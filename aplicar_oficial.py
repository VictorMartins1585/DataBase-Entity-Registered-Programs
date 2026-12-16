"""
Aplica "Usar oficial" em lote nas pendências da tela de revisão de território.

Uso (na pasta do app, de preferência com o app FECHADO):
    python aplicar_oficial.py sistema.db                      # SIMULAÇÃO: só conta, não grava
    python aplicar_oficial.py sistema.db --gravar             # grava os conflitos (faz backup antes)
    python aplicar_oficial.py sistema.db --gravar --diverge-mesma-zona
        # também grava os casos "endereço x bairro/CEP não batem" em que o ponto oficial
        # fica na MESMA zona da faixa do CEP (sinal de que o bairro salvo é que está errado)

Regras:
  - Só pendências (decisao vazia). Decisões já tomadas na tela não são tocadas.
  - motivo 'conflito': o endereço caiu num território oficial sem dúvida -> grava o oficial.
  - divisa, homônimo e rua não encontrada: NÃO há um valor oficial único -> ficam para a tela.
  - Cada linha aplicada fica marcada como decisao='oficial' e pode ser desfeita na tela
    (o "desfazer" volta o que estava salvo antes).
"""

import argparse
import os
import re
import sqlite3
from datetime import datetime

from territorio import zona_por_cep
from territorio_oficial import TabelaOficial

COLS = {'entidades': ('distrito', 'subprefeitura', 'conselho_tutelar'),
        'servicos': ('distrito_se', 'subprefeitura_se', 'conselho_se')}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('db')
    ap.add_argument('--gravar', action='store_true')
    ap.add_argument('--diverge-mesma-zona', action='store_true')
    args = ap.parse_args()

    tabela = TabelaOficial()
    con = sqlite3.connect(args.db)
    linhas = con.execute(
        "SELECT id, tabela, chave, motivo, endereco, distrito_oficial, subprefeitura_oficial, conselho_oficial "
        "FROM revisao_territorio WHERE decisao IS NULL").fetchall()

    aplicar, cont = [], {}
    for id_, tab, chave, motivo, endereco, d, s, c in linhas:
        grupo = motivo
        if motivo == 'diverge' and d:
            m = re.search(r'CEP\s*([\d.-]+)', endereco or '')
            zona_cep = zona_por_cep(m.group(1)) if m else ''
            of = tabela.do_distrito(d)
            grupo = 'diverge (mesma zona do CEP)' if zona_cep and of and of['zona'] == zona_cep \
                else 'diverge (zona diferente / sem CEP)'
        cont[grupo] = cont.get(grupo, 0) + 1
        if not d:
            continue
        if motivo == 'conflito' or (args.diverge_mesma_zona and grupo == 'diverge (mesma zona do CEP)'):
            aplicar.append((id_, tab, chave, (d, s, c)))

    print('Pendências por grupo:')
    for g, n in sorted(cont.items(), key=lambda x: -x[1]):
        print(f'  {g}: {n}')
    print(f'Seriam aplicadas: {len(aplicar)}')

    if not args.gravar:
        print('SIMULAÇÃO: nada foi gravado. Use --gravar para aplicar.')
        return

    agora = datetime.now().strftime('%Y-%m-%d_%H-%M')
    pasta = os.path.join(os.path.dirname(os.path.abspath(args.db)), 'BackupBanco')
    os.makedirs(pasta, exist_ok=True)
    backup = os.path.join(pasta, f'backupSistema_antes_aplicar_oficial_{agora}.db')
    destino = sqlite3.connect(backup)
    con.backup(destino)
    destino.close()
    print(f'Backup criado: {backup}')

    feitos = sem_cadastro = 0
    quando = datetime.now().strftime('%Y-%m-%d %H:%M')
    try:
        with con:
            for id_, tab, chave, valores in aplicar:
                cols = COLS[tab]
                sets = [(col, v) for col, v in zip(cols, valores) if v]
                if tab == 'entidades':
                    onde, par = 'registro = ?', chave
                else:
                    onde, par = 'rowid = ?', int(chave)
                cur = con.execute(f"UPDATE {tab} SET {', '.join(f'{c} = ?' for c, _ in sets)} WHERE {onde}",
                                  [v for _, v in sets] + [par])
                if cur.rowcount == 0:
                    sem_cadastro += 1
                    continue
                con.execute("UPDATE revisao_territorio SET decisao = 'oficial', decidido_em = ? WHERE id = ?",
                            (quando, id_))
                feitos += 1
        print(f'Gravado: {feitos} cadastros com o território oficial. '
              f'{sem_cadastro} pendências apontavam para cadastro que não existe mais (ficaram pendentes).')
    except Exception:
        print('ERRO na gravação: nada foi alterado (rollback).')
        raise
    finally:
        con.close()


if __name__ == '__main__':
    main()
