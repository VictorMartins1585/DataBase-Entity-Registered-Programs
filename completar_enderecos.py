"""
Completa endereço e território de entidades e programas antigos — consulta a BrasilAPI pelo CEP.

Uso (na pasta do app, com o territorio.py ao lado, de preferência com o app FECHADO):
    python completar_enderecos.py sistema.db                 # SIMULAÇÃO: não grava nada, só gera o Excel
    python completar_enderecos.py sistema.db --gravar        # grava (faz backup antes)
    python completar_enderecos.py sistema.db --limite 20     # simulação rápida com 20 CEPs, para testar

Regras:
  - Só preenche campos VAZIOS. Nada que já está salvo é alterado.
  - Rua e bairro vêm da BrasilAPI (/api/cep/v1/<cep>).
  - Distrito, subprefeitura e conselho seguem a mesma regra do cadastro (territorio.montar_territorio):
    casamento exato do bairro na tabela territorios_sp, sem ambiguidade, e sem contradizer o que já está salvo.
    Se o bairro apontar para um conselho diferente do salvo, NADA do território é preenchido: vai para revisão.
  - Programa com CEP vazio, 00000-000 ou igual ao da sede herda os dados da sede (sem consultar a API).
  - Programa com CEP fora da capital ou sem entidade: só aparece no relatório.
  - Respostas da API ficam em cache (cache_ceps.json): se o script parar, roda de novo e continua de onde parou,
    e a gravação usa as mesmas respostas da simulação.
  - Com --gravar: backup em BackupBanco\\ e gravação numa transação só (se der erro, nada muda).
"""

import argparse
import json
import os
import shutil
import sqlite3
import sys
import time
from datetime import datetime

import pandas as pd
import requests

from territorio import (IndiceTerritorios, ReferenciaCeps, montar_territorio, limpar_cep,
                        cep_da_capital_sp)

URL = "https://brasilapi.com.br/api/cep/v1/{}"
CEP_ZERO = '00000000'

CAMPOS_ENT = ('rua', 'bairro', 'distrito', 'subprefeitura', 'conselho_tutelar')
CAMPOS_PROG = ('rua_se', 'bairro_se', 'distrito_se', 'subprefeitura_se', 'conselho_se')
ROTULOS = ('rua', 'bairro', 'distrito', 'subprefeitura', 'conselho')


def vazio(v):
    return v is None or str(v).strip() in ('', 'None', 'nan')


def txt(v):
    return '' if vazio(v) else str(v).strip()


# ------------------------------------------------------------------ BrasilAPI + cache

class ConsultaCep:
    def __init__(self, caminho_cache, pausa, tentativas=3):
        self.caminho = caminho_cache
        self.pausa = pausa
        self.tentativas = tentativas
        self.cache = {}
        if os.path.exists(caminho_cache):
            with open(caminho_cache, encoding='utf-8') as f:
                self.cache = json.load(f)
        self.novas = 0
        self.sessao = requests.Session()

    def salvar(self):
        tmp = self.caminho + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(self.cache, f, ensure_ascii=False, indent=0)
        os.replace(tmp, self.caminho)

    def consultar(self, cep8):
        """{'status': 'ok'|'nao_encontrado'|'erro', 'rua', 'bairro', 'cidade', 'uf', 'erro'}.
        Só 'ok' e 'nao_encontrado' entram no cache; erro é tentado de novo na próxima rodada."""
        if cep8 in self.cache:
            return self.cache[cep8]
        ultimo_erro = ''
        for tentativa in range(self.tentativas):
            time.sleep(self.pausa if tentativa == 0 else self.pausa * 5 * (2 ** tentativa))
            try:
                r = self.sessao.get(URL.format(cep8), timeout=10)
            except requests.RequestException as e:
                ultimo_erro = f'conexão: {e.__class__.__name__}'
                continue
            if r.status_code == 200:
                d = r.json()
                res = {'status': 'ok', 'rua': d.get('street') or '', 'bairro': d.get('neighborhood') or '',
                       'cidade': d.get('city') or '', 'uf': d.get('state') or ''}
                break
            if r.status_code == 404:
                res = {'status': 'nao_encontrado', 'rua': '', 'bairro': '', 'cidade': '', 'uf': ''}
                break
            ultimo_erro = f'HTTP {r.status_code}'   # 429 / 5xx: espera mais e tenta de novo
        else:
            return {'status': 'erro', 'rua': '', 'bairro': '', 'cidade': '', 'uf': '', 'erro': ultimo_erro}
        self.cache[cep8] = res
        self.novas += 1
        if self.novas % 25 == 0:
            self.salvar()
        return res


# ------------------------------------------------------------------ cálculo

def classificar(antes, depois, avisos, api):
    faltava = [i for i, v in enumerate(antes) if vazio(v)]
    preencheu = [i for i in faltava if not vazio(depois[i])]
    if not faltava:
        return 'já completo'
    if any('mas o cadastro tem outro valor' in a for a in avisos):
        return 'conflito (revisar)'
    if api and api['status'] == 'erro':
        return 'erro na API (rodar de novo)'
    if api and api['status'] == 'nao_encontrado' and not preencheu:
        return 'CEP não encontrado na API'
    if len(preencheu) == len(faltava):
        return 'completo'
    if preencheu:
        return 'parcial'
    return 'não resolvido'


def proposta(salvo, api, indice, referencia, cep):
    """salvo: (rua, bairro, distrito, sub, conselho). Devolve (novo, avisos) só completando vazios."""
    rua, bairro, d, s, c = (txt(x) for x in salvo)
    rua_api = (api or {}).get('rua', '')
    bairro_api = (api or {}).get('bairro', '')
    terr, avisos = montar_territorio(indice, d, s, c, bairros=[bairro, bairro_api],
                                     cep=cep, referencia=referencia)
    novo = (rua or rua_api, bairro or bairro_api, terr['distrito'], terr['subprefeitura'], terr['conselho'])
    # garantia extra: nunca troca o que já existe
    novo = tuple(txt(a) if not vazio(a) else txt(n) for a, n in zip(salvo, novo))
    return novo, avisos


def linha_relatorio(ident, nome, cep, salvo, novo, status, avisos, api, extra=None):
    l = {**(extra or {}), 'id': ident, 'nome': nome, 'cep': cep, 'status': status}
    for r, a, n in zip(ROTULOS, salvo, novo):
        l[f'{r} (antes)'] = txt(a)
        l[f'{r} (novo)'] = txt(n) if vazio(a) and not vazio(n) else ''
    l['bairro da API'] = (api or {}).get('bairro', '')
    l['cidade da API'] = (api or {}).get('cidade', '')
    l['avisos'] = ' | '.join(a for a in avisos if a)
    return l


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('db')
    ap.add_argument('--gravar', action='store_true', help='grava no banco (faz backup antes)')
    ap.add_argument('--saida', default=None, help='Excel do relatório')
    ap.add_argument('--cache', default='cache_ceps.json')
    ap.add_argument('--pausa', type=float, default=1.0, help='segundos entre consultas (padrão 1)')
    ap.add_argument('--limite', type=int, default=0, help='consultar no máximo N CEPs novos (teste)')
    args = ap.parse_args()

    agora = datetime.now().strftime('%Y-%m-%d_%H-%M')
    saida = args.saida or f"relatorio_enderecos_{'GRAVADO' if args.gravar else 'simulacao'}_{agora}.xlsx"

    con = sqlite3.connect(args.db)
    indice = IndiceTerritorios(con.execute(
        'SELECT bairro, distrito, subprefeitura, conselho FROM territorios_sp').fetchall())
    referencia = ReferenciaCeps(
        con.execute('SELECT cep, distrito, subprefeitura, conselho_tutelar FROM entidades').fetchall()
        + con.execute('SELECT cep_se, distrito_se, subprefeitura_se, conselho_se FROM servicos').fetchall())

    ents = con.execute(f"SELECT rowid, registro, nome_ong, cep, {', '.join(CAMPOS_ENT)} FROM entidades").fetchall()
    progs = con.execute(f"SELECT rowid, registro_se, id_programa, servico_programa, cep_se, "
                        f"{', '.join(CAMPOS_PROG)} FROM servicos").fetchall()
    sede_cep = {e[1]: limpar_cep(e[3]) for e in ents}

    # CEPs que precisam de consulta
    precisa = []
    for e in ents:
        if any(vazio(v) for v in e[4:]) and limpar_cep(e[3]):
            precisa.append(limpar_cep(e[3]))
    for p in progs:
        cep = limpar_cep(p[4])
        if (p[1] in sede_cep and cep and cep != CEP_ZERO and cep != sede_cep[p[1]]
                and cep_da_capital_sp(cep) and any(vazio(v) for v in p[5:])):
            precisa.append(cep)
    precisa = list(dict.fromkeys(precisa))

    api = ConsultaCep(args.cache, args.pausa)
    faltam = [c for c in precisa if c not in api.cache]
    no_cache = len(precisa) - len(faltam)
    if args.limite:
        faltam = faltam[:args.limite]
    print(f'{len(precisa)} CEPs necessários; {no_cache} já no cache; '
          f'consultando {len(faltam)} (≈{len(faltam) * args.pausa / 60:.0f} min)...')
    respostas = {}
    inicio = time.time()
    try:
        for i, cep in enumerate(faltam, 1):
            respostas[cep] = api.consultar(cep)
            if i % 50 == 0 or i == len(faltam):
                print(f'  {i}/{len(faltam)}  ({time.time() - inicio:.0f}s)')
    finally:
        api.salvar()
    for cep in precisa:
        if cep not in respostas:
            respostas[cep] = api.cache.get(cep) or {'status': 'nao_consultado', 'rua': '', 'bairro': ''}

    # ---------------- entidades
    rel_ent, upd_ent, novo_sede = [], [], {}
    for rowid, reg, nome, cep_raw, *salvo in ents:
        cep = limpar_cep(cep_raw)
        r = respostas.get(cep) if any(vazio(v) for v in salvo) else None
        novo, avisos = proposta(salvo, r, indice, referencia, cep)
        status = classificar(salvo, novo, avisos, r)
        if r and r['status'] == 'nao_consultado':
            status = 'não consultado (--limite)'
        novo_sede[reg] = (cep, novo)
        if status != 'já completo':
            rel_ent.append(linha_relatorio(reg, nome, cep_raw, salvo, novo, status, avisos, r))
        mud = {c: n for c, a, n in zip(CAMPOS_ENT, salvo, novo) if vazio(a) and not vazio(n)}
        if mud:
            upd_ent.append((rowid, mud))

    # ---------------- programas
    rel_prog, upd_prog = [], []
    for rowid, reg, id_prog, nome, cep_raw, *salvo in progs:
        if not any(vazio(v) for v in salvo):
            continue
        cep = limpar_cep(cep_raw)
        extra = {'registro da entidade': reg}
        r, avisos = None, []
        if reg not in sede_cep:
            novo, status = tuple(salvo), 'sem entidade cadastrada'
        elif not cep or cep == CEP_ZERO or cep == sede_cep[reg]:
            # mesmo endereço da sede: herda o que a sede tem (ou terá) — só nos campos vazios
            _, novo_s = novo_sede[reg]
            if any(not vazio(v) for v in salvo[2:]):
                # já tem parte do território próprio: completa pela regra, usando o bairro da sede
                novo, avisos = proposta(salvo, {'rua': novo_s[0], 'bairro': novo_s[1]},
                                        indice, referencia, sede_cep[reg])
            else:
                novo = tuple(txt(a) if not vazio(a) else txt(n) for a, n in zip(salvo, novo_s))
            status = classificar(salvo, novo, avisos, None)
            if status not in ('já completo', 'conflito (revisar)'):
                status += ' (herdado da sede)'
        elif not cep_da_capital_sp(cep):
            novo, status = tuple(salvo), 'CEP fora da capital (revisar)'
        else:
            r = respostas.get(cep)
            novo, avisos = proposta(salvo, r, indice, referencia, cep)
            status = classificar(salvo, novo, avisos, r)
            if r and r['status'] == 'nao_consultado':
                status = 'não consultado (--limite)'
        rel_prog.append(linha_relatorio(id_prog or rowid, nome, cep_raw, salvo, novo, status, avisos, r, extra))
        mud = {c: n for c, a, n in zip(CAMPOS_PROG, salvo, novo) if vazio(a) and not vazio(n)}
        if mud:
            upd_prog.append((rowid, mud))

    # ---------------- resumo
    df_e, df_p = pd.DataFrame(rel_ent), pd.DataFrame(rel_prog)
    resumo = [('Modo', 'GRAVAÇÃO' if args.gravar else 'SIMULAÇÃO (nada foi gravado)'),
              ('CEPs consultados/no cache', len(precisa)),
              ('Entidades que seriam alteradas', len(upd_ent)),
              ('Programas que seriam alterados', len(upd_prog))]
    for nome_t, df in (('Entidades', df_e), ('Programas', df_p)):
        if len(df):
            for st, n in df['status'].value_counts().items():
                resumo.append((f'{nome_t}: {st}', n))
    df_r = pd.DataFrame(resumo, columns=['item', 'quantidade'])
    pend = lambda df: df[~df['status'].str.startswith(('completo', 'já completo'))] if len(df) else df

    # ---------------- gravação
    backup = ''
    if args.gravar:
        pasta = os.path.join(os.path.dirname(os.path.abspath(args.db)), 'BackupBanco')
        os.makedirs(pasta, exist_ok=True)
        backup = os.path.join(pasta, f'backupSistema_antes_enderecos_{agora}.db')
        destino = sqlite3.connect(backup)
        con.backup(destino)
        destino.close()
        print(f'Backup criado: {backup}')
        try:
            with con:   # uma transação só: erro = rollback de tudo
                for tabela, lista in (('entidades', upd_ent), ('servicos', upd_prog)):
                    for rowid, mud in lista:
                        for col, val in mud.items():
                            con.execute(f'UPDATE {tabela} SET {col} = ? WHERE rowid = ? '
                                        f"AND ({col} IS NULL OR TRIM({col}) = '')", (val, rowid))
            print(f'Gravado: {len(upd_ent)} entidades e {len(upd_prog)} programas.')
        except Exception:
            print('ERRO na gravação: nada foi alterado (rollback).')
            raise
        df_r.loc[len(df_r)] = ('Backup', backup)
    con.close()

    with pd.ExcelWriter(saida, engine='openpyxl') as w:
        df_r.to_excel(w, sheet_name='Resumo', index=False)
        df_e.to_excel(w, sheet_name='Entidades', index=False)
        df_p.to_excel(w, sheet_name='Programas', index=False)
        pend(df_e).to_excel(w, sheet_name='Revisar_entidades', index=False)
        pend(df_p).to_excel(w, sheet_name='Revisar_programas', index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = 'A2'
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    45, max(10, *(len(str(c.value or '')) for c in col[:200])))
            ws.auto_filter.ref = ws.dimensions
    print(f'Relatório: {saida}')
    print(df_r.to_string(index=False))


if __name__ == '__main__':
    main()
