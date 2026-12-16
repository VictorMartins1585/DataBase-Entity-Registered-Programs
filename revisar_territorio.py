"""
Confere e completa distrito / subprefeitura / conselho tutelar de entidades e programas
usando os MAPAS OFICIAIS da Prefeitura (GeoSampa), a partir da rua + número.

Uso (na pasta do app, de preferência com o app FECHADO):
    python revisar_territorio.py sistema.db                    # SIMULAÇÃO: não grava nada, só gera o Excel
    python revisar_territorio.py sistema.db --gravar           # grava (faz backup antes)
    python revisar_territorio.py sistema.db --limite 30        # teste rápido: só 30 cadastros
    python revisar_territorio.py sistema.db --atualizar-mapas  # baixa de novo os mapas do GeoSampa

Regras:
  - Os mapas oficiais ficam na pasta geo\\ (baixados na primeira vez). As ruas consultadas ficam em
    geo\\cache_logradouros.json: se o script parar, roda de novo e continua de onde parou.
  - Só preenche campos VAZIOS, e só quando o endereço caiu num território sem dúvida.
  - Se o território oficial for diferente do que está salvo, NADA é alterado: o cadastro vai para
    a tela de revisão (/territorio/revisao), onde alguém decide "usar o oficial" ou "manter".
  - Rua na divisa, rua com nome repetido na cidade ou rua não encontrada também vão para revisão.
  - Conferência: se o ponto achado ficar a mais de 1,5 km do distrito que o bairro/CEP indica, o
    cadastro vai para revisão ('diverge') em vez de ser preenchido. A base oficial de ruas tem
    lacunas (ex.: nomes como 'PRATES - COREIA'), e isso evita gravar um lugar errado.
  - Conselho salvo como SIGILOSO ou DIVERSOS nunca é mexido.
  - Programa no mesmo CEP da sede e sem território próprio continua herdando o da sede (não é gravado).
  - Com --gravar: backup em BackupBanco\\ e gravação numa transação só (se der erro, nada muda).
"""

import argparse
import json
import os
import sqlite3
import time
from datetime import datetime

import pandas as pd

from territorio import IndiceTerritorios, limpar_cep, cep_da_capital_sp, zona_por_cep
from territorio_oficial import (PASTA_GEO, MapaOficial, Logradouros, TabelaOficial, baixar_mapas,
                                localizar, mesmo_nome, chave, distrito_base)

CEP_ZERO = '00000000'
INTOCAVEIS = {'SIGILOSO', 'DIVERSOS'}
SEM_VALOR = {'', 'NONE', 'NAN', 'NAO INFORMADO', 'VERIFICAR'}
CAMPOS = ('distrito', 'subprefeitura', 'conselho')
COLS_ENT = ('distrito', 'subprefeitura', 'conselho_tutelar')
COLS_PROG = ('distrito_se', 'subprefeitura_se', 'conselho_se')

SQL_REVISAO = """
CREATE TABLE IF NOT EXISTS revisao_territorio (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    tabela TEXT NOT NULL,            -- 'entidades' ou 'servicos'
    chave TEXT NOT NULL,             -- registro da entidade ou rowid do programa
    nome TEXT,
    endereco TEXT,
    motivo TEXT,                     -- conflito | divisa | homonimo | diverge | nao_encontrado
    detalhe TEXT,
    distrito_salvo TEXT, subprefeitura_salvo TEXT, conselho_salvo TEXT,
    distrito_oficial TEXT, subprefeitura_oficial TEXT, conselho_oficial TEXT,
    candidatos TEXT,                 -- JSON com as opções oficiais (divisa/homônimo)
    decisao TEXT,                    -- NULL = pendente | oficial | mantido
    decidido_em TEXT,
    criado_em TEXT
)"""


def vazio(v):
    return v is None or chave(v) in SEM_VALOR


def txt(v):
    return '' if v is None or str(v).strip() in ('None', 'nan') else str(v).strip()


def comparar(salvo, oficial):
    """Lista de campos em que o salvo (preenchido) difere do oficial.
    'CIDADE TIRADENTES I' como distrito conta como 'CIDADE TIRADENTES' (sufixo da tabela antiga)."""
    dif = []
    for c, s in zip(CAMPOS, salvo):
        if vazio(s) or not oficial.get(c):
            continue
        s_cmp = distrito_base(s) if c == 'distrito' else s
        if not mesmo_nome(s_cmp, oficial[c]):
            dif.append(c)
    return dif


def distritos_do_bairro(indice, bairros):
    """Distritos que a tabela antiga dá para os bairros (só casamento exato e sem ambiguidade)."""
    saida = []
    for b in bairros:
        if b:
            r = indice.resolver(b)
            if r.resolvido and r.territorio.distrito:
                saida.append(distrito_base(r.territorio.distrito))
    return saida


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('db')
    ap.add_argument('--gravar', action='store_true', help='grava no banco (faz backup antes)')
    ap.add_argument('--saida', default=None, help='Excel do relatório')
    ap.add_argument('--atualizar-mapas', action='store_true', help='baixa de novo as camadas do GeoSampa')
    ap.add_argument('--offline', action='store_true', help='não consulta o GeoSampa (usa só o cache)')
    ap.add_argument('--limite', type=int, default=0, help='processar só N cadastros de cada tabela (teste)')
    ap.add_argument('--cache-ceps', default='cache_ceps.json', help='bairros dos Correios (do completar_enderecos)')
    args = ap.parse_args()

    if args.atualizar_mapas or not MapaOficial.disponivel():
        baixar_mapas()
    mapa = MapaOficial()
    tabela = TabelaOficial()
    logr = Logradouros(online=not args.offline)

    agora = datetime.now().strftime('%Y-%m-%d_%H-%M')
    saida = args.saida or f"relatorio_territorio_{'GRAVADO' if args.gravar else 'simulacao'}_{agora}.xlsx"

    ceps = {}
    if os.path.exists(args.cache_ceps):
        with open(args.cache_ceps, encoding='utf-8') as f:
            ceps = json.load(f)

    con = sqlite3.connect(args.db)
    indice = IndiceTerritorios(con.execute(
        'SELECT bairro, distrito, subprefeitura, conselho FROM territorios_sp').fetchall())

    ents = con.execute(f"SELECT rowid, registro, nome_ong, cep, rua, numero, bairro, "
                       f"{', '.join(COLS_ENT)} FROM entidades").fetchall()
    progs = con.execute(f"SELECT rowid, registro_se, id_programa, servico_programa, cep_se, rua_se, numero_se, "
                        f"bairro_se, {', '.join(COLS_PROG)} FROM servicos").fetchall()
    if args.limite:
        ents, progs = ents[:args.limite], progs[:args.limite]
    sede = {e[1]: e for e in ents}
    if args.limite:  # programas do teste precisam da sede mesmo fora do limite
        sede.update({e[1]: e for e in con.execute(
            f"SELECT rowid, registro, nome_ong, cep, rua, numero, bairro, {', '.join(COLS_ENT)} FROM entidades")})

    resultados = {}   # (rua, numero, cep) -> Localizacao

    def local(rua, numero, cep, bairro):
        k = (chave(rua), str(numero or ''), cep)
        if k not in resultados:
            bairro_api = (ceps.get(cep) or {}).get('bairro', '')
            resultados[k] = localizar(mapa, logr, rua, numero,
                                      distritos_dica=distritos_do_bairro(indice, [bairro, bairro_api]),
                                      zona_cep=zona_por_cep(cep) if cep else '')
            if len(resultados) % 100 == 0:
                logr.salvar()
                print(f'  {len(resultados)} endereços ({logr.consultas} ruas consultadas no GeoSampa)')
        return resultados[k]

    rel_ent, rel_prog, upd, revisao = [], [], [], []

    def avaliar(tabela_db, ident, nome, endereco, salvo, loc, cols, rowid, herda=False):
        """Decide o que fazer com um cadastro. Devolve a linha do relatório."""
        salvo = [txt(s) for s in salvo]
        of = {'distrito': loc.distrito, 'subprefeitura': loc.subprefeitura, 'conselho': loc.conselho}
        motivo, mud = '', {}
        if chave(salvo[2]) in INTOCAVEIS:
            status = f'ignorado (conselho {salvo[2]})'
        elif loc.status in ('sem_rede', 'sem_rua'):
            status = 'não verificado: ' + loc.detalhe
        elif not loc.resolvido:
            status, motivo = 'revisar: ' + loc.status, loc.status
        else:
            dif = comparar(salvo, of)
            if dif:
                status, motivo = 'conflito: ' + ', '.join(dif), 'conflito'
            elif herda and all(vazio(s) for s in salvo):
                status = 'herda da sede'
            else:
                mud = {col: of[c] for c, col, s in zip(CAMPOS, cols, salvo) if vazio(s) and of[c]}
                status = 'preencher: ' + ', '.join(c for c, s in zip(CAMPOS, salvo) if vazio(s) and of[c]) \
                    if mud else 'confere'
        if mud:
            upd.append((tabela_db, rowid, mud))
        if motivo:
            revisao.append({
                'tabela': tabela_db, 'chave': str(ident if tabela_db == 'entidades' else rowid), 'nome': nome,
                'endereco': endereco, 'motivo': motivo, 'detalhe': loc.detalhe,
                'distrito_salvo': salvo[0], 'subprefeitura_salvo': salvo[1], 'conselho_salvo': salvo[2],
                'distrito_oficial': of['distrito'], 'subprefeitura_oficial': of['subprefeitura'],
                'conselho_oficial': of['conselho'],
                'candidatos': json.dumps(loc.candidatos, ensure_ascii=False) if loc.candidatos else '',
            })
        return {'id': ident, 'nome': nome, 'endereço usado': endereco, 'status': status,
                'distrito salvo': salvo[0], 'distrito oficial': of['distrito'],
                'subprefeitura salva': salvo[1], 'subprefeitura oficial': of['subprefeitura'],
                'conselho salvo': salvo[2], 'conselho oficial': of['conselho'],
                'zona oficial': loc.zona, 'localização': loc.status, 'detalhe': loc.detalhe,
                'lat': loc.lat, 'lon': loc.lon}

    print(f'Entidades: {len(ents)}  Programas: {len(progs)}')
    inicio = time.time()
    try:
        for rowid, reg, nome, cep_raw, rua, numero, bairro, *salvo in ents:
            cep = limpar_cep(cep_raw)
            loc = local(rua, numero, cep, bairro)
            rel_ent.append(avaliar('entidades', reg, nome, f'{txt(rua)}, {txt(numero)} - CEP {txt(cep_raw)}',
                                   salvo, loc, COLS_ENT, rowid))

        for rowid, reg, id_prog, nome, cep_raw, rua, numero, bairro, *salvo in progs:
            cep = limpar_cep(cep_raw)
            s = sede.get(reg)
            mesmo = s is not None and (not cep or cep == CEP_ZERO or cep == limpar_cep(s[3]))
            if s is None and not txt(rua):
                rel_prog.append({'id': id_prog or rowid, 'nome': nome, 'status': 'sem entidade cadastrada'})
                continue
            if cep and cep != CEP_ZERO and not cep_da_capital_sp(cep):
                rel_prog.append({'id': id_prog or rowid, 'nome': nome, 'status': 'CEP fora da capital'})
                continue
            if mesmo:
                rua_u = txt(rua) or txt(s[4])
                num_u = txt(numero) or txt(s[5])
                cep_u = limpar_cep(s[3])
                bairro_u = txt(bairro) or txt(s[6])
            else:
                rua_u, num_u, cep_u, bairro_u = txt(rua) or (ceps.get(cep) or {}).get('rua', ''), txt(numero), cep, txt(bairro)
            loc = local(rua_u, num_u, cep_u, bairro_u)
            linha = avaliar('servicos', id_prog or rowid, nome, f'{rua_u}, {num_u} - CEP {cep_u}',
                            salvo, loc, COLS_PROG, rowid, herda=mesmo)
            linha['registro da entidade'] = reg
            rel_prog.append(linha)
    finally:
        logr.salvar()
    print(f'Endereços localizados: {len(resultados)} em {time.time() - inicio:.0f}s '
          f'({logr.consultas} ruas consultadas agora no GeoSampa)')

    # --------------------------------------------- tabela oficial e territorios_sp divergente
    df_tab = pd.DataFrame([{**t, 'conselhos': ' | '.join(t['conselhos'])}
                           for t in sorted(tabela.por_distrito.values(), key=lambda t: chave(t['distrito']))])
    diverg = []
    for id_, b, d, s, c in con.execute('SELECT id, bairro, distrito, subprefeitura, conselho FROM territorios_sp'):
        t = tabela.do_distrito(d)
        if not t:
            diverg.append({'id': id_, 'bairro': b, 'distrito': d, 'subprefeitura': s, 'conselho': c,
                           'problema': 'distrito não existe na divisão oficial'})
            continue
        probs = []
        if s and not mesmo_nome(s, t['subprefeitura']):
            probs.append(f"subprefeitura oficial: {t['subprefeitura']}")
        if c and not any(mesmo_nome(c, x) for x in t['conselhos']):
            probs.append(f"conselho oficial: {' ou '.join(t['conselhos'])}")
        if probs:
            diverg.append({'id': id_, 'bairro': b, 'distrito': d, 'subprefeitura': s, 'conselho': c,
                           'problema': '; '.join(probs)})
    df_div = pd.DataFrame(diverg)

    # ------------------------------------------------------------------------- resumo
    df_e, df_p = pd.DataFrame(rel_ent), pd.DataFrame(rel_prog)
    resumo = [('Modo', 'GRAVAÇÃO' if args.gravar else 'SIMULAÇÃO (nada foi gravado)'),
              ('Mapas oficiais gerados em', tabela.gerado_em),
              ('Entidades que teriam campos vazios preenchidos', sum(1 for u in upd if u[0] == 'entidades')),
              ('Programas que teriam campos vazios preenchidos', sum(1 for u in upd if u[0] == 'servicos')),
              ('Cadastros para a tela de revisão', len(revisao)),
              ('Linhas da territorios_sp que divergem do oficial', len(df_div))]
    for nome_t, df in (('Entidades', df_e), ('Programas', df_p)):
        if len(df):
            for st, n in df['status'].str.replace(r':.*', '', regex=True).value_counts().items():
                resumo.append((f'{nome_t}: {st}', n))
    df_r = pd.DataFrame(resumo, columns=['item', 'quantidade'])

    # ------------------------------------------------------------------------- gravação
    if args.gravar:
        pasta = os.path.join(os.path.dirname(os.path.abspath(args.db)), 'BackupBanco')
        os.makedirs(pasta, exist_ok=True)
        backup = os.path.join(pasta, f'backupSistema_antes_territorio_{agora}.db')
        destino = sqlite3.connect(backup)
        con.backup(destino)
        destino.close()
        print(f'Backup criado: {backup}')
        try:
            with con:   # uma transação só: erro = rollback de tudo
                for tabela_db, rowid, mud in upd:
                    for col, val in mud.items():
                        con.execute(f'UPDATE {tabela_db} SET {col} = ? WHERE rowid = ? '
                                    f"AND ({col} IS NULL OR TRIM({col}) = '' OR UPPER(TRIM({col})) "
                                    f"IN ('NONE', 'NAN', 'VERIFICAR', 'NÃO INFORMADO', 'NAO INFORMADO'))",
                                    (val, rowid))
                con.execute(SQL_REVISAO)
                # pendências antigas saem; decisões já tomadas ficam (e não voltam a aparecer
                # enquanto o oficial e o salvo forem os mesmos de quando alguém decidiu)
                con.execute('DELETE FROM revisao_territorio WHERE decisao IS NULL')
                decididos = {(r[0], r[1], r[2], r[3], r[4]) for r in con.execute(
                    'SELECT tabela, chave, conselho_salvo, conselho_oficial, distrito_oficial '
                    'FROM revisao_territorio WHERE decisao IS NOT NULL')}
                n_rev = 0
                for r in revisao:
                    if (r['tabela'], r['chave'], r['conselho_salvo'], r['conselho_oficial'],
                            r['distrito_oficial']) in decididos:
                        continue
                    cols = list(r) + ['criado_em']
                    con.execute(f"INSERT INTO revisao_territorio ({', '.join(cols)}) VALUES "
                                f"({', '.join('?' * len(cols))})", [*r.values(), agora])
                    n_rev += 1
            print(f'Gravado: {len(upd)} cadastros completados; {n_rev} pendências na tela de revisão.')
        except Exception:
            print('ERRO na gravação: nada foi alterado (rollback).')
            raise
        df_r.loc[len(df_r)] = ('Backup', backup)
    con.close()

    revisar = lambda df: df[df['status'].str.startswith(('conflito', 'revisar'))] if len(df) else df
    with pd.ExcelWriter(saida, engine='openpyxl') as w:
        df_r.to_excel(w, sheet_name='Resumo', index=False)
        df_tab.to_excel(w, sheet_name='Tabela_oficial', index=False)
        df_div.to_excel(w, sheet_name='territorios_sp_divergente', index=False)
        df_e.to_excel(w, sheet_name='Entidades', index=False)
        df_p.to_excel(w, sheet_name='Programas', index=False)
        revisar(df_e).to_excel(w, sheet_name='Revisar_entidades', index=False)
        revisar(df_p).to_excel(w, sheet_name='Revisar_programas', index=False)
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
