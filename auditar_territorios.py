"""
Auditoria de território do sistema.db — gera uma planilha para revisão.

Uso (na pasta do app, com o territorio.py ao lado):
    python auditar_territorios.py sistema.db
    python auditar_territorios.py sistema.db --com-api      # também consulta a BrasilAPI (lento)
    python auditar_territorios.py sistema.db --saida minha_auditoria.xlsx

Abas geradas:
  Resumo                  contagens de cada verificação
  Tabela_bairros_ambiguos mesmo nome de bairro com territórios diferentes na territorios_sp
  Tabela_distritos        distritos ligados a mais de uma subprefeitura ou conselho
  CEPs_suspeitos          CEPs de entidades/programas com formato quebrado ou fora da capital
  Entidades               território salvo x o que a regra nova encontraria, com status
  Programas  (--com-api)  programas com CEP próprio: território do local x conselho da sede
                          (o certificado de programas antigo imprimia sempre o da sede)
  Desempate_por_CEP       cadastros com bairro de nome repetido: o que o desempate pelo CEP
                          escolheria x o que está salvo (o próprio cadastro fica de fora do
                          teste, para medir a taxa de acerto de verdade)

Nada é gravado no banco. A planilha é só para conferência.
"""

import argparse
import re
import sqlite3
import sys
import time
import unicodedata

import pandas as pd
import requests

from territorio import (IndiceTerritorios, ReferenciaCeps, RESOLVIDOS, montar_territorio, limpar_cep,
                        diagnosticar_cep, normalizar_nome)


# ----------------------------------------------------------- regra ANTIGA (só p/ comparar)
def _normalizar_antigo(texto):
    if not texto:
        return ""
    texto = str(texto)
    texto = ''.join(c for c in unicodedata.normalize('NFD', texto) if unicodedata.category(c) != 'Mn').lower()
    texto = re.sub(r'\s*\((zl|zs|zn|zo|zc|zona leste|zona sul|zona norte|zona oeste|centro)\)\s*', '', texto)
    texto = texto.replace('jd.', 'jardim ').replace('vl.', 'vila ').replace('pq.', 'parque ')
    texto = re.sub(r'\s+', ' ', texto)
    return texto.strip()


def regra_antiga_programas(linhas_tabela, bairro_api):
    """Cópia da lógica de gerar_certificado_programas do app.py antigo."""
    b = _normalizar_antigo(bairro_api)
    if not b:
        return None
    for bairro, distrito, sub, conselho in linhas_tabela:
        tb = _normalizar_antigo(bairro)
        if tb and (tb == b or b in tb):
            return (bairro, distrito, sub, conselho)
    return None


def regra_antiga_certificado(linhas_tabela, bairro_api):
    """Cópia da lógica de gerar_certificado (registro) do app.py antigo."""
    b = _normalizar_antigo(bairro_api)
    for bairro, distrito, sub, conselho in linhas_tabela:
        tb = _normalizar_antigo(bairro)
        if tb and (tb in b or b in tb):
            return (bairro, distrito, sub, conselho)
    return None


def cep_como_o_app_antigo_lia(cep):
    """O app antigo só tirava os não-dígitos: '2856000.0' virava '28560000'."""
    d = ''.join(filter(str.isdigit, str(cep or '')))
    return d if len(d) == 8 else ''


def avaliar(valores, referencia):
    """'SIM' se algum campo impresso contradiz a referência; 'não verificável' se
    imprimiu algo que não dá para conferir (referência vazia)."""
    errado = any(valores[c] and referencia[c]
                 and normalizar_nome(valores[c]) != normalizar_nome(referencia[c]) for c in valores)
    if errado:
        return 'SIM'
    if any(valores[c] and not referencia[c] for c in valores):
        return 'não verificável'
    return ''


# ------------------------------------------------------------------------------- API
_cache_api = {}


def consultar_cep(cep, pausa=0.3, ja_limpo=False):
    cep8 = cep if ja_limpo else limpar_cep(cep)
    if not cep8:
        return '', ''
    if cep8 in _cache_api:
        return _cache_api[cep8]
    try:
        r = requests.get(f"https://brasilapi.com.br/api/cep/v1/{cep8}", timeout=8)
        r.raise_for_status()
        d = r.json()
        val = (d.get('street') or '', d.get('neighborhood') or '')
    except Exception as e:
        print(f"  CEP {cep8}: erro na API ({e})", file=sys.stderr)
        val = ('', '')
    _cache_api[cep8] = val
    time.sleep(pausa)
    return val


# ---------------------------------------------------------------------------- auditoria
def chave_salva(d, s, c):
    """Chave do território salvo, ou None se estiver incompleto."""
    if all(str(x or '').strip() for x in (d, s, c)):
        return tuple(normalizar_nome(x) for x in (d, s, c))
    return None


def comparar(salvo, auto):
    """Compara um campo salvo com o automático."""
    if not auto:
        return 'sem resolução automática' if salvo else 'vazio nos dois'
    if not salvo:
        return 'vazio no cadastro'
    return 'ok' if normalizar_nome(salvo) == normalizar_nome(auto) else 'DIVERGE'


def auditar(caminho_db, com_api=False):
    con = sqlite3.connect(caminho_db)
    linhas_tabela = con.execute(
        "SELECT bairro, distrito, subprefeitura, conselho FROM territorios_sp ORDER BY rowid"
    ).fetchall()
    indice = IndiceTerritorios(linhas_tabela)

    entidades = pd.read_sql_query(
        "SELECT registro, nome_ong, cep, rua, bairro, distrito, subprefeitura, conselho_tutelar FROM entidades", con)
    # Colunas de território do programa (criadas pelo app novo na primeira vez que ele roda)
    cols_serv = {linha[1] for linha in con.execute("PRAGMA table_info(servicos)")}
    extras = [c for c in ('bairro_se', 'distrito_se', 'subprefeitura_se', 'conselho_se') if c in cols_serv]
    servicos = pd.read_sql_query(
        "SELECT rowid AS rowid_prog, registro_se, id_programa, servico_programa, cep_se, situacao_se"
        + ''.join(f", {c}" for c in extras) + " FROM servicos", con)
    for c in ('bairro_se', 'distrito_se', 'subprefeitura_se', 'conselho_se'):
        if c not in servicos.columns:
            servicos[c] = ''
    con.close()
    # NULL do banco vira '' (senão o pandas devolve NaN, que conta como "preenchido")
    entidades = entidades.astype(object).where(entidades.notna(), '')
    servicos = servicos.astype(object).where(servicos.notna(), '')

    # CEPs de cadastros com território completo: referência para desempatar homônimos
    referencia = ReferenciaCeps(
        [(e.cep, e.distrito, e.subprefeitura, e.conselho_tutelar) for e in entidades.itertuples(index=False)]
        + [(x.cep_se, x.distrito_se, x.subprefeitura_se, x.conselho_se) for x in servicos.itertuples(index=False)])

    abas = {}
    desempates = []

    def avaliar_desempate(origem, registro, programa, cep, bairro, d, s_, c):
        if indice.resolver(bairro).status != 'ambiguo':
            return
        ch = chave_salva(d, s_, c)
        ign = (limpar_cep(cep), ch) if ch else None   # deixa o próprio cadastro de fora
        r = indice.resolver(bairro, cep=cep, referencia=referencia, ignorar=ign)
        if not r.resolvido:
            resultado = 'sem decisão (escolha manual)'
        elif not ch:
            resultado = 'sem território salvo para comparar'
        elif r.territorio.chave() == ch:
            resultado = 'ACERTOU'
        else:
            resultado = 'ERROU'
        desempates.append({
            'origem': origem, 'registro': registro, 'programa': programa, 'cep': cep, 'bairro': bairro,
            'candidatos': len(r.candidatos),
            'escolhido_pelo_cep': (f"{r.territorio.distrito} / {r.territorio.subprefeitura} / {r.territorio.conselho}"
                                   if r.resolvido else ''),
            'digitos_em_comum': r.digitos or '', 'vizinhos': r.vizinhos or '',
            'territorio_salvo': ' / '.join(str(x or '') for x in (d, s_, c)) if ch else '',
            'resultado': resultado,
        })

    # 1. Tabela: bairros ambíguos
    amb = [{'bairro_normalizado': nb,
            'tipo': tipo,
            'qtd_territorios': len(ts),
            'territorios': ' | '.join(f"{t.bairro} -> {t.distrito} / {t.subprefeitura} / {t.conselho}" for t in ts)}
           for nb, ts, tipo in indice.bairros_ambiguos()]
    abas['Tabela_bairros_ambiguos'] = pd.DataFrame(
        amb, columns=['bairro_normalizado', 'tipo', 'qtd_territorios', 'territorios']).sort_values('tipo')

    # 2. Tabela: distritos inconsistentes
    dist = [{'distrito': d, 'subprefeituras': ' | '.join(s), 'conselhos': ' | '.join(c)}
            for d, s, c in indice.distritos_inconsistentes()]
    abas['Tabela_distritos'] = pd.DataFrame(dist, columns=['distrito', 'subprefeituras', 'conselhos'])

    # 3. CEPs suspeitos
    ceps = []
    for _, e in entidades.iterrows():
        prob = diagnosticar_cep(e['cep'])
        if prob:
            ceps.append({'origem': 'entidade', 'registro': e['registro'], 'programa': '',
                         'cep_salvo': e['cep'], 'cep_corrigido': limpar_cep(e['cep']), 'problema': prob})
    for _, s in servicos.iterrows():
        if s['cep_se'] in (None, '') or str(s['cep_se']).strip() in ('', 'None', 'nan'):
            continue  # programa sem CEP próprio usa o da sede: não é erro
        prob = diagnosticar_cep(s['cep_se'])
        if prob:
            ceps.append({'origem': 'programa', 'registro': s['registro_se'],
                         'programa': f"{s['id_programa'] or ''} {s['servico_programa'] or ''}".strip(),
                         'cep_salvo': s['cep_se'], 'cep_corrigido': limpar_cep(s['cep_se']), 'problema': prob})
    abas['CEPs_suspeitos'] = pd.DataFrame(
        ceps, columns=['origem', 'registro', 'programa', 'cep_salvo', 'cep_corrigido', 'problema'])

    # 4. Entidades
    linhas_ent = []
    total = len(entidades)
    for i, e in enumerate(entidades.itertuples(index=False), 1):
        salvo = {'distrito': str(e.distrito).strip(), 'subprefeitura': str(e.subprefeitura).strip(),
                 'conselho': str(e.conselho_tutelar).strip()}
        bairro_salvo = str(e.bairro).strip()
        bairro_api = ''
        if com_api:
            print(f"Entidade {i}/{total} ({e.registro})", file=sys.stderr)
            _, bairro_api = consultar_cep(e.cep)

        # O que a regra nova encontraria só pelo endereço (ignorando o território salvo)
        ch = chave_salva(*salvo.values())
        ign = (limpar_cep(e.cep), ch) if ch else None   # o próprio cadastro não vale como referência
        auto, avisos = montar_territorio(indice, bairros=[bairro_salvo, bairro_api],
                                         cep=e.cep, referencia=referencia, ignorar=ign)
        avaliar_desempate('entidade', e.registro, '', e.cep, bairro_salvo or bairro_api, *salvo.values())
        # Referência para julgar os certificados antigos: o salvo; se vazio, o automático estrito
        ref = {c: salvo[c] or auto[c] for c in salvo}

        linha = {
            'registro': e.registro, 'entidade': e.nome_ong, 'cep': e.cep,
            'bairro_salvo': bairro_salvo,
            'status_bairro_salvo': indice.resolver(bairro_salvo, cep=e.cep, referencia=referencia, ignorar=ign).status,
            'distrito_salvo': salvo['distrito'], 'distrito_auto': auto['distrito'],
            'cmp_distrito': comparar(salvo['distrito'], auto['distrito']),
            'subprefeitura_salva': salvo['subprefeitura'], 'subprefeitura_auto': auto['subprefeitura'],
            'cmp_subprefeitura': comparar(salvo['subprefeitura'], auto['subprefeitura']),
            'conselho_salvo': salvo['conselho'], 'conselho_auto': auto['conselho'],
            'cmp_conselho': comparar(salvo['conselho'], auto['conselho']),
            'avisos': ' | '.join(avisos),
        }

        if com_api:
            linha['bairro_api'] = bairro_api
            # Bairro que o app ANTIGO recebia (ele lia '2856000.0' como '28560000')
            cep_antigo = cep_como_o_app_antigo_lia(e.cep)
            if cep_antigo and cep_antigo != limpar_cep(e.cep):
                _, bairro_antigo = consultar_cep(cep_antigo, ja_limpo=True)
            else:
                bairro_antigo = bairro_api if cep_antigo else ''

            # Certificado de registro antigo: salvo + campos vazios por substring
            impresso = dict(salvo)
            if not all(salvo.values()) and bairro_antigo:
                m = regra_antiga_certificado(linhas_tabela, bairro_antigo)
                if m:
                    for c, v in zip(('distrito', 'subprefeitura', 'conselho'), m[1:]):
                        impresso[c] = impresso[c] or (v or '')
            linha['cert_registro_ANTIGO'] = ' / '.join(impresso.values())
            linha['cert_registro_antigo_errado'] = avaliar(impresso, ref)

            # Certificado de programas antigo: ignorava o salvo, só substring
            m = regra_antiga_programas(linhas_tabela, bairro_antigo)
            impresso_p = {'distrito': '', 'subprefeitura': '', 'conselho': (m[3] or '') if m else ''}
            linha['conselho_cert_programas_ANTIGO'] = impresso_p['conselho']
            linha['cert_programas_antigo_errado'] = avaliar(impresso_p, ref)
        linhas_ent.append(linha)
    df_ent = pd.DataFrame(linhas_ent)
    if not df_ent.empty:
        def acao(l):
            cmps = [l['cmp_distrito'], l['cmp_subprefeitura'], l['cmp_conselho']]
            itens = []
            if l.get('cert_registro_antigo_errado') == 'SIM' or l.get('cert_programas_antigo_errado') == 'SIM':
                itens.append('1-REEMITIR certificado')
            if 'DIVERGE' in cmps:
                itens.append('2-CONFERIR cadastro (diverge do automático)')
            if 'vazio no cadastro' in cmps:
                itens.append('3-COMPLETAR com o automático')
            if 'vazio nos dois' in cmps:
                itens.append('4-PREENCHER manualmente')
            return '; '.join(itens)
        df_ent.insert(0, 'acao', df_ent.apply(acao, axis=1))
        df_ent['_ordem'] = df_ent['acao'].replace('', '9')
        df_ent = df_ent.sort_values(['_ordem', 'registro']).drop(columns='_ordem')
    abas['Entidades'] = df_ent

    # 5. Programas com CEP próprio (precisa da API: a tabela servicos não guarda bairro)
    if com_api:
        ent_por_reg = {e.registro: e for e in entidades.itertuples(index=False)}
        linhas_prog = []
        for s in servicos.itertuples(index=False):
            ong = ent_por_reg.get(s.registro_se)
            cep_prog = limpar_cep(s.cep_se)
            if not cep_prog or (ong is not None and cep_prog == limpar_cep(ong.cep)):
                continue
            print(f"Programa {s.rowid_prog} ({s.registro_se})", file=sys.stderr)
            _, bairro = consultar_cep(cep_prog)
            ch = chave_salva(s.distrito_se, s.subprefeitura_se, s.conselho_se)
            terr, avisos = montar_territorio(indice, bairros=[s.bairro_se, bairro], cep=cep_prog,
                                             referencia=referencia,
                                             ignorar=(cep_prog, ch) if ch else None)
            cons_sede = ong.conselho_tutelar if ong is not None else ''
            cons_salvo = str(s.conselho_se or '').strip()
            linhas_prog.append({
                'registro': s.registro_se, 'rowid_programa': s.rowid_prog,
                'id_programa': s.id_programa, 'programa': s.servico_programa, 'situacao': s.situacao_se,
                'cep_programa': s.cep_se, 'bairro_api': bairro,
                'distrito_local': terr['distrito'], 'subprefeitura_local': terr['subprefeitura'],
                'conselho_local': terr['conselho'],
                'conselho_salvo_no_programa': cons_salvo,
                'cmp_conselho_salvo': comparar(cons_salvo, terr['conselho']),
                'conselho_da_sede (impresso pelo cert. antigo)': cons_sede,
                'diferente_da_sede': ('SIM' if terr['conselho'] and cons_sede
                                      and normalizar_nome(terr['conselho']) != normalizar_nome(cons_sede) else ''),
                'avisos': ' | '.join(avisos),
            })
        abas['Programas'] = pd.DataFrame(linhas_prog)

    # 6. Programas com CEP próprio no teste de desempate (usa o bairro salvo; a API só com --com-api)
    ent_cep = {e.registro: limpar_cep(e.cep) for e in entidades.itertuples(index=False)}
    for x in servicos.itertuples(index=False):
        cep_prog = limpar_cep(x.cep_se)
        if not cep_prog or cep_prog == ent_cep.get(x.registro_se):
            continue
        bairro = str(x.bairro_se).strip() or (consultar_cep(cep_prog)[1] if com_api else '')
        if bairro:
            avaliar_desempate('programa', x.registro_se, f"{x.id_programa or ''} {x.servico_programa or ''}".strip(),
                              x.cep_se, bairro, x.distrito_se, x.subprefeitura_se, x.conselho_se)
    abas['Desempate_por_CEP'] = pd.DataFrame(desempates, columns=[
        'origem', 'registro', 'programa', 'cep', 'bairro', 'candidatos', 'escolhido_pelo_cep',
        'digitos_em_comum', 'vizinhos', 'territorio_salvo', 'resultado'])

    # Resumo
    dd = abas['Desempate_por_CEP']
    acertos = int((dd['resultado'] == 'ACERTOU').sum())
    erros = int((dd['resultado'] == 'ERROU').sum())
    resumo = [
        ('Linhas na territorios_sp', len(linhas_tabela)),
        ('Bairros ambíguos na tabela', len(abas['Tabela_bairros_ambiguos'])),
        ('  ...dos quais parecem erro de grafia (mesmo distrito)',
         int(abas['Tabela_bairros_ambiguos']['tipo'].str.startswith('mesmo distrito').sum())),
        ('Cadastros com território completo (referência de CEP)', len(referencia)),
        ('Cadastros com bairro ambíguo', len(dd)),
        ('  ...desempatados pelo CEP', int((dd['escolhido_pelo_cep'] != '').sum())),
        ('  ...desempate conferido com o salvo: acertos', acertos),
        ('  ...desempate conferido com o salvo: erros', erros),
        ('  ...taxa de acerto do desempate',
         f"{acertos / (acertos + erros):.0%}" if acertos + erros else 'sem dados para medir'),
        ('Distritos com mais de uma subprefeitura/conselho', len(abas['Tabela_distritos'])),
        ('CEPs suspeitos (entidades + programas)', len(abas['CEPs_suspeitos'])),
        ('Entidades', len(df_ent)),
    ]
    if not df_ent.empty:
        resumo += [
            ('Entidades com território salvo DIVERGENTE do automático', int(df_ent['acao'].str.contains('CONFERIR').sum())),
            ('Entidades com território incompleto no cadastro',
             int(df_ent[['distrito_salvo', 'subprefeitura_salva', 'conselho_salvo']]
                 .apply(lambda c: c.fillna('').astype(str).str.strip().eq('')).any(axis=1).sum())),
            ('Entidades sem bairro salvo ou com bairro fora da tabela',
             int((~df_ent['status_bairro_salvo'].isin(RESOLVIDOS)).sum())),
        ]
        if com_api:
            resumo += [
                ('Certificados de REGISTRO antigos com território errado',
                 int((df_ent['cert_registro_antigo_errado'] == 'SIM').sum())),
                ('Certificados de PROGRAMAS antigos com conselho da sede errado',
                 int((df_ent['cert_programas_antigo_errado'] == 'SIM').sum())),
            ]
    if com_api:
        dfp = abas['Programas']
        resumo += [
            ('Programas com CEP próprio', len(dfp)),
            ('Programas cujo conselho do local difere do da sede',
             int((dfp['diferente_da_sede'] == 'SIM').sum()) if not dfp.empty else 0),
        ]
    abas = {'Resumo': pd.DataFrame(resumo, columns=['verificação', 'quantidade']), **abas}
    return abas


def salvar(abas, saida):
    with pd.ExcelWriter(saida, engine='openpyxl') as w:
        for nome, df in abas.items():
            df.to_excel(w, sheet_name=nome[:31], index=False)
            ws = w.sheets[nome[:31]]
            ws.freeze_panes = 'A2'
            for col in ws.columns:
                largura = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max(largura + 2, 10), 60)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('db', help='caminho do sistema.db')
    ap.add_argument('--com-api', action='store_true', help='consulta a BrasilAPI para cada CEP (lento)')
    ap.add_argument('--saida', default='auditoria_territorios.xlsx')
    args = ap.parse_args()

    abas = auditar(args.db, com_api=args.com_api)
    salvar(abas, args.saida)
    print(abas['Resumo'].to_string(index=False))
    print(f"\nPlanilha salva em {args.saida}")
