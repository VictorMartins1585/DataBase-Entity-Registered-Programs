"""
Resolução de território (bairro -> distrito / subprefeitura / conselho tutelar) para São Paulo.

Este módulo é o ÚNICO lugar com a regra de casamento. O app (formulário e certificados)
e o script de auditoria usam as mesmas funções, para que o que aparece na tela, no
certificado e na auditoria seja sempre igual.

Regras:
  1. Normaliza nomes palavra por palavra (acentos, caixa, pontuação, abreviações).
  2. Só aceita casamento EXATO do nome normalizado. Nada de "contém" (substring).
  3. Se o mesmo nome de bairro aparece na tabela com territórios diferentes -> AMBÍGUO:
     não escolhe sozinho, devolve os candidatos.
  4. Sem casamento exato -> devolve SUGESTÕES (difflib) para um humano confirmar.
     Sugestão nunca é gravada nem impressa automaticamente.
  5. Valores já salvos no cadastro sempre têm prioridade sobre o automático.

Não depende do Flask nem do SQLAlchemy: recebe as linhas da tabela como tuplas.
"""

import difflib
import re
import unicodedata
from dataclasses import dataclass, field, asdict

CAMPOS = ('distrito', 'subprefeitura', 'conselho')

# Abreviações comuns em nomes de bairro (aplicadas por palavra inteira, nunca no meio da palavra)
ABREVIACOES = {
    'jd': 'jardim', 'jdm': 'jardim', 'jdim': 'jardim',
    'vl': 'vila',
    'pq': 'parque', 'pqe': 'parque', 'pque': 'parque', 'prq': 'parque',
    'cj': 'conjunto', 'cjto': 'conjunto', 'conj': 'conjunto',
    'res': 'residencial', 'resid': 'residencial',
    'hab': 'habitacional',
    'cid': 'cidade',
    'chac': 'chacara',
    'lot': 'loteamento',
    'sta': 'santa', 'sto': 'santo',
    'sra': 'senhora',
    'dr': 'doutor', 'prof': 'professor', 'eng': 'engenheiro', 'cel': 'coronel',
}

_ZONA = re.compile(
    r'\(\s*(?:z\.?\s*[lsnoc]|zona\s+(?:leste|sul|norte|oeste|central|centro)|centro)\s*\)'
)


def normalizar_bairro(texto):
    """'Jd. São José (Zona Sul)' -> 'jardim sao jose'."""
    if not texto:
        return ""
    t = unicodedata.normalize('NFD', str(texto))
    t = ''.join(c for c in t if unicodedata.category(c) != 'Mn').lower()
    t = _ZONA.sub(' ', t)
    t = re.sub(r"[^\w\s]", ' ', t)          # pontuação vira espaço: . - ' , / ( )
    palavras = [ABREVIACOES.get(p, p) for p in t.split()]
    return ' '.join(palavras)


def normalizar_nome(texto):
    """Normalização simples para comparar distrito/subprefeitura/conselho."""
    return normalizar_bairro(texto)


# ----------------------------------------------------------------------------- CEP

def limpar_cep(valor):
    """Devolve o CEP com 8 dígitos, ou '' se não der para confiar nele.

    Trata os dois estragos típicos de importação via Excel/pandas:
      - '1310100.0'  (CEP virou float)  -> '01310100'
      - '1310100'    (perdeu o zero)    -> '01310100'
    Sem esse cuidado, '1310100.0' vira '13101000' — um CEP de outra cidade.
    """
    if valor is None:
        return ''
    s = str(valor).strip()
    if not s or s.lower() in ('none', 'nan'):
        return ''
    if re.fullmatch(r'\d+\.0+', s):
        s = s.split('.')[0]
    d = re.sub(r'\D', '', s)
    if len(d) == 7:
        d = d.zfill(8)
    return d if len(d) == 8 else ''


def cep_da_capital_sp(cep8):
    """Faixas de CEP do município de São Paulo: 01000-000 a 05999-999 e 08000-000 a 08499-999."""
    if not cep8 or len(cep8) != 8:
        return False
    n = int(cep8)
    return 1000000 <= n <= 5999999 or 8000000 <= n <= 8499999


def diagnosticar_cep(valor):
    """Texto curto explicando o problema de um CEP salvo, ou '' se estiver ok."""
    if valor is None or str(valor).strip() in ('', 'None', 'nan'):
        return 'CEP vazio'
    s = str(valor).strip()
    if re.fullmatch(r'\d+\.0+', s):
        return 'CEP salvo como número (termina em .0) — provável importação do Excel'
    d = re.sub(r'\D', '', s)
    if len(d) == 7:
        return 'CEP com 7 dígitos — zero à esquerda perdido'
    if len(d) != 8:
        return f'CEP com {len(d)} dígitos'
    if not cep_da_capital_sp(d):
        return 'CEP fora da faixa do município de São Paulo'
    return ''


# ----------------------------------------------------------------------- territórios

@dataclass(frozen=True)
class Territorio:
    bairro: str
    distrito: str
    subprefeitura: str
    conselho: str

    def chave(self):
        return tuple(normalizar_nome(getattr(self, c)) for c in CAMPOS)

    def como_dict(self):
        return asdict(self)


RESOLVIDOS = ('exato', 'desempatado')


@dataclass
class Resultado:
    status: str                    # exato | desempatado | ambiguo | sugestao | nao_encontrado | vazio
    bairro_consultado: str = ''
    territorio: Territorio = None  # preenchido quando status está em RESOLVIDOS
    candidatos: list = field(default_factory=list)
    cep: str = ''                  # só no desempate
    digitos: int = 0               # dígitos iniciais em comum com os CEPs vizinhos confirmados
    vizinhos: int = 0              # quantos cadastros confirmados têm esse prefixo

    @property
    def resolvido(self):
        return self.status in RESOLVIDOS

    @property
    def aviso(self):
        b = self.bairro_consultado
        if self.status == 'exato':
            return ''
        if self.status == 'desempatado':
            t = self.territorio
            return (f'"{b}" existe em {len(self.candidatos)} lugares da cidade. Escolhido {t.distrito} / '
                    f'{t.subprefeitura} / {t.conselho} porque o CEP tem os mesmos {self.digitos} primeiros '
                    f'dígitos de {self.vizinhos} cadastro(s) já confirmado(s) nesse território. Confira.')
        if self.status == 'vazio':
            return 'Bairro não informado.'
        if self.status == 'ambiguo':
            ops = '; '.join(f"{t.distrito} / {t.subprefeitura} / {t.conselho}" for t in self.candidatos)
            return f'O bairro "{b}" existe em mais de um território na tabela ({ops}). Escolha manualmente.'
        if self.status == 'sugestao':
            ops = ', '.join(sorted({t.bairro for t in self.candidatos}))
            return f'O bairro "{b}" não está na tabela. Parecidos: {ops}. Confirme manualmente.'
        return f'O bairro "{b}" não está na tabela de territórios.'


def prefixo_comum(a, b):
    n = 0
    for x, y in zip(a, b):
        if x != y:
            break
        n += 1
    return n


class ReferenciaCeps:
    """CEPs de cadastros com território completo (entidades e programas já revisados).

    Serve para UMA coisa: quando um bairro tem o mesmo nome em lugares diferentes,
    escolher entre esses candidatos aquele que já tem cadastros confirmados com CEP
    parecido. O CEP é geográfico (região > sub-região > setor > subsetor > divisor),
    então CEPs que começam igual ficam perto um do outro.

    Nunca inventa território: só escolhe entre os candidatos que a tabela já deu.
    """

    MIN_DIGITOS = 4   # precisa coincidir pelo menos até o subsetor (ex.: 0300x-xxx)

    def __init__(self, linhas):
        """linhas: iterável de (cep, distrito, subprefeitura, conselho)."""
        self.por_chave = {}
        for cep, d, s, c in linhas:
            cep8 = limpar_cep(cep)
            if not (cep8 and (d or '').strip() and (s or '').strip() and (c or '').strip()):
                continue
            chave = tuple(normalizar_nome(x) for x in (d, s, c))
            self.por_chave.setdefault(chave, []).append(cep8)

    def __len__(self):
        return sum(len(v) for v in self.por_chave.values())

    def desempatar(self, cep, candidatos, ignorar=None):
        """Devolve (territorio, digitos, vizinhos) ou None se não der para decidir com segurança.

        Regra: o candidato vencedor precisa ter um CEP confirmado com pelo menos MIN_DIGITOS
        iniciais em comum, e MAIS dígitos em comum que qualquer outro candidato. Empate = não decide.
        ignorar: (cep8, chave) de um registro a deixar de fora (a auditoria usa para se auto-testar).
        """
        cep8 = limpar_cep(cep)
        if not cep8 or len(candidatos) < 2:
            return None
        placar = []
        for t in candidatos:
            ceps = list(self.por_chave.get(t.chave(), []))
            if ignorar and ignorar[1] == t.chave() and ignorar[0] in ceps:
                ceps.remove(ignorar[0])
            melhor = max((prefixo_comum(cep8, c) for c in ceps), default=0)
            vizinhos = sum(1 for c in ceps if melhor and prefixo_comum(cep8, c) == melhor)
            placar.append((melhor, vizinhos, t))
        placar.sort(key=lambda x: (x[0], x[1]), reverse=True)
        (d1, v1, t1), (d2, _, _) = placar[0], placar[1]
        if d1 >= self.MIN_DIGITOS and d1 > d2:
            return t1, d1, v1
        return None


class IndiceTerritorios:
    """Índice em memória da tabela territorios_sp.

    Se `oficial` for passado (territorio_oficial.TabelaOficial, gerada dos mapas do GeoSampa),
    a tabela antiga só decide o DISTRITO a partir do bairro; subprefeitura e conselho passam
    a vir da divisão oficial daquele distrito. Distrito dividido entre dois conselhos
    (Cidade Tiradentes, Grajaú) mantém o conselho da tabela só se ele for um dos oficiais."""

    def __init__(self, linhas, oficial=None):
        """linhas: iterável de (bairro, distrito, subprefeitura, conselho)."""
        self.oficial = oficial if oficial is not None and getattr(oficial, 'ok', False) else None
        self.por_bairro = {}
        self.por_distrito = {}
        for bairro, distrito, sub, conselho in linhas:
            t = self._oficializar(Territorio((bairro or '').strip(), (distrito or '').strip(),
                                             (sub or '').strip(), (conselho or '').strip()))
            nb = normalizar_bairro(t.bairro)
            if nb:
                self.por_bairro.setdefault(nb, []).append(t)
            nd = normalizar_nome(t.distrito)
            if nd:
                self.por_distrito.setdefault(nd, []).append(t)

    def _oficializar(self, t):
        if not self.oficial or not t.distrito:
            return t
        of = self.oficial.do_distrito(t.distrito)
        if not of:
            return t
        conss = of['conselhos']
        if len(conss) == 1:
            conselho = conss[0]
        else:
            conselho = next((c for c in conss if normalizar_nome(c) == normalizar_nome(t.conselho)), '')
        return Territorio(t.bairro, of['distrito'], of['subprefeitura'], conselho)

    @staticmethod
    def _distintos(territorios):
        vistos, unicos = set(), []
        for t in territorios:
            if t.chave() not in vistos:
                vistos.add(t.chave())
                unicos.append(t)
        return unicos

    def resolver(self, bairro, cep=None, referencia=None, ignorar=None):
        nb = normalizar_bairro(bairro)
        if not nb:
            return Resultado('vazio', bairro or '')
        if nb in self.por_bairro:
            distintos = self._distintos(self.por_bairro[nb])
            if len(distintos) == 1:
                return Resultado('exato', bairro, distintos[0], distintos)
            if referencia is not None and cep:
                d = referencia.desempatar(cep, distintos, ignorar=ignorar)
                if d:
                    t, digitos, vizinhos = d
                    return Resultado('desempatado', bairro, t, distintos,
                                     cep=limpar_cep(cep), digitos=digitos, vizinhos=vizinhos)
            return Resultado('ambiguo', bairro, None, distintos)
        parecidos = difflib.get_close_matches(nb, list(self.por_bairro), n=3, cutoff=0.85)
        if parecidos:
            cands = self._distintos([t for p in parecidos for t in self.por_bairro[p]])
            return Resultado('sugestao', bairro, None, cands)
        return Resultado('nao_encontrado', bairro)

    def completar_por_distrito(self, distrito):
        """Subprefeitura e conselho que a tabela associa a um distrito — só se forem únicos.
        Com a tabela oficial carregada, ela vence."""
        if self.oficial:
            of = self.oficial.do_distrito(distrito)
            if of:
                return of['subprefeitura'], (of['conselhos'][0] if len(of['conselhos']) == 1 else '')
        linhas = self.por_distrito.get(normalizar_nome(distrito), [])
        subs = {t.subprefeitura for t in linhas if t.subprefeitura}
        conss = {t.conselho for t in linhas if t.conselho}
        return (subs.pop() if len(subs) == 1 else '',
                conss.pop() if len(conss) == 1 else '')

    # --- diagnósticos da própria tabela (usados pela auditoria)
    def bairros_ambiguos(self):
        """[(bairro_normalizado, territorios_distintos, tipo)]"""
        saida = []
        for nb, ts in sorted(self.por_bairro.items()):
            d = self._distintos(ts)
            if len(d) > 1:
                distritos = {normalizar_nome(t.distrito) for t in d}
                if len(distritos) == 1:
                    tipo = 'mesmo distrito com grafias diferentes (provável erro na tabela)'
                else:
                    tipo = 'nome repetido em distritos diferentes (homônimo ou bairro dividido)'
                saida.append((nb, d, tipo))
        return saida

    def distritos_inconsistentes(self):
        saida = []
        for nd, ts in sorted(self.por_distrito.items()):
            subs = sorted({t.subprefeitura for t in ts if t.subprefeitura})
            conss = sorted({t.conselho for t in ts if t.conselho})
            if len(subs) > 1 or len(conss) > 1:
                saida.append((ts[0].distrito, subs, conss))
        return saida


def montar_territorio(indice, distrito='', subprefeitura='', conselho='', bairros=(),
                      cep=None, referencia=None, ignorar=None):
    """Decide o território que vai para um documento.

    - O que está salvo no cadastro (revisado por alguém) sempre vence.
    - Campos vazios são completados, nesta ordem:
        a) pelo distrito salvo (subprefeitura e conselho dependem do distrito);
        b) pelo primeiro bairro de `bairros` com casamento exato e não ambíguo
           (ou ambíguo mas desempatado pelo CEP, se `referencia` for passada),
           e só se ele não contradisser nenhum campo já salvo.
    - Se nada for confiável, o campo fica vazio (o certificado mostra o campo editável)
      e um aviso explica o motivo.

    Retorna (dict com distrito/subprefeitura/conselho, lista de avisos).
    """
    res = {'distrito': (distrito or '').strip(),
           'subprefeitura': (subprefeitura or '').strip(),
           'conselho': (conselho or '').strip()}
    avisos = []

    if all(res.values()):
        return res, avisos

    if res['distrito']:
        sub, cons = indice.completar_por_distrito(res['distrito'])
        res['subprefeitura'] = res['subprefeitura'] or sub
        res['conselho'] = res['conselho'] or cons
        if all(res.values()):
            return res, avisos

    for b in bairros:
        if not b:
            continue
        r = indice.resolver(b, cep=cep, referencia=referencia, ignorar=ignorar)
        if not r.resolvido:
            avisos.append(r.aviso)
            continue
        t = r.territorio
        conflitos = [c for c in CAMPOS
                     if res[c] and normalizar_nome(res[c]) != normalizar_nome(getattr(t, c))]
        if conflitos:
            avisos.append(
                f'O bairro "{b}" aponta para {t.distrito} / {t.subprefeitura} / {t.conselho}, '
                f'mas o cadastro tem outro valor em: {", ".join(conflitos)}. '
                f'Os campos vazios não foram preenchidos para não misturar territórios.'
            )
            break
        for c in CAMPOS:
            res[c] = res[c] or getattr(t, c)
        avisos = []  # resolveu: descarta avisos de tentativas anteriores
        break

    return res, avisos


# --------------------------------------------------------------------------- zonas

ZONAS = ('Centro', 'Norte', 'Sul', 'Leste', 'Oeste')

# Subprefeituras -> zona (divisão oficial em 5 regiões da Prefeitura).
# Chaves já normalizadas; casamento por palavra inteira, o nome mais longo primeiro
# (assim "vila mariana" não é confundida com "vila maria").
_ZONA_POR_SUBPREFEITURA = {
    'se': 'Centro',
    'perus': 'Norte', 'pirituba': 'Norte', 'jaragua': 'Norte', 'freguesia': 'Norte',
    'brasilandia': 'Norte', 'casa verde': 'Norte', 'cachoeirinha': 'Norte',
    'santana': 'Norte', 'tucuruvi': 'Norte', 'jacana': 'Norte', 'tremembe': 'Norte',
    'vila maria': 'Norte', 'vila guilherme': 'Norte',
    'lapa': 'Oeste', 'butanta': 'Oeste', 'pinheiros': 'Oeste',
    'santo amaro': 'Sul', 'jabaquara': 'Sul', 'cidade ademar': 'Sul', 'campo limpo': 'Sul',
    'm boi mirim': 'Sul', 'mboi mirim': 'Sul', 'capela do socorro': 'Sul', 'parelheiros': 'Sul',
    'vila mariana': 'Sul', 'ipiranga': 'Sul', 'jardim sao luis': 'Sul',
    'mooca': 'Leste', 'aricanduva': 'Leste', 'formosa': 'Leste', 'carrao': 'Leste',
    'itaquera': 'Leste', 'guaianases': 'Leste', 'guaianazes': 'Leste',
    'cidade tiradentes': 'Leste', 'sao mateus': 'Leste', 'vila prudente': 'Leste',
    'sapopemba': 'Leste', 'penha': 'Leste', 'ermelino matarazzo': 'Leste',
    'sao miguel': 'Leste', 'itaim paulista': 'Leste',
}
_SUBPREF_ORDENADAS = sorted(_ZONA_POR_SUBPREFEITURA, key=len, reverse=True)

# Faixas de CEP (5 primeiros dígitos) -> zona. Aproximação: segue a divisão das
# subprefeituras, com os ajustes conhecidos onde a faixa dos Correios cruza a divisa
# (Jardins e Itaim Bibi -> Oeste; Pirituba/Perus/Jaraguá -> Norte; Campo Limpo,
# Capão Redondo e M'Boi Mirim -> Sul).
_FAIXAS_CEP_ZONA = (
    (1000, 1139, 'Centro'),
    (1140, 1159, 'Oeste'),    # Barra Funda (Subpref. Lapa)
    (1160, 1399, 'Centro'),
    (1400, 1499, 'Oeste'),    # Jardim Paulista / Cerqueira César (Subpref. Pinheiros)
    (1500, 1599, 'Centro'),
    (2000, 2999, 'Norte'),
    (3000, 3999, 'Leste'),
    (4000, 4529, 'Sul'),
    (4530, 4579, 'Oeste'),    # Itaim Bibi / Vila Olímpia / Brooklin (Subpref. Pinheiros)
    (4580, 4999, 'Sul'),
    (5000, 5119, 'Oeste'),    # inclui Vila Jaguara / Vila Leopoldina (Subpref. Lapa)
    (5120, 5299, 'Norte'),    # Pirituba, Jaraguá, Perus
    (5300, 5649, 'Oeste'),
    (5650, 5669, 'Sul'),      # Paraisópolis / Vila Andrade (Subpref. Campo Limpo)
    (5670, 5749, 'Oeste'),
    (5750, 5999, 'Sul'),      # Campo Limpo, Capão Redondo, Jardim Ângela
    (8000, 8499, 'Leste'),
)


def zona_por_subprefeitura(subprefeitura):
    """'Freguesia / Brasilândia' -> 'Norte'. '' se não reconhecer."""
    s = ' ' + normalizar_nome(subprefeitura) + ' '
    if not s.strip():
        return ''
    for chave in _SUBPREF_ORDENADAS:
        if f' {chave} ' in s:
            return _ZONA_POR_SUBPREFEITURA[chave]
    return ''


def zona_por_cep(cep):
    """Zona aproximada pela faixa do CEP. '' se o CEP for inválido ou de fora da capital."""
    d = limpar_cep(cep)
    if not cep_da_capital_sp(d):
        return ''
    p = int(d[:5])
    for ini, fim, zona in _FAIXAS_CEP_ZONA:
        if ini <= p <= fim:
            return zona
    return ''


def zona_de(subprefeitura='', cep=None, subprefeitura_reserva='', cep_reserva=None):
    """Zona de um endereço: subprefeitura salva primeiro, depois o CEP.
    Os parâmetros *_reserva são usados quando o endereço principal não resolve
    (ex.: programa sem endereço próprio -> endereço da sede)."""
    return (zona_por_subprefeitura(subprefeitura) or zona_por_cep(cep)
            or zona_por_subprefeitura(subprefeitura_reserva) or zona_por_cep(cep_reserva))
