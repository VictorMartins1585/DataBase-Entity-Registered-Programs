"""
Território OFICIAL da Prefeitura de São Paulo (GeoSampa): distrito, subprefeitura, zona e
Conselho Tutelar a partir do ENDEREÇO (rua + número), sem depender do bairro digitado.

Fontes (serviço WFS público do GeoSampa, sem login):
  geoportal:distrito_municipal         96 distritos (com subprefeitura e região)
  geoportal:subprefeitura              32 subprefeituras
  geoportal:conselho_tutelar_perimetro 52 áreas de atuação dos Conselhos Tutelares
  geoportal:segmento_logradouro        trechos de rua com faixa de numeração (consultado por rua)

Como funciona:
  1. `baixar_mapas()` salva as três camadas de área na pasta geo/ (uma vez; repetir só para
     atualizar). Sem internet, o resto continua funcionando com os arquivos já baixados.
  2. `MapaOficial` carrega os polígonos e responde "em que distrito / conselho cai este ponto".
  3. `Logradouros` acha o ponto de um endereço: procura a rua na camada oficial de logradouros
     e escolhe o trecho cuja faixa de números contém o número. As consultas ficam em cache
     (geo/cache_logradouros.json), então cada rua é perguntada ao GeoSampa uma vez só.
  4. `localizar()` junta tudo e devolve um Localizacao com status:
       exato          ponto achado e longe de divisa -> pode preencher sozinho
       divisa         a rua É a divisa entre dois distritos/conselhos -> não decide sozinho
       homonimo       há ruas com esse nome em lugares diferentes da cidade e o CEP/bairro
                      não bastou para escolher -> não decide sozinho
       nao_encontrado a rua não foi achada na base oficial
     Nos casos que não são 'exato', `candidatos` lista as opções para revisão humana.

Não depende do Flask. Usa só a biblioteca padrão + requests (já instalado no projeto).
"""

import json
import math
import os
import re
import time
import unicodedata
from dataclasses import dataclass, field

WFS_URL = 'http://wfs.geosampa.prefeitura.sp.gov.br/geoserver/ows'
PASTA_GEO = os.path.join(os.path.abspath(os.path.dirname(__file__)), 'geo')

CAMADAS = {
    'distritos': 'geoportal:distrito_municipal',
    'subprefeituras': 'geoportal:subprefeitura',
    'conselhos': 'geoportal:conselho_tutelar_perimetro',
}

# --------------------------------------------------------------------- nomes de exibição
# O GeoSampa grava nomes sem acento ("SAO MIGUEL"). O sistema usa a grafia com acento já
# presente nos cadastros. Chave = nome normalizado (sem acento, maiúsculo).

DISTRITOS = {
    'AGUA RASA': 'ÁGUA RASA', 'ALTO DE PINHEIROS': 'ALTO DE PINHEIROS', 'ANHANGUERA': 'ANHANGUERA',
    'ARICANDUVA': 'ARICANDUVA', 'ARTUR ALVIM': 'ARTUR ALVIM', 'BARRA FUNDA': 'BARRA FUNDA',
    'BELA VISTA': 'BELA VISTA', 'BELEM': 'BELÉM', 'BOM RETIRO': 'BOM RETIRO', 'BRAS': 'BRÁS',
    'BRASILANDIA': 'BRASILÂNDIA', 'BUTANTA': 'BUTANTÃ', 'CACHOEIRINHA': 'CACHOEIRINHA',
    'CAMBUCI': 'CAMBUCI', 'CAMPO BELO': 'CAMPO BELO', 'CAMPO GRANDE': 'CAMPO GRANDE',
    'CAMPO LIMPO': 'CAMPO LIMPO', 'CANGAIBA': 'CANGAÍBA', 'CAPAO REDONDO': 'CAPÃO REDONDO',
    'CARRAO': 'CARRÃO', 'CASA VERDE': 'CASA VERDE', 'CIDADE ADEMAR': 'CIDADE ADEMAR',
    'CIDADE DUTRA': 'CIDADE DUTRA', 'CIDADE LIDER': 'CIDADE LÍDER',
    'CIDADE TIRADENTES': 'CIDADE TIRADENTES', 'CONSOLACAO': 'CONSOLAÇÃO', 'CURSINO': 'CURSINO',
    'ERMELINO MATARAZZO': 'ERMELINO MATARAZZO', 'FREGUESIA DO O': 'FREGUESIA DO Ó',
    'GRAJAU': 'GRAJAÚ', 'GUAIANASES': 'GUAIANASES', 'IGUATEMI': 'IGUATEMI', 'IPIRANGA': 'IPIRANGA',
    'ITAIM BIBI': 'ITAIM BIBI', 'ITAIM PAULISTA': 'ITAIM PAULISTA', 'ITAQUERA': 'ITAQUERA',
    'JABAQUARA': 'JABAQUARA', 'JACANA': 'JAÇANÃ', 'JAGUARA': 'JAGUARA', 'JAGUARE': 'JAGUARÉ',
    'JARAGUA': 'JARAGUÁ', 'JARDIM ANGELA': 'JARDIM ÂNGELA', 'JARDIM HELENA': 'JARDIM HELENA',
    'JARDIM PAULISTA': 'JARDIM PAULISTA', 'JARDIM SAO LUIS': 'JARDIM SÃO LUÍS',
    'JOSE BONIFACIO': 'JOSÉ BONIFÁCIO', 'LAJEADO': 'LAJEADO', 'LAPA': 'LAPA', 'LIBERDADE': 'LIBERDADE',
    'LIMAO': 'LIMÃO', 'MANDAQUI': 'MANDAQUI', 'MARSILAC': 'MARSILAC', 'MOEMA': 'MOEMA', 'MOOCA': 'MOOCA',
    'MORUMBI': 'MORUMBI', 'PARELHEIROS': 'PARELHEIROS', 'PARI': 'PARI', 'PARQUE DO CARMO': 'PARQUE DO CARMO',
    'PEDREIRA': 'PEDREIRA', 'PENHA': 'PENHA', 'PERDIZES': 'PERDIZES', 'PERUS': 'PERUS',
    'PINHEIROS': 'PINHEIROS', 'PIRITUBA': 'PIRITUBA', 'PONTE RASA': 'PONTE RASA',
    'RAPOSO TAVARES': 'RAPOSO TAVARES', 'REPUBLICA': 'REPÚBLICA', 'RIO PEQUENO': 'RIO PEQUENO',
    'SACOMA': 'SACOMÃ', 'SANTA CECILIA': 'SANTA CECÍLIA', 'SANTANA': 'SANTANA', 'SANTO AMARO': 'SANTO AMARO',
    'SAO DOMINGOS': 'SÃO DOMINGOS', 'SAO LUCAS': 'SÃO LUCAS', 'SAO MATEUS': 'SÃO MATEUS',
    'SAO MIGUEL': 'SÃO MIGUEL', 'SAO RAFAEL': 'SÃO RAFAEL', 'SAPOPEMBA': 'SAPOPEMBA', 'SAUDE': 'SAÚDE',
    'SE': 'SÉ', 'SOCORRO': 'SOCORRO', 'TATUAPE': 'TATUAPÉ', 'TREMEMBE': 'TREMEMBÉ', 'TUCURUVI': 'TUCURUVI',
    'VILA ANDRADE': 'VILA ANDRADE', 'VILA CURUCA': 'VILA CURUÇÁ', 'VILA FORMOSA': 'VILA FORMOSA',
    'VILA GUILHERME': 'VILA GUILHERME', 'VILA JACUI': 'VILA JACUÍ', 'VILA LEOPOLDINA': 'VILA LEOPOLDINA',
    'VILA MARIA': 'VILA MARIA', 'VILA MARIANA': 'VILA MARIANA', 'VILA MATILDE': 'VILA MATILDE',
    'VILA MEDEIROS': 'VILA MEDEIROS', 'VILA PRUDENTE': 'VILA PRUDENTE', 'VILA SONIA': 'VILA SÔNIA',
}

# Grafia de subprefeitura mais usada hoje nos cadastros (evita trocar o padrão existente).
SUBPREFEITURAS = {
    'ARICANDUVA FORMOSA CARRAO': 'ARICANDUVA', 'BUTANTA': 'BUTANTÃ', 'CAMPO LIMPO': 'CAMPO LIMPO',
    'CAPELA DO SOCORRO': 'CAPELA DO SOCORRO', 'CASA VERDE CACHOEIRINHA': 'CASA VERDE',
    'CIDADE ADEMAR': 'CIDADE ADEMAR', 'CIDADE TIRADENTES': 'CIDADE TIRADENTES',
    'ERMELINO MATARAZZO': 'ERMELINO MATARAZZO', 'FREGUESIA BRASILANDIA': 'FREGUESIA DO Ó',
    'GUAIANASES': 'GUAIANASES', 'IPIRANGA': 'IPIRANGA', 'ITAIM PAULISTA': 'ITAIM PAULISTA',
    'ITAQUERA': 'ITAQUERA', 'JABAQUARA': 'JABAQUARA', 'JACANA TREMEMBE': 'JAÇANÃ', 'LAPA': 'LAPA',
    'M BOI MIRIM': "M'BOI MIRIM", 'MOOCA': 'MOOCA', 'PARELHEIROS': 'PARELHEIROS', 'PENHA': 'PENHA',
    'PERUS': 'PERUS', 'PINHEIROS': 'PINHEIROS', 'PIRITUBA JARAGUA': 'PIRITUBA',
    'SANTANA TUCURUVI': 'SANTANA', 'SANTO AMARO': 'SANTO AMARO', 'SAO MATEUS': 'SÃO MATEUS',
    'SAO MIGUEL': 'SÃO MIGUEL', 'SAPOPEMBA': 'SAPOPEMBA', 'SE': 'SÉ',
    'VILA MARIA VILA GUILHERME': 'VILA MARIA/VILA GUILHERME', 'VILA MARIANA': 'VILA MARIANA',
    'VILA PRUDENTE': 'VILA PRUDENTE',
}

# Conselho oficial (nome do GeoSampa sem "Conselho Tutelar de/da/do") -> nome na tabela
# conselhos_tutelares do sistema (que guarda e-mail e telefone).
CONSELHOS = {
    'ANHANGUERA': 'ANHANGUERA', 'ARICANDUVA': 'ARICANDUVA', 'BELA VISTA': 'BELA VISTA',
    'BRASILANDIA': 'BRASILÂNDIA', 'BUTANTA': 'BUTANTÃ', 'CAMPO LIMPO': 'CAMPO LIMPO',
    'CANGAIBA': 'CANGAÍBA', 'CAPELA DO SOCORRO': 'CAPELA DO SOCORRO', 'CAPAO REDONDO': 'CAPÃO REDONDO',
    'CASA VERDE': 'CASA VERDE', 'CIDADE ADEMAR': 'CIDADE ADEMAR', 'CIDADE LIDER': 'CIDADE LÍDER',
    'CIDADE TIRADENTES I': 'CIDADE TIRADENTES I', 'CIDADE TIRADENTES II': 'CIDADE TIRADENTES II',
    'ERMELINO MATARAZZO': 'ERMELINO MATARAZZO', 'FREGUESIA DO O': 'FREGUESIA DO Ó',
    'GRAJAU I': 'GRAJAÚ I', 'GRAJAU II': 'GRAJAÚ II', 'GUAIANASES': 'GUAIANASES', 'IPIRANGA': 'IPIRANGA',
    'ITAIM PAULISTA': 'ITAIM PAULISTA', 'ITAQUERA': 'ITAQUERA', 'JABAQUARA': 'JABAQUARA',
    'JARAGUA': 'JARAGUÁ', 'JARDIM HELENA': 'JARDIM HELENA', 'JARDIM SAO LUIZ': 'JARDIM SÃO LUIZ',
    'JACANA': 'JAÇANÃ', 'JOSE BONIFACIO': 'JOSÉ BONIFÁCIO', 'LAJEADO': 'LAJEADO', 'LAPA': 'LAPA',
    'M BOI MIRIM': "M'BOI MIRIM", 'MOOCA': 'MOOCA', 'PARELHEIROS': 'PARELHEIROS', 'PEDREIRA': 'PEDREIRA',
    'PENHA': 'PENHA', 'PERUS': 'PERUS', 'PINHEIROS': 'PINHEIROS', 'PIRITUBA': 'PIRITUBA',
    'RIO PEQUENO': 'RIO PEQUENO', 'SACOMA': 'SACOMÃ', 'SANTANA': 'SANTANA', 'SANTO AMARO': 'SANTO AMARO',
    'SAPOPEMBA': 'SAPOPEMBA', 'SAO MATEUS': 'SÃO MATEUS', 'SAO MIGUEL': 'SÃO MIGUEL PAULISTA',
    'SAO RAFAEL': 'SÃO RAFAEL', 'SE': 'SÉ', 'TREMEMBE': 'TREMEMBÉ', 'VILA CURUCA': 'VILA CURUÇÁ',
    'VILA MARIA': 'VILA MARIA', 'VILA MARIANA': 'VILA MARIANA', 'VILA PRUDENTE': 'VILA PRUDENTE',
}


def chave(texto):
    """'São Miguel Paulista' -> 'SAO MIGUEL PAULISTA'; "M’Boi Mirim" -> 'M BOI MIRIM'."""
    if not texto:
        return ''
    t = unicodedata.normalize('NFD', str(texto))
    t = ''.join(c for c in t if unicodedata.category(c) != 'Mn').upper()
    return re.sub(r'[^A-Z0-9]+', ' ', t).strip()


def distrito_base(nome):
    """'CIDADE TIRADENTES I' / 'ITAIM PAULISTA 1' / 'CAPELA DO SOCORRO III' -> nome sem o sufixo,
    quando o resto for um distrito oficial. Esses sufixos vêm da tabela antiga (divisões de conselho),
    não existem como distrito. 'CAPELA DO SOCORRO' não é distrito: devolve como veio."""
    k = chave(nome)
    base = re.sub(r' (I{1,3}|[1-3])$', '', k)
    if base != k and base in DISTRITOS:
        return DISTRITOS[base]
    return nome


def nome_distrito(oficial):
    return DISTRITOS.get(chave(oficial), str(oficial).strip().upper())


def nome_subprefeitura(oficial):
    return SUBPREFEITURAS.get(chave(oficial), str(oficial).strip().upper())


def nome_conselho(oficial):
    """'XXXIV - Conselho Tutelar de Pedreira' / 'Conselho de Pedreira' -> 'PEDREIRA'."""
    t = chave(oficial)
    t = re.sub(r'^[IVXLC]+ ', '', t)                       # número romano do decreto
    t = re.sub(r'^CONSELHO( TUTELAR)?( D[AEO]S?)? ', '', t)
    return CONSELHOS.get(t, t)


def mesmo_nome(a, b):
    """Compara nomes de território ignorando acento, caixa, pontuação e as variações
    conhecidas ('SÃO MIGUEL' = 'SÃO MIGUEL PAULISTA'; 'FREGUESIA / BRASILÂNDIA' = 'FREGUESIA DO Ó')."""
    ka, kb = chave(a), chave(b)
    if not ka or not kb:
        return False
    if ka == kb:
        return True
    for tabela in (CONSELHOS, SUBPREFEITURAS, DISTRITOS):
        na, nb = tabela.get(ka), tabela.get(kb)
        if (na and chave(na) == kb) or (nb and chave(nb) == ka) or (na and na == nb):
            return True
    return False


# ------------------------------------------------------------------------------ WFS

def _wfs(params, timeout=60, tentativas=3):
    import requests
    base = {'service': 'WFS', 'version': '2.0.0', 'request': 'GetFeature',
            'outputFormat': 'application/json', 'srsName': 'EPSG:4326'}
    base.update(params)
    erro = None
    for i in range(tentativas):
        try:
            r = requests.get(WFS_URL, params=base, timeout=timeout)
            r.raise_for_status()
            return r.json()
        except Exception as e:          # rede instável: tenta de novo com espera crescente
            erro = e
            time.sleep(2 * (i + 1))
    raise RuntimeError(f'GeoSampa não respondeu ({erro})')


def baixar_mapas(pasta=PASTA_GEO, log=print):
    """Baixa as camadas de área do GeoSampa para `pasta` e gera territorio_oficial.json
    (a tabela de 96 distritos). Devolve o caminho da tabela."""
    os.makedirs(pasta, exist_ok=True)
    for nome, camada in CAMADAS.items():
        log(f'Baixando {camada} ...')
        dados = _wfs({'typeNames': camada}, timeout=180)
        with open(os.path.join(pasta, f'{nome}.geojson'), 'w', encoding='utf-8') as f:
            json.dump(dados, f, ensure_ascii=False)
        log(f'  {len(dados["features"])} áreas')
    mapa = MapaOficial(pasta)
    tabela = mapa.gerar_tabela()
    caminho = os.path.join(pasta, 'territorio_oficial.json')
    with open(caminho, 'w', encoding='utf-8') as f:
        json.dump({'gerado_em': time.strftime('%Y-%m-%d %H:%M'), 'fonte': WFS_URL,
                   'distritos': tabela}, f, ensure_ascii=False, indent=1)
    log(f'Tabela oficial: {len(tabela)} distritos -> {caminho}')
    return caminho


# --------------------------------------------------------------------------- geometria

def _aneis(geom):
    if geom['type'] == 'Polygon':
        return [geom['coordinates']]
    if geom['type'] == 'MultiPolygon':
        return geom['coordinates']
    return []


def _no_anel(x, y, anel):
    dentro = False
    j = len(anel) - 1
    for i in range(len(anel)):
        xi, yi = anel[i][0], anel[i][1]
        xj, yj = anel[j][0], anel[j][1]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi) + xi:
            dentro = not dentro
        j = i
    return dentro


class _Area:
    __slots__ = ('props', 'poligonos', 'bbox')

    def __init__(self, feature):
        self.props = feature['properties']
        self.poligonos = _aneis(feature['geometry'])
        xs = [p[0] for pol in self.poligonos for p in pol[0]]
        ys = [p[1] for pol in self.poligonos for p in pol[0]]
        self.bbox = (min(xs), min(ys), max(xs), max(ys))

    def contem(self, x, y):
        b = self.bbox
        if not (b[0] <= x <= b[2] and b[1] <= y <= b[3]):
            return False
        return any(_no_anel(x, y, pol[0]) and not any(_no_anel(x, y, h) for h in pol[1:])
                   for pol in self.poligonos)


def _carregar(caminho):
    with open(caminho, encoding='utf-8') as f:
        return [_Area(ft) for ft in json.load(f)['features']]


class MapaOficial:
    """Polígonos oficiais de distrito, subprefeitura e conselho tutelar."""

    def __init__(self, pasta=PASTA_GEO):
        self.pasta = pasta
        self.distritos = _carregar(os.path.join(pasta, 'distritos.geojson'))
        self.subprefeituras = _carregar(os.path.join(pasta, 'subprefeituras.geojson'))
        self.conselhos = _carregar(os.path.join(pasta, 'conselhos.geojson'))
        self._sub_por_id = {a.props['cd_identificador_subprefeitura']: a.props['nm_subprefeitura']
                            for a in self.subprefeituras}

    @staticmethod
    def disponivel(pasta=PASTA_GEO):
        return all(os.path.exists(os.path.join(pasta, f'{n}.geojson')) for n in CAMADAS)

    def distancia_distrito(self, distrito, x, y):
        """Metros do ponto até o distrito (0 se estiver dentro). None se o distrito não existir."""
        k = chave(distrito)
        area = next((a for a in self.distritos if chave(nome_distrito(a.props['nm_distrito_municipal'])) == k
                     or chave(a.props['nm_distrito_municipal']) == k), None)
        if area is None:
            return None
        if area.contem(x, y):
            return 0.0
        fx = 111320 * math.cos(math.radians(y))
        fy = 110540
        melhor = float('inf')
        for pol in area.poligonos:
            anel = pol[0]
            for i in range(1, len(anel)):
                ax, ay = (anel[i - 1][0] - x) * fx, (anel[i - 1][1] - y) * fy
                bx, by = (anel[i][0] - x) * fx, (anel[i][1] - y) * fy
                dx, dy = bx - ax, by - ay
                tam = dx * dx + dy * dy
                t = 0 if tam == 0 else max(0, min(1, -(ax * dx + ay * dy) / tam))
                melhor = min(melhor, math.hypot(ax + t * dx, ay + t * dy))
        return melhor

    def _distrito_area(self, x, y):
        return next((a for a in self.distritos if a.contem(x, y)), None)

    def _conselho_area(self, x, y):
        return next((a for a in self.conselhos if a.contem(x, y)), None)

    def no_ponto(self, lon, lat):
        """{'distrito','subprefeitura','zona','conselho'} do ponto (vazio fora da cidade)."""
        d = self._distrito_area(lon, lat)
        c = self._conselho_area(lon, lat)
        if not d:
            return None
        return {
            'distrito': nome_distrito(d.props['nm_distrito_municipal']),
            'subprefeitura': nome_subprefeitura(self._sub_por_id.get(d.props['cd_identificador_subprefeitura'], '')),
            'zona': d.props.get('nm_regiao_05') or '',
            'conselho': nome_conselho(c.props['nm_conselho_tutelar']) if c else '',
        }

    def gerar_tabela(self, n=24):
        """Tabela distrito -> subprefeitura, zona, conselho(s). O(s) conselho(s) de cada
        distrito saem de uma grade de n x n pontos dentro do distrito (fatias < 3% são
        ignoradas: são só imprecisões de traçado nas divisas)."""
        tabela = []
        for d in self.distritos:
            x0, y0, x1, y1 = d.bbox
            cont, total = {}, 0
            for i in range(n):
                for j in range(n):
                    x = x0 + (x1 - x0) * (i + .5) / n
                    y = y0 + (y1 - y0) * (j + .5) / n
                    if not d.contem(x, y):
                        continue
                    total += 1
                    c = self._conselho_area(x, y)
                    if c:
                        nome = nome_conselho(c.props['nm_conselho_tutelar'])
                        cont[nome] = cont.get(nome, 0) + 1
            conselhos = sorted((k for k, v in cont.items() if total and v / total >= .03),
                               key=lambda k: -cont[k])
            p = d.props
            tabela.append({
                'codigo': p.get('cd_distrito_municipal'),
                'distrito': nome_distrito(p['nm_distrito_municipal']),
                'subprefeitura': nome_subprefeitura(self._sub_por_id.get(p['cd_identificador_subprefeitura'], '')),
                'zona': p.get('nm_regiao_05') or '',
                'conselhos': conselhos,
            })
        return sorted(tabela, key=lambda t: chave(t['distrito']))


# ------------------------------------------------------------------- tabela (sem polígonos)

class TabelaOficial:
    """Só a tabela de 96 distritos (geo/territorio_oficial.json). Leve: o app usa esta."""

    def __init__(self, pasta=PASTA_GEO):
        caminho = os.path.join(pasta, 'territorio_oficial.json')
        self.ok = os.path.exists(caminho)
        self.por_distrito = {}
        self.gerado_em = ''
        if self.ok:
            with open(caminho, encoding='utf-8') as f:
                dados = json.load(f)
            self.gerado_em = dados.get('gerado_em', '')
            for t in dados['distritos']:
                self.por_distrito[chave(t['distrito'])] = t

    def do_distrito(self, distrito):
        return self.por_distrito.get(chave(distrito))

    def conselho_combina(self, distrito, conselho):
        """True/False; None quando não dá para dizer (distrito fora da tabela ou campo vazio)."""
        t = self.do_distrito(distrito)
        if not t or not (conselho or '').strip():
            return None
        return any(mesmo_nome(conselho, c) for c in t['conselhos'])

    def listas(self):
        ts = sorted(self.por_distrito.values(), key=lambda t: chave(t['distrito']))
        return {
            'distritos': [t['distrito'] for t in ts],
            'subprefeituras': sorted({t['subprefeitura'] for t in ts}, key=chave),
            'conselhos': sorted({c for t in ts for c in t['conselhos']}, key=chave),
        }


# ------------------------------------------------------------------------- logradouros

TIPOS = {
    'RUA': 'R', 'R': 'R', 'AVENIDA': 'AV', 'AV': 'AV', 'TRAVESSA': 'TV', 'TV': 'TV',
    'ESTRADA': 'EST', 'EST': 'EST', 'PRACA': 'PC', 'PC': 'PC', 'ALAMEDA': 'AL', 'AL': 'AL',
    'VIELA': 'VL', 'LARGO': 'LG', 'VIADUTO': 'VD', 'PASSAGEM': 'PSG', 'VIA': 'VIA',
    'RODOVIA': 'ROD', 'PRAIA': 'PR', 'VILA': 'VL', 'BECO': 'BC', 'PARQUE': 'PQ',
}
TITULOS = {
    'DOUTOR', 'DR', 'DOUTORA', 'PROFESSOR', 'PROFESSORA', 'PROF', 'BRIGADEIRO', 'PADRE', 'BARAO',
    'BARONESA', 'CORONEL', 'GENERAL', 'ENGENHEIRO', 'DOM', 'DONA', 'CONDE', 'CONDESSA', 'VISCONDE',
    'MAJOR', 'CAPITAO', 'MARECHAL', 'PRESIDENTE', 'DEPUTADO', 'VEREADOR', 'SENADOR', 'DESEMBARGADOR',
    'MINISTRO', 'IRMA', 'IRMAO', 'FREI', 'MAESTRO', 'POETA', 'CARDEAL', 'MONSENHOR', 'TENENTE',
    'ALMIRANTE', 'COMENDADOR', 'PASTOR', 'PREFEITO', 'GOVERNADOR', 'JORNALISTA', 'ARCEBISPO', 'BISPO',
    'MADRE', 'SARGENTO', 'CABO', 'SOLDADO', 'COMANDANTE', 'CONSELHEIRO', 'DESEMBARGADORA', 'JUIZ',
    'MARQUES', 'MARQUESA', 'DUQUE', 'PRINCESA', 'PRINCIPE', 'IMPERADOR', 'IMPERATRIZ', 'REGENTE',
    'ESCRITOR', 'PINTOR', 'CANTOR', 'ATOR', 'ATRIZ', 'MAESTRINA', 'APOSTOLO', 'BEATO', 'BEATA',
    'SANTO', 'SANTA', 'SAO', 'NOSSA', 'SENHORA', 'MESTRE', 'AVIADOR', 'BRIGADEIRA', 'CAPITA', 'TEN',
    'CEL', 'GAL', 'ENG', 'PE', 'DEP', 'VER', 'PRES', 'CONS', 'COM', 'MAL', 'ALM', 'CAP', 'MAJ', 'STA', 'STO',
}
PREPOSICOES = {'DA', 'DAS', 'DO', 'DOS', 'DE', 'D'}


def variantes_nome(rua):
    """'Rua Doutor Cesário Mota Júnior' -> ('R', ['DOUTOR CESARIO MOTA JUNIOR',
    'CESARIO MOTA JUNIOR'], [False, True]). No GeoSampa o título (Doutor, Padre...) e a
    preposição inicial ficam em colunas separadas, então tenta o nome cheio e depois sem eles.
    O terceiro item diz, para cada nome, se um TÍTULO foi tirado do endereço para chegar nele."""
    rua = str(rua or '')
    rua = re.sub(r'\s+\d+\s*,.*$', '', rua)            # 'R Sete de Abril 59, 59' -> 'R Sete de Abril'
    rua = re.sub(r'\s*(,|\bN[º°]\.?)\s*\d+.*$', '', rua, flags=re.I)  # 'R X, 59' / 'R X nº 59' -> 'R X'
    palavras = chave(rua).split()
    tipo = None
    if palavras and palavras[0] in TIPOS:
        tipo = TIPOS[palavras[0]]
        palavras = palavras[1:]
    nomes, com_titulo, tirou_titulo = [], [], False
    while palavras:
        nome = ' '.join(palavras)
        if nome not in nomes:
            nomes.append(nome)
            com_titulo.append(tirou_titulo)
        if len(palavras) > 1 and (palavras[0] in TITULOS or palavras[0] in PREPOSICOES):
            tirou_titulo = tirou_titulo or palavras[0] in TITULOS
            palavras = palavras[1:]
        else:
            break
    return tipo, nomes, com_titulo


def numero_inteiro(numero):
    if numero is None:
        return None
    m = re.match(r'\s*(\d+)', str(numero))
    if not m:
        return None
    n = int(m.group(1))
    return n if n > 0 else None


class Logradouros:
    """Consulta (com cache em disco) os trechos oficiais de uma rua no GeoSampa."""

    VERSAO_CACHE = 2   # 2: guarda o título do logradouro (Conde, Doutor...)

    def __init__(self, pasta=PASTA_GEO, online=True, pausa=0.3):
        self.caminho = os.path.join(pasta, 'cache_logradouros.json')
        self.online = online
        self.pausa = pausa
        self.alterado = False
        self.consultas = 0
        self.cache = {'__versao__': self.VERSAO_CACHE}
        if os.path.exists(self.caminho):
            with open(self.caminho, encoding='utf-8') as f:
                dados = json.load(f)
            if dados.get('__versao__') == self.VERSAO_CACHE:   # cache antigo é refeito
                self.cache = dados

    def salvar(self):
        if self.alterado:
            os.makedirs(os.path.dirname(self.caminho), exist_ok=True)
            tmp = self.caminho + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(self.cache, f, ensure_ascii=False)
            os.replace(tmp, self.caminho)
            self.alterado = False

    def _consultar(self, nome, prefixo=False):
        """Trechos com nm_logradouro == nome (ou, com prefixo=True, que começam com
        'NOME - ', como 'PRATES - COREIA'). Lista de dicts compactos; None = sem rede."""
        k = ('PREFIXO:' if prefixo else '') + nome
        if k in self.cache:
            return self.cache[k]
        if not self.online:
            return None
        n = nome.replace("'", "''")
        filtro = f"nm_logradouro LIKE '{n} - %'" if prefixo else f"nm_logradouro='{n}'"
        dados = _wfs({'typeNames': 'geoportal:segmento_logradouro', 'CQL_FILTER': filtro,
                      'propertyName': 'codlog,cd_tipo_logradouro,nm_logradouro,cd_titulo_logradouro,'
                                      'cd_numero_inicial_par,cd_numero_final_par,'
                                      'cd_numero_inicial_impar,cd_numero_final_impar,ge_linha'})
        self.consultas += 1
        trechos = []
        for ft in dados.get('features', []):
            p, g = ft['properties'], ft.get('geometry') or {}
            linhas = g.get('coordinates') or []
            if g.get('type') == 'MultiLineString':
                linhas = [pt for parte in linhas for pt in parte]
            if not linhas:
                continue
            trechos.append({
                'codlog': p.get('codlog'), 'tipo': p.get('cd_tipo_logradouro'),
                'titulo': p.get('cd_titulo_logradouro') or '', 'nome': p.get('nm_logradouro'),
                'par': [p.get('cd_numero_inicial_par'), p.get('cd_numero_final_par')],
                'impar': [p.get('cd_numero_inicial_impar'), p.get('cd_numero_final_impar')],
                'linha': [[round(x, 6), round(y, 6)] for x, y in linhas[:2] + linhas[-1:]]
                         if len(linhas) > 3 else [[round(x, 6), round(y, 6)] for x, y in linhas],
            })
        self.cache[k] = trechos
        self.alterado = True
        if self.pausa:
            time.sleep(self.pausa)
        return trechos

    def trechos(self, rua):
        """(trechos, nome_usado, incerto). Prefere trechos do mesmo tipo (Rua/Avenida...).

        incerto=True quando o que se achou pode ser OUTRA rua de nome parecido: o endereço
        não tem título mas a rua oficial tem ('Rua Prates' x 'Rua Conde de Prates'), ou o
        tipo é diferente (Rua x Avenida). Nesses casos o resultado só vale se o CEP/bairro
        confirmar a região."""
        tipo, nomes, tirou = variantes_nome(rua)
        for nome, tirou_titulo in zip(nomes, tirou):
            ts = self._consultar(nome)
            if ts is None:
                return None, nome, False
            sem_titulo = [t for t in ts if not t.get('titulo')]
            if not tirou_titulo and not sem_titulo:
                # o endereço não tem título: procura também 'NOME - COMPLEMENTO' (ex.: PRATES - COREIA)
                extra = self._consultar(nome, prefixo=True)
                if extra is None:
                    return None, nome, False
                ts = ts + extra
                sem_titulo = [t for t in ts if not t.get('titulo')]
            if not ts:
                continue
            incerto = False
            if not tirou_titulo:
                if sem_titulo:
                    ts = sem_titulo
                else:
                    incerto = True
            do_tipo = [t for t in ts if not tipo or t['tipo'] == tipo]
            if not do_tipo:
                incerto = True
            return (do_tipo or ts), nome, incerto
        return [], (nomes[0] if nomes else ''), False


def _ponto_no_trecho(trecho, numero):
    """Ponto aproximado do número dentro do trecho (interpolado na faixa)."""
    linha = trecho['linha']
    frac = .5
    if numero:
        ini, fim = trecho['par'] if numero % 2 == 0 else trecho['impar']
        if ini is not None and fim is not None and fim > ini:
            frac = min(1, max(0, (numero - ini) / (fim - ini)))
    (x0, y0), (x1, y1) = linha[0], linha[-1]
    return x0 + (x1 - x0) * frac, y0 + (y1 - y0) * frac, (x1 - x0, y1 - y0)


def _distancia_faixa(trecho, numero):
    """0 se o número está na faixa do trecho; senão quantos números fora."""
    ini, fim = trecho['par'] if numero % 2 == 0 else trecho['impar']
    if ini is None or fim is None:
        return 10 ** 9
    if ini <= numero <= fim:
        return 0
    return min(abs(numero - ini), abs(numero - fim))


@dataclass
class Localizacao:
    status: str                       # exato | divisa | homonimo | diverge | nao_encontrado | sem_rede | sem_rua
    distrito: str = ''
    subprefeitura: str = ''
    zona: str = ''
    conselho: str = ''
    lon: float = None
    lat: float = None
    candidatos: list = field(default_factory=list)   # [{distrito, subprefeitura, zona, conselho}]
    detalhe: str = ''

    @property
    def resolvido(self):
        return self.status == 'exato'


DESLOCAMENTO_M = 30   # distância testada para cada lado da rua (metros)


def _lados(mapa, x, y, direcao):
    """Território no ponto e a DESLOCAMENTO_M metros de cada lado da rua."""
    dx, dy = direcao
    norma = math.hypot(dx * math.cos(math.radians(y)), dy) or 1
    # perpendicular, convertida de metros para graus
    px = -dy / norma * DESLOCAMENTO_M / (111320 * math.cos(math.radians(y)))
    py = dx * math.cos(math.radians(y)) / norma * DESLOCAMENTO_M / 110540
    pontos = [(x, y), (x + px, y + py), (x - px, y - py)]
    return [mapa.no_ponto(a, b) for a, b in pontos]


def _unicos(ts):
    vistos, saida = set(), []
    for t in ts:
        if not t:
            continue
        k = (chave(t['distrito']), chave(t['conselho']))
        if k not in vistos:
            vistos.add(k)
            saida.append(t)
    return saida


LIMITE_DICA_M = 1500   # ponto a mais disso do distrito indicado pelo bairro/CEP = não confia


def localizar(mapa, logradouros, rua, numero=None, distritos_dica=(), zona_cep=''):
    """Território oficial de um endereço.

    distritos_dica: distritos que o bairro (salvo ou dos Correios) indica pela tabela antiga.
    zona_cep: zona pela faixa do CEP. As dicas servem para (1) escolher entre candidatos oficiais
    em homônimos e divisas e (2) CONFERIR o resultado: se o ponto achado ficar longe do distrito
    indicado (ou em outra zona, quando não há distrito indicado), o cadastro vai para revisão em vez
    de ser preenchido. Elas nunca inventam um território fora dos candidatos oficiais.
    """
    distritos_dica = [d for d in dict.fromkeys(distritos_dica) if d]

    def escolher(candidatos):
        if distritos_dica:
            ok = [c for c in candidatos if any(mesmo_nome(c['distrito'], d) for d in distritos_dica)]
            if len(ok) == 1:
                return ok[0]
        if zona_cep:
            ok = [c for c in candidatos if c['zona'] == zona_cep]
            if len(ok) == 1:
                return ok[0]
        return None

    def conferir(loc, incerto):
        """Rebaixa um 'exato' para 'diverge' quando o endereço contradiz o CEP/bairro."""
        if not loc.resolvido or loc.lon is None:
            return loc
        if distritos_dica:
            dist = [mapa.distancia_distrito(d, loc.lon, loc.lat) for d in distritos_dica]
            dist = [d for d in dist if d is not None]
            if dist and min(dist) > LIMITE_DICA_M:
                loc.candidatos = loc.candidatos or [dict(distrito=loc.distrito, subprefeitura=loc.subprefeitura,
                                                         zona=loc.zona, conselho=loc.conselho)]
                loc.detalhe = (f'O endereço caiu em {loc.distrito}, a {min(dist) / 1000:.1f} km do distrito '
                               f'indicado pelo bairro/CEP ({" ou ".join(distritos_dica)}). Confira.')
                loc.status = 'diverge'
                return loc
            return loc
        if zona_cep and loc.zona and zona_cep != loc.zona and incerto:
            loc.detalhe = f'O endereço caiu na zona {loc.zona}, mas o CEP é da zona {zona_cep}. Confira.'
            loc.status = 'diverge'
        elif incerto and not zona_cep:
            loc.detalhe = 'Nome de rua parecido, mas não idêntico ao oficial, e sem CEP/bairro para conferir.'
            loc.status = 'diverge'
        return loc

    if not (rua or '').strip():
        return Localizacao('sem_rua', detalhe='Endereço sem rua.')
    try:
        trechos, nome, incerto = logradouros.trechos(rua)
    except RuntimeError as e:
        return Localizacao('sem_rede', detalhe=str(e))
    if trechos is None:
        return Localizacao('sem_rede', detalhe='Sem conexão com o GeoSampa e rua fora do cache.')
    if not trechos:
        return Localizacao('nao_encontrado', detalhe=f'Rua "{nome}" não encontrada na base oficial de logradouros.')

    num = numero_inteiro(numero)
    por_codlog = {}
    for t in trechos:
        por_codlog.setdefault(t['codlog'], []).append(t)

    # Um ponto (com os dois lados da rua) por logradouro homônimo
    opcoes = []          # [(codlog, [territórios no ponto e nos lados], (x, y))]
    for codlog, ts in por_codlog.items():
        if num:
            melhor = min(_distancia_faixa(t, num) for t in ts)
            escolhidos = [t for t in ts if _distancia_faixa(t, num) == melhor]
        else:
            escolhidos = ts            # sem número: considera a rua inteira
        terrs, xy = [], None
        for t in escolhidos:
            x, y, direcao = _ponto_no_trecho(t, num)
            terrs += _lados(mapa, x, y, direcao)
            xy = xy or (x, y)
        opcoes.append((codlog, _unicos(terrs), xy))
    opcoes = [o for o in opcoes if o[1]]
    if not opcoes:
        return Localizacao('nao_encontrado', detalhe='Rua encontrada, mas fora dos limites do município.')

    candidatos = _unicos([t for o in opcoes for t in o[1]])
    if len(candidatos) == 1:
        c = candidatos[0]
        x, y = opcoes[0][2]
        return conferir(Localizacao('exato', lon=x, lat=y, candidatos=candidatos, **c), incerto)

    escolhido = escolher(candidatos)
    if escolhido:
        x, y = next((o[2] for o in opcoes if escolhido in o[1]), (None, None))
        motivo = 'homônimo' if len(opcoes) > 1 else 'divisa'
        return conferir(Localizacao('exato', lon=x, lat=y, candidatos=candidatos,
                                    detalhe=f'{motivo} resolvido pelo CEP/bairro', **escolhido), incerto)

    if len(opcoes) > 1:
        status, msg = 'homonimo', f'Há {len(opcoes)} ruas "{nome}" em lugares diferentes da cidade.'
    else:
        status, msg = 'divisa', 'A rua fica na divisa entre territórios.'
        if not num:
            msg = 'Sem número e a rua passa por mais de um território.'
    return Localizacao(status, candidatos=candidatos,
                       detalhe=msg + ' Opções: ' + '; '.join(
                           f"{c['distrito']} / {c['conselho']}" for c in candidatos))
