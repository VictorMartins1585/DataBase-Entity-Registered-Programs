from datetime import date, datetime, timedelta
import json
import os
from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image
from openpyxl.worksheet.page import PageMargins
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU, points_to_pixels
import requests
import re
import pandas as pd
import base64
import io
import difflib
import sqlite3
import unicodedata
import traceback
from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify, session
from werkzeug.security import check_password_hash
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text, or_
from functools import lru_cache

# Regra única de território (mesma usada no formulário, nos certificados e na auditoria)
from territorio import (IndiceTerritorios, ReferenciaCeps, montar_territorio, limpar_cep,
                        normalizar_bairro, ZONAS, zona_de)
# Divisão oficial da Prefeitura (GeoSampa): distrito -> subprefeitura, zona e conselho tutelar.
# A tabela fica em geo/territorio_oficial.json (gerada pelo revisar_territorio.py). Sem ela,
# o sistema continua funcionando só com a tabela territorios_sp, como antes.
from territorio_oficial import TabelaOficial, mesmo_nome

app = Flask(__name__)

basedir = os.path.abspath(os.path.dirname(__file__))
load_dotenv(os.path.join(basedir, '.env'))

# Segredos ficam no arquivo .env (fora do git). Veja .env.example.
app.secret_key = os.getenv('FLASK_SECRET_KEY')
SENHA_SISTEMA_HASH = os.getenv('SENHA_SISTEMA_HASH')

_faltando = [nome for nome, valor in (('FLASK_SECRET_KEY', app.secret_key),
                                      ('SENHA_SISTEMA_HASH', SENHA_SISTEMA_HASH)) if not valor]
if _faltando:
    raise RuntimeError(
        'Configuração ausente no arquivo .env: ' + ', '.join(_faltando) +
        '. Copie .env.example para .env e preencha os valores.')

# --- INÍCIO DO FILTRO DE DATAS ---
@app.template_filter('formatardata')
def formatardata(valor):
    if not valor or str(valor).lower() == 'none':
        return '-' 
    try:
        segundos = int(valor) / 1000.0
        return datetime.fromtimestamp(segundos).strftime('%d/%m/%Y')
    except Exception:
        return str(valor)
# --- FIM DO FILTRO ---

basedir = os.path.abspath(os.path.dirname(__file__))

app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'sistema.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

# ==========================================
# MODELOS
# ==========================================

class ConselhoTutelar(db.Model):
    __tablename__ = 'conselhos_tutelares'
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(150))
    telefone = db.Column(db.String(50))

class TerritorioSP(db.Model):
    __tablename__ = 'territorios_sp'
    id = db.Column(db.Integer, primary_key=True)
    bairro = db.Column(db.String(150))
    distrito = db.Column(db.String(150))
    subprefeitura = db.Column(db.String(150))
    conselho = db.Column(db.String(150))

class RevisaoTerritorio(db.Model):
    """Cadastros cujo território salvo difere do oficial (ou que o script não conseguiu decidir).
    Preenchida pelo revisar_territorio.py --gravar; decidida na tela /territorio/revisao."""
    __tablename__ = 'revisao_territorio'
    id = db.Column(db.Integer, primary_key=True)
    tabela = db.Column(db.Text, nullable=False)
    chave = db.Column(db.Text, nullable=False)
    nome = db.Column(db.Text)
    endereco = db.Column(db.Text)
    motivo = db.Column(db.Text)
    detalhe = db.Column(db.Text)
    distrito_salvo = db.Column(db.Text)
    subprefeitura_salvo = db.Column(db.Text)
    conselho_salvo = db.Column(db.Text)
    distrito_oficial = db.Column(db.Text)
    subprefeitura_oficial = db.Column(db.Text)
    conselho_oficial = db.Column(db.Text)
    candidatos = db.Column(db.Text)
    decisao = db.Column(db.Text)
    decidido_em = db.Column(db.Text)
    criado_em = db.Column(db.Text)

class Entidade(db.Model):
    __tablename__ = 'entidades'
    
    registro = db.Column('registro', db.String(50), primary_key=True)
    cnpj = db.Column('cnpj', db.String(50))
    nome_ong = db.Column('nome_ong', db.String(255))
    sigla = db.Column('sigla', db.String(100))
    presidencia = db.Column('presidencia', db.String(150))
    email = db.Column('email', db.String(150))
    cep = db.Column('cep', db.String(20))
    rua = db.Column('rua', db.String(255))
    bairro = db.Column('bairro', db.String(150))
    numero = db.Column('numero', db.String(20))
    distrito = db.Column('distrito', db.String(150))
    subprefeitura = db.Column('subprefeitura', db.String(150))
    complemento = db.Column('complemento', db.String(150))
    telefone1 = db.Column('telefone1', db.String(20))
    telefone2 = db.Column('telefone2', db.String(20))
    cel = db.Column('cel', db.String(20)) 
    site = db.Column('site', db.String(150))
    processo_sei = db.Column('processo_sei', db.String(100)) 
    proc_atualizacao = db.Column('proc_atualizacao', db.String(100))
    tipo_de_atendimento = db.Column('tipo_de_atendimento', db.String(100))
    documento_sede = db.Column('documento_sede', db.String(100))
    historico_sei = db.Column('historico_sei', db.Text)
    conselho_tutelar = db.Column('conselho_tutelar', db.String(150))

class Registro(db.Model):
    __tablename__ = 'registros'

    id = db.Column(db.Integer, primary_key=True)
    controle = db.Column('controle', db.String(50))
    registro_reg = db.Column('registro_reg', db.String(50))
    situacao = db.Column('situacao', db.String(50))
    data_ro = db.Column('data_ro', db.String(20))
    vencimento = db.Column('vencimento', db.String(20))
    processo_fisico = db.Column('processo_fisico', db.String(100))
    solicitacao = db.Column('solicitacao', db.String(100))
    resolucao = db.Column('resolucao', db.String(100))
    validade = db.Column('validade', db.String(50))
    observacoes = db.Column('observacoes', db.Text) 
    data_do = db.Column('data_do', db.String(50))
    pag_doc = db.Column('pag_doc', db.String(50))
    cpr = db.Column('cpr', db.String(50))
    protocolo = db.Column('protocolo', db.String(100))
    campo1 = db.Column('campo1', db.String(255))
    campo2 = db.Column('campo2', db.String(255))
    campo3 = db.Column('campo3', db.String(255))

class Servico(db.Model):
    __tablename__ = 'servicos'

    rowid = db.Column('rowid', db.Integer, primary_key=True)
    
    controle_se = db.Column('controle_se', db.String(50))
    id_programa = db.Column('id_programa', db.String(50))
    registro_se = db.Column('registro_se', db.String(50))
    tipo_se = db.Column('tipo_se', db.String(100))
    cnpj_prog = db.Column('cnpj_prog', db.String(50))
    regime_atendimento = db.Column('regime_atendimento', db.String(100))
    servico_programa = db.Column('servico_programa', db.String(255))
    situacao_se = db.Column('situacao_se', db.String(50))
    resolucao_se = db.Column('resolucao_se', db.String(255))
    numero_atendidos = db.Column('numero_atendidos', db.String(50))
    faixa_etaria = db.Column('faixa_etaria', db.String(100))
    atendidos = db.Column('atendidos', db.String(100))
    numero_se = db.Column('numero_se', db.String(50))
    complemento_se = db.Column('complemento_se', db.String(150))
    cep_se = db.Column('cep_se', db.String(20))
    termo_convenio = db.Column('termo_convenio', db.String(100))
    licenca_pmsp = db.Column('licenca_pmsp', db.String(100))
    laudo_hab = db.Column('laudo_hab', db.String(100))
    avcb = db.Column('avcb', db.String(100))
    laudo_seg = db.Column('laudo_seg', db.String(100))
    situacao2 = db.Column('situacao2', db.String(50))
    telefone_se = db.Column('telefone_se', db.String(20))
    celular_se = db.Column('celular_se', db.String(20))
    n_curso_aprendiz = db.Column('n_curso_aprendiz', db.String(100))
    processo_sei_prog = db.Column('processo_sei_prog', db.String(100))
    data_do_se = db.Column('data_do_se', db.String(50))
    vencimento_prog_se = db.Column('vencimento_prog_se', db.String(50))
    protocolo_se = db.Column('protocolo_se', db.String(100))
    cpr_se = db.Column('cpr_se', db.String(50))
    data_ro_se = db.Column('data_ro_se', db.String(50))
    pag_do_se = db.Column('pag_do_se', db.String(50))
    proc_prog_atualizacao = db.Column('proc_prog_atualizacao', db.String(100))

    # Endereço e território do LOCAL onde o programa funciona.
    # Vazio = programa no endereço da sede: o certificado usa o território da entidade.
    rua_se = db.Column('rua_se', db.String(255))
    bairro_se = db.Column('bairro_se', db.String(150))
    distrito_se = db.Column('distrito_se', db.String(150))
    subprefeitura_se = db.Column('subprefeitura_se', db.String(150))
    conselho_se = db.Column('conselho_se', db.String(150))

CAMPOS_TERRITORIO_PROG = ('rua_se', 'bairro_se', 'distrito_se', 'subprefeitura_se', 'conselho_se')


def garantir_colunas(tabela, colunas):
    """O create_all não cria colunas novas em tabela que já existe (SQLite).
    Isto adiciona as que faltarem, uma vez só. Não mexe nos dados."""
    existentes = {linha[1] for linha in db.session.execute(text(f"PRAGMA table_info({tabela})"))}
    for nome, tipo in colunas:
        if nome not in existentes:
            db.session.execute(text(f"ALTER TABLE {tabela} ADD COLUMN {nome} {tipo}"))
            print(f"[migração] coluna {tabela}.{nome} criada")
    db.session.commit()


with app.app_context():
    db.create_all()
    garantir_colunas('servicos', [('rua_se', 'VARCHAR(255)'), ('bairro_se', 'VARCHAR(150)'),
                                  ('distrito_se', 'VARCHAR(150)'), ('subprefeitura_se', 'VARCHAR(150)'),
                                  ('conselho_se', 'VARCHAR(150)')])

    db.session.execute(text("UPDATE registros SET id = rowid WHERE id IS NULL"))
    db.session.commit()


def _resolver_caminho_logo(nome_arquivo):
    candidatos = [
        os.path.join(basedir, "static", nome_arquivo),
        os.path.join(basedir, nome_arquivo),
    ]
    nome_sem_ext, _ = os.path.splitext(nome_arquivo)
    for ext in (".png", ".jpg", ".jpeg", ".webp"):
        candidatos.append(os.path.join(basedir, "static", f"{nome_sem_ext}{ext}"))
        candidatos.append(os.path.join(basedir, f"{nome_sem_ext}{ext}"))
    for caminho in candidatos:
        if os.path.isfile(caminho):
            return caminho
    return None


def inserir_logo_planilha(ws, nome_arquivo="logo_ro.png", altura_linha_pt=218.25, margem_px=10, ultima_col="G"):
    """Coloca a logo dentro da linha 1, alinhada à direita da tabela, com a
    altura ajustada à altura da linha. Devolve True/False para facilitar o diagnóstico."""
    caminho_logo = _resolver_caminho_logo(nome_arquivo)
    if not caminho_logo:
        print(f"[LOGO] NÃO ENCONTRADA: procurei '{nome_arquivo}' em {os.path.join(basedir, 'static')} e em {basedir}")
        return False

    try:
        img = Image(caminho_logo)  # exige Pillow: pip install pillow
        altura_alvo = max(1, int(points_to_pixels(altura_linha_pt)) - 2 * margem_px)
        proporcao = altura_alvo / img.height
        largura = max(1, int(round(img.width * proporcao)))
        altura = max(1, int(round(img.height * proporcao)))
        img.width, img.height = largura, altura

        # Converte a letra da última coluna (ex.: 'G' -> 6, 'D' -> 3) e alinha à direita
        col_idx = openpyxl.utils.column_index_from_string(ultima_col) - 1
        largura_col = ws.column_dimensions[ultima_col].width or 10
        largura_col_px = int(largura_col * 7 + 5)  # 1 unidade de coluna Excel ≈ 7px
        offset_x_px = max(0, largura_col_px - largura - margem_px)

        marcador = AnchorMarker(
            col=col_idx,
            colOff=pixels_to_EMU(offset_x_px),
            row=0,
            rowOff=pixels_to_EMU(margem_px),
        )
        img.anchor = OneCellAnchor(
            _from=marcador,
            ext=XDRPositiveSize2D(pixels_to_EMU(largura), pixels_to_EMU(altura)),
        )
        ws.add_image(img)
        print(f"[LOGO] inserida à direita na col {ultima_col}: {caminho_logo} ({largura}x{altura}px)")
        return True
    except ImportError as e:
        import sys
        import openpyxl.drawing.image as _oi
        print(f"[LOGO] ImportError: {e}")
        print(f"[LOGO] Python que está rodando o Flask: {sys.executable}")
        print(f"[LOGO] openpyxl enxergou o Pillow ao iniciar? {bool(_oi.PILImage)}"
              " (False = Pillow não existia quando o Flask iniciou ou está em outro Python; feche o terminal e inicie de novo)")
    except Exception:
        print(f"[LOGO] erro ao inserir '{caminho_logo}':")
        traceback.print_exc()
    return False


def chave_ordenacao_registro(numero_registro):
    """Chave de ordenação cronológica para registros no formato '0000/00' (mais antigo primeiro).
    Anos >= 90 são tratados como 19XX (a partir de 94 -> 1994) e anos < 90 como 20XX."""
    texto = (numero_registro or "").strip()
    match = re.search(r'(\d+)\s*/\s*(\d{2,4})', texto)
    if match:
        numero = int(match.group(1))
        ano = int(match.group(2))
        if ano < 100:
            ano_completo = 1900 + ano if ano >= 90 else 2000 + ano
        else:
            ano_completo = ano
        return (0, ano_completo, numero, texto)
    return (1, 9999, 999999, texto)


# ==========================================
# ROTAS
# ==========================================
@app.route('/')
def index():
    return redirect(url_for('listar_entidades'))

@app.route('/entidades')
def listar_entidades():
    termo_busca = request.args.get('busca')
    pagina_atual = request.args.get('page', 1, type=int)
    
    if termo_busca:
        termo = f"%{termo_busca}%"

        termo_cnpj = termo 
        termo_registro = termo
        numeros_busca = re.sub(r'\D', '', termo_busca)
        
        if len(numeros_busca) == 14:
            termo_cnpj = f"%{numeros_busca[:2]}.{numeros_busca[2:5]}.{numeros_busca[5:8]}/{numeros_busca[8:12]}-{numeros_busca[12:]}%"
        elif 4 <= len(numeros_busca) <= 7: 
            termo_registro = f"%{numeros_busca[:-2]}/{numeros_busca[-2:]}%"

        paginacao = Entidade.query.filter(
            db.or_(
                Entidade.registro.ilike(termo),
                Entidade.cnpj.ilike(termo_cnpj),
                Entidade.registro.ilike(termo_registro),
                Entidade.sigla.ilike(termo),
                Entidade.nome_ong.ilike(termo),
                Entidade.sigla.ilike(termo),
                Entidade.cep.ilike(termo),
                Entidade.numero.ilike(termo),
                Entidade.complemento.ilike(termo),
                Entidade.telefone1.ilike(termo),
                Entidade.telefone2.ilike(termo),
                Entidade.cel.ilike(termo),
                Entidade.email.ilike(termo),
                Entidade.site.ilike(termo),
                Entidade.processo_sei.ilike(termo),
                Entidade.proc_atualizacao.ilike(termo),
                Entidade.tipo_de_atendimento.ilike(termo),
                Entidade.documento_sede.ilike(termo)
            )
        ).paginate(page=pagina_atual, per_page=20, error_out=False)
    else:
        paginacao = Entidade.query.order_by(text('rowid DESC')).paginate(page=pagina_atual, per_page=20, error_out=False)
        
    return render_template('entidades.html', entidades=paginacao, busca=termo_busca)

@app.route('/entidade/<path:id_registro>')
def detalhe_entidade(id_registro):
    ong = Entidade.query.get(id_registro)
    
    if not ong:
        return redirect(url_for('listar_entidades'))
        
    registro_vinculado = Registro.query.filter_by(registro_reg=ong.registro).first()
    tem_registro = True if registro_vinculado else False
        
    return render_template('detalhe_entidade.html', ong=ong, tem_registro=tem_registro)

@app.route('/entidade/<path:id_registro>/editar', methods=['GET', 'POST'])
def editar_entidade(id_registro):
    ong = Entidade.query.get(id_registro)
    
    if not ong:
        return redirect(url_for('listar_entidades'))
        
    if request.method == 'POST':
        # Dados Institucionais
        ong.cnpj = request.form.get('cnpj')
        ong.nome_ong = request.form.get('nome_ong')
        ong.sigla = request.form.get('sigla')
        
        # Endereço e Território
        ong.cep = request.form.get('cep')
        ong.rua = request.form.get('rua')
        ong.bairro = request.form.get('bairro')
        ong.numero = request.form.get('numero')
        ong.complemento = request.form.get('complemento')
        ong.distrito = request.form.get('distrito')
        ong.subprefeitura = request.form.get('subprefeitura')
        ong.conselho_tutelar = request.form.get('conselho_tutelar')
        
        # Contato e Liderança
        ong.presidencia = request.form.get('presidencia')
        ong.email = request.form.get('email')
        ong.telefone1 = request.form.get('telefone1')
        ong.telefone2 = request.form.get('telefone2')
        ong.cel = request.form.get('cel')
        ong.site = request.form.get('site')
        
        # Documentação e Processos
        ong.processo_sei = request.form.get('processo_sei')
        ong.proc_atualizacao = request.form.get('proc_atualizacao')
        ong.tipo_de_atendimento = request.form.get('tipo_de_atendimento')
        ong.documento_sede = request.form.get('documento_sede')
        ong.historico_sei = request.form.get('historico_sei')
        ong.conselho_tutelar = request.form.get('conselho_tutelar')
        
        db.session.commit()
        return redirect(f'/entidade/{ong.registro}')
        
    return render_template('editar_entidade.html', ong=ong)
        
def variantes_data(valor):
    """Uma data do filtro (AAAA-MM-DD, vinda do campo de data) nas formas em que pode estar salva."""
    d = converter_para_data(valor)
    if not d:
        return [valor]
    return [d.strftime('%Y-%m-%d'), d.strftime('%d/%m/%Y')]


# ------------------------------------------------------------------ zonas de SP
# A zona não fica salva: é calculada na hora pela subprefeitura (se preenchida) ou pelo CEP.
# Registros usam a sede da entidade; programas usam o próprio endereço e, se não tiverem
# CEP/subprefeitura válidos, o da sede.

def _enderecos_entidades():
    """{registro: (subprefeitura, cep)} de todas as entidades."""
    return {reg: (sub, cep) for reg, sub, cep in
            db.session.query(Entidade.registro, Entidade.subprefeitura, Entidade.cep)}


def zonas_das_entidades():
    """{registro: zona} ('' quando não dá para saber)."""
    return {reg: zona_de(sub, cep) for reg, (sub, cep) in _enderecos_entidades().items()}


def zonas_dos_programas():
    """{rowid do programa: zona} ('' quando não dá para saber)."""
    sede = _enderecos_entidades()
    saida = {}
    for rowid, reg, sub, cep in db.session.query(Servico.rowid, Servico.registro_se,
                                                 Servico.subprefeitura_se, Servico.cep_se):
        sub_sede, cep_sede = sede.get(reg, ('', ''))
        saida[rowid] = zona_de(sub, cep, sub_sede, cep_sede)
    return saida


def normalizar_filtro_zona(valor):
    """Aceita só as zonas conhecidas (ou SEM_ZONA); qualquer outra coisa = sem filtro."""
    valor = (valor or '').strip()
    return valor if valor in ZONAS or valor == 'SEM_ZONA' else ''


def _ids_da_zona(mapa, filtro_zona):
    alvo = '' if filtro_zona == 'SEM_ZONA' else filtro_zona
    return [chave for chave, zona in mapa.items() if zona == alvo]


def aplicar_filtros_registros(query, termo_busca, filtro_status, filtro_cpr=None, filtro_ro=None,
                              filtro_zona=None):
    """Aplica a busca textual, o filtro de situação, as datas e a zona numa query de Registro."""

    if termo_busca:
        termo = f"%{termo_busca.strip()}%"
        termo_data = termo 
        match_data = re.search(r'(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})', termo_busca)
        
        if match_data:
            dia, mes, ano = match_data.groups()
            if len(ano) == 2:
                ano = f"20{ano}"
            data_formatada = f"{ano}-{mes.zfill(2)}-{dia.zfill(2)}"
            termo_data = f"%{data_formatada}%"

        query = query.filter(
            db.or_(
                Registro.registro_reg.ilike(termo),
                Registro.solicitacao.ilike(termo),
                Registro.processo_fisico.ilike(termo),
                Registro.resolucao.ilike(termo),
                Registro.validade.ilike(termo),
                Registro.data_ro.ilike(termo_data),
                Registro.vencimento.ilike(termo_data),
                Registro.data_do.ilike(termo_data),
                Registro.cpr.ilike(termo_data),
                Registro.protocolo.ilike(termo_data)
            )
        )

    if filtro_status == 'A_VENCER':
        hoje = datetime.now().strftime('%Y-%m-%d')
        daqui_90_dias = (datetime.now() + timedelta(days=90)).strftime('%Y-%m-%d')
        query = query.filter(
            Registro.vencimento >= hoje,
            Registro.vencimento <= daqui_90_dias
        )
        query = query.order_by(Registro.vencimento.asc())
    elif filtro_status:
        query = query.filter(Registro.situacao.ilike(filtro_status))

    # Filtro exclusivo de CPR
    if filtro_cpr:
        query = query.filter(Registro.cpr == filtro_cpr)
        
    # === NOVO: FILTRO EXCLUSIVO DE DATA RO ===
    if filtro_ro:
        # Aceita a data salva como AAAA-MM-DD ou DD/MM/AAAA (registros antigos)
        query = query.filter(Registro.data_ro.in_(variantes_data(filtro_ro)))
    # =========================================

    if filtro_zona:
        query = query.filter(Registro.registro_reg.in_(
            _ids_da_zona(zonas_das_entidades(), filtro_zona)))

    if filtro_status != 'A_VENCER':
        query = query.order_by(text('rowid DESC'))

    return query

@app.route('/registros')
def listar_registros():
    termo_busca = request.args.get('busca', '')
    filtro_status = request.args.get('status', '')
    filtro_cpr = request.args.get('data_cpr', '') 
    filtro_ro = request.args.get('data_ro', '') # NOVO CAPTURADOR
    filtro_zona = normalizar_filtro_zona(request.args.get('zona'))
    pagina_atual = request.args.get('page', 1, type=int)
    
    # Repassando os dois filtros de data e a zona
    query = aplicar_filtros_registros(Registro.query, termo_busca, filtro_status, filtro_cpr, filtro_ro,
                                      filtro_zona)
    paginacao = query.paginate(page=pagina_atual, per_page=20, error_out=False)

    hoje = datetime.now().strftime('%Y-%m-%d')
    daqui_90_dias = (datetime.now() + timedelta(days=90)).strftime('%Y-%m-%d')

    # Enviando as duas variáveis de data para a tela
    return render_template('registros.html', registros=paginacao, busca=termo_busca, status=filtro_status, data_cpr=filtro_cpr, data_ro=filtro_ro, hoje=hoje, daqui_90_dias=daqui_90_dias,
                           zona=filtro_zona, zonas=ZONAS)

@app.route('/registros/exportar-excel')
def exportar_registros_excel():
    termo_busca = request.args.get('busca', '')
    filtro_status = request.args.get('status', '')
    filtro_cpr = request.args.get('data_cpr', '')
    filtro_ro = request.args.get('data_ro', '')
    filtro_zona = normalizar_filtro_zona(request.args.get('zona'))

    # Repassando o filtro_cpr e a zona para a exportação
    query = aplicar_filtros_registros(Registro.query, termo_busca, filtro_status, filtro_cpr, filtro_ro,
                                      filtro_zona)
    registros_filtrados = query.all()
    zonas = zonas_das_entidades()

    linhas = []

    for reg in registros_filtrados:
        ong = Entidade.query.filter_by(registro=reg.registro_reg).first()

        linhas.append({
            'Registro': reg.registro_reg,
            'Situação': reg.situacao,
            'Data RO': converter_para_data(reg.data_ro),
            'Vencimento': converter_para_data(reg.vencimento),
            'Data DO': converter_para_data(reg.data_do),
            'Solicitação': reg.solicitacao,
            'Processo Físico': reg.processo_fisico,
            'Resolução': reg.resolucao,
            'Validade': reg.validade,
            'CPR': formatardata(reg.cpr),
            'Protocolo': converter_para_data(reg.protocolo),
            'Observações': reg.observacoes,
            'Nome da Entidade': ong.nome_ong if ong else '',
            'Sigla': ong.sigla if ong else '',
            'CNPJ': formatar_cnpj(ong.cnpj) if ong and ong.cnpj else '',
            'Presidência': ong.presidencia if ong else '',
            'E-mail': ong.email if ong else '',
            'Telefone 1': ong.telefone1 if ong else '',
            'Telefone 2': ong.telefone2 if ong else '',
            'Celular': ong.cel if ong else '',
            'Zona': zonas.get(reg.registro_reg, ''),
        })

    colunas = ['Registro', 'Situação', 'Data RO', 'Vencimento', 'Data DO', 'Solicitação',
               'Processo Físico', 'Resolução', 'Validade', 'CPR', 'Protocolo', 'Observações',
               'Nome da Entidade', 'Sigla', 'CNPJ', 'Presidência', 'E-mail',
               'Telefone 1', 'Telefone 2', 'Celular', 'Zona']

    df = pd.DataFrame(linhas, columns=colunas)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Registros Filtrados', index=False)
    output.seek(0)

    return send_file(output, download_name='Registros_Filtrados.xlsx', as_attachment=True)

@app.route('/servicos/exportar-tabela-ro')
def exportar_tabela_ro():
    termo_busca = request.args.get('q', '').strip()
    data_ro_escolhida = converter_para_data(request.args.get('data_ro', '').strip())

    if data_ro_escolhida:
        # Data de RO escolhida: pega os programas com essa data em QUALQUER situação.
        # (No dia da RO o sistema já passa os programas de AGUARDANDO RO para ATIVO,
        # então filtrar só por AGUARDANDO RO deixaria a tabela vazia.)
        filtro_status = request.args.get('status', '').strip()
        if filtro_status.upper() == 'A_VENCER':
            filtro_status = ''
        query = aplicar_filtros_servicos(Servico.query, termo_busca, filtro_status)
        # Compara como data (não como texto), para pegar também datas salvas em outro formato
        servicos_filtrados = [s for s in query.all() if converter_para_data(s.data_ro_se) == data_ro_escolhida]
    else:
        # Sem data: comportamento de sempre, só os programas que estão 'AGUARDANDO RO'
        query = aplicar_filtros_servicos(Servico.query, termo_busca, 'AGUARDANDO RO')
        servicos_filtrados = query.all()

    # Ordena do registro mais antigo para o mais novo (e por ID do programa dentro da mesma OSC)
    servicos_filtrados.sort(
        key=lambda s: (
            chave_ordenacao_registro(s.registro_se),
            (s.id_programa or '').strip().upper(),
            s.rowid or 0,
        )
    )

    # Agrupa os serviços pelo número do registro (mantendo a ordem cronológica)
    grupos = {}
    for serv in servicos_filtrados:
        reg = serv.registro_se or "S/N"
        if reg not in grupos:
            grupos[reg] = []
        grupos[reg].append(serv)

    # Cria o arquivo Excel em branco
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tabela RO"

    # --- INÍCIO: CONFIGURAÇÕES FORÇADAS DE IMPRESSÃO / PDF ---
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE # Folha deitada
    ws.page_setup.paperSize = ws.PAPERSIZE_A4 # Papel A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToHeight = 0  # 0 significa que a altura é livre (pode ter várias páginas)
    ws.page_setup.fitToWidth = 1   # Força todas as colunas a caberem na largura de 1 folha
    
    ws.print_options.horizontalCentered = True # Centraliza no meio da folha
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.4, bottom=0.4, header=0.2, footer=0.2) # margens estreitas: menos branco ao redor da tabela
    ws.print_title_rows = '2:2' # Só o cabeçalho azul (linha 2) repete; o título+logo (linha 1) fica só na 1ª página
    # --- FIM: CONFIGURAÇÕES FORÇADAS DE IMPRESSÃO / PDF ---

    # --- CONFIGURAÇÃO DE ESTÉTICA ---
    font_titulo = Font(name="Arial", size=40, bold=True)
    font_cabecalho = Font(name="Arial", size=36, bold=True)
    font_texto = Font(name="Arial", size=36)
    
    # Cor Azul Escuro Padrão
    fill_cabecalho = PatternFill(start_color="FF9BC2E6", end_color="FF9BC2E6", fill_type="solid")
    align_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borda_fina = Border(left=Side(style='thin'), right=Side(style='thin'), 
                        top=Side(style='thin'), bottom=Side(style='thin'))

    # Larguras EXATAS das colunas do seu modelo
    ws.column_dimensions['A'].width = 44.5
    ws.column_dimensions['B'].width = 240.5
    ws.column_dimensions['C'].width = 42.5
    ws.column_dimensions['D'].width = 106.1
    ws.column_dimensions['E'].width = 255.5
    ws.column_dimensions['F'].width = 66.0
    ws.column_dimensions['G'].width = 91.3

    data_ro_str = datetime.now().strftime('%d.%m.%Y') # Fallback caso a lista esteja vazia
    if data_ro_escolhida:
        data_ro_str = data_ro_escolhida.strftime('%d.%m.%Y')
    elif servicos_filtrados and servicos_filtrados[0].data_ro_se:
        try:
            data_obj = datetime.strptime(str(servicos_filtrados[0].data_ro_se)[:10], '%Y-%m-%d')
            data_ro_str = data_obj.strftime('%d.%m.%Y')
        except Exception:
            pass

    # --- LINHA 1: Título Geral Mesclado ---
    ws.merge_cells('A1:G1')
    c1 = ws['A1']
    c1.value = f"Tabela de Programas - RO {data_ro_str}"
    c1.font = font_titulo
    c1.alignment = align_centro
    ws.row_dimensions[1].height = 218.25

    inserir_logo_planilha(ws, nome_arquivo="logo_ro.jpg", altura_linha_pt=218.25, ultima_col="G")

    # --- LINHA 2: Cabeçalhos Azuis ---
    cabecalhos = ['Nº REGISTRO', 'RAZÃO SOCIAL', 'ID', 'REGIME DE ATENDIMENTO', 'SERVIÇO - PROGRAMA', 'VALIDADE', 'RESOLUÇÃO']
    ws.append(cabecalhos)
    ws.row_dimensions[2].height = 140.25

    for col_idx in range(1, 8):
        cell = ws.cell(row=2, column=col_idx)
        cell.font = font_cabecalho
        cell.fill = fill_cabecalho
        cell.alignment = align_centro
        cell.border = borda_fina

    # Lógica para traduzir as datas no formato "04 (QUATRO) ANOS"
    def calcular_validade(data_ro, vencimento):
        if data_ro and vencimento:
            try:
                ro = datetime.strptime(str(data_ro)[:10], '%Y-%m-%d')
                venc = datetime.strptime(str(vencimento)[:10], '%Y-%m-%d')
                anos = round((venc - ro).days / 365.25)
                if anos == 2: return "02 (DOIS) ANOS"
                elif anos == 4: return "04 (QUATRO) ANOS"
                elif anos == 1: return "01 (UM) ANO"
                elif anos == 3: return "03 (TRÊS) ANOS"
                elif anos == 5: return "05 (CINCO) ANOS"
                else: return f"{anos:02d} ANOS"
            except:
                pass
        return ""

    # --- CORPO DA TABELA ---
    linha_atual = 3
    for reg, servicos_grupo in grupos.items():
        linha_inicio = linha_atual
        ong = Entidade.query.filter_by(registro=reg).first()
        razao_social = ong.nome_ong if ong else ""

        for serv in servicos_grupo:
            validade_str = calcular_validade(serv.data_ro_se, serv.vencimento_prog_se)
            
            ws.cell(row=linha_atual, column=1, value=reg)
            ws.cell(row=linha_atual, column=2, value=razao_social)
            ws.cell(row=linha_atual, column=3, value=serv.id_programa)
            ws.cell(row=linha_atual, column=4, value=serv.regime_atendimento)
            ws.cell(row=linha_atual, column=5, value=serv.servico_programa)
            ws.cell(row=linha_atual, column=6, value=validade_str)
            ws.cell(row=linha_atual, column=7, value=serv.resolucao_se)

            ws.row_dimensions[linha_atual].height = 142.5

            # Aplica bordas, fontes e alinhamento em cada célula preenchida
            for col_idx in range(1, 8):
                cell = ws.cell(row=linha_atual, column=col_idx)
                cell.font = font_texto
                cell.alignment = align_centro
                cell.border = borda_fina
            
            linha_atual += 1

        # MÁGICA: Se a mesma OSC tem vários programas, mescla as células do Registro e Razão Social
        if len(servicos_grupo) > 1:
            linha_fim = linha_atual - 1
            ws.merge_cells(start_row=linha_inicio, start_column=1, end_row=linha_fim, end_column=1)
            ws.merge_cells(start_row=linha_inicio, start_column=2, end_row=linha_fim, end_column=2)

    # Devolve a planilha formatada para o navegador baixar
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(output, download_name=f'TABELA_RO_{data_ro_str}.xlsx', as_attachment=True)

@app.route('/registros/exportar-tabela-ro')
def exportar_tabela_registros_ro():
    termo_busca = request.args.get('busca', '').strip()
    data_ro_escolhida = converter_para_data(request.args.get('data_ro', '').strip())

    if data_ro_escolhida:
        # Data de RO escolhida: registros com essa data em qualquer situação
        # (no dia da RO eles já passaram de AGUARDANDO RO para ATIVO)
        filtro_status = request.args.get('status', '').strip()
        if filtro_status.upper() == 'A_VENCER':
            filtro_status = ''
        query = aplicar_filtros_registros(Registro.query, termo_busca, filtro_status)
        registros_filtrados = [r for r in query.all() if converter_para_data(r.data_ro) == data_ro_escolhida]
    else:
        # Sem data: comportamento de sempre, só os registros que estão 'AGUARDANDO RO'
        query = aplicar_filtros_registros(Registro.query, termo_busca, 'AGUARDANDO RO')
        registros_filtrados = query.all()

    # Ordena do registro mais antigo para o mais novo
    registros_filtrados.sort(
        key=lambda r: (
            chave_ordenacao_registro(r.registro_reg),
            r.id or 0,
        )
    )

    # Cria o arquivo Excel em branco
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tabela Registros RO"

    # --- INÍCIO: CONFIGURAÇÕES FORÇADAS DE IMPRESSÃO / PDF ---
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToHeight = 0
    ws.page_setup.fitToWidth = 1
    
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.4, bottom=0.4, header=0.2, footer=0.2) # margens estreitas: menos branco ao redor da tabela
    ws.print_title_rows = '2:2'
    # --- FIM: CONFIGURAÇÕES FORÇADAS DE IMPRESSÃO / PDF ---

    # --- CONFIGURAÇÃO DE ESTÉTICA ---
    font_titulo = Font(name="Arial", size=40, bold=True)
    font_cabecalho = Font(name="Arial", size=36, bold=True)
    font_texto = Font(name="Arial", size=36)
    
    fill_cabecalho = PatternFill(start_color="FF9BC2E6", end_color="FF9BC2E6", fill_type="solid")
    align_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borda_fina = Border(left=Side(style='thin'), right=Side(style='thin'), 
                        top=Side(style='thin'), bottom=Side(style='thin'))

    # Larguras das colunas adaptadas para o padrão do PDF de registros
    ws.column_dimensions['A'].width = 44.5
    ws.column_dimensions['B'].width = 240.5
    ws.column_dimensions['C'].width = 106.1
    ws.column_dimensions['D'].width = 150.0

    data_ro_str = datetime.now().strftime('%d.%m.%Y') # Fallback de segurança
    if data_ro_escolhida:
        data_ro_str = data_ro_escolhida.strftime('%d.%m.%Y')
    elif registros_filtrados and registros_filtrados[0].data_ro:
        try:
            data_obj = datetime.strptime(str(registros_filtrados[0].data_ro)[:10], '%Y-%m-%d')
            data_ro_str = data_obj.strftime('%d.%m.%Y')
        except Exception:
            pass

    # --- LINHA 1: Título Geral Mesclado ---
    ws.merge_cells('A1:D1')
    c1 = ws['A1']
    c1.value = f"Tabela de Registros - RO {data_ro_str}"
    c1.font = font_titulo
    c1.alignment = align_centro
    ws.row_dimensions[1].height = 218.25

    inserir_logo_planilha(ws, nome_arquivo="logo_ro.jpg", altura_linha_pt=218.25, ultima_col="D")

    # --- LINHA 2: Cabeçalhos Azuis ---
    cabecalhos = ['Nº REGISTRO', 'RAZÃO SOCIAL', 'Validade', 'Resolução']
    ws.append(cabecalhos)
    ws.row_dimensions[2].height = 140.25

    for col_idx in range(1, 5):
        cell = ws.cell(row=2, column=col_idx)
        cell.font = font_cabecalho
        cell.fill = fill_cabecalho
        cell.alignment = align_centro
        cell.border = borda_fina

    # Lógica de cálculo de datas
    def calcular_validade(data_ro, vencimento):
        if data_ro and vencimento:
            try:
                ro = datetime.strptime(str(data_ro)[:10], '%Y-%m-%d')
                venc = datetime.strptime(str(vencimento)[:10], '%Y-%m-%d')
                anos = round((venc - ro).days / 365.25)
                if anos == 2: return "02 (DOIS) ANOS"
                elif anos == 4: return "04 (QUATRO) ANOS"
                elif anos == 1: return "01 (UM) ANO"
                elif anos == 3: return "03 (TRÊS) ANOS"
                elif anos == 5: return "05 (CINCO) ANOS"
                else: return f"{anos:02d} ANOS"
            except:
                pass
        return ""

    # --- CORPO DA TABELA ---
    linha_atual = 3
    for reg in registros_filtrados:
        ong = Entidade.query.filter_by(registro=reg.registro_reg).first()
        razao_social = ong.nome_ong if ong else ""
        
        validade_str = calcular_validade(reg.data_ro, reg.vencimento)
        
        ws.cell(row=linha_atual, column=1, value=reg.registro_reg)
        ws.cell(row=linha_atual, column=2, value=razao_social)
        ws.cell(row=linha_atual, column=3, value=validade_str)
        ws.cell(row=linha_atual, column=4, value=reg.resolucao)

        ws.row_dimensions[linha_atual].height = 142.5

        for col_idx in range(1, 5):
            cell = ws.cell(row=linha_atual, column=col_idx)
            cell.font = font_texto
            cell.alignment = align_centro
            cell.border = borda_fina
        
        linha_atual += 1

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(output, download_name=f'TABELA_REGISTROS_RO_{data_ro_str}.xlsx', as_attachment=True)

@app.route('/registros/relatorio-ativos-conselho')
def relatorio_ativos_conselho():
    # Procura apenas os registos com a situação ATIVO
    registros_ativos = Registro.query.filter(Registro.situacao.ilike('ATIVO')).all()
    
    agrupado = {}
    
    for reg in registros_ativos:
        ong = Entidade.query.filter_by(registro=reg.registro_reg).first()
        if ong:
            # Se a ONG não tiver conselho, vai para uma lista de 'NÃO INFORMADO'
            conselho = ong.conselho_tutelar if ong.conselho_tutelar else "NÃO INFORMADO"
            conselho = conselho.upper().strip()
            
            if conselho not in agrupado:
                agrupado[conselho] = []
                
            agrupado[conselho].append({
                'registro': ong.registro,
                'nome_ong': ong.nome_ong,
                'cnpj': ong.cnpj,
                'vencimento': reg.vencimento,
                'resolucao': reg.resolucao
            })
            
    # Ordena os Conselhos por ordem alfabética e, dentro deles, as ONGs por nome
    agrupado_ordenado = {
        k: sorted(v, key=lambda x: (x['nome_ong'] or '')) 
        for k, v in sorted(agrupado.items())
    }
    
    hoje_str = datetime.now().strftime('%d de %B de %Y')
    
    return render_template('relatorio_ativos_conselho.html', 
                           agrupado=agrupado_ordenado, 
                           hoje=hoje_str)

def aplicar_filtros_servicos(query, termo_busca, filtro_status, filtro_ro=None, filtro_cpr=None,
                             filtro_zona=None):
    """Aplica a busca textual, o filtro de situação e o filtro de data numa query de Servico."""
    if termo_busca:
        busca_formatada = f"%{termo_busca}%"
        busca_cnpj = busca_formatada
        busca_registro = busca_formatada
        
        numeros_busca = re.sub(r'\D', '', termo_busca)
        if len(numeros_busca) == 14:
            busca_cnpj = f"%{numeros_busca[:2]}.{numeros_busca[2:5]}.{numeros_busca[5:8]}/{numeros_busca[8:12]}-{numeros_busca[12:]}%"
        elif 4 <= len(numeros_busca) <= 7:
            busca_registro = f"%{numeros_busca[:-2]}/{numeros_busca[-2:]}%"

        query = query.filter(
            or_(
                Servico.registro_se.ilike(busca_formatada),
                Servico.registro_se.ilike(busca_registro), 
                Servico.servico_programa.ilike(busca_formatada),
                Servico.cnpj_prog.ilike(busca_cnpj),
                Servico.processo_sei_prog.ilike(busca_formatada),
                Servico.resolucao_se.ilike(busca_formatada),
                Servico.situacao_se.ilike(busca_formatada)
            )
        )

    if filtro_status == 'A_VENCER':
        hoje = datetime.now().strftime('%Y-%m-%d')
        daqui_90_dias = (datetime.now() + timedelta(days=90)).strftime('%Y-%m-%d')

        query = query.filter(
            Servico.vencimento_prog_se >= hoje,
            Servico.vencimento_prog_se <= daqui_90_dias
        )
        query = query.order_by(Servico.vencimento_prog_se.asc())
        
    elif filtro_status:
        query = query.filter(Servico.situacao_se.ilike(filtro_status))

    if filtro_ro:
        # Aceita a data salva como AAAA-MM-DD ou DD/MM/AAAA (registros antigos)
        query = query.filter(Servico.data_ro_se.in_(variantes_data(filtro_ro)))
    
    if filtro_cpr:
        query = query.filter(Servico.cpr_se == filtro_cpr)

    if filtro_zona:
        query = query.filter(Servico.rowid.in_(_ids_da_zona(zonas_dos_programas(), filtro_zona)))

    if filtro_status != 'A_VENCER':
        query = query.order_by(Servico.rowid.desc())

    return query

@app.route('/servicos')
def listar_servicos():
    termo_busca = request.args.get('q', '').strip()
    filtro_status = request.args.get('status', '') 
    filtro_ro = request.args.get('data_ro', '') 
    filtro_cpr = request.args.get('data_cpr', '') 
    filtro_zona = normalizar_filtro_zona(request.args.get('zona'))
    page = request.args.get('page', 1, type=int)
    
    # 1. Aplica todos os filtros (inclusive os dois de data e a zona)
    query = aplicar_filtros_servicos(Servico.query, termo_busca, filtro_status, filtro_ro, filtro_cpr,
                                     filtro_zona)
    servicos = query.paginate(page=page, per_page=20)

    # 2. DEFINIÇÃO DA VARIÁVEL QUE ESTAVA FALTANDO
    registro_exato = None
    
    # 3. Lógica para o botão de "Excluir Selecionados" (busca exata)
    if termo_busca:
        termo_registro = termo_busca
        numeros = re.sub(r'\D', '', termo_busca)
        
        if 4 <= len(numeros) <= 7:
            termo_registro = f"{numeros[:-2]}/{numeros[-2:]}"
            
        ong_existe = Entidade.query.filter(
            db.or_(
                Entidade.registro == termo_busca,
                Entidade.registro == termo_registro
            )
        ).first()
        
        if ong_existe:
            registro_exato = ong_existe.registro

    # 4. Datas para a bolinha de "A Vencer"
    hoje = datetime.now().strftime('%Y-%m-%d')
    daqui_90_dias = (datetime.now() + timedelta(days=90)).strftime('%Y-%m-%d')

    # 5. Renderiza a tela enviando tudo
    return render_template('servicos.html', 
                           servicos=servicos, 
                           termo_busca=termo_busca, 
                           registro_exato=registro_exato, 
                           hoje=hoje, 
                           daqui_90_dias=daqui_90_dias, 
                           status=filtro_status, 
                           data_ro=filtro_ro, 
                           data_cpr=filtro_cpr,
                           zona=filtro_zona,
                           zonas=ZONAS)

@app.route('/servicos/exportar-excel')
def exportar_servicos_excel():
    """Exporta pra Excel cruzando com os filtros aplicados."""
    termo_busca = request.args.get('q', '').strip()
    filtro_status = request.args.get('status', '') 
    filtro_ro = request.args.get('data_ro', '')
    filtro_cpr = request.args.get('data_cpr', '')
    filtro_zona = normalizar_filtro_zona(request.args.get('zona'))

    query = aplicar_filtros_servicos(Servico.query, termo_busca, filtro_status, filtro_ro, filtro_cpr,
                                     filtro_zona)
    servicos_filtrados = query.all()
    zonas = zonas_dos_programas()

    linhas = []
    for serv in servicos_filtrados:
        ong = Entidade.query.filter_by(registro=serv.registro_se).first()

        data_ro_fmt = formatar_data_br(formatardata(serv.data_ro_se))
        vencimento_fmt = formatar_data_br(formatardata(serv.vencimento_prog_se))
        data_do_fmt = formatar_data_br(formatardata(serv.data_do_se))
        protocolo_se_fmt = formatar_data_br(formatardata(serv.protocolo_se))

        linhas.append({
            'Registro': serv.registro_se,
            'Programa/Serviço': serv.servico_programa,
            'Tipo': serv.tipo_se,
            'Situação': serv.situacao_se,
            'CNPJ do Programa': formatar_cnpj(serv.cnpj_prog) if serv.cnpj_prog else '',
            'Regime de Atendimento': serv.regime_atendimento,
            'Nº de Atendidos': serv.numero_atendidos,
            'Faixa Etária': serv.faixa_etaria,
            'Resolução': serv.resolucao_se,
            'Processo SEI': formatar_sei(serv.processo_sei_prog) if serv.processo_sei_prog else '',
            'Data RO': data_ro_fmt,
            'Data D.O.': data_do_fmt,
            'Vencimento': vencimento_fmt,
            'Protocolo': protocolo_se_fmt,
            'Telefone': serv.telefone_se,
            'Celular': serv.celular_se,
            'Nome da Entidade': ong.nome_ong if ong else '',
            'Sigla': ong.sigla if ong else '',
            'E-mail': ong.email if ong else '',
            'Presidência': ong.presidencia if ong else '',
            'Zona': zonas.get(serv.rowid, ''),
        })
    colunas = ['Registro', 'Programa/Serviço', 'Tipo', 'Situação', 'CNPJ do Programa',
               'Regime de Atendimento', 'Nº de Atendidos', 'Faixa Etária', 'Resolução',
               'Processo SEI', 'Data RO', 'Data D.O.', 'Vencimento', 'Protocolo',
               'Telefone', 'Celular', 'Nome da Entidade', 'Sigla', 'E-mail', 'Presidência', 'Zona']
    df = pd.DataFrame(linhas, columns=colunas)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Serviços Filtrados', index=False)
    output.seek(0)

    return send_file(output, download_name='Servicos_Filtrados.xlsx', as_attachment=True)

@app.route('/entidade/<path:id_registro>/excluir')
def excluir_entidade(id_registro):
    ong = Entidade.query.get(id_registro)
    
    if ong:
        try:
            db.session.delete(ong)
            db.session.commit()
            
        except Exception as e:
            db.session.rollback()
            print(f"Erro ao excluir entidade: {e}")
            return f"Erro interno ao tentar excluir: {e}", 500
        
    return redirect(url_for('listar_entidades'))

@app.route('/registro/<int:id>/excluir')
def excluir_registro(id):
    reg = Registro.query.get(id)
    
    if reg:
        try:
            db.session.delete(reg)
            db.session.commit()
        except Exception as e:
            db.session.rollback()
            print(f"Erro ao excluir registro: {e}")
            return f"Erro interno ao tentar excluir o registro: {e}", 500
            
    return redirect('/registros')

def entidades_sem_registro():
    """Entidades que ainda não têm nenhum Registro vinculado (pelo número de registro).
    Usado tanto pra alimentar a busca em 'Novo Registro' quanto o aviso na tela de detalhe."""
    numeros_com_registro = db.session.query(Registro.registro_reg).filter(Registro.registro_reg.isnot(None))

    return Entidade.query.filter(~Entidade.registro.in_(numeros_com_registro)).order_by(Entidade.nome_ong).all()

@app.route('/registro/novo', methods=['GET', 'POST'])
def novo_registro_geral():
    if request.method == 'POST':
        registro_digitado = request.form.get('registro_reg')
        
        entidade_valida = Entidade.query.filter_by(registro=registro_digitado).first()
        
        if not entidade_valida:
            entidades = entidades_sem_registro()
            return render_template('novo_registro.html', entidades=entidades, erro="Erro: O número de registro digitado não pertence a nenhuma entidade cadastrada!")

        registro_existente = Registro.query.filter_by(registro_reg=registro_digitado).first()
        
        if registro_existente:
            entidades = entidades_sem_registro()
            return render_template('novo_registro.html', entidades=entidades, erro=f"Erro: Já existe um Registro cadastrado para a entidade {registro_digitado}!")
            
        todos_registros = Registro.query.all()
        maior_controle = 0
        
        for reg in todos_registros:
            if reg and reg.controle: 
                try:
                    num = int(reg.controle)
                    if num > maior_controle:
                        maior_controle = num
                except (ValueError, TypeError):
                    continue
                    
        novo_numero_controle = str(maior_controle + 1)
        
        maior_id = db.session.query(db.func.max(Registro.id)).scalar()
        novo_id = (maior_id or 0) + 1

        novo_reg = Registro(
            id=novo_id,
            controle=novo_numero_controle, 
            registro_reg=registro_digitado,
            processo_fisico=request.form.get('processo_fisico'),
            solicitacao=request.form.get('solicitacao'),
            data_ro=request.form.get('data_ro'),
            vencimento=request.form.get('vencimento'),
            resolucao=request.form.get('resolucao'),
            validade=request.form.get('validade'),
            observacoes=request.form.get('observacoes'),
            data_do=request.form.get('data_do'),
            pag_doc=request.form.get('pag_doc'),
            cpr=request.form.get('cpr'),
            protocolo=request.form.get('protocolo'),
            situacao="AGUARDANDO RO" 
        )
        
        db.session.add(novo_reg)
        db.session.commit()
        return redirect('/registros')
        
    entidades = entidades_sem_registro()
    registro_url = request.args.get('registro_reg', '')
    
    return render_template('novo_registro.html', entidades=entidades, registro_preenchido=registro_url)

@app.route('/registro/<int:id>')
def detalhe_registro(id):
    reg = Registro.query.get(id)
    
    if not reg:
        return redirect('/registros')
        
    ong = Entidade.query.filter_by(registro=reg.registro_reg).first()
    
    return render_template('detalhe_registro.html', reg=reg, ong=ong)


@app.route('/registro/<int:id>/editar', methods=['GET', 'POST'])
def editar_registro(id):
    reg = Registro.query.get(id)
    
    if not reg:
        return redirect('/registros')
        
    if request.method == 'POST':
        reg.solicitacao = request.form.get('solicitacao')
        reg.processo_fisico = request.form.get('processo_fisico')
        reg.resolucao = request.form.get('resolucao')
        reg.situacao = request.form.get('situacao')
        
        reg.data_ro = request.form.get('data_ro')
        reg.vencimento = request.form.get('vencimento')
        reg.validade = request.form.get('validade')
        
        reg.data_do = request.form.get('data_do')
        reg.pag_doc = request.form.get('pag_doc')
        reg.cpr = request.form.get('cpr')
        reg.protocolo = request.form.get('protocolo')
        reg.observacoes = request.form.get('observacoes')
        
        texto_obs = request.form.get('observacoes', '').replace('[STATUS_TRAVADO]', '').strip()
        
        if request.form.get('travar_status') == 'sim':
            reg.observacoes = f"{texto_obs}\n[STATUS_TRAVADO]".strip()
        else:
            reg.observacoes = texto_obs
        
        db.session.commit()
        
        return redirect(f'/registro/{reg.id}')
        
    return render_template('editar_registro.html', reg=reg)

def converter_para_data(valor_data):
    if not valor_data or str(valor_data).lower() == 'none':
        return None

    valor_str = str(valor_data).strip()

    if '-' in valor_str and len(valor_str) == 10:
        try:
            return datetime.strptime(valor_str, '%Y-%m-%d').date()
        except Exception:
            return None

    # Tenta ler formato brasileiro (DD/MM/AAAA)
    match = re.search(r'(\d{2})/(\d{2})/(\d{4})', valor_str)
    if match:
        try:
            return datetime.strptime(valor_str, '%d/%m/%Y').date()
        except Exception:
            pass

    try:
        segundos = int(valor_str) / 1000.0
        return date.fromtimestamp(segundos)
    except Exception:
        return None


@app.template_filter('data_input')
def data_input(valor):
    """Filtro exclusivo para preencher formulários HTML (AAAA-MM-DD)"""
    if not valor or str(valor).lower() == 'none':
        return ''
    
    valor_str = str(valor).strip()
    
    # Se já estiver no formato do banco/HTML (AAAA-MM-DD)
    if '-' in valor_str and len(valor_str) == 10:
        return valor_str
        
    # Tenta ler formato brasileiro (DD/MM/AAAA) e inverte para o HTML (AAAA-MM-DD)
    match = re.search(r'(\d{2})/(\d{2})/(\d{4})', valor_str)
    if match:
        dia, mes, ano = match.groups()
        return f"{ano}-{mes}-{dia}"
        
    # Tenta ler milissegundos antigos
    try:
        segundos = int(valor_str) / 1000.0
        return datetime.fromtimestamp(segundos).strftime('%Y-%m-%d')
    except Exception:
        return ''

def gerar_novo_registro():
    entidades = Entidade.query.all()
    maior_numero = 0
    
    for ong in entidades:
        if ong.registro and '/' in ong.registro:
            try:
                numero_str = ong.registro.split('/')[0]
                numero = int(numero_str)
                
                if numero > maior_numero:
                    maior_numero = numero
            except ValueError:
                continue
                
    novo_numero = maior_numero + 1
    ano_atual = datetime.now().strftime('%y')
    novo_registro_formatado = f"{str(novo_numero).zfill(4)}/{ano_atual}"
    
    return novo_registro_formatado

def atualizar_status_temporal_registros():
    hoje = date.today()
    todos_registros = Registro.query.all()
    
    # Variável para rastrear se realmente precisamos salvar algo no banco
    teve_alteracao = False
    
    for reg in todos_registros:
        # 1. CORREÇÃO DA RAIZ DO ERRO: Força o ID a ser número, resolvendo a falha do SQLAlchemy
        if isinstance(reg.id, str):
            try:
                reg.id = int(reg.id)
            except ValueError:
                pass
                
        d_ro = converter_para_data(reg.data_ro)
        d_ven = converter_para_data(reg.vencimento)
        d_do = converter_para_data(reg.data_do) 
        
        # 2. SÓ ATUALIZA SE A DATA ESTIVER NO FORMATO ANTIGO
        if d_ro and str(reg.data_ro).isdigit():
            novo_ro = d_ro.strftime('%Y-%m-%d')
            if reg.data_ro != novo_ro:
                reg.data_ro = novo_ro
                teve_alteracao = True
                
        if d_ven and str(reg.vencimento).isdigit():
            novo_ven = d_ven.strftime('%Y-%m-%d')
            if reg.vencimento != novo_ven:
                reg.vencimento = novo_ven
                teve_alteracao = True
                
        if d_do and str(reg.data_do).isdigit():
            novo_do = d_do.strftime('%Y-%m-%d')
            if reg.data_do != novo_do:
                reg.data_do = novo_do
                teve_alteracao = True

        # 3. SÓ ATUALIZA A SITUAÇÃO SE ELA DE FATO TIVER MUDADO HOJE
        if not (reg.observacoes and "[STATUS_TRAVADO]" in reg.observacoes):
            nova_situacao = reg.situacao
            if d_ro and d_ven:
                if hoje < d_ro:
                    nova_situacao = "AGUARDANDO RO"
                elif d_ro <= hoje <= d_ven:
                    nova_situacao = "ATIVO"
                elif hoje > d_ven:
                    nova_situacao = "VENCIDO"
                    
            if reg.situacao != nova_situacao:
                reg.situacao = nova_situacao
                teve_alteracao = True
                
    # 4. SALVA APENAS UMA VEZ NO FINAL E SOMENTE SE HOUVE MUDANÇA
    if teve_alteracao:
        try:
            db.session.commit()
        except Exception as e:
            db.session.rollback()
            print(f"Erro no commit: {e}")


def atualizar_status_temporal_servicos():
    hoje = date.today()
    todos_servicos = Servico.query.all()
    teve_alteracao = False
    
    for serv in todos_servicos:
        if not serv or not serv.rowid:
            continue
                
        # 1. Puxa as datas convertidas
        d_ro = converter_para_data(serv.data_ro_se)
        d_ven = converter_para_data(serv.vencimento_prog_se)
        d_do = converter_para_data(serv.data_do_se) 
        
        # 2. Arruma formatos antigos (se houver) diretamente no objeto
        if d_ro and str(serv.data_ro_se).isdigit():
            serv.data_ro_se = d_ro.strftime('%Y-%m-%d')
            teve_alteracao = True
                
        if d_ven and str(serv.vencimento_prog_se).isdigit():
            serv.vencimento_prog_se = d_ven.strftime('%Y-%m-%d')
            teve_alteracao = True
            
        if d_do and str(serv.data_do_se).isdigit():
            serv.data_do_se = d_do.strftime('%Y-%m-%d')
            teve_alteracao = True

        # 3. Calcula a situação do serviço
        nova_situacao = serv.situacao_se
        
        if d_ven and hoje > d_ven:
            nova_situacao = "VENCIDO"
        elif d_ro and hoje < d_ro:
            nova_situacao = "AGUARDANDO RO"
        elif d_ro and d_ven and d_ro <= hoje <= d_ven:
            nova_situacao = "ATIVO"
                
        # 4. Salva a nova situação de forma natural e rastreável pelo sistema
        if serv.situacao_se != nova_situacao:
            serv.situacao_se = nova_situacao
            teve_alteracao = True
                
    # 5. Efetiva todas as mudanças de uma vez no banco
    if teve_alteracao:
        try:
            db.session.commit()
        except Exception as e:
            db.session.rollback()
            print(f"Erro no commit de serviços (via ORM): {e}")

@app.before_request
def rodar_automacoes_background():
    # Só roda a automação em carregamentos de página real (ignora arquivos estáticos como imagens e CSS)
    if request.endpoint and 'static' not in request.endpoint:
        try:
            atualizar_status_temporal_registros()
            atualizar_status_temporal_servicos()
        except Exception as e:
            db.session.rollback()
            print(f"Erro na automação de status: {e}")

@app.route('/nova_entidade', methods=['GET', 'POST'])
def nova_entidade():
    if request.method == 'POST':
        novo_registro = gerar_novo_registro()
        
        nova_ong = Entidade(
            registro=novo_registro,
            cnpj=request.form.get('cnpj'),
            nome_ong=request.form.get('nome_ong'),
            sigla=request.form.get('sigla'),
            cep=request.form.get('cep'),
            numero=request.form.get('numero'),
            complemento=request.form.get('complemento'),
            presidencia=request.form.get('presidencia'),
            email=request.form.get('email'),
            telefone1=request.form.get('telefone1'),
            telefone2=request.form.get('telefone2'),
            cel=request.form.get('cel'),
            site=request.form.get('site'),
            processo_sei=request.form.get('processo_sei'),
            proc_atualizacao=request.form.get('proc_atualizacao'),
            tipo_de_atendimento=request.form.get('tipo_de_atendimento'),
            rua=request.form.get('rua'),
            bairro=request.form.get('bairro'),
            distrito=request.form.get('distrito'),
            subprefeitura=request.form.get('subprefeitura'),
            conselho_tutelar=request.form.get('conselho_tutelar'),
            documento_sede=request.form.get('documento_sede')
        )
        
        db.session.add(nova_ong)
        db.session.commit()
        
        return redirect(f'/entidade/{novo_registro}')
    
    sugestao_registro = gerar_novo_registro()
    return render_template('nova_entidade.html', registro_gerado=sugestao_registro)

@app.route('/programa/novo', methods=['GET', 'POST'])
def novo_programa():
    if request.method == 'POST':
        registro_digitado = request.form.get('registro_se')
        
        entidade_valida = Entidade.query.filter_by(registro=registro_digitado).first()
        
        if not entidade_valida and registro_digitado:
            if request.args.get('modo') == 'lote':
                return jsonify({'ok': False, 'erro': 'O número de registro digitado não pertence a nenhuma entidade cadastrada!'}), 400
            entidades = Entidade.query.order_by(text('rowid DESC')).all()
            return render_template('novo_programa.html', entidades=entidades, erro="Erro: O número de registro digitado não pertence a nenhuma entidade cadastrada!", **listas_territorio())

        # ID automático garantido no servidor: se o campo vier vazio (ex.: "Salvar e Adicionar Outro"),
        # calcula a próxima letra na hora de gravar, já contando os programas salvos antes.
        id_programa = (request.form.get('id_programa') or '').strip()
        if not id_programa and entidade_valida:
            id_programa = calcular_proximo_id_alfabetico(registro_digitado)
            
        novo_prog = Servico(
            registro_se=registro_digitado,
            id_programa=id_programa,
            controle_se=request.form.get('controle_se', ''),
            cnpj_prog=request.form.get('cnpj_prog'),
            servico_programa=request.form.get('servico_programa'),
            tipo_se=request.form.get('tipo_se'),
            regime_atendimento=request.form.get('regime_atendimento'),
            faixa_etaria=request.form.get('faixa_etaria'),
            atendidos=request.form.get('atendidos'),
            numero_atendidos=request.form.get('numero_atendidos'),
            cep_se=request.form.get('cep_se'),
            numero_se=request.form.get('numero_se'),
            complemento_se=request.form.get('complemento_se'),
            telefone_se=request.form.get('telefone_se'),
            celular_se=request.form.get('celular_se'),
            avcb=request.form.get('avcb'),
            laudo_hab=request.form.get('laudo_hab'),
            laudo_seg=request.form.get('laudo_seg'),
            licenca_pmsp=request.form.get('licenca_pmsp'),
            termo_convenio=request.form.get('termo_convenio'),
            situacao2=request.form.get('situacao2'),
            processo_sei_prog=request.form.get('processo_sei_prog'),
            proc_prog_atualizacao=request.form.get('proc_prog_atualizacao'),
            n_curso_aprendiz=request.form.get('n_curso_aprendiz'),
            resolucao_se=request.form.get('resolucao_se'),
            data_ro_se=request.form.get('data_ro_se'),
            vencimento_prog_se=request.form.get('vencimento_prog_se'),
            data_do_se=request.form.get('data_do_se'),
            pag_do_se=request.form.get('pag_do_se'),
            protocolo_se=request.form.get('protocolo_se'),
            cpr_se=request.form.get('cpr_se'),
            situacao_se=request.form.get('situacao_se', 'ATIVO'),
            **territorio_do_form(request.form)
        )
        
        db.session.add(novo_prog)
        db.session.commit()

        if request.args.get('modo') == 'lote':
            # A tela usa isto para mostrar o ID gravado e já deixar o próximo no campo
            return jsonify({'ok': True, 'id_salvo': novo_prog.id_programa,
                            'proximo_id': calcular_proximo_id_alfabetico(registro_digitado)}), 200

        return redirect('/servicos')
        
    entidades = Entidade.query.order_by(text('rowid DESC')).all()
    return render_template('novo_programa.html', entidades=entidades, **listas_territorio())

@app.route('/programa/<int:id_linha>/editar', methods=['GET', 'POST'])
def editar_programa(id_linha):
    prog = Servico.query.get(id_linha)
    
    if not prog:
        return redirect('/servicos')
        
    if request.method == 'POST':
        prog.registro_se = request.form.get('registro_se')
        prog.controle_se = request.form.get('controle_se', '')
        prog.id_programa = request.form.get('id_programa')
        prog.cnpj_prog = request.form.get('cnpj_prog')
        prog.servico_programa = request.form.get('servico_programa')
        prog.tipo_se = request.form.get('tipo_se')
        prog.regime_atendimento = request.form.get('regime_atendimento')
        prog.faixa_etaria = request.form.get('faixa_etaria')
        prog.atendidos = request.form.get('atendidos')
        prog.numero_atendidos = request.form.get('numero_atendidos')
        prog.cep_se = request.form.get('cep_se')
        prog.numero_se = request.form.get('numero_se')
        prog.complemento_se = request.form.get('complemento_se')
        prog.telefone_se = request.form.get('telefone_se')
        prog.celular_se = request.form.get('celular_se')
        prog.avcb = request.form.get('avcb')
        prog.laudo_hab = request.form.get('laudo_hab')
        prog.laudo_seg = request.form.get('laudo_seg')
        prog.licenca_pmsp = request.form.get('licenca_pmsp')
        prog.termo_convenio = request.form.get('termo_convenio')
        prog.situacao2 = request.form.get('situacao2')
        prog.processo_sei_prog = request.form.get('processo_sei_prog')
        prog.proc_prog_atualizacao = request.form.get('proc_prog_atualizacao')
        prog.n_curso_aprendiz = request.form.get('n_curso_aprendiz')
        prog.resolucao_se = request.form.get('resolucao_se')
        prog.pag_do_se = request.form.get('pag_do_se')
        prog.protocolo_se = request.form.get('protocolo_se')
        prog.cpr_se = request.form.get('cpr_se')
        prog.data_ro_se = request.form.get('data_ro_se')
        prog.vencimento_prog_se = request.form.get('vencimento_prog_se')
        prog.data_do_se = request.form.get('data_do_se')
        for campo, valor in territorio_do_form(request.form).items():
            setattr(prog, campo, valor)
        
        db.session.commit()
        
        return redirect(f'/servicos/{id_linha}')
        
    ong = Entidade.query.filter_by(registro=prog.registro_se).first()
    entidades = Entidade.query.order_by(text('rowid DESC')).all()
    
    return render_template('editar_programa.html', prog=prog, ong=ong, entidades=entidades, **listas_territorio())

@app.route('/servicos/<int:id_linha>')
def detalhe_programa(id_linha):
    
    prog = Servico.query.get(id_linha) 
    
    if not prog:
        return redirect('/servicos') 
        
    ong = Entidade.query.filter_by(registro=prog.registro_se).first()
    
    return render_template('detalhe_programa.html', prog=prog, ong=ong)

@app.route('/programa/<int:id_linha>/excluir')
def excluir_programa(id_linha):
    prog = Servico.query.get(id_linha)
    
    if prog:
        try:
            db.session.delete(prog)
            db.session.commit()
        except Exception as e:
            db.session.rollback()
            print(f"Erro ao excluir programa: {e}")
            return f"Erro interno ao tentar excluir o programa: {e}", 500
            
    return redirect('/servicos')

# ==========================================
# TERRITÓRIO (endereço -> distrito / subprefeitura / conselho tutelar)
# ==========================================
# Princípio: o território é decidido no CADASTRO e fica salvo. O certificado só lê
# o que está salvo. A API e a tabela territorios_sp servem para completar campos
# vazios, e mesmo assim só quando o casamento é exato e sem ambiguidade.

@lru_cache(maxsize=4096)
def _consultar_cep_api(cep8):
    resposta = requests.get(f"https://brasilapi.com.br/api/cep/v1/{cep8}", timeout=5)
    resposta.raise_for_status()          # erro não entra no cache
    dados = resposta.json()
    return (dados.get('street') or '', dados.get('neighborhood') or '')


def consultar_cep(cep):
    """(rua, bairro) de um CEP pela BrasilAPI, com cache. Nunca levanta exceção."""
    cep8 = limpar_cep(cep)
    if not cep8:
        return '', ''
    try:
        return _consultar_cep_api(cep8)
    except Exception as e:
        print(f"Erro ao consultar CEP {cep8}: {e}")
        return '', ''


_tabela_oficial = {'mtime': None, 'tabela': None}


def tabela_oficial():
    """geo/territorio_oficial.json, relido só quando o arquivo muda."""
    caminho = os.path.join(basedir, 'geo', 'territorio_oficial.json')
    mtime = os.path.getmtime(caminho) if os.path.exists(caminho) else None
    if _tabela_oficial['tabela'] is None or _tabela_oficial['mtime'] != mtime:
        _tabela_oficial['tabela'] = TabelaOficial(os.path.join(basedir, 'geo'))
        _tabela_oficial['mtime'] = mtime
    return _tabela_oficial['tabela']


def carregar_indice_territorios():
    linhas = db.session.query(TerritorioSP.bairro, TerritorioSP.distrito,
                              TerritorioSP.subprefeitura, TerritorioSP.conselho).all()
    return IndiceTerritorios(linhas, oficial=tabela_oficial())


def carregar_referencia_ceps():
    """CEPs de entidades e programas com território completo salvo.
    Usados para desempatar bairros de mesmo nome em lugares diferentes."""
    linhas = db.session.query(Entidade.cep, Entidade.distrito, Entidade.subprefeitura,
                              Entidade.conselho_tutelar).all()
    linhas += db.session.query(Servico.cep_se, Servico.distrito_se, Servico.subprefeitura_se,
                               Servico.conselho_se).all()
    return ReferenciaCeps(linhas)


def territorio_da_entidade(ong, indice, referencia=None):
    """Endereço e território da sede, priorizando o que está salvo no cadastro."""
    rua = (ong.rua or '').strip()
    bairro = (ong.bairro or '').strip()
    territorio_completo = ong.distrito and ong.subprefeitura and ong.conselho_tutelar

    rua_api = bairro_api = ''
    if (not rua or not bairro or not territorio_completo) and ong.cep:
        rua_api, bairro_api = consultar_cep(ong.cep)

    terr, avisos = montar_territorio(
        indice, ong.distrito, ong.subprefeitura, ong.conselho_tutelar,
        bairros=[bairro, bairro_api],   # bairro salvo (revisado) primeiro, API depois
        cep=ong.cep, referencia=referencia,
    )
    if avisos:
        avisos = [f"Sede ({ong.registro}): {a}" for a in avisos]
    return {'rua': rua or rua_api, 'bairro': bairro or bairro_api, **terr, 'avisos': avisos}


def territorio_do_form(form):
    """Campos de endereço/território do programa vindos do formulário.
    Só devolve os que vieram no POST, para não apagar nada se outro formulário postar."""
    return {c: (form.get(c) or '').strip() for c in CAMPOS_TERRITORIO_PROG if c in form}


def listas_territorio():
    """Listas de sugestão dos formulários: bairros da territorios_sp; distritos,
    subprefeituras e conselhos da divisão oficial (quando a tabela oficial existe)."""
    linhas = db.session.query(TerritorioSP.bairro, TerritorioSP.distrito,
                              TerritorioSP.subprefeitura, TerritorioSP.conselho).all()
    def unicos(i):
        return sorted({(l[i] or '').strip() for l in linhas if (l[i] or '').strip()})
    listas = {'lista_bairros': unicos(0), 'lista_distritos': unicos(1),
              'lista_subprefeituras': unicos(2), 'lista_conselhos': unicos(3)}
    oficial = tabela_oficial()
    if oficial.ok:
        o = oficial.listas()
        listas.update({'lista_distritos': o['distritos'], 'lista_subprefeituras': o['subprefeituras'],
                       'lista_conselhos': o['conselhos']})
    return listas


def territorio_do_programa(servico, ong, terr_ong, indice, referencia=None):
    """Endereço e território do local onde o programa funciona.
    - O que está salvo no próprio programa vence.
    - Programa sem território salvo e no mesmo CEP da sede (ou sem CEP): herda o da sede.
    - Nos outros casos, completa o que faltar pela API + tabela (só casamento exato)."""
    cep_prog = limpar_cep(servico.cep_se)
    mesmo_endereco = not cep_prog or (ong is not None and cep_prog == limpar_cep(ong.cep))
    rua = (servico.rua_se or '').strip()
    bairro = (servico.bairro_se or '').strip()
    salvo = [servico.distrito_se, servico.subprefeitura_se, servico.conselho_se]

    if mesmo_endereco and not any(salvo):
        return {'rua': rua or terr_ong['rua'], 'bairro': bairro or terr_ong['bairro'],
                'distrito': terr_ong['distrito'], 'subprefeitura': terr_ong['subprefeitura'],
                'conselho': terr_ong['conselho'], 'avisos': []}

    if mesmo_endereco:
        rua_ref, bairro_ref = terr_ong['rua'], terr_ong['bairro']
    elif not rua or not bairro or not all(salvo):
        rua_ref, bairro_ref = consultar_cep(cep_prog)
    else:
        rua_ref = bairro_ref = ''

    cep_ref = cep_prog or (ong.cep if ong is not None else None)
    terr, avisos = montar_territorio(indice, *salvo, bairros=[bairro, bairro_ref],
                                     cep=cep_ref, referencia=referencia)
    if not mesmo_endereco and not bairro and not bairro_ref and not all(terr.values()):
        avisos = [f"a API não devolveu bairro para o CEP {cep_prog}"]
    nome = servico.servico_programa or f"ID {servico.id_programa or servico.rowid}"
    avisos = [f"Programa {nome}: {a}" for a in avisos]
    return {'rua': rua or rua_ref or 'Endereço não informado', 'bairro': bairro or bairro_ref,
            **terr, 'avisos': avisos}


def aplicar_territorio_no_servico(servico, t):
    """Atributos temporários para o template (não mexem nas colunas salvas)."""
    servico.rua_cert = t['rua']
    servico.bairro_cert = t['bairro']
    servico.distrito_cert = t['distrito']
    servico.subprefeitura_cert = t['subprefeitura']
    servico.conselho_cert = t['conselho']


@app.route('/entidade/<path:registro>/certificado')
def gerar_certificado(registro):
    ong = Entidade.query.filter_by(registro=registro).first()
    if not ong:
        return redirect('/entidades')

    dados_registro = Registro.query.filter_by(registro_reg=registro).order_by(text('rowid DESC')).first()

    terr = territorio_da_entidade(ong, carregar_indice_territorios(), carregar_referencia_ceps())
    for aviso in terr['avisos']:
        print(f"[território] {aviso}")

    return render_template('certificado.html',
                           ong=ong,
                           rua=terr['rua'] or "Endereço não informado",
                           bairro=terr['bairro'],
                           reg=dados_registro,
                           distrito=terr['distrito'],
                           subprefeitura=terr['subprefeitura'],
                           conselho=terr['conselho'],
                           avisos=terr['avisos'])


@app.template_filter('limpar_numero')
def limpar_numero(valor):
    if not valor:
        return 'S/N'
        
    texto = str(valor)
    
    if texto.endswith('.0'):
        return texto[:-2]
        
    return texto

@app.template_filter('formatar_sei')
def formatar_sei(valor):
    if not valor:
        return '-'
    
    numeros = re.sub(r'\D', '', str(valor))
    
    if len(numeros) == 16:
        return f"{numeros[:4]}.{numeros[4:8]}/{numeros[8:15]}-{numeros[15]}"
    
    return valor

@app.template_filter('formatar_cnpj')
def formatar_cnpj(valor):
    if not valor:
        return '-'
    numeros = re.sub(r'\D', '', str(valor))
    
    if len(numeros) == 14:
        return f"{numeros[:2]}.{numeros[2:5]}.{numeros[5:8]}/{numeros[8:12]}-{numeros[12:]}"
    
    return valor

@app.route('/api/dados_registro')
def api_dados_registro():
    numero_registro = request.args.get('registro')
    
    if not numero_registro:
        return jsonify({'erro': 'Registro não informado'}), 400

    ong = Entidade.query.filter_by(registro=numero_registro).first()
    reg = Registro.query.filter_by(registro_reg=numero_registro).order_by(Registro.id.desc()).first()

    if not ong:
        return jsonify({'erro': 'Registro não encontrado'}), 404

    proximo_id = calcular_proximo_id_alfabetico(numero_registro)

    dados = {
        'cnpj': ong.cnpj if ong.cnpj else '',
        'processo_sei': ong.processo_sei if ong.processo_sei else '',
        'resolucao': reg.resolucao if reg and reg.resolucao else '',
        'vencimento': reg.vencimento if reg and reg.vencimento else '',
        'data_do': reg.data_do if reg and reg.data_do else '',
        'telefone': ong.telefone1 if ong.telefone1 else '',
        'data_ro': reg.data_ro if reg and reg.data_ro else '',
        'situacao': reg.situacao if reg and reg.situacao else '',
        'protocolo': reg.protocolo if reg and reg.protocolo else '',
        'cpr': reg.cpr if reg and reg.cpr else '',
        'proximo_id': proximo_id
    }
    
    return jsonify(dados)

@app.template_filter('data_br')
def formatar_data_br(valor):
    if not valor:
        return ""

    try:
        if isinstance(valor, str):
            data_obj = datetime.strptime(valor, '%Y-%m-%d')
            return data_obj.strftime('%d/%m/%Y')

        if hasattr(valor, 'strftime'):
            return valor.strftime('%d/%m/%Y')

    except ValueError:
        return valor

    return valor

@app.route('/entidade/<path:registro>/certificado_programas')
def gerar_certificado_programas(registro):
    ong = Entidade.query.filter_by(registro=registro).first()

    if not ong:
        return redirect('/servicos')

    # Puxa os dados gerais do registro da entidade
    reg = Registro.query.filter_by(registro_reg=registro).order_by(text('rowid DESC')).first()

    lista_servicos = Servico.query.filter(
        Servico.registro_se == registro,
        Servico.situacao_se != 'VENCIDO'
    ).order_by(
        Servico.id_programa.asc(),
        Servico.rowid.asc()
    ).all()

    indice = carregar_indice_territorios()
    referencia = carregar_referencia_ceps()

    # 1. Sede: usa o que está salvo no cadastro da entidade
    terr_ong = territorio_da_entidade(ong, indice, referencia)
    avisos = list(terr_ong['avisos'])

    # 2. Cada programa: território do local onde ele funciona
    for servico in lista_servicos:
        terr_prog = territorio_do_programa(servico, ong, terr_ong, indice, referencia)
        aplicar_territorio_no_servico(servico, terr_prog)
        avisos += terr_prog['avisos']

    for aviso in avisos:
        print(f"[território] {aviso}")

    return render_template('certificado_programas.html',
                           ong=ong,
                           reg=reg,
                           servicos=lista_servicos,
                           rua=terr_ong['rua'] or "Endereço não informado",
                           bairro=terr_ong['bairro'],
                           distrito=terr_ong['distrito'],
                           subprefeitura=terr_ong['subprefeitura'],
                           conselho=terr_ong['conselho'],
                           avisos=avisos)

# ==========================================
# SISTEMA DE AUTENTICAÇÃO (SENHA ÚNICA)
# ==========================================

@app.before_request
def travar_sistema():
    rotas_liberadas = ['login', 'static']
    
    if request.endpoint not in rotas_liberadas:
        if not session.get('autenticado'):
            return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    erro = None
    if request.method == 'POST':
        senha_digitada = request.form.get('senha')
        
        if check_password_hash(SENHA_SISTEMA_HASH, senha_digitada):
            session['autenticado'] = True
            return redirect(url_for('listar_entidades'))
        else:
            erro = "Senha incorreta. Acesso negado."
            
    return render_template('login.html', erro=erro)

@app.route('/logout')
def logout():
    session.pop('autenticado', None)
    return redirect(url_for('login'))

@app.route('/servicos/excluir_multiplos', methods=['POST'])
def excluir_multiplos_programas():
    dados = request.get_json()
    
    if not dados or 'ids' not in dados or not dados['ids']:
        return jsonify({"sucesso": False, "mensagem": "Nenhum programa selecionado"}), 400

    ids_para_excluir = dados['ids']
    
    try:
        db.session.query(Servico).filter(Servico.rowid.in_(ids_para_excluir)).delete(synchronize_session=False)
        db.session.commit()
        return jsonify({"sucesso": True})
        
    except Exception as e:
        db.session.rollback()
        print(f"Erro na exclusão em lote: {e}")
        return jsonify({"sucesso": False, "mensagem": str(e)}), 500

def calcular_proximo_id_alfabetico(registro_ong):
    # Busca todos os serviços daquela ONG que já possuem algum ID preenchido
    servicos_existentes = Servico.query.filter(
        Servico.registro_se == registro_ong,
        Servico.id_programa.isnot(None),
        Servico.id_programa != ''
    ).all()
    
    if not servicos_existentes:
        return 'A'
        
    # Extrai apenas as letras, ignorando possíveis espaços
    ids_existentes = [s.id_programa.strip().upper() for s in servicos_existentes]
    
    # Função para transformar letra em número (A=1, B=2... AA=27)
    def letra_para_numero(letras):
        num = 0
        for char in letras:
            num = num * 26 + (ord(char) - ord('A') + 1)
        return num
        
    # Função para transformar número em letra (1=A, 2=B... 27=AA)
    def numero_para_letra(num):
        letras = ""
        while num > 0:
            num, resto = divmod(num - 1, 26)
            letras = chr(65 + resto) + letras
        return letras

    # Encontra o maior "número" entre as letras cadastradas
    maior_num = 0
    for id_letra in ids_existentes:
        # Pega apenas as letras A-Z do ID, caso alguém tenha digitado "A-1" por engano
        # (letras acentuadas como "Ç" ou "É" gerariam números absurdos)
        apenas_letras = ''.join(c for c in id_letra if 'A' <= c <= 'Z')
        if apenas_letras:
            num = letra_para_numero(apenas_letras)
            if num > maior_num:
                maior_num = num
                
    # O próximo ID é o maior + 1
    proximo_num = maior_num + 1
    return numero_para_letra(proximo_num)

@app.route('/conselhos')
def listar_conselhos():
    # Busca todos os conselhos e ordena por ordem alfabética
    conselhos = ConselhoTutelar.query.order_by(ConselhoTutelar.nome).all()
    return render_template('conselhos.html', conselhos=conselhos)

def _resposta_territorio(rua, bairro, indice, cep=None, referencia=None):
    """Formato devolvido ao formulário. Só preenche distrito/subprefeitura/conselho
    quando o casamento é exato (ou desempatado pelo CEP); nos outros casos manda
    'aviso' e 'candidatos'."""
    resultado = {'rua': rua, 'bairro': bairro, 'distrito': '', 'subprefeitura': '',
                 'conselho': '', 'status': '', 'aviso': '', 'candidatos': []}
    r = indice.resolver(bairro, cep=cep, referencia=referencia)
    resultado['status'] = r.status
    resultado['aviso'] = r.aviso
    resultado['candidatos'] = [t.como_dict() for t in r.candidatos]
    if r.resolvido:
        resultado['distrito'] = r.territorio.distrito
        resultado['subprefeitura'] = r.territorio.subprefeitura
        resultado['conselho'] = r.territorio.conselho
    return resultado


@app.route('/api/cep/<cep>')
def api_buscar_cep(cep):
    if not limpar_cep(cep):
        return jsonify({'rua': '', 'bairro': '', 'distrito': '', 'subprefeitura': '',
                        'conselho': '', 'status': 'cep_invalido',
                        'aviso': 'CEP inválido.', 'candidatos': []})

    # Formulário de programa manda ?registro=: se o CEP é o da sede, o programa herda o território dela
    registro = request.args.get('registro', '').strip()
    if registro:
        ong = Entidade.query.filter_by(registro=registro).first()
        if ong and limpar_cep(ong.cep) == limpar_cep(cep):
            t = territorio_da_entidade(ong, carregar_indice_territorios(), carregar_referencia_ceps())
            resumo = ' / '.join(t[c] or '?' for c in ('distrito', 'subprefeitura', 'conselho'))
            return jsonify({'rua': '', 'bairro': '', 'distrito': '', 'subprefeitura': '', 'conselho': '',
                            'status': 'sede', 'candidatos': [],
                            'aviso': f'Mesmo CEP da sede ({registro}). Pode deixar endereço e território '
                                     f'em branco: o certificado usa o da entidade ({resumo}).'})

    rua, bairro = consultar_cep(cep)
    if not rua and not bairro:
        return jsonify({'rua': '', 'bairro': '', 'distrito': '', 'subprefeitura': '',
                        'conselho': '', 'status': 'cep_nao_encontrado',
                        'aviso': 'A API não encontrou este CEP (ou está fora do ar).',
                        'candidatos': []})

    return jsonify(_resposta_territorio(rua, bairro, carregar_indice_territorios(),
                                        cep=cep, referencia=carregar_referencia_ceps()))


@app.route('/api/territorio')
def api_territorio_por_bairro():
    """Resolve o território a partir do que foi digitado no formulário.
    /api/territorio?bairro=Vila%20Mariana  -> distrito, subprefeitura e conselho do bairro
    /api/territorio?bairro=...&cep=03000002 -> idem, desempatando homônimos pelo CEP
    /api/territorio?distrito=Sé            -> subprefeitura e conselho do distrito"""
    indice = carregar_indice_territorios()
    distrito = request.args.get('distrito', '').strip()
    if distrito:
        of = tabela_oficial().do_distrito(distrito)
        if of:
            dividido = len(of['conselhos']) > 1
            return jsonify({'distrito': of['distrito'], 'subprefeitura': of['subprefeitura'],
                            'conselho': '' if dividido else of['conselhos'][0],
                            'status': 'oficial', 'candidatos': [],
                            'conselhos_possiveis': of['conselhos'],
                            'aviso': (f'O distrito {of["distrito"]} é dividido entre os conselhos '
                                      f'{" e ".join(of["conselhos"])}. Escolha pelo endereço.') if dividido else ''})
        sub, cons = indice.completar_por_distrito(distrito)
        conhecido = normalizar_bairro(distrito) in indice.por_distrito
        if not conhecido:
            aviso = f'O distrito "{distrito}" não está na tabela de territórios.'
        elif not sub or not cons:
            aviso = f'O distrito "{distrito}" tem mais de uma subprefeitura ou conselho na tabela. Escolha manualmente.'
        else:
            aviso = ''
        return jsonify({'distrito': distrito, 'subprefeitura': sub, 'conselho': cons,
                        'status': 'exato' if conhecido and sub and cons else 'incompleto',
                        'aviso': aviso, 'candidatos': []})
    bairro = request.args.get('bairro', '').strip()
    cep = request.args.get('cep', '').strip()
    return jsonify(_resposta_territorio('', bairro, indice, cep=cep or None,
                                        referencia=carregar_referencia_ceps() if cep else None))

@app.route('/api/territorio/validar')
def api_validar_territorio():
    """Confere se o conselho combina com o distrito pela divisão oficial (aviso no formulário).
    /api/territorio/validar?distrito=Lajeado&conselho=Guaianases"""
    distrito = request.args.get('distrito', '').strip()
    conselho = request.args.get('conselho', '').strip()
    of = tabela_oficial().do_distrito(distrito) if distrito else None
    if not of or not conselho:
        return jsonify({'combina': None, 'aviso': '', 'conselhos': of['conselhos'] if of else []})
    if normalizar_bairro(conselho).upper() in ('SIGILOSO', 'DIVERSOS'):
        return jsonify({'combina': None, 'aviso': '', 'conselhos': of['conselhos']})
    combina = any(mesmo_nome(conselho, c) for c in of['conselhos'])
    aviso = '' if combina else (
        f'Pela divisão oficial da Prefeitura, o distrito {of["distrito"]} é atendido pelo conselho '
        f'{" ou ".join(of["conselhos"])}, não por {conselho}. Confira antes de salvar.')
    return jsonify({'combina': combina, 'aviso': aviso, 'conselhos': of['conselhos']})


# ---------------------------------------------------------------- revisão de território

ROTULO_MOTIVO = {'conflito': 'Conselho/distrito salvo diferente do oficial',
                 'divisa': 'Endereço na divisa entre territórios',
                 'homonimo': 'Rua com nome repetido na cidade',
                 'diverge': 'Endereço e CEP/bairro não batem',
                 'nao_encontrado': 'Rua não encontrada nos mapas oficiais'}


def _cadastro_da_revisao(rev):
    if rev.tabela == 'entidades':
        obj = Entidade.query.filter_by(registro=rev.chave).first()
        return obj, ('distrito', 'subprefeitura', 'conselho_tutelar')
    obj = Servico.query.get(int(rev.chave)) if str(rev.chave).isdigit() else None
    return obj, ('distrito_se', 'subprefeitura_se', 'conselho_se')


@app.route('/territorio/revisao')
def revisao_territorio():
    motivo = request.args.get('motivo', '').strip()
    ver = request.args.get('ver', 'pendentes')
    try:
        q = RevisaoTerritorio.query
        q = q.filter(RevisaoTerritorio.decisao.is_(None)) if ver == 'pendentes' else \
            q.filter(RevisaoTerritorio.decisao.isnot(None))
        if motivo:
            q = q.filter_by(motivo=motivo)
        itens = q.order_by(RevisaoTerritorio.conselho_salvo, RevisaoTerritorio.distrito_oficial,
                           RevisaoTerritorio.nome).all()
        contagem = dict(db.session.query(RevisaoTerritorio.motivo, db.func.count())
                        .filter(RevisaoTerritorio.decisao.is_(None))
                        .group_by(RevisaoTerritorio.motivo).all())
    except Exception:
        itens, contagem = [], {}
    for it in itens:
        try:
            it.opcoes = json.loads(it.candidatos) if it.candidatos else []
        except ValueError:
            it.opcoes = []
    return render_template('revisao_territorio.html', itens=itens, contagem=contagem,
                           motivo=motivo, ver=ver, rotulos=ROTULO_MOTIVO,
                           gerado_em=tabela_oficial().gerado_em)


@app.route('/territorio/revisao/<int:id_rev>', methods=['POST'])
def decidir_revisao_territorio(id_rev):
    """acao=oficial: grava distrito/subprefeitura/conselho oficiais no cadastro.
    acao=opcao&opcao=N: grava a opção N (divisa/homônimo). acao=mantido: não muda o cadastro."""
    rev = RevisaoTerritorio.query.get(id_rev)
    volta = redirect(url_for('revisao_territorio', motivo=request.form.get('motivo', ''),
                             ver=request.form.get('ver', 'pendentes')))
    if not rev:
        return volta
    acao = request.form.get('acao', '')
    novo = None
    if acao == 'oficial' and rev.distrito_oficial:
        novo = (rev.distrito_oficial, rev.subprefeitura_oficial, rev.conselho_oficial)
    elif acao == 'opcao':
        try:
            op = json.loads(rev.candidatos or '[]')[int(request.form.get('opcao', ''))]
            novo = (op['distrito'], op['subprefeitura'], op['conselho'])
        except (ValueError, IndexError, KeyError, TypeError):
            return volta
    elif acao == 'desfazer':
        # volta a pendente; se o oficial tinha sido gravado, restaura o que estava salvo antes
        if rev.decisao == 'oficial':
            obj, cols = _cadastro_da_revisao(rev)
            if obj:
                for col, val in zip(cols, (rev.distrito_salvo, rev.subprefeitura_salvo, rev.conselho_salvo)):
                    setattr(obj, col, val or None)
        rev.decisao = None
        rev.decidido_em = None
        db.session.commit()
        return volta
    elif acao != 'mantido':
        return volta
    if novo:
        obj, cols = _cadastro_da_revisao(rev)
        if not obj:
            return volta
        for col, val in zip(cols, novo):
            if val:
                setattr(obj, col, val)
    rev.decisao = 'mantido' if acao == 'mantido' else 'oficial'
    rev.decidido_em = datetime.now().strftime('%Y-%m-%d %H:%M')
    db.session.commit()
    return volta


@app.route('/diagnostico-logo')
def diagnostico_logo():
    """Página de diagnóstico: mostra por que a logo entra (ou não) nas planilhas."""
    import sys
    linhas = [f"Python em uso pelo Flask: {sys.executable}", f"basedir (pasta do app.py): {basedir}"]
    try:
        import PIL
        linhas.append(f"Pillow: OK (versão {PIL.__version__})")
    except ImportError as e:
        linhas.append(f"Pillow: NÃO INSTALADO neste Python ({e})")
        linhas.append(f'  -> rode: "{sys.executable}" -m pip install pillow  (e reinicie o Flask)')
    import openpyxl.drawing.image as _oi
    linhas.append(f"openpyxl enxergou o Pillow ao iniciar o Flask: {bool(_oi.PILImage)}"
                  + ("" if _oi.PILImage else "  <- FALSE: feche o terminal por completo e inicie o Flask de novo"))
    pasta = os.path.join(basedir, "static")
    linhas.append(f"Pasta static: {pasta} (existe: {os.path.isdir(pasta)})")
    if os.path.isdir(pasta):
        achou = False
        for f in sorted(os.listdir(pasta)):
            if "logo" in f.lower():
                achou = True
                linhas.append(f"  arquivo com 'logo' no nome: {f!r} ({os.path.getsize(os.path.join(pasta, f))} bytes)")
        if not achou:
            linhas.append("  NENHUM arquivo com 'logo' no nome dentro de static/")
    achado = _resolver_caminho_logo("logo_ro.jpg")
    linhas.append(f"Caminho resolvido para logo_ro.jpg: {achado}")
    if achado:
        try:
            img = Image(achado)
            linhas.append(f"openpyxl abriu a imagem: {img.width}x{img.height}px, formato {img.format}")
        except Exception as e:
            linhas.append(f"ERRO ao abrir a imagem: {e!r}")
    return "\n".join(linhas), 200, {"Content-Type": "text/plain; charset=utf-8"}

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0')
