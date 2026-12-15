import io
import os
import re
import time
import pandas as pd
import streamlit as st
from PIL import Image
from datetime import datetime
if 'biblioteca_aulas' not in st.session_state:
  st.session_state['biblioteca_aulas'] = []
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

# Tentar importar o SDK oficial da Google Gemini API
try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False
import unicodedata

def gerar_nome_arquivo(disciplina, serie, trimestre, tema, extensao='docx'):
    texto_bruto = f"{disciplina}_{serie}_{trimestre}_{tema[:35]}"
    sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFD', texto_bruto)
        if unicodedata.category(c) != 'Mn'
    )
    limpo = re.sub(r'[^a-zA-Z0-9]+', '_', sem_acentos).strip('_')
    return f"{limpo}.{extensao}"


# ==============================================================================
# 1. FUNÇÃO DE LEITURA E CARREGAMENTO DE CSVs (BNCC, CREP & PLANEJAMENTO)
# ==============================================================================

@st.cache_data
def carregar_dados_curriculo():
    """Busca e carrega arquivos CSV do currículo (habilidades e planejamentos)

    em diretórios locais do projeto ou /workspace/
    """
    diretorios = ['.', '/workspace/knowledge', '/workspace/artifacts', './knowledge', './artifacts']
    arquivos_encontrados = {}

    for d in diretorios:
        if not os.path.exists(d):
            continue
        for fname in os.listdir(d):
            if fname.endswith('.csv') and fname not in arquivos_encontrados:
                fpath = os.path.join(d, fname)
                try:
                    try:
                        df = pd.read_csv(fpath)
                        if len(df.columns) == 1 and ';' in str(df.columns[0]):
                            df = pd.read_csv(fpath, sep=';')
                    except Exception:
                        df = pd.read_csv(fpath, sep=';')
                    arquivos_encontrados[fname] = df
                except Exception:
                    pass
    return arquivos_encontrados


def obter_aulas_disponiveis(dfs, componente, ano_serie, trimestre):
    """Filtra exclusivamente o Planejamento Anual por Componente, Série e Trimestre e cruza com o CREP/BNCC."""
    opcoes = []
    serie_limpa = ano_serie.replace('(EF)', '').replace('(EM)', '').strip().lower()
    comp_limpo = componente.strip().lower()
    if 'filos' in comp_limpo:
        comp_crep = 'filosofia'
    elif 'projeto' in comp_limpo:
        comp_crep = 'sociologia'
    else:
        comp_crep = comp_limpo

    trim_limpo = trimestre.strip().lower()

    # Localiza os dataframes pelo nome do arquivo (com ou sem .csv)
    planilhas_plan = []
    for name, df in dfs.items():
        if 'planejamento' in name.lower():
            df_norm = df.copy()
            df_norm.columns = [
                ''.join(
                    c for c in unicodedata.normalize('NFD', str(col).strip().lower())
                    if unicodedata.category(c) != 'Mn'
                )
                for col in df_norm.columns
            ]
            df_norm = df_norm.loc[:, ~df_norm.columns.duplicated()]
            planilhas_plan.append(df_norm)
    df_plan = pd.concat(planilhas_plan, ignore_index=True) if planilhas_plan else pd.DataFrame()
    df_crep_ef = next((df for name, df in dfs.items() if 'crep' in name.lower() and 'finais' in name.lower()), pd.DataFrame())
    df_crep_em = next((df for name, df in dfs.items() if 'crep' in name.lower() and 'humanas' in name.lower()), pd.DataFrame())

    if not df_plan.empty:
        df_temp = df_plan.copy()
        df_temp.columns = [str(c).strip().lower() for c in df_temp.columns]

        if 'disciplina' in df_temp.columns:
            df_temp = df_temp[df_temp['disciplina'].astype(str).str.strip().str.lower() == comp_limpo]
        if 'ano_serie' in df_temp.columns:
            df_temp = df_temp[df_temp['ano_serie'].astype(str).str.strip().str.lower() == serie_limpa]
        if 'trimestre' in df_temp.columns:
            df_temp = df_temp[df_temp['trimestre'].astype(str).str.strip().str.lower() == trim_limpo]

        for _, row in df_temp.iterrows():
            aula_dia = str(row.get('aula_dia', '')).strip()
            conteudo = str(row.get('conteudo', row.get('conteúdo', ''))).strip()
            objetivo = str(row.get('objetivo', '')).strip()

            hab_vinculada = 'Alinhada ao Planejamento Seed-PR'
            palavras = [p.lower() for p in re.findall(r'\w+', f'{conteudo} {objetivo}') if len(p) > 4]

            if 'ano' in serie_limpa and not df_crep_ef.empty:
                f_crep = df_crep_ef[
                    (df_crep_ef['Ano'].astype(str).str.lower() == serie_limpa) &
                    (df_crep_ef['Trimestre'].astype(str).str.lower() == trim_limpo)
                ]
                achados = [
                    f"{r['Codigo_BNCC']} ({r['Objetos_Conhecimento_PR']})"
                    for _, r in f_crep.iterrows()
                    if any(p in str(r['Objetos_Conhecimento_PR']).lower() or p in str(r['Habilidade']).lower() for p in palavras)
                ]
                if achados:
                    hab_vinculada = ' | '.join(achados[:2])
            elif not df_crep_em.empty:
                f_crep = df_crep_em[
                    (df_crep_em['Componente'].astype(str).str.lower() == comp_crep) &
                    (df_crep_em['Ano_Serie'].astype(str).str.lower() == serie_limpa)
                ]
                achados = [
                    f"{r['Codigo_Habilidade']} ({r['Objeto_Conhecimento']})"
                    for _, r in f_crep.iterrows()
                    if any(p in str(r['Objeto_Conhecimento']).lower() for p in palavras)
                ]
                if achados:
                    hab_vinculada = ' | '.join(achados[:2])

            if conteudo and conteudo != 'nan':
                opcoes.append({
                    'label': f"{aula_dia} - {conteudo}" if aula_dia and aula_dia != 'nan' else conteudo,
                    'tema': conteudo,
                    'habilidade': hab_vinculada,
                    'objeto': objetivo
                })

        if not opcoes:
            if 'projeto' in comp_limpo:
                hab_padrao = 'BNCC-CG06 (Autoconhecimento, Autogestão e Projeto de Vida)'
            elif 'filos' in comp_limpo:
                hab_padrao = 'EM13CHS101 (Leitura, Interpretação e Argumentação Filosófica)'
            else:
                hab_padrao = 'EM13CHS401' if 'série' in serie_limpa else 'EF08HI01'
    
            opcoes.append({
                'label': f"⚠️ Sem planejamento cadastrado para {componente} ({ano_serie} - {trimestre})",
                'tema': '',
                'habilidade': hab_padrao,
                'objeto': '',
            })


    return opcoes
import requests

import urllib.parse

def buscar_imagem_wikimedia(lista_termos):
    headers = {'User-Agent': 'GeradorPedagogicoSeedPR/1.0 (educacao@pr.gov.br)'}
    dominio = 'pt.wikipedia.org'
    for t in lista_termos:
        if not t:
            continue
        t_limpo = re.sub(r'\(.*?\)', '', str(t)).split(':')[0].split('.')[0].strip()
        if len(t_limpo) < 3:
            continue
        try:
            q = urllib.parse.quote(t_limpo)
            search_url = f'https://{dominio}/w/api.php?action=opensearch&search={q}&limit=3&format=json'
            res_search = requests.get(search_url, headers=headers, timeout=8).json()
            titulos = res_search[1] if len(res_search) > 1 else []
            for titulo in titulos:
                t_q = urllib.parse.quote(titulo)
                sum_url = f'https://{dominio}/api/rest_v1/page/summary/{t_q}'
                res_sum = requests.get(sum_url, headers=headers, timeout=8).json()
                img_url = res_sum.get('thumbnail', {}).get('source') or res_sum.get('originalimage', {}).get('source')
                if img_url and not img_url.lower().endswith('.svg'):
                    try:
                        img_bytes = requests.get(img_url, headers=headers, timeout=8).content
                        if len(img_bytes) > 1000:
                            return img_bytes, img_url
                    except Exception:
                        pass
                    return None, img_url
        except Exception:
            continue
    return None, None

def salvar_aula_sheets(registro):
    url_sheets = st.secrets.get('BIBLIOTECA_URL', '').strip()
    if not url_sheets:
        return False, 'BIBLIOTECA_URL não encontrada nos Secrets.'
    try:
        r = requests.post(url_sheets, json=registro, timeout=12, allow_redirects=True)
        return (r.status_code == 200), f'Status {r.status_code}'
    except Exception as e:
        return False, str(e)

def carregar_aulas_sheets():
    url_sheets = st.secrets.get('BIBLIOTECA_URL', '').strip()
    if not url_sheets:
        return []
    try:
        r = requests.get(url_sheets, timeout=12, allow_redirects=True)
        if r.status_code == 200:
            dados = r.json()
            if isinstance(dados, list):
                return dados
    except Exception:
        pass
    return []
def enviar_relatorio_google_docs(payload):
    """Envia o relatório estruturado para o Web App do Google Apps Script e retorna a URL do Docs."""
    url_docs = st.secrets.get('DOCS_WEBAPP_URL', '').strip()
    if not url_docs:
        return False, 'Adicione DOCS_WEBAPP_URL nos Secrets do Streamlit para criar direto no Google Docs.'
    try:
        r = requests.post(url_docs, json=payload, timeout=25, allow_redirects=True)
        if r.status_code == 200:
            resp = r.json()
            if resp.get('status') == 'ok' and resp.get('url'):
                return True, resp['url']
            return False, resp.get('mensagem', 'Erro desconhecido no Apps Script.')
        return False, f'Erro HTTP {r.status_code}'
    except Exception as e:
        return False, str(e)


def preparar_doc_padrao_gdocs():
    """Inicializa um Document com fonte Arial e margens compatíveis com Google Docs."""
    doc = Document()
    estilo_normal = doc.styles['Normal']
    estilo_normal.font.name = 'Arial'
    estilo_normal.font.size = Pt(10.5)
    for section in doc.sections:
        section.top_margin = Inches(0.79)
        section.bottom_margin = Inches(0.79)
        section.left_margin = Inches(0.79)
        section.right_margin = Inches(0.79)
    return doc


def ajustar_larguras_tabela(tabela, larguras_polegadas):
    """Fixa larguras explícitas das colunas para evitar distorção ao importar no Google Docs."""
    tabela.autofit = False
    for row in tabela.rows:
        for idx, largura in enumerate(larguras_polegadas):
            if idx < len(row.cells):
                row.cells[idx].width = Inches(largura)

# ==============================================================================
# 2. FUNÇÕES DE ESTILIZAÇÃO E GERADOR DE DOCX PROFISSIONAL COM MÍDIAS & PAEE
# ==============================================================================

def set_cell_background(cell, fill_hex):
    """Aplica cor de fundo a uma célula de tabela docx."""
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=140, bottom=140, left=200, right=200):
    """Define margens internas (padding) para célula da tabela."""
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def add_callout_box(doc, title, text_content, border_color='1B365D', bg_color='F0F4F8'):
    """Cria uma caixa de destaque (callout) elegante no Word."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_background(cell, bg_color)
    set_cell_margins(cell, top=180, bottom=180, left=240, right=240)

    tcPr = cell._element.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="36" w:space="0" w:color="{border_color}"/>'
        f'<w:top w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)

    r_title = p.add_run(f'📌 {title}\n')
    r_title.bold = True
    r_title.font.name = 'Calibri'
    r_title.font.size = Pt(11)
    r_title.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    r_text = p.add_run(text_content)
    r_text.font.name = 'Calibri'
    r_text.font.size = Pt(10.5)
    r_text.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def criar_docx_profissional(
    titulo,
    disciplina,
    ano_serie,
    trimestre,
    habilidade,
    objeto,
    conteudo_detalhado,
    texto_quadro,
    registro_rco,
    paee_info='',
    midias_info='',
    img_bytes=None,
):

    """Gera um arquivo .docx profissional e padronizado contendo o Plano de Aula,

    Roteiro Dialogado, Texto de Quadro, Registro RCO, Adaptações PAEE e Mídias.
    """
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.98)
        section.bottom_margin = Inches(0.98)
        section.left_margin = Inches(0.98)
        section.right_margin = Inches(0.98)

    p_header = doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_header.add_run('SISTEMA DE ENSINO DE CIÊNCIAS HUMANAS E SOCIAIS APLICADAS (SEED-PR)\n')
    r_sub.font.size = Pt(9)
    r_sub.font.bold = True
    r_sub.font.color.rgb = RGBColor(0x7F, 0x8C, 0x8D)

    r_main = p_header.add_run(f'PLANO DE AULA & ROTEIRO DIALOGADO\n{titulo.upper()}')
    r_main.font.size = Pt(14)
    r_main.font.bold = True
    r_main.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    p_header.paragraph_format.space_after = Pt(12)

    meta_tbl = doc.add_table(rows=3, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.autofit = False

    meta_data = [
        [f'Componente Curricular: {disciplina}', f'Ano / Série: {ano_serie}'],
        [f'Trimestre: {trimestre}', f'Código Habilidade: {habilidade}'],
        [f'Objeto de Conhecimento: {objeto[:50]}...', 'Status RCO: Concluído / Alinhado BNCC'],
    ]

    for row_idx, row in enumerate(meta_tbl.rows):
        for col_idx, cell in enumerate(row.cells):
          cell.width = Inches(3.2)
          set_cell_background(cell, 'F2F4F8' if row_idx % 2 == 0 else 'FFFFFF')
          set_cell_margins(cell, top=100, bottom=100, left=150, right=150)
          cell.text = str(meta_data[row_idx][col_idx])            

    # 1. Roteiro Pedagógico
    if img_bytes:
        try:
            img_pil = Image.open(io.BytesIO(img_bytes)).convert('RGB')
            buf_png = io.BytesIO()
            img_pil.save(buf_png, format='PNG')
            buf_png.seek(0)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(buf_png, width=Inches(4.5))
        except Exception:
            pass


    h1 = doc.add_heading('1. Roteiro Pedagógico & Fala Dialogada', level=1)
    if h1.runs:
        h1.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    for linha in conteudo_detalhado.split('\n'):
        if not linha.strip():
            continue
        p_conteudo = doc.add_paragraph()
        p_conteudo = doc.add_paragraph()
        p_conteudo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        p_conteudo.paragraph_format.space_after = Pt(4)
        partes = linha.split('**')
        for i, parte in enumerate(partes):
            r = p_conteudo.add_run(parte)
            r.font.name = 'Calibri'
            r.font.size = Pt(10.5)
            if i % 2 == 1:
                r.bold = True

    # 2. Esquema para o Quadro
    h2 = doc.add_heading('2. Esquema para Registro no Quadro (Lousa)', level=1)
    if h2.runs:
        h2.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    add_callout_box(
        doc,
        'TEXTO PARA O QUADRO DA AULA',
        texto_quadro,
        border_color='1B365D',
        bg_color='F0F4F8',
    )

    # 3. Adaptações PAEE / Inclusão (se houver)
    if paee_info and paee_info.strip():
        h_paee = doc.add_heading('3. Adaptações de Inclusão & Acessibilidade (PAEE/PEI)', level=1)
        if h_paee.runs:
            h_paee.runs[0].font.color.rgb = RGBColor(0xD3, 0x54, 0x00)
        add_callout_box(
            doc,
            'ENCAMINHAMENTOS DE ACESSIBILIDADE E PEI/PDI',
            paee_info,
            border_color='D35400',
            bg_color='FDF2E9',
        )

    # 4. Repertório Cultural & Mídias
    if midias_info and midias_info.strip():
        h_midia = doc.add_heading('4. Repertório Cultural & Multimídia (Filmes, Podcasts, YouTube e Imagens)', level=1)
        if h_midia.runs:
            h_midia.runs[0].font.color.rgb = RGBColor(0x29, 0x80, 0xB9)
        add_callout_box(
            doc,
            'RECURSOS MULTIMÍDIA E CLASSIFICAÇÃO INDICATIVA',
            midias_info,
            border_color='2980B9',
            bg_color='EBF5FB',
        )

    # 5. Registro RCO
    h3 = doc.add_heading('5. Síntese para Registro no RCO (Diário de Classe)', level=1)
    if h3.runs:
        h3.runs[0].font.color.rgb = RGBColor(0x27, 0xAE, 0x60)
    add_callout_box(
        doc,
        'REGISTRO DE CLASSE ONLINE (RCO)',
        registro_rco,
        border_color='27AE60',
        bg_color='EAFAF1',
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# ==============================================================================
# 3. FUNÇÕES DE CHAMADA E TESTE DA GEMINI API (COM FALLBACK COMPLETO)
# ==============================================================================

def testar_conexao_api(api_key):
    """Testa a conexão com a API utilizando os modelos ativos e endpoint v1beta."""
    if not HAS_GENAI:
        return False, "⚠️ A biblioteca `google-genai` não está instalada no ambiente."

    modelos_teste = [
        'gemini-3.8-flash',
        'gemini-3.5-flash-lite',
        'gemini-3.6-flash',
        'gemini-3.1-flash-lite',
        'gemini-2.5-flash',
        'gemini-2.0-flash',
        'gemini-1.5-flash'
    ]

    try:
        client = genai.Client(api_key=api_key, http_options={'api_version': 'v1beta'})
        for modelo in modelos_teste:
            try:
                response = client.models.generate_content(
                    model=modelo,
                    contents="Responda apenas 'OK'.",
                    config=types.GenerateContentConfig(temperature=0.1)
                )
                if response.text:
                    return True, f"✅ Conexão bem-sucedida! (Modelo ativo: {modelo})"
            except Exception:
                continue
        return False, "❌ Nenhum dos modelos respondeu. Verifique sua chave no Google AI Studio."
    except Exception as e:
        return False, f"❌ Erro ao testar conexão: {str(e)[:120]}"


def gerar_conteudo_gemini(prompt, api_key):
    """Realiza a chamada à Gemini API utilizando os modelos solicitados com suporte a fallback."""
    if not api_key:
        return None, "⚠️ Chave de API não inserida. Digite a sua API Key na barra lateral."

    if not HAS_GENAI:
        return None, "⚠️ A biblioteca `google-genai` não está instalada no ambiente."

    modelos = [
        'gemini-3.8-flash',
        'gemini-3.5-flash-lite',
        'gemini-3.6-flash',
        'gemini-3.1-flash-lite',
        'gemini-2.5-flash',
        'gemini-2.0-flash',
        'gemini-1.5-flash'
    ]

    client = genai.Client(api_key=api_key, http_options={'api_version': 'v1beta'})
    ultimo_erro = ""

    for modelo in modelos:
        # 1ª Tentativa: Com busca ativa
        try:
            response = client.models.generate_content(
                model=modelo,
                contents=prompt,
                config=types.GenerateContentConfig(
                    tools=[{'google_search': {}}],
                    temperature=0.7
                )
            )
            return response.text, None
        except Exception as e1:
            ultimo_erro = str(e1)

        # 2ª Tentativa: Sem busca (fallback para economizar cota)
        try:
            response = client.models.generate_content(
                model=modelo,
                contents=prompt,
                config=types.GenerateContentConfig(temperature=0.7)
            )
            return response.text, None
        except Exception as e2:
            ultimo_erro = str(e2)

    return None, f"Erro na chamada à API: {ultimo_erro}"


# ==============================================================================
# 4. CONFIGURAÇÃO DA PÁGINA E BARRA LATERAL (SIDEBAR)
# ==============================================================================

st.set_page_config(
    page_title='Gerador Pedagógico CHSA - BNCC / CREP-PR',
    page_icon='📚',
    layout='wide',
)
# ==============================================================================
# BLOQUEIO DE ACESSO POR SENHA
# ==============================================================================
senha_correta = st.secrets.get("SENHA_APP", "")
if senha_correta and not st.session_state.get("autenticado", False):
    st.title("🔐 Acesso Restrito - Gerador Pedagógico")
    with st.form("form_login"):
        senha_digitada = st.text_input("Senha de acesso:", type="password")
        entrou = st.form_submit_button("Entrar", type="primary")
        if entrou:
            if senha_digitada == senha_correta:
                st.session_state["autenticado"] = True
                st.rerun()
            else:
                st.error("❌ Senha incorreta.")
    st.stop()

st.title('📚 Plataforma de Gestão Pedagógica - CHSA & RCO')
st.markdown('**Ciências Humanas e Sociais Aplicadas** | Integração BNCC, CREP-PR, IA Gemini & DOCX')

# Carregar CSVs automaticamente no início da sessão
dados_csv = carregar_dados_curriculo()

st.sidebar.header('⚙️ Configurações & API')
api_key = st.sidebar.text_input(
    'Chave API Gemini (Google AI)',
    type='password',
    value=st.secrets.get('GEMINI_API_KEY', ''),
    help='Puxada automaticamente dos Secrets do Streamlit',
)


if st.sidebar.button('🔍 Testar Conexão da API Key', use_container_width=True, key='btn_testar_api'):
    if not api_key:
        st.sidebar.error('⚠️ Cole sua API Key no campo acima antes de testar!')
    else:
        with st.sidebar.spinner('Verificando chave no Google AI Studio...'):
            sucesso, mensagem = testar_conexao_api(api_key)
            if sucesso:
                st.sidebar.success(mensagem)
            else:
                st.sidebar.error(mensagem)

st.sidebar.markdown('---')
st.sidebar.header('📌 Parâmetros da Aula')
componente_sel = st.sidebar.selectbox('Componente Curricular', ['História', 'Projeto de Vida', 'Filosofia', 'Sociologia', 'Análise de Textos Filosóficos'], key='sb_componente')
ano_serie_sel = st.sidebar.selectbox('Ano / Série', ['7º Ano (EF)', '8º Ano (EF)', '9º Ano (EF)', '1ª Série (EM)', '2ª Série (EM)', '3ª Série (EM)'], key='sb_ano_serie')
trimestre_sel = st.sidebar.selectbox('Trimestre', ['1º Trimestre', '2º Trimestre', '3º Trimestre'], key='sb_trimestre')

# Faixa Etária e Classificação Indicativa Automática
is_em = 'Série' in ano_serie_sel or 'EM' in ano_serie_sel
classificacao_etaria = "14 a 16 anos (Ensino Médio)" if is_em else "12 a 14 anos (Ensino Fundamental Anos Finais)"

# Status de carregamento de planilhas
st.sidebar.markdown('---')
st.sidebar.subheader('📊 Planilhas Conectadas')
if dados_csv:
    for name in dados_csv.keys():
        st.sidebar.caption(f"✅ `{name}` ({len(dados_csv[name])} registros)")
else:
    st.sidebar.caption("ℹ️ Nenhuma planilha encontrada. Usando dados padrão.")
# Upload Seguro de PEI/PDI (Anonimizado - LGPD)
st.sidebar.markdown('---')
st.sidebar.header('♿ Inclusão PEI/PDI (LGPD)')
arquivo_pei = st.sidebar.file_uploader(
    'Subir Planilha PEI (.xlsx - Turma + Nº Chamada)',
    type=['xlsx'],
    help='Dados processados apenas na memória temporária da sessão.',
    key='sb_pei_uploader',
)
df_pei = pd.read_excel(arquivo_pei) if arquivo_pei else pd.DataFrame()


# ==============================================================================
# 5. ABAS DA APLICAÇÃO
# ==============================================================================

aba1, aba2, aba3, aba4, aba5, aba6 = st.tabs([
    '📖 Aba 1: Plano & Aula Dialogada',
    '📝 Aba 2: Avaliações & PAEE',
    '🏛️ Aba 3: Jogo POLIS',
    '🗓️ Aba 4: Projetos & Datas',
    '📚 Aba 5: Biblioteca de Aulas',
    '📋 Aba 6: Relatórios & Pareceres',
])

# ------------------------------------------------------------------------------
# ABA 1: PLANO DE AULA & AULA DIALOGADA (COM CSV, PAEE E MÍDIAS)
# ------------------------------------------------------------------------------
with aba1:
    st.subheader('📖 Gerador de Plano de Aula, Roteiro Dialogado, Mídias e RCO')
    col1, col2 = st.columns([1, 1.2])

    with col1:
        st.markdown('### 📝 1. Seleção da Aula do Dia & Planilhas')

        # Menu Suspenso Conectado aos CSVs
        aulas_disponiveis = obter_aulas_disponiveis(dados_csv, componente_sel, ano_serie_sel, trimestre_sel)
        labels_aulas = [a['label'] for a in aulas_disponiveis] + ['[Personalizado] Inserir Tema Manualmente']

        aula_selecionada = st.selectbox(
            '📌 Selecione a Aula / Objeto de Conhecimento do Dia (via Planilhas):',
            options=labels_aulas,
            key='sb_aula_dia'
        )

        # Preenchimento automático dos campos
        if aula_selecionada != '[Personalizado] Inserir Tema Manualmente':
            dados_item = next(item for item in aulas_disponiveis if item['label'] == aula_selecionada)
            val_tema = dados_item['tema']
            val_hab = dados_item['habilidade']
            val_obj = dados_item['objeto']
        else:
            val_tema = 'A Revolução Industrial e a Reorganização do Trabalho'
            val_hab = 'EM13CHS401 / EF08HI03'
            val_obj = 'Mudanças no processo produtivo, pioneirismo inglês e emergência da classe operária.'

        tema_aula = st.text_input('Tema / Título da Aula', value=val_tema, key=f'input_tema_{val_tema}')
        hab_codigo = st.text_input('Código da Habilidade (BNCC / CREP)', value=val_hab, key=f'input_hab_{val_tema}')
        obj_conhecimento = st.text_area('Objeto de Conhecimento / Objetivo', value=val_obj, key=f'input_obj_{val_tema}')
        duracao_min = st.slider('Duração da Aula (minutos)', 45, 100, 50, key='slider_duracao')

        st.markdown('---')
        st.markdown('### 🧩 2. Inclusão & Acessibilidade na Turma (PAEE / PEI / PDI)')
        necessidades_paee_aba1 = st.multiselect(
            'Estudantes com Necessidades Específicas na Turma:',
            [
                'TEA (Espectro Autista - Comunicação Objetiva e Visual)',
                'TDAH (Tempo Fracionado / Pausas Ativas)',
                'Deficiência Intelectual (Linguagem Concreta)',
                'Baixa Visão / Deficiência Auditiva (Acessibilidade)',
                'Altas Habilidades / Superdotação (Atividades Suplementares)',
            ],
            default=['TEA (Espectro Autista - Comunicação Objetiva e Visual)'],
            key='ms_paee_aba1'
        )
        estrategias_pei_aba1 = st.text_area(
            'Estratégias Específicas do PEI/PDI para esta Aula:',
            value='Uso de organizadores visuais no quadro, antecipação da rotina e tempo estendido para cópia.',
            key='ta_pei_aba1'
        )

        st.markdown('---')
        st.markdown('### 🎬 3. Repertório Cultural & Mídias')
        incluir_midias = st.checkbox('Gerar recomendações automáticas de Filmes, Podcasts (ex: História em Meia Hora) e YouTube (ex: Parabólica)', value=True, key='cb_incluir_midias')
        incluir_imagem = st.checkbox(
          '🖼️ Incluir Imagem Histórica / Mapa Automático (Wikimedia)',
          value=True,
          key='chk_img_aba1',
    )
        termo_imagem = ''
        if incluir_imagem:
          sugestao_curta = re.sub(r'\(.*?\)', '', val_tema.split(':')[-1]).strip()
          termo_imagem = st.text_input(
              'Termo para busca na Wikimedia (edite se quiser algo específico, ex: Leonardo da Vinci):',
              value=sugestao_curta,
              key=f'input_img_{val_tema}',
      )


        btn_gerar_aba1 = st.button(
            '🚀 Gerar Aula Dialogada, Mídias & RCO (Gemini API)',
            type='primary',
            use_container_width=True,
            key='btn_gerar_aba1',
        )

    with col2:
        st.markdown('### 🗣️ 4. Roteiro Dialogado, Quadro, Mídias & RCO')

        if btn_gerar_aba1:
            prompt_aba1 = f"""
Atue como um professor especialista e excelente contador de histórias da rede pública do Paraná (Seed-PR).
NÃO RESUMA A AULA. Escreva o ROTEIRO INTEGRAL E DETALHADO de uma aula de {duracao_min} minutos, frase por frase, exatamente como o professor deve falar em sala de aula, com linguagem leve, envolvente, acessível e cheia de curiosidades reais.

DADOS DA AULA:
- Componente: {componente_sel} ({ano_serie_sel})
- Trimestre: {trimestre_sel}
- Tema: {tema_aula}
- Habilidade: {hab_codigo}
- Objeto de Conhecimento: {obj_conhecimento}
- Classificação Indicativa Recomendada: {classificacao_etaria}
- Foco Metodológico Específico: {
    'Trabalhe leitura guiada de trechos filosóficos curtos, identificação de conceitos-chave, tese e argumentos do autor, conectando com dilemas atuais dos jovens.' if 'filos' in componente_sel.lower()
    else 'Trabalhe autoconhecimento, competências socioemocionais (empatia, resiliência, foco), escolhas profissionais/acadêmicas e dinâmicas práticas de reflexão.' if 'projeto' in componente_sel.lower()
    else 'Aprofundamento histórico-social crítico alinhado à BNCC e CREP-PR.'
}


INCLUSÃO PAEE / PEI DA TURMA:
- Estudantes com: {', '.join(necessidades_paee_aba1)}
- Orientação PEI/PDI: {estrategias_pei_aba1}

REGRAS OBRIGATÓRIAS:
1. Escreva o roteiro dividido por blocos de tempo (Abertura e Curiosidade; Explicação Dialogada Parte 1; Explicação Dialogada Parte 2; Debate/Investigação; Fechamento).
2. Inclua NO MÍNIMO 12 falas longas e naturais do Professor (explicando conceitos com analogias do cotidiano dos jovens e dados reais).
3. Após CADA pergunta do professor, escreva: 'Espaço para a resposta dos alunos: (Espera-se que...)'.
4. Integre orientações práticas de acessibilidade do PEI durante as falas do professor.
5. Recomende 1 Filme/Série (rigorosamente adequado à faixa etária {classificacao_etaria}), 1 Episódio de Podcast real (ex: História em Meia Hora, Filosofia Pop, GeoPizza) e 1 Canal do YouTube (ex: Parabólica, Nostalgia).

            Forneça a resposta dividida EXATAMENTE nestas 4 seções (não escreva o título da seção dentro dela):

            ---SECAO1---
            (Roteiro integral de aula dialogada frase a frase, falas longas do professor, curiosidades reais e espaços de resposta dos alunos)

            ---SECAO2---
            (Esquema completo e organizado em tópicos para o professor copiar no quadro/lousa)

            ---SECAO3---
            (Sugestões de filmes, séries, livros respeitando a classificação indicativa da série, além de episódios de podcasts e vídeos do YouTube relacionados ao tema)

            ---SECAO4---
            (Síntese objetiva e limpa, sem asteriscos, pronta para colar no RCO)
            """

            with st.spinner('Conectando à Gemini API para criar a aula integral...'):
                resposta_txt, erro = gerar_conteudo_gemini(prompt_aba1, api_key)

                if erro:
                    st.warning(erro)
                    st.info('💡 Exibindo estrutura de demonstração pré-carregada:')
                    sec1 = (
                        "**Momento Inicial (10 min)**: O professor exibe a imagem de uma manufatura e de uma fábrica a vapor.\n\n"
                        "**Diálogo Mediado**:\n"
                        "• **[Professor]**: 'Pessoal, ao olhar para a fábrica do século XIX, qual a principal diferença no ritmo de trabalho comparado ao campo?'\n"
                        "• **[Alunos (Resposta Esperada)]**: 'No campo dependia do sol e das estações. Na fábrica, quem dita o ritmo é a máquina e o relógio.'\n"
                        "• **[Professor]**: 'Exatamente! Isso é a disciplina do tempo no capitalismo industrial. E como ficavam as condições dos operários?'\n"
                        "• **[Alunos (Resposta Esperada)]**: 'Trabalhavam muitas horas, em locais insalubres e recebendo baixos salários.'"
                    )
                    sec2 = (
                        "REVOLUÇÃO INDUSTRIAL E O MUNDO DO TRABALHO\n"
                        "1. Pioneirismo Inglês: Carvão, ferro, capital acumulado e cercamentos.\n"
                        "2. Mudança no Processo: Manufatura ➔ Maquinofatura.\n"
                        "3. Nova Estrutura Social: Burguesia Industrial vs. Proletariado Operário.\n"
                        "4. Resistência Operária: Ludismo e Cartismo."
                    )
                    sec3 = (
                        "🎬 Filme Sugerido: 'Tempos Modernos' (Classificação Livre) - Analisar a cena da esteira de produção.\n"
                        "🎧 Podcast: 'História em Meia Hora' - Episódio: A Revolução Industrial.\n"
                        "📺 YouTube: Canal Parabólica - 'Como surgiu o capitalismo industrial'."
                    )
                    sec4 = (
                        "Desenvolvimento do conteúdo sobre a Revolução Industrial, abordando o pioneirismo inglês, "
                        "a transição para a maquinofatura e a disciplina fabril. Atividade adaptada para estudantes PAEE com apoio visual."
                    )
                    st.session_state['aba1_sec1'] = sec1
                    st.session_state['aba1_sec2'] = sec2
                    st.session_state['aba1_sec3'] = sec3
                    st.session_state['aba1_sec4'] = sec4
                else:
                    partes = resposta_txt.split('---SECAO')
                    sec1 = partes[1].replace('1---', '').strip() if len(partes) > 1 else resposta_txt
                    sec2 = partes[2].replace('2---', '').strip() if len(partes) > 2 else ''
                    sec3 = partes[3].replace('3---', '').strip() if len(partes) > 3 else ''
                    sec4 = partes[4].replace('4---', '').strip() if len(partes) > 4 else ''

                    st.session_state['aba1_sec1'] = sec1
                    st.session_state['aba1_sec2'] = sec2
                    st.session_state['aba1_sec3'] = sec3
                    st.session_state['aba1_sec4'] = sec4

                    termos_parenteses = re.findall(r'\(([^)]+)\)', hab_codigo)
                    termo_hab = termos_parenteses[0].split('.')[0].strip() if termos_parenteses else ''
                    tema_curto = re.sub(r'\(.*?\)', '', tema_aula.split(':')[-1]).strip()

                    if incluir_imagem:
                        lista_busca = [termo_imagem, termo_hab, tema_curto]
                        img_b, img_u = buscar_imagem_wikimedia(lista_busca)
                        st.session_state['aba1_img_bytes'] = img_b
                        st.session_state['aba1_img_url'] = img_u
                    else:
                        st.session_state['aba1_img_bytes'] = None
                        st.session_state['aba1_img_url'] = None

                    registro_novo = {
                        'Data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                        'Componente': componente_sel,
                        'Serie': ano_serie_sel,
                        'Trimestre': trimestre_sel,
                        'Tema': tema_aula,
                        'Habilidade': hab_codigo,
                        'Roteiro': sec1,
                        'Quadro': sec2,
                        'RCO': sec4,
                        'Img_URL': st.session_state.get('aba1_img_url', '') or '',
                    }
                    st.session_state['biblioteca_aulas'].append(registro_novo)
                    salvar_aula_sheets(registro_novo)

        if 'aba1_sec1' in st.session_state:
            st.markdown('#### 🖼️ Recurso Visual da Aula')
            img_mostrar = st.session_state.get('aba1_img_bytes') or st.session_state.get('aba1_img_url')
            if img_mostrar:
                st.image(
                    img_mostrar,
                    caption=f"Fonte: {st.session_state.get('aba1_img_url', 'Wikipedia')}",
                    use_container_width=True,
                )
            else:
                st.info('💡 Nenhuma imagem encontrada para o termo longo. Digite 1 ou 2 palavras-chave abaixo (ex: Iluminismo, Revolucao Francesa) e clique em Buscar:')
                col_img1, col_img2 = st.columns([3, 1])
                with col_img1:
                    novo_termo_img = st.text_input('Palavra-chave visual:', placeholder='Ex: Leonardo da Vinci', label_visibility='collapsed', key='busca_rapida_img')
                with col_img2:
                    if st.button('🔍 Buscar Foto', key='btn_busca_rapida_img'):
                        b_new, u_new = buscar_imagem_wikimedia([novo_termo_img])
                        st.session_state['aba1_img_bytes'] = b_new
                        st.session_state['aba1_img_url'] = u_new
                        st.rerun()


            st.markdown('#### 💬 Fala do Professor & Resposta Esperada')

            st.markdown(st.session_state['aba1_sec1'])

            st.markdown('#### 📌 Texto para o Quadro')
            st.code(st.session_state['aba1_sec2'], language='markdown')

            st.markdown('#### 🎬 Repertório Cultural & Mídias')
            st.info(st.session_state.get('aba1_sec3', 'Mídias indisponíveis.'))

            st.markdown('#### 📝 Registro RCO (Pronto para copiar)')
            st.success(st.session_state.get('aba1_sec4', st.session_state.get('aba1_sec3', '')))

            docx_bytes = criar_docx_profissional(
                titulo=tema_aula,
                disciplina=componente_sel,
                ano_serie=ano_serie_sel,
                trimestre=trimestre_sel,
                habilidade=hab_codigo,
                objeto=obj_conhecimento,
                conteudo_detalhado=st.session_state['aba1_sec1'],
                texto_quadro=st.session_state['aba1_sec2'],
                registro_rco=st.session_state.get('aba1_sec4', st.session_state.get('aba1_sec3', '')),
                paee_info=f"Estudantes PAEE: {', '.join(necessidades_paee_aba1)}\nEstratégias PEI: {estrategias_pei_aba1}",
                midias_info=st.session_state.get('aba1_sec3', ''),
                img_bytes=st.session_state.get('aba1_img_bytes'),
            )


            st.download_button(
                label='📥 Baixar Plano Completo em .DOCX Profissional',
                data=docx_bytes,
                file_name=gerar_nome_arquivo(componente_sel, ano_serie_sel, trimestre_sel, tema_aula, 'docx'),
                mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                use_container_width=True,
                key='btn_download_docx_aba1',
            )
        else:
            st.info('👈 Preencha as definições na Coluna 1 e clique em "Gerar Aula Dialogada" para visualizar o roteiro.')

# ------------------------------------------------------------------------------
# ABA 2: AVALIAÇÕES & ADAPTAÇÕES PAEE
# ------------------------------------------------------------------------------
with aba2:
    st.subheader('📝 Gerador de Avaliações Alinhadas & Adaptações PAEE')
    st.markdown('Crie instrumentos avaliativos padronizados e adaptados para o Atendimento Educacional Especializado (PAEE).')

    aulas_salvas = carregar_aulas_sheets() or st.session_state.get('biblioteca_aulas', [])
    opcoes_ministradas = [
        f"{a.get('Data', '')} | {a.get('Componente', '')} ({a.get('Serie', '')}) - {a.get('Tema', '')}"
        for a in aulas_salvas if a.get('Tema')
    ]
    aulas_escolhidas_av = st.multiselect(
        '📚 Selecione 1 ou mais Aulas Já Ministradas (da Biblioteca) para cobrar nesta Avaliação:',
        options=opcoes_ministradas,
        key='ms_aulas_ministradas_av',
    )
  
    col_av1, col_av2 = st.columns(2)
    with col_av1:
        st.markdown('### 📄 Configuração da Avaliação Regular')
        tipo_av = st.selectbox(
            'Tipo de Avaliação',
            ['Formativa / Atividade Integrada', 'Sumativa / Prova Trimestral', 'Diagnóstica'],
            key='sb_tipo_av',
        )
        num_objetivas = st.slider('Número de Questões Objetivas (Múltipla Escolha)', 1, 5, 3, key='slider_num_obj')
        num_discursivas = st.slider('Número de Questões Discursivas', 1, 4, 2, key='slider_num_disc')
        nivel_dificuldade = st.select_slider(
            'Nível de Complexidade Cognitiva',
            options=['Fácil (Compreensão)', 'Médio (Análise)', 'Avançado (Síntese/Avaliação)'],
            key='ss_dificuldade',
        )

    with col_av2:
        st.markdown('### 🧩 Adaptações Pedagógicas (PAEE / Neurodivergência)')
        necessidades_paee = st.multiselect(
            'Selecione as Necessidades Específicas do Estudante:',
            [
                'TDAH (Desatenção / Hiperatividade)',
                'TEA (Espectro Autista - Comunicação Objetiva)',
                'Deficiência Intelectual (Linguagem Simplificada / Concreta)',
                'Baixa Visão (Fonte Ampliada e Contraste)',
                'Altas Habilidades / Superdotação (Desafio Extensivo)',
            ],
            default=['TEA (Espectro Autista - Comunicação Objetiva)'],
            key='ms_necessidades_paee',
        )
        estrategias_paee = st.text_area(
            'Estratégias Específicas Adicionais',
            value='Usar apoio visual, frases curtas, destacar palavras-chave em negrito e evitar ambiguidades.',
            key='ta_estrategias_paee',
        )

    btn_gerar_aba2 = st.button('🚀 Gerar Avaliação Regular e Versão Adaptada PAEE', type='primary', key='btn_gerar_aba2')
  
    if btn_gerar_aba2:
        contexto_aulas = '\n'.join(aulas_escolhidas_av) if aulas_escolhidas_av else f"{tema_aula} ({componente_sel} - {ano_serie_sel}) - Habilidade: {hab_codigo}"
        prompt_aba2 = f"""
Elabore um instrumento de avaliação completo baseado EXCLUSIVAMENTE nas seguintes aulas já ministradas à turma:
{contexto_aulas}

Gere DUAS partes bem distintas:
1. **AVALIAÇÃO REGULAR**:
   - {num_objetivas} questões de múltipla escolha com 4 alternativas cada (A, B, C, D) e gabarito comentado.
   - {num_discursivas} questões discursivas com expectativa de resposta e critérios de correção.

2. **VERSÃO ADAPTADA PAEE** (Para estudantes com: {', '.join(necessidades_paee)}):
   - Adapte as mesmas questões utilizando: {estrategias_paee}.
   - Questões diretas, vocabulário simplificado e apoio conceitual.
"""
        with st.spinner('Gerando avaliação e versão adaptada PAEE...'):
            txt_av, erro_av = gerar_conteudo_gemini(prompt_aba2, api_key)
            if erro_av:
                st.warning(erro_av)
                st.markdown('#### 📄 Exemplo de Avaliação Adaptada PAEE (Demonstração):')
                st.markdown("""
**Questão 1 (Objetiva Adaptada - TEA/TDAH):**
Durante a Revolução Industrial na Inglaterra, qual máquina substituiu o trabalho manual nas tecelagens?
- (A) O tear mecânico a vapor. **[CORRETA]**
- (B) A carruagem elétrica.
- (C) O computador digital.
- (D) O moinho de pedra manual.

---
**Questão 2 (Discursiva Adaptada com Apoio Visual):**
Escreva **duas** mudanças que aconteceram na vida dos trabalhadores após a chegada das fábricas:
*Dica: Pense no horário de trabalho e nos salários.*
""")
            else:
                st.markdown(txt_av)
                doc_av = Document()
                h_av = doc_av.add_heading(f'Avaliação - {tema_aula}', level=1)
                h_av.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
                doc_av.add_paragraph(f'{componente_sel} | {ano_serie_sel} | {trimestre_sel} | Habilidade: {hab_codigo}')
                for linha in txt_av.split('\n'):
                    if linha.strip():
                        p = doc_av.add_paragraph()
                        for i, parte in enumerate(linha.split('**')):
                            r = p.add_run(parte)
                            if i % 2 == 1:
                                r.bold = True
                buf_av = io.BytesIO()
                doc_av.save(buf_av)
                buf_av.seek(0)
                st.download_button(
                    label='📥 Baixar Avaliações (Regular + PAEE) em .DOCX',
                    data=buf_av.getvalue(),
                    file_name=gerar_nome_arquivo(componente_sel, ano_serie_sel, trimestre_sel, f'Avaliacao_{tema_aula}', 'docx'),
                    mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    key='dl_aba2_docx',
                )


# ------------------------------------------------------------------------------
# ABA 3: JOGO POLIS (COM GERADOR DE IA & INTEGRAÇÃO GLIDE / GOOGLE SHEETS)
# ------------------------------------------------------------------------------
with aba3:
    st.subheader('🏛️ Jogo POLIS: Simulação, Dilemas com IA & Integração Glide')
    st.markdown('Um jogo educativo gamificado onde os estudantes assumem o papel de conselheiros da **Polis (Cidade-Estado)**, tomam decisões ético-políticas e enviam justificativas para o app do Glide.')

    if 'polis_pontos' not in st.session_state:
        st.session_state['polis_pontos'] = 100
        st.session_state['polis_cidadania'] = 75
        st.session_state['polis_ambiente'] = 80
        st.session_state['polis_rodada'] = 1

    col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)
    col_stat1.metric('💰 Tesouro da Polis', f"{st.session_state['polis_pontos']} moedas")
    col_stat2.metric('👥 Índice de Cidadania', f"{st.session_state['polis_cidadania']}%")
    col_stat3.metric('🌿 Sustentabilidade', f"{st.session_state['polis_ambiente']}%")
    col_stat4.metric('🔄 Rodada Atual', f"Nível {st.session_state['polis_rodada']}")

    st.markdown('---')
    col_pol_actions1, col_pol_actions2 = st.columns(2)

    with col_pol_actions1:
        btn_gerar_dilema_ia = st.button('✨ Gerar Novo Dilema Inédito com IA (Baseado na Aula)', type='primary', use_container_width=True, key='btn_gerar_dilema_ia')

    with col_pol_actions2:
        if st.button('🔄 Reiniciar Simulação POLIS', use_container_width=True, key='btn_polis_reset'):
            st.session_state['polis_pontos'] = 100
            st.session_state['polis_cidadania'] = 75
            st.session_state['polis_ambiente'] = 80
            st.session_state['polis_rodada'] = 1
            st.rerun()

    # Gerar dilema inédito com Gemini se solicitado
    if btn_gerar_dilema_ia:
        prompt_polis = f"""
Crie um dilema ético, político e econômico inédito para o jogo educativo POLIS, baseado na aula sobre: {tema_aula} ({componente_sel}).
Cite um pensador/filósofo relevante (ex: Aristóteles, Rousseau, Marx, Adam Smith, Hannah Arendt).

Forneça a resposta exatamente nesta estrutura:
TITULO: [Título impactante]
CONTEXTO: [2 parágrafos de contexto histórico-social]
FILOSOFO: [Citação do Filósofo/Pensador]
OPCAO_A: [Decisão A] (Efeito: Cidadania +15, Tesouro -10, Sustentabilidade +5)
OPCAO_B: [Decisão B] (Efeito: Cidadania -10, Tesouro +25, Sustentabilidade -15)
GAZETA: [Um pequeno boletim de jornal noticiando os impactos das escolhas]
"""
        with st.spinner('O oráculo da Pólis está formulando o dilema com IA...'):
            txt_polis, erro_p = gerar_conteudo_gemini(prompt_polis, api_key)
            if not erro_p and txt_polis:
                st.session_state['dilema_ia_txt'] = txt_polis

    if 'dilema_ia_txt' in st.session_state:
        st.markdown('### 📜 Dilema da Rodada Gerado por IA:')
        st.info(st.session_state['dilema_ia_txt'])
    else:
        st.markdown('### 📜 Dilema Histórico-Social da Rodada:')
        st.markdown(f"#### 🏛️ A Instalação das Primeiras Fábricas e a Poluição dos Rios (Século XIX)")
        st.write("Empresários industriais querem construir fábricas na margem do rio principal da cidade. Isso trará empregos e riqueza ao Tesouro, mas destruirá a água da comunidade agrícola e aumentará a jornada dos operários.")

    st.markdown('---')
    st.markdown('### 📝 Envio de Justificativa da Turma / Casus Belli (Sincronização Glide & Google Sheets)')

    justificativa_turma = st.text_area(
        'Insira a justificativa ou acordo diplomático elaborado pelo grupo de alunos:',
        value='Decidimos aprovar a regulamentação das fábricas para garantir os direitos dos trabalhadores e a preservação do rio, pois segundo Rousseau, o pacto social deve defender o bem comum.',
        key='ta_justificativa_glide'
    )

    if st.button('⚖️ Avaliar Acordo com IA & Gerar Payload para o Glide', key='btn_avaliar_glide'):
        prompt_eval = f"""
Avalie como tribunal pedagógico a seguinte resolução proposta pelos alunos para a Pólis:
"{justificativa_turma}"

Conceda:
1. Nota Pedagógica (0 a 10)
2. Análise dos Argumentos Filosóficos e Históricos
3. Texto Formatado para colagem no Google Sheets / Glide App (JSON ou Tabela)
"""
        with st.spinner('Avaliando a proposta dos conselheiros da Pólis...'):
            txt_eval, erro_ev = gerar_conteudo_gemini(prompt_eval, api_key)
            if not erro_ev:
                st.success("✅ Proposta Avaliada com Sucesso!")
                st.markdown(txt_eval)

# ------------------------------------------------------------------------------
# ABA 4: PROJETOS INTERDISCIPLINARES & DATAS COMEMORATIVAS
# ------------------------------------------------------------------------------
with aba4:
    st.subheader('🗓️ Gerador de Projetos Interdisciplinares & Datas Comemorativas')
    st.markdown('Desenvolva projetos pedagógicos alinhados aos Temas Contemporâneos Transversais da BNCC e ao calendário escolar.')

    col_proj1, col_proj2 = st.columns(2)
    with col_proj1:
        tema_proj = st.selectbox(
            'Selecione o Tema Transversal ou Data Comemorativa:',
            [
                '20 de Novembro - Dia Nacional da Consciência Negra (Lei 10.639/03)',
                'Semana do Meio Ambiente e Justiça Climática (ODS 13)',
                'Combate ao Bullying e Cultura da Paz na Escola (Lei 13.185/15)',
                '19 de Dezembro - Emancipação Política do Paraná (História Regional)',
                '8 de Março - História das Lutas das Mulheres e Igualdade de Gênero',
            ],
            key='sb_tema_proj',
        )
        componentes_envolvidos = st.multiselect(
            'Componentes Interdisciplinares Participantes:',
            [
                'História',
                'Geografia',
                'Filosofia',
                'Sociologia',
                'Arte',
                'Língua Portuguesa',
            ],
            default=['História', 'Sociologia', 'Geografia'],
            key='ms_componentes_proj',
        )

    with col_proj2:
        produto_final = st.selectbox(
            'Produto Final Esperado dos Estudantes:',
            [
                'Feira Cultural / Exposição Fotográfica',
                'Podcast / Programa de Rádio Escolar',
                'Cartilha Digital / Infográfico Interativo',
                'Seminário / Debate Regrado',
                'Documentário Curto em Vídeo',
            ],
            key='sb_produto_proj',
        )
        duracao_proj = st.radio(
            'Duração Estimada do Projeto:',
            ['1 Semana (Curto)', '1 Mês (Médio Prazo)', 'Trimestral'],
            horizontal=True,
            key='radio_duracao_proj',
        )

    btn_gerar_proj = st.button('🚀 Gerar Projeto Interdisciplinar Completo', type='primary', key='btn_gerar_aba4')

    if btn_gerar_proj:
        prompt_aba4 = f"""
Crie um Projeto Pedagógico Interdisciplinar completo para o tema: {tema_proj}.
- Componentes envolvidos: {', '.join(componentes_envolvidos)}
- Produto final: {produto_final}
- Duração: {duracao_proj}
- Faixa Etária: {classificacao_etaria}

Estruture a resposta em:
1. Justificativa e Relevância Social
2. Objetivos Gerais e Específicos (Alinhados à BNCC)
3. Detalhamento das Atividades por Componente Curricular
4. Cronograma de Execução e Entrega do Produto Final
5. Critérios de Avaliação Formativa
"""
        with st.spinner('Desenhando projeto pedagógico interdisciplinar...'):
            txt_proj, erro_proj = gerar_conteudo_gemini(prompt_aba4, api_key)
            if erro_proj:
                st.warning(erro_proj)
                st.markdown('#### 📌 Exemplo de Estrutura do Projeto (Demonstração):')
                st.markdown(f"""
### 📌 Projeto: {tema_proj}
* **Justificativa**: Promover o pensamento crítico, o respeito à diversidade cultural e o combate ao preconceito.
* **Atividade de História**: Pesquisa sobre o protagonismo negro e as lideranças abolicionistas.
* **Atividade de Sociologia**: Análise de dados estatísticos sobre a desigualdade racial e a decolonialidade.
* **Atividade de Geografia**: Mapeamento das comunidades quilombolas e territórios tradicionais.
* **Produto Final**: {produto_final}.
""")
            else:
                st.markdown(txt_proj)
  # ==============================================================================
# 7. ABA 5: BIBLIOTECA DE ARQUIVOS GERADOS & BACKUP
# ==============================================================================
with aba5:
    st.subheader('📚 Biblioteca Permanente de Aulas (Google Planilhas)')
    col_b1, col_b2 = st.columns(2)
    with col_b1:
        if st.button('🔄 Carregar Histórico da Planilha Google', key='btn_refresh_bib', use_container_width=True):
            dados_nuvem = carregar_aulas_sheets()
            if dados_nuvem:
                st.session_state['biblioteca_aulas'] = dados_nuvem
                st.success(f'✅ {len(dados_nuvem)} aula(s) carregada(s) da Planilha Google!')
            else:
                st.warning('⚠️ A planilha ainda está vazia ou a URL nos Secrets precisa de permissão "Qualquer pessoa".')
    with col_b2:
        if st.button('☁️ Enviar Aulas desta Sessão para a Planilha Google', key='btn_push_bib', use_container_width=True):
            enviadas = 0
            for reg in st.session_state.get('biblioteca_aulas', []):
                ok, msg = salvar_aula_sheets(reg)
                if ok:
                    enviadas += 1
            if enviadas > 0:
                st.success(f'✅ {enviadas} aula(s) gravada(s) na Planilha Google!')
            else:
                st.error('❌ Não foi possível gravar. Verifique se BIBLIOTECA_URL está nos Secrets e publicada como "Qualquer pessoa".')



    if not st.session_state.get('biblioteca_aulas'):
        st.session_state['biblioteca_aulas'] = carregar_aulas_sheets()

    if not st.session_state.get('biblioteca_aulas'):
        st.info('Nenhuma aula encontrada ainda na planilha. Crie uma aula na Aba 1 para salvá-la automaticamente.')
    else:
        df_bib = pd.DataFrame(st.session_state['biblioteca_aulas'])
        st.download_button(
            label='💾 Exportar Toda a Biblioteca (.CSV)',
            data=df_bib.to_csv(index=False).encode('utf-8-sig'),
            file_name=f"Biblioteca_Aulas_{datetime.now().strftime('%Y-%m-%d')}.csv",
            mime='text/csv',
            type='primary',
        )

        st.markdown('---')
        for i, item in enumerate(reversed(st.session_state['biblioteca_aulas'])):
            with st.expander(f"📄 {item.get('Data', '')} | {item.get('Componente', '')} - {item.get('Serie', '')} | {item.get('Tema', '')}"):
                st.caption(f"Habilidade: {item.get('Habilidade', '')} | {item.get('Trimestre', '')}")
                if item.get('Img_URL'):
                    st.image(item['Img_URL'], width=400)
                st.markdown('**Registro RCO:**')
                st.code(item.get('RCO', ''), language=None)
                st.markdown('**Texto para o Quadro:**')
                st.code(item.get('Quadro', ''), language='markdown')
                doc_item = criar_docx_profissional(
                    titulo=item.get('Tema', ''),
                    disciplina=item.get('Componente', ''),
                    ano_serie=item.get('Serie', ''),
                    trimestre=item.get('Trimestre', ''),
                    habilidade=item.get('Habilidade', ''),
                    objeto=item.get('Tema', ''),
                    conteudo_detalhado=item.get('Roteiro', ''),
                    texto_quadro=item.get('Quadro', ''),
                    registro_rco=item.get('RCO', ''),
                )
                st.download_button(
                    label='📥 Baixar esta aula em .DOCX',
                    data=doc_item,
                    file_name=gerar_nome_arquivo(item.get('Componente', 'Aula'), item.get('Serie', ''), item.get('Trimestre', ''), item.get('Tema', ''), 'docx'),
                    key=f'dl_bib_{i}',
                )
              # ==============================================================================
# ==============================================================================
# 8. ABA 6: RELATÓRIOS & PARECERES OFICIAIS (ELIAS ABRAHÃO & JOF) - LGPD SAFE
# ==============================================================================
with aba6:
    st.subheader('📋 Gerador de Pareceres Descritivos, Retidos e PAI (Seed-PR)')
    st.warning('🔒 **Aviso LGPD:** Insira **apenas as iniciais** do(a) estudante (ex: `F.S.` ou `K.M.`) e **nunca** inclua data de nascimento ou diagnósticos clínicos neste formulário. O espaço para o nome completo sai pronto no documento para preenchimento local.')

    col_esc1, col_esc2, col_esc3 = st.columns([1.5, 1, 1])
    with col_esc1:
        escola_sel = st.selectbox(
            '🏫 Selecione a Instituição de Ensino:',
            [
                'Colégio Estadual João de Oliveira Franco - EFM',
                'Colégio Estadual Professor Elias Abrahão',
            ],
            key='sb_escola_rel',
        )
    with col_esc2:
        iniciais_est = st.text_input('Iniciais do(a) Estudante (LGPD):', placeholder='Ex: F.M.', key='txt_iniciais_rel')
    with col_esc3:
        turma_rel = st.text_input('Turma / Ano:', value=ano_serie_sel, key='txt_turma_rel')

    prof_nome = st.text_input('Professor(a) Responsável:', value='Laura Vilani Molinari', key='txt_prof_rel')

    aulas_ref_rel = obter_aulas_disponiveis(dados_csv, componente_sel, ano_serie_sel, trimestre_sel)
    lista_habs_rel = list(dict.fromkeys([f"{a['habilidade']} - {a['tema']}" for a in aulas_ref_rel if a['tema']]))

    sub_baixo, sub_retido, sub_pai = st.tabs([
        '📉 1. Parecer de Baixo Desempenho',
        '📑 2. Parecer de Estudante Retido (Final)',
        '🧩 3. PAI (Plano de Avaliação Individual)',
    ])

    # --------------------------------------------------------------------------
    # SUB-ABA 1: PARECER DESCRITIVO DE BAIXO DESEMPENHO
    # --------------------------------------------------------------------------
    with sub_baixo:
        c_bd1, c_bd2 = st.columns(2)
        with c_bd1:
            media_trim = st.text_input('Média Trimestral:', placeholder='Ex: 5,2', key='txt_media_bd')
            tem_laudo = st.radio('Estudante possui acompanhamento especializado / PEI?', ['Não', 'Sim'], horizontal=True, key='rad_laudo_bd')
            ja_retido = st.radio('Estudante já foi retido nesta série/ano?', ['Não', 'Sim'], horizontal=True, key='rad_ret_bd')
            dificuldades_bd = st.multiselect(
                'Dificuldades Apresentadas pelo(a) Estudante:',
                [
                    'Dificuldades de interpretação de diferentes tipologias textuais',
                    'Dificuldades na leitura verbal',
                    'Apresenta necessidade de ampliar estratégias de comunicação e argumentação',
                    f'Dificuldades na aplicação de conceitos básicos de {componente_sel}',
                    'Dificuldades com vocabulário',
                    'Dificuldade de concentração nas atividades em sala de aula',
                    'Necessita de acompanhamento para organização e conclusão das atividades',
                ],
                key='ms_dif_bd',
            )
        with c_bd2:
            freq_bd = st.selectbox('Frequência Escolar:', ['Acima de 90%', 'Entre 75% e 89%', 'Abaixo de 75%'], index=1, key='sb_freq_bd')
            plat_bd = st.selectbox('Utilização dos Recursos Educacionais Digitais / Plataformas:', ['Utiliza regularmente', 'Utiliza parcialmente', 'Utiliza raramente', 'Não utiliza'], index=1, key='sb_plat_bd')
            ativ_bd = st.selectbox('Realização das Atividades Propostas:', ['Realiza com autonomia', 'Realiza com mediação', 'Realiza parcialmente', 'Não realiza'], index=2, key='sb_ativ_bd')
            org_bd = st.selectbox('Organização com Materiais e Rotina:', ['Mantém organização adequada', 'Necessita lembretes ocasionais', 'Necessita acompanhamento frequente'], index=1, key='sb_org_bd')
            part_bd = st.selectbox('Participação nas Aulas:', ['Participa ativamente', 'Participa quando solicitado(a)', 'Participa pouco'], index=1, key='sb_part_bd')

        habs_nao_desenv = st.multiselect(
            'Habilidades / Conteúdos não consolidados no trimestre (via Planilhas):',
            options=lista_habs_rel,
            key='ms_habs_bd',
        )
        obs_fatos_bd = st.text_area(
            'Evidências observadas (faltas, não entrega no Classroom, recuperação paralela, etc.):',
            placeholder='Ex: Estudante participa oralmente, mas não realizou a avaliação trimestral nem entregou a recuperação paralela.',
            key='ta_obs_bd',
        )

        if st.button('🚀 Gerar Parecer de Baixo Desempenho (Google Docs)', type='primary', key='btn_gerar_bd'):
            prompt_bd = f"""
Redija os 3 campos descritivos oficiais de um PARECER DESCRITIVO DE BAIXO DESEMPENHO ({trimestre_sel} de 2026) para o componente {componente_sel} ({turma_rel}).
IMPORTANTE (LGPD): Refira-se sempre como "o(a) estudante" (nunca invente nomes). Seja objetivo, técnico, respeitoso e sem juízos de valor.

DADOS OBSERVADOS:
- Dificuldades marcadas: {', '.join(dificuldades_bd) if dificuldades_bd else 'Nenhuma específica marcada'}
- Métricas: Frequência {freq_bd} | Plataformas {plat_bd} | Atividades {ativ_bd} | Organização {org_bd} | Participação {part_bd}
- Habilidades não consolidadas: {'; '.join(habs_nao_desenv) if habs_nao_desenv else tema_aula}
- Evidências do professor: {obs_fatos_bd}

Divida a resposta EXATAMENTE nestas 3 etiquetas:
---BLOCO1---
(DESENVOLVIMENTO PEDAGÓGICO: Liste em tópicos claros as habilidades fundamentais não desenvolvidas no trimestre e por que ficaram sem validação formal)
---BLOCO2---
(REGISTRO DESCRITIVO: Parágrafo técnico analisando assiduidade, desempenho cognitivo, participação e realização das avaliações/recuperações)
---BLOCO3---
(REPLANO DE AÇÕES PARA O PRÓXIMO TRIMESTRE: 3 encaminhamentos didático-pedagógicos concretos em tópicos com títulos em negrito para recomposição da aprendizagem)
"""
            with st.spinner('Redigindo Parecer Descritivo de Baixo Desempenho...'):
                txt_bd, err_bd = gerar_conteudo_gemini(prompt_bd, api_key)
                if err_bd:
                    st.error(err_bd)
                elif txt_bd:
                    b1 = txt_bd.split('---BLOCO1---')[-1].split('---BLOCO2---')[0].strip() if '---BLOCO1---' in txt_bd else txt_bd
                    b2 = txt_bd.split('---BLOCO2---')[-1].split('---BLOCO3---')[0].strip() if '---BLOCO2---' in txt_bd else ''
                    b3 = txt_bd.split('---BLOCO3---')[-1].strip() if '---BLOCO3---' in txt_bd else ''

                    cab_escola = (
                        'COLÉGIO ESTADUAL JOÃO DE OLIVEIRA FRANCO - EFM\nRua Manoel da Nóbrega, 1489 – Fanny – Curitiba/PR'
                        if 'João de Oliveira' in escola_sel
                        else 'COLÉGIO ESTADUAL PROFESSOR ELIAS ABRAHÃO\nEnsino Fundamental e Médio – Curitiba/PR'
                    )
                    tit_doc = f'PARECER DESCRITIVO DE BAIXO DESEMPENHO - {trimestre_sel.upper()} DE 2026'
                    linha_est = f"ESTUDANTE: {iniciais_est or '____________________________________'}   TURMA: {turma_rel}   MÉDIA: {media_trim or '______'}"
                    linha_prof = f"COMPONENTE CURRICULAR: {componente_sel}   |   PROFESSOR(A): {prof_nome}"
                    linha_checks = f"Possui PEI/Laudo: ({'X' if tem_laudo=='Sim' else ' '}) Sim  ({'X' if tem_laudo=='Não' else ' '}) Não   |   Já foi retido: ({'X' if ja_retido=='Sim' else ' '}) Sim  ({'X' if ja_retido=='Não' else ' '}) Não"
                    lista_engajamento = (
                        f"• Frequência escolar: {freq_bd}\n"
                        f"• Recursos Educacionais Digitais: {plat_bd}\n"
                        f"• Realização das atividades: {ativ_bd}\n"
                        f"• Organização e rotina: {org_bd}\n"
                        f"• Participação nas aulas: {part_bd}"
                    )
                    assinaturas_bd = 'Assinatura do(a) Professor(a): _______________________________________\nAssinatura do(a) Pedagogo(a): _________________________________________\nCuritiba, _____/_____/2026.'

                    st.session_state['parecer_bd_pronto'] = {
                        'b1': b1,
                        'b2': b2,
                        'b3': b3,
                        'nome_arquivo': gerar_nome_arquivo('Parecer_Baixo_Desempenho', turma_rel, trimestre_sel, iniciais_est or 'Estudante', 'docx'),
                        'payload_gdocs': {
                            'acao': 'criar_google_docs',
                            'titulo_arquivo': gerar_nome_arquivo('Parecer_Baixo_Desempenho', turma_rel, trimestre_sel, iniciais_est or 'Estudante', 'gdoc').replace('.gdoc', ''),
                            'cabecalho_escola': cab_escola,
                            'titulo_documento': tit_doc,
                            'blocos': [
                                {'tipo': 'paragrafo', 'texto': f"{linha_est}\n{linha_prof}\n{linha_checks}"},
                                {'tipo': 'subtitulo', 'texto': 'DESENVOLVIMENTO PEDAGÓGICO (Habilidades não consolidadas)'},
                                {'tipo': 'paragrafo', 'texto': b1, 'justificado': True},
                                {'tipo': 'subtitulo', 'texto': 'ENGAJAMENTO E ROTINA ESCOLAR'},
                                {'tipo': 'paragrafo', 'texto': lista_engajamento},
                                {'tipo': 'paragrafo', 'texto': b2, 'justificado': True},
                                {'tipo': 'subtitulo', 'texto': 'REPLANO DAS AÇÕES PARA O PRÓXIMO TRIMESTRE'},
                                {'tipo': 'paragrafo', 'texto': b3, 'justificado': True},
                                {'tipo': 'paragrafo', 'texto': f"\n{assinaturas_bd}"},
                            ],
                        },
                        'cab_escola': cab_escola,
                        'tit_doc': tit_doc,
                        'linha_est': linha_est,
                        'linha_prof': linha_prof,
                        'linha_checks': linha_checks,
                        'lista_engajamento': lista_engajamento,
                        'assinaturas_bd': assinaturas_bd,
                    }
                    st.session_state.pop('url_gdocs_bd', None)

        if 'parecer_bd_pronto' in st.session_state:
            dados_bd = st.session_state['parecer_bd_pronto']
            st.markdown('#### 📄 Prévia do Parecer Gerado:')
            st.info(f"**Desenvolvimento Pedagógico:**\n{dados_bd['b1']}\n\n**Registro Descritivo:**\n{dados_bd['b2']}\n\n**Replanejamento:**\n{dados_bd['b3']}")

            # Monta .DOCX configurado para Google Docs
            doc_bd = preparar_doc_padrao_gdocs()
            p_cab = doc_bd.add_paragraph()
            p_cab.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r1 = p_cab.add_run(dados_bd['cab_escola'] + '\n')
            r1.bold = True
            r1.font.size = Pt(11)
            r2 = p_cab.add_run(dados_bd['tit_doc'])
            r2.bold = True
            r2.font.size = Pt(12)
            r2.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

            doc_bd.add_paragraph(dados_bd['linha_est'])
            doc_bd.add_paragraph(dados_bd['linha_prof'])
            doc_bd.add_paragraph(dados_bd['linha_checks'])

            doc_bd.add_heading('DESENVOLVIMENTO PEDAGÓGICO (Habilidades não consolidadas)', level=2)
            p_b1 = doc_bd.add_paragraph(dados_bd['b1'])
            p_b1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            doc_bd.add_heading('ENGAJAMENTO E ROTINA ESCOLAR', level=2)
            doc_bd.add_paragraph(dados_bd['lista_engajamento'])
            p_b2 = doc_bd.add_paragraph(dados_bd['b2'])
            p_b2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            doc_bd.add_heading('REPLANO DAS AÇÕES PARA O PRÓXIMO TRIMESTRE', level=2)
            p_b3 = doc_bd.add_paragraph(dados_bd['b3'])
            p_b3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            doc_bd.add_paragraph('\n' + dados_bd['assinaturas_bd'])

            buf_bd = io.BytesIO()
            doc_bd.save(buf_bd)
            buf_bd.seek(0)

            col_btn_bd1, col_btn_bd2 = st.columns(2)
            with col_btn_bd1:
                if st.button('📄 Criar Direto no Google Docs', type='primary', use_container_width=True, key='btn_gdocs_bd'):
                    with st.spinner('Criando documento no seu Google Drive...'):
                        ok_g, res_g = enviar_relatorio_google_docs(dados_bd['payload_gdocs'])
                        if ok_g:
                            st.session_state['url_gdocs_bd'] = res_g
                        else:
                            st.error(res_g)
                if st.session_state.get('url_gdocs_bd'):
                    st.link_button('🔗 Abrir Parecer no Google Docs', st.session_state['url_gdocs_bd'], use_container_width=True)

            with col_btn_bd2:
                st.download_button(
                    label='📥 Baixar .DOCX (Compatível Google Docs)',
                    data=buf_bd.getvalue(),
                    file_name=dados_bd['nome_arquivo'],
                    mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    use_container_width=True,
                    key='dl_bd_docx',
                )

    # --------------------------------------------------------------------------
    # SUB-ABA 2: PARECER DE ESTUDANTE RETIDO (RELATÓRIO FINAL - JOF & ELIAS ABRAHÃO)
    # --------------------------------------------------------------------------
    with sub_retido:
        sit_ret = st.selectbox(
            'Situação Escolar do Estudante:',
            [
                'Rendimento insuficiente (habilidades)',
                'Frequência Insuficiente (Abaixo de 75%)',
                'Aprovado por Conselho de Classe',
                'Aprovado por média, com dificuldades de aprendizagem',
            ],
            key='sb_sit_ret',
        )
        habs_ret = st.multiselect('Habilidades essenciais não desenvolvidas:', options=lista_habs_rel, key='ms_habs_ret')
        acoes_ret = st.text_area(
            'Estratégias, intervenções realizadas e ações do "Se Liga!":',
            value='Aulas expositivas dialogadas, mapas conceituais, leitura orientada de textos curtos e atividades de recuperação paralela e recomposição no Se Liga!.',
            key='ta_acoes_ret',
        )
        evid_ret = st.text_area(
            'Evidências observadas e dificuldades persistentes (objetivo, sem juízos de valor):',
            placeholder='Descreva de forma objetiva as evidências de aprendizagem, assiduidade e entrega de atividades.',
            key='ta_evid_ret',
        )

        asp_med = asp_aut = asp_resp = asp_aten = 'Às vezes'
        enc_esp_ea = []
        if 'Elias Abrahão' in escola_sel:
            st.markdown('**Aspectos Observados no Processo (Modelo Elias Abrahão):**')
            c_ea1, c_ea2 = st.columns(2)
            with c_ea1:
                asp_med = st.selectbox('Necessita de mediação frequente para iniciar/concluir:', ['Sim', 'Não', 'Às vezes'], key='sb_ea_med')
                asp_aut = st.selectbox('Dificuldade na realização autônoma das atividades:', ['Sim', 'Não', 'Às vezes'], key='sb_ea_aut')
            with c_ea2:
                asp_resp = st.selectbox('Dificuldade em contatos com os responsáveis:', ['Sim', 'Não', 'Às vezes'], index=1, key='sb_ea_resp')
                asp_aten = st.selectbox('Dificuldade em manter atenção em atividades longas:', ['Sim', 'Não', 'Às vezes'], key='sb_ea_aten')
            enc_esp_ea = st.multiselect(
                'Encaminhamento para serviços especializados (Item III.C):',
                ['Apoio Psicológico/Social', 'Acompanhamento de Saúde', 'Sala de Recursos Multifuncionais', 'Atendimento Educacional Especializado'],
                key='ms_ea_enc',
            )

        if st.button('🚀 Gerar Parecer Oficial (Google Docs)', type='primary', key='btn_gerar_ret'):
            eh_jof = 'João de Oliveira' in escola_sel

            if eh_jof:
                prompt_ret = f"""
Redija o conteúdo de um RELATÓRIO FINAL – PARECER DESCRITIVO DO PROFESSOR – ESTUDANTES RETIDOS (Colégio Estadual João de Oliveira Franco - Seed-PR) para {componente_sel} ({turma_rel}).

REGRAS OBRIGATÓRIAS DE ESTILO (SIGA RIGOROSAMENTE):
- Escreva TODAS as 4 respostas EXCLUSIVAMENTE em lista de tópicos curtos, diretos e objetivos iniciados com "• " (um tópico por linha, 4 a 5 tópicos por bloco).
- NÃO escreva parágrafos corridos nem introduções como "Com base nas evidências..." ou "Em relação aos avanços...".
- NÃO use asteriscos (**), negrito Markdown, LaTeX nem o símbolo $.
- Use linguagem pedagógica formal e objetiva (sempre "o(a) estudante", sem inventar nomes).

DADOS DO CASO:
- Situação escolar: {sit_ret}
- Habilidades / temas não consolidados: {'; '.join(habs_ret) if habs_ret else tema_aula}
- Estratégias e ações desenvolvidas: {acoes_ret}
- Evidências observadas e motivos da não recuperação: {evid_ret}

Divida a resposta EXATAMENTE nestas 4 etiquetas:
---R1---
(4 a 5 tópicos com "• " respondendo: Quais foram as habilidades não desenvolvidas pelo estudante?)
---R2---
(4 a 5 tópicos com "• " respondendo: De quais conteúdos essenciais para a série seguinte o estudante não se apropriou?)
---R3---
(4 a 5 tópicos com "• " respondendo: Quais foram as ações desenvolvidas para oportunizar a aprendizagem do estudante?)
---R4---
(4 a 6 tópicos com "• " respondendo: Quais os encaminhamentos propostos no "Se Liga" para proporcionar que o estudante recuperasse conteúdos e notas e a que se deve a não recuperação de notas pelo estudante?)
"""
            else:
                prompt_ret = f"""
Redija os textos pedagógicos oficiais de um PARECER DESCRITIVO DE APRENDIZAGEM ({componente_sel} - {turma_rel}) seguindo rigorosamente as normas da Seed-PR (objetividade, sigilo, sem juízos de valor ou hipóteses diagnósticas).
Use sempre "o(a) estudante". NÃO use Markdown (**) nem o símbolo $.

DADOS:
- Situação escolar: {sit_ret}
- Habilidades não consolidadas: {'; '.join(habs_ret) if habs_ret else tema_aula}
- Estratégias e Se Liga!: {acoes_ret}
- Evidências observadas: {evid_ret}

Divida a resposta em 5 blocos exatos:
---R1---
(Item II.A / Habilidades não desenvolvidas: descreva com base em evidências as habilidades específicas ainda não consolidadas)
---R2---
(Conteúdos essenciais não apropriados e evidências objetivas observadas)
---R3---
(Item II.C / Estratégias e intervenções realizadas: metodologias, mediações, recomposição e ações do Se Liga! realizadas)
---R4---
(Item II.D / Avanços observados e dificuldades persistentes: registre o que avançou e o que precisa ser desenvolvido, incluindo fatores do Se Liga!)
---R5---
(Item III.A e III.B / Sugestões e encaminhamentos pedagógicos para o próximo ano letivo e registros objetivos de atendimentos, sem hipóteses diagnósticas)
"""
            with st.spinner('Gerando Parecer Oficial...'):
                txt_ret, err_ret = gerar_conteudo_gemini(prompt_ret, api_key)
                if err_ret:
                    st.error(err_ret)
                elif txt_ret:
                    def limpar_bloco(texto):
                        t = texto.replace('**', '').replace('$', '').strip()
                        return t

                    r1_t = limpar_bloco(txt_ret.split('---R1---')[-1].split('---R2---')[0]) if '---R1---' in txt_ret else limpar_bloco(txt_ret)
                    r2_t = limpar_bloco(txt_ret.split('---R2---')[-1].split('---R3---')[0]) if '---R2---' in txt_ret else ''
                    r3_t = limpar_bloco(txt_ret.split('---R3---')[-1].split('---R4---')[0]) if '---R3---' in txt_ret else ''
                    if '---R5---' in txt_ret:
                        r4_t = limpar_bloco(txt_ret.split('---R4---')[-1].split('---R5---')[0])
                        r5_t = limpar_bloco(txt_ret.split('---R5---')[-1])
                    else:
                        r4_t = limpar_bloco(txt_ret.split('---R4---')[-1]) if '---R4---' in txt_ret else ''
                        r5_t = ''

                    st.session_state['parecer_ret_pronto'] = {
                        'escola_sel': escola_sel,
                        'iniciais_est': iniciais_est,
                        'turma_rel': turma_rel,
                        'prof_nome': prof_nome,
                        'pedagogo_nome': st.session_state.get('txt_pedagogo_rel', ''),                        
                        'componente_sel': componente_sel,
                        'tema_aula': tema_aula,
                        'sit_ret': sit_ret,
                        'habs_ret': habs_ret,
                        'evid_ret': evid_ret,
                        'asp_med': asp_med,
                        'asp_aut': asp_aut,
                        'asp_resp': asp_resp,
                        'asp_aten': asp_aten,
                        'enc_esp_ea': enc_esp_ea,
                        'r1_t': r1_t,
                        'r2_t': r2_t,
                        'r3_t': r3_t,
                        'r4_t': r4_t,
                        'r5_t': r5_t,
                    }
                    st.session_state.pop('url_gdocs_ret', None)

        if 'parecer_ret_pronto' in st.session_state:
            d_ret = st.session_state['parecer_ret_pronto']
            st.markdown('#### 📄 Prévia do Parecer Gerado:')
            st.info(
                f"**1. Habilidades não desenvolvidas:**\n{d_ret['r1_t']}\n\n"
                f"**2. Conteúdos essenciais não apropriados:**\n{d_ret['r2_t']}\n\n"
                f"**3. Ações desenvolvidas:**\n{d_ret['r3_t']}\n\n"
                f"**4. Encaminhamentos no Se Liga e motivos da não recuperação:**\n{d_ret['r4_t']}"
            )

            doc_ret = preparar_doc_padrao_gdocs()
            p_cab_r = doc_ret.add_paragraph()
            p_cab_r.alignment = WD_ALIGN_PARAGRAPH.CENTER

            if 'João de Oliveira' in d_ret['escola_sel']:
                cab_r_txt = (
                    'COLÉGIO ESTADUAL JOÃO DE OLIVEIRA FRANCO - EFM\n'
                    'Rua MANOEL DA NÓBREGA, 1489 - FANNY -\n'
                    'TEL:3246-6922 CEP:81030-330 - Curitiba/PR'
                )
                tit_r_txt = 'RELATÓRIO FINAL  ANO 2026'

                rc1 = p_cab_r.add_run(cab_r_txt + '\n')
                rc1.bold = True
                rc1.font.size = Pt(10.5)
                rc2 = p_cab_r.add_run('\n' + tit_r_txt)
                rc2.bold = True
                rc2.font.size = Pt(11.5)

                # Tabela 1: IDENTIFICAÇÃO (idêntica ao modelo JOF)
                linhas_id_jof = [
                    ['IDENTIFICAÇÃO', ''],
                    ['Professor(a):', d_ret['prof_nome']],
                    ['Pedagogo(a):', d_ret.get('pedagogo_nome', '')],
                    ['Turma/Componente Curricular:', f"{d_ret['turma_rel']} / {d_ret['componente_sel']}"],
                    ['Nome do Aluno(a):', d_ret['iniciais_est'] or ''],
                ]
                tbl_id_jof = doc_ret.add_table(rows=len(linhas_id_jof), cols=2)
                tbl_id_jof.style = 'Table Grid'
                hdr_id = tbl_id_jof.cell(0, 0).merge(tbl_id_jof.cell(0, 1))
                hdr_id.text = 'IDENTIFICAÇÃO'
                hdr_id.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                hdr_id.paragraphs[0].runs[0].bold = True
                set_cell_background(hdr_id, 'D9D9D9')
                for r_i in range(1, len(linhas_id_jof)):
                    c0 = tbl_id_jof.cell(r_i, 0)
                    c1 = tbl_id_jof.cell(r_i, 1)
                    c0.text = linhas_id_jof[r_i][0]
                    c0.paragraphs[0].runs[0].bold = True
                    c1.text = linhas_id_jof[r_i][1]
                    set_cell_margins(c0, top=80, bottom=80, left=120, right=120)
                    set_cell_margins(c1, top=80, bottom=80, left=120, right=120)
                ajustar_larguras_tabela(tbl_id_jof, [2.2, 4.7])

                doc_ret.add_paragraph().paragraph_format.space_after = Pt(4)

                # Tabela 2: PARECER DESCRITIVO DO PROFESSOR - ESTUDANTES RETIDOS (perguntas literais do JOF)
                perguntas_jof = [
                    ('Quais foram as habilidades não desenvolvidas pelo estudante?', d_ret['r1_t']),
                    ('De quais conteúdos essenciais para a série seguinte o estudante não se apropriou?', d_ret['r2_t']),
                    ('Quais foram as ações desenvolvidas para oportunizar a aprendizagem do estudante?', d_ret['r3_t']),
                    ('Quais os encaminhamentos propostos no "Se Liga" para proporcionar que o estudante recuperasse conteúdos e notas? A que se deve a não recuperação de notas pelo estudante (faltou ao processo, não se apropriou de conteúdos essenciais)?', d_ret['r4_t']),
                ]
                tbl_r = doc_ret.add_table(rows=len(perguntas_jof) + 1, cols=2)
                tbl_r.style = 'Table Grid'
                hdr_par = tbl_r.cell(0, 0).merge(tbl_r.cell(0, 1))
                hdr_par.text = 'PARECER DESCRITIVO DO PROFESSOR - ESTUDANTES RETIDOS'
                hdr_par.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                hdr_par.paragraphs[0].runs[0].bold = True
                set_cell_background(hdr_par, 'D9D9D9')

                for idx, (perg, resp) in enumerate(perguntas_jof, start=1):
                    c0 = tbl_r.cell(idx, 0)
                    c1 = tbl_r.cell(idx, 1)
                    c0.text = perg
                    c0.paragraphs[0].runs[0].bold = True
                    c1.text = resp
                    set_cell_margins(c0, top=100, bottom=100, left=120, right=120)
                    set_cell_margins(c1, top=100, bottom=100, left=120, right=120)
                ajustar_larguras_tabela(tbl_r, [2.2, 4.7])

                ass_jof = '\nAssinatura do Professor(a): ___________________________________________\n\nAssinatura equipe pedagógica: ________________________________________'
                doc_ret.add_paragraph(ass_jof)

                nome_gdoc_jof = gerar_nome_arquivo('Relatorio_Se_Liga_JOF', d_ret['turma_rel'], d_ret['componente_sel'], d_ret['iniciais_est'] or 'Estudante', 'gdoc').replace('.gdoc', '')
                template_jof_id = st.secrets.get('TEMPLATE_JOF_ID', '').strip()

                if template_jof_id:
                    payload_ret_gdocs = {
                        'acao': 'criar_de_template',
                        'template_id': template_jof_id,
                        'titulo_arquivo': nome_gdoc_jof,
                        'campos': {
                            'ANO': '2026',
                            'PROFESSOR': d_ret['prof_nome'],
                            'PEDAGOGO': d_ret.get('pedagogo_nome', ''),
                            'TURMA_COMPONENTE': f"{d_ret['turma_rel']} / {d_ret['componente_sel']}",
                            'ALUNO': d_ret['iniciais_est'] or '',
                            'R1': d_ret['r1_t'],
                            'R2': d_ret['r2_t'],
                            'R3': d_ret['r3_t'],
                            'R4': d_ret['r4_t'],
                        },
                    }
                else:
                    linhas_par_gdocs = [['PARECER DESCRITIVO DO PROFESSOR - ESTUDANTES RETIDOS', '']] + [[p, r] for p, r in perguntas_jof]
                    payload_ret_gdocs = {
                        'acao': 'criar_google_docs',
                        'titulo_arquivo': nome_gdoc_jof,
                        'cabecalho_escola': cab_r_txt,
                        'titulo_documento': tit_r_txt,
                        'blocos': [
                            {'tipo': 'tabela', 'faixa_titulo': True, 'primeira_coluna_negrito': True, 'larguras': [165, 325], 'linhas': linhas_id_jof},
                            {'tipo': 'tabela', 'faixa_titulo': True, 'primeira_coluna_negrito': True, 'larguras': [165, 325], 'linhas': linhas_par_gdocs},
                            {'tipo': 'paragrafo', 'texto': ass_jof},
                        ],
                    }
            else:
                cab_r_txt = 'COLÉGIO ESTADUAL PROFESSOR ELIAS ABRAHÃO\nENSINO FUNDAMENTAL E MÉDIO'
                tit_r_txt = 'PARECER DESCRITIVO DE APRENDIZAGEM E ENCAMINHAMENTOS PEDAGÓGICOS - 2026'
                rc1 = p_cab_r.add_run(cab_r_txt + '\n')
                rc1.bold = True
                rc2 = p_cab_r.add_run(tit_r_txt)
                rc2.bold = True

                m_freq = 'X' if 'Frequência' in d_ret['sit_ret'] else ' '
                m_rend = 'X' if 'Rendimento' in d_ret['sit_ret'] else ' '
                m_cons = 'X' if 'Conselho' in d_ret['sit_ret'] else ' '
                m_med = 'X' if 'média' in d_ret['sit_ret'] else ' '

                linhas_id = [
                    [f"Nome Completo do estudante: {d_ret['iniciais_est'] or '___________________________'}", f"Turma: {d_ret['turma_rel']}"],
                    [f"Professor(a) Responsável: {d_ret['prof_nome']}", f"Componente Curricular: {d_ret['componente_sel']}"],
                    ['Situação escolar do estudante:', f"({m_freq}) Frequência Insuficiente (<75%)   ({m_rend}) Rendimento insuficiente\n({m_cons}) Aprovado por Conselho   ({m_med}) Aprovado com dificuldades"],
                ]
                doc_ret.add_heading('I. Identificação do Estudante', level=2)
                tbl_id = doc_ret.add_table(rows=3, cols=2)
                tbl_id.style = 'Table Grid'
                for r_idx, l_vals in enumerate(linhas_id):
                    tbl_id.cell(r_idx, 0).text = l_vals[0]
                    tbl_id.cell(r_idx, 1).text = l_vals[1]
                ajustar_larguras_tabela(tbl_id, [3.5, 3.2])

                doc_ret.add_heading('II. Análise do Desempenho Acadêmico', level=2)
                p_a = doc_ret.add_paragraph()
                p_a.add_run('A. Habilidades essenciais não consolidadas:\n').bold = True
                p_a.add_run(d_ret['r1_t'])
                p_a.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                p_b = doc_ret.add_paragraph()
                p_b.add_run('B. Nível de Domínio das Habilidades Essenciais:').bold = True
                lista_h_tabela = d_ret['habs_ret'] if d_ret['habs_ret'] else [d_ret['tema_aula']]
                cab_hab = ['Habilidade Essencial', 'Plenamente Dominada', 'Em Desenvolvimento', 'Não Consolidada', 'Evidências observadas']
                linhas_hab_gdocs = [cab_hab]

                tbl_hab = doc_ret.add_table(rows=len(lista_h_tabela) + 1, cols=5)
                tbl_hab.style = 'Table Grid'
                for c_i, titulo_c in enumerate(cab_hab):
                    tbl_hab.cell(0, c_i).text = titulo_c
                for r_i, h_item in enumerate(lista_h_tabela, start=1):
                    evid_txt = d_ret['evid_ret'][:80] if d_ret['evid_ret'] else 'Avaliações e registros em sala'
                    linha_atual = [h_item, '(   )', '(   )', '( X )', evid_txt]
                    linhas_hab_gdocs.append(linha_atual)
                    for c_i, val_c in enumerate(linha_atual):
                        tbl_hab.cell(r_i, c_i).text = val_c
                ajustar_larguras_tabela(tbl_hab, [2.1, 0.95, 0.95, 0.95, 1.75])

                p_c = doc_ret.add_paragraph()
                p_c.add_run('\nC. Estratégias e intervenções pedagógicas realizadas (incluindo Se Liga!):\n').bold = True
                p_c.add_run(d_ret['r3_t'])
                p_c.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                p_d = doc_ret.add_paragraph()
                p_d.add_run('D. Avanços observados e dificuldades persistentes:\n').bold = True
                p_d.add_run(d_ret['r4_t'])
                p_d.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                p_e = doc_ret.add_paragraph()
                p_e.add_run('E. Aspectos observados no processo de ensino e aprendizagem:').bold = True
                linhas_asp = [
                    ('Necessita de mediação frequente para iniciar e concluir as atividades propostas', d_ret['asp_med']),
                    ('Apresenta dificuldade na realização autônoma das atividades', d_ret['asp_aut']),
                    ('Dificuldades em realizar contatos com os responsáveis nas datas registradas', d_ret['asp_resp']),
                    ('Apresenta dificuldade em manter a atenção durante atividades de longa duração', d_ret['asp_aten']),
                ]
                linhas_asp_gdocs = [['Aspecto Observado', 'Sim', 'Não', 'Às vezes']]
                tbl_asp = doc_ret.add_table(rows=5, cols=4)
                tbl_asp.style = 'Table Grid'
                for c_i, h_txt in enumerate(linhas_asp_gdocs[0]):
                    tbl_asp.cell(0, c_i).text = h_txt
                for idx_a, (txt_a, val_a) in enumerate(linhas_asp, start=1):
                    row_a = [
                        txt_a,
                        '( X )' if val_a == 'Sim' else '(   )',
                        '( X )' if val_a == 'Não' else '(   )',
                        '( X )' if val_a == 'Às vezes' else '(   )',
                    ]
                    linhas_asp_gdocs.append(row_a)
                    for c_i, val_c in enumerate(row_a):
                        tbl_asp.cell(idx_a, c_i).text = val_c
                ajustar_larguras_tabela(tbl_asp, [4.3, 0.75, 0.75, 0.9])

                doc_ret.add_heading('III. Sugestões e Encaminhamentos Pedagógicos para 2027', level=2)
                p_iii = doc_ret.add_paragraph(d_ret['r5_t'])
                p_iii.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                opcoes_enc = ['Apoio Psicológico/Social', 'Acompanhamento de Saúde', 'Sala de Recursos Multifuncionais', 'Atendimento Educacional Especializado']
                txt_enc_marcado = '   '.join([f"({'X' if op in d_ret['enc_esp_ea'] else ' '}) {op}" for op in opcoes_enc])
                p_iiic = doc_ret.add_paragraph()
                p_iiic.add_run('C. Encaminhamento para serviços especializados:\n').bold = True
                p_iiic.add_run(txt_enc_marcado)

                doc_ret.add_paragraph('\nCuritiba, _____/_____/2026.')
                linhas_ass = [
                    ['NOME COMPLETO', 'ASSINATURA'],
                    [f"Professor(a): {d_ret['prof_nome']}", ''],
                    ['Pedagogo(a):', ''],
                    ['Direção:', ''],
                ]
                tbl_ass = doc_ret.add_table(rows=4, cols=2)
                tbl_ass.style = 'Table Grid'
                for r_i, l_ass in enumerate(linhas_ass):
                    tbl_ass.cell(r_i, 0).text = l_ass[0]
                    tbl_ass.cell(r_i, 1).text = l_ass[1]
                ajustar_larguras_tabela(tbl_ass, [3.4, 3.3])

                payload_ret_gdocs = {
                    'acao': 'criar_google_docs',
                    'titulo_arquivo': gerar_nome_arquivo('Parecer_Elias_Abrahao', d_ret['turma_rel'], d_ret['componente_sel'], d_ret['iniciais_est'] or 'Estudante', 'gdoc').replace('.gdoc', ''),
                    'cabecalho_escola': cab_r_txt,
                    'titulo_documento': tit_r_txt,
                    'blocos': [
                        {'tipo': 'subtitulo', 'texto': 'I. Identificação do Estudante'},
                        {'tipo': 'tabela', 'cabecalho_destaque': False, 'linhas': linhas_id},
                        {'tipo': 'subtitulo', 'texto': 'II. Análise do Desempenho Acadêmico'},
                        {'tipo': 'campo_rotulo', 'rotulo': 'A. Habilidades essenciais não consolidadas:', 'texto': d_ret['r1_t']},
                        {'tipo': 'paragrafo', 'texto': 'B. Nível de Domínio das Habilidades Essenciais:', 'negrito': True},
                        {'tipo': 'tabela', 'cabecalho_destaque': True, 'linhas': linhas_hab_gdocs},
                        {'tipo': 'campo_rotulo', 'rotulo': 'C. Estratégias e intervenções pedagógicas realizadas (incluindo Se Liga!):', 'texto': d_ret['r3_t']},
                        {'tipo': 'campo_rotulo', 'rotulo': 'D. Avanços observados e dificuldades persistentes:', 'texto': d_ret['r4_t']},
                        {'tipo': 'paragrafo', 'texto': 'E. Aspectos observados no processo de ensino e aprendizagem:', 'negrito': True},
                        {'tipo': 'tabela', 'cabecalho_destaque': True, 'linhas': linhas_asp_gdocs},
                        {'tipo': 'subtitulo', 'texto': 'III. Sugestões e Encaminhamentos Pedagógicos para 2027'},
                        {'tipo': 'paragrafo', 'texto': d_ret['r5_t'], 'justificado': True},
                        {'tipo': 'campo_rotulo', 'rotulo': 'C. Encaminhamento para serviços especializados:', 'texto': txt_enc_marcado},
                        {'tipo': 'paragrafo', 'texto': '\nCuritiba, _____/_____/2026.'},
                        {'tipo': 'tabela', 'cabecalho_destaque': True, 'linhas': linhas_ass},
                    ],
                }

            buf_ret = io.BytesIO()
            doc_ret.save(buf_ret)
            buf_ret.seek(0)

            col_btn_ret1, col_btn_ret2 = st.columns(2)
            with col_btn_ret1:
                if st.button('📄 Criar Direto no Google Docs', type='primary', use_container_width=True, key='btn_gdocs_ret'):
                    with st.spinner('Criando documento no seu Google Drive...'):
                        ok_r, res_r = enviar_relatorio_google_docs(payload_ret_gdocs)
                        if ok_r:
                            st.session_state['url_gdocs_ret'] = res_r
                        else:
                            st.error(res_r)
                if st.session_state.get('url_gdocs_ret'):
                    st.link_button('🔗 Abrir Parecer no Google Docs', st.session_state['url_gdocs_ret'], use_container_width=True)

            with col_btn_ret2:
                st.download_button(
                    label='📥 Baixar .DOCX (Compatível Google Docs)',
                    data=buf_ret.getvalue(),
                    file_name=gerar_nome_arquivo('Parecer_Elias_Abrahao' if 'Elias' in d_ret['escola_sel'] else 'Parecer_JOF', d_ret['turma_rel'], d_ret['componente_sel'], d_ret['iniciais_est'] or 'Estudante', 'docx'),
                    mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    use_container_width=True,
                    key='dl_ret_docx',
                )
