import io
import re
import streamlit as st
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


# ==============================================================================
# 1. FUNÇÕES AUXILIARES & GERADOR DE DOCX PROFISSIONAL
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


def add_callout_box(
    doc, title, text_content, border_color='1B365D', bg_color='F0F4F8'
):
  """Cria uma caixa de destaque (callout) elegante no Word."""
  tbl = doc.add_table(rows=1, cols=1)
  tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
  cell = tbl.cell(0, 0)
  set_cell_background(cell, bg_color)
  set_cell_margins(cell, top=180, bottom=180, left=240, right=240)

  # Borda esquerda espessa (estilo institucional)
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
):
  """Gera um arquivo .docx profissional e padronizado contendo o Plano de Aula,

  Roteiro Dialogado, Texto de Quadro e Registro RCO.
  """
  doc = Document()

  # Margens padrão (2.5 cm)
  for section in doc.sections:
    section.top_margin = Inches(0.98)
    section.bottom_margin = Inches(0.98)
    section.left_margin = Inches(0.98)
    section.right_margin = Inches(0.98)

  # Cabeçalho do Documento
  p_header = doc.add_paragraph()
  p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
  r_sub = p_header.add_run(
      'SISTEMA DE ENSINO DE CIÊNCIAS HUMANAS E SOCIAIS APLICADAS\n'
  )
  r_sub.font.size = Pt(9)
  r_sub.font.bold = True
  r_sub.font.color.rgb = RGBColor(0x7F, 0x8C, 0x8D)

  r_main = p_header.add_run(
      f'PLANO DE AULA & ROTEIRO DIALOGADO\n{titulo.upper()}'
  )
  r_main.font.size = Pt(15)
  r_main.font.bold = True
  r_main.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
  p_header.paragraph_format.space_after = Pt(12)

  # Tabela de Metadados
  meta_tbl = doc.add_table(rows=3, cols=2)
  meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
  meta_tbl.autofit = False

  meta_data = [
      [f'Componente Curricular: {disciplina}', f'Ano / Série: {ano_serie}'],
      [f'Trimestre: {trimestre}', f'Código Habilidade: {habilidade}'],
      [
          f'Objeto de Conhecimento: {objeto}',
          'Status RCO: Concluído / Alinhado',
      ],
  ]

  for row_idx, row in enumerate(meta_tbl.rows):
    for col_idx, cell in enumerate(row.cells):
      cell.width = Inches(3.2)
      set_cell_background(cell, 'F2F4F8' if row_idx % 2 == 0 else 'FFFFFF')
      set_cell_margins(cell, top=100, bottom=100, left=150, right=150)
      p = cell.paragraphs[0]
      p.paragraph_format.space_after = Pt(2)
      r = p.add_run(meta_data[row_idx][col_idx])
      r.font.name = 'Calibri'
      r.font.size = Pt(10)
      if col_idx == 0 and 'Componente' in meta_data[row_idx][col_idx]:
        r.bold = True

  doc.add_paragraph().paragraph_format.space_after = Pt(10)

  # Seção 1: Roteiro Dialogado
  h1 = doc.add_heading('1. Roteiro Pedagógico & Fala Dialogada', level=1)
  h1.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

  for linha in conteudo_detalhado.split('\n'):
      if not linha.strip():
          continue
      p_conteudo = doc.add_paragraph()
      p_conteudo.paragraph_format.space_after = Pt(6)
      partes = linha.split('**')
      for i, parte in enumerate(partes):
          r = p_conteudo.add_run(parte)
          r.font.name = 'Calibri'
          r.font.size = Pt(11)
          if i % 2 == 1:
              r.bold = True

  # Seção 2: Texto para o Quadro
  h2 = doc.add_heading('2. Esquema para Registro no Quadro (Lousa)', level=1)
  h2.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
  add_callout_box(
      doc,
      'TEXTO PARA O QUADRO DA AULA',
      texto_quadro,
      border_color='1B365D',
      bg_color='F0F4F8',
  )

  # Seção 3: Registro Oficial RCO
  h3 = doc.add_heading(
      '3. Síntese para Registro no RCO (Diário de Classe)', level=1
  )
  h3.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
  add_callout_box(
      doc,
      'REGISTRO DE CLASSE ONLINE (RCO)',
      registro_rco,
      border_color='27AE60',
      bg_color='EAFAF1',
  )

  # Salvar em buffer binário para download imediato
  buffer = io.BytesIO()
  doc.save(buffer)
  buffer.seek(0)
  return buffer


import time


def gerar_conteudo_gemini(prompt, api_key):
  """Realiza a chamada à Gemini API utilizando APENAS os modelos oficiais ativos

  (gemini-2.0-flash e gemini-1.5-flash) com suporte a retentativas e fallback.
  """
  if not api_key:
    return (
        None,
        '⚠️ Chave de API Gemini não inserida. Digite a sua API Key na barra'
        ' lateral.',
    )

  if not HAS_GENAI:
    return (
        None,
        '⚠️ A biblioteca `google-genai` não está instalada. Instale com `pip'
        ' install google-genai`.',
    )

  # Apenas modelos OFICIAIS ativos no Google AI Studio
  modelos_oficiais = [
      'gemini-2.0-flash',
      'gemini-1.5-flash',
      'gemini-1.5-flash-8b',
  ]

  client = genai.Client(api_key=api_key)
  ultimo_erro = ''

  for modelo in modelos_oficiais:
    # 1ª Tentativa: Com busca Google ativada
    try:
      response = client.models.generate_content(
          model=modelo,
          contents=prompt,
          config=types.GenerateContentConfig(
              tools=[{'google_search': {}}],
              temperature=0.7,
          ),
      )
      return response.text, None
    except Exception as e1:
      ultimo_erro = str(e1)
      time.sleep(1)

    # 2ª Tentativa: Sem busca (economiza cota se o motivo do 429 for a busca)
    try:
      response = client.models.generate_content(
          model=modelo,
          contents=prompt,
          config=types.GenerateContentConfig(temperature=0.7),
      )
      return response.text, None
    except Exception as e2:
      ultimo_erro = str(e2)
      time.sleep(1.5)

  # Se todas as tentativas falharem, exibe o erro exato retornado pela API
  if '429' in ultimo_erro or 'RESOURCE_EXHAUSTED' in ultimo_erro:
    return (
        None,
        '⚠️ Cota da chave temporariamente excedida (Erro 429). Aguarde 60'
        ' segundos antes de clicar novamente.',
    )
  elif 'API_KEY_INVALID' in ultimo_erro or '403' in ultimo_erro:
    return (
        None,
        '⚠️ Chave de API inválida. Verifique sua chave no Google AI Studio'
        ' (https://aistudio.google.com/).',
    )
  else:
    return None, f'Erro na chamada à Gemini API: {ultimo_erro}'
    
# ==============================================================================
# 2. CONFIGURAÇÃO E INTERFACE STREAMLIT
# ==============================================================================

st.set_page_config(
    page_title='Gerador Pedagógico CHSA - BNCC / CREP-PR',
    page_icon='📚',
    layout='wide',
)

st.title('📚 Plataforma de Gestão Pedagógica - CHSA & RCO')
st.markdown(
    '**Ciências Humanas e Sociais Aplicadas** | Integração BNCC, CREP-PR, IA'
    ' Gemini 3.5-Flash-Lite & DOCX'
)

# ==============================================================================
# CONFIGURAÇÃO DA BARRA LATERAL (SIDEBAR)
# ==============================================================================
st.sidebar.header("⚙️ Configurações & API")
api_key = st.sidebar.text_input(
    "Chave API Gemini (Google AI)",
    type="password",
    help="Insira sua chave do Google AI Studio"
)

# ==============================================================================
# 1. FUNÇÃO DE TESTE DE CONEXÃO (DEVE FICAR ANTES DA BARRA LATERAL)
# ==============================================================================
def testar_conexao_api(api_key):
  """Testa se a API Key está ativa e funcionando com o modelo oficial gemini-2.0-flash."""
  if not HAS_GENAI:
    return (
        False,
        '⚠️ A biblioteca `google-genai` não está instalada no ambiente.',
    )

  try:
    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model='gemini-2.0-flash',
        contents="Responda apenas 'OK'.",
        config=types.GenerateContentConfig(temperature=0.1),
    )
    if response.text:
      return (
          True,
          '✅ Conexão bem-sucedida com a Gemini API! (Modelo: gemini-2.0-flash)',
      )
    return False, '❌ A API não retornou resposta.'
  except Exception as e:
    erro_str = str(e)
    if '429' in erro_str or 'RESOURCE_EXHAUSTED' in erro_str:
      return (
          False,
          '⚠️ Chave válida, mas cota por minuto excedida (Erro 429). Aguarde'
          ' 60s.',
      )
    elif 'API_KEY_INVALID' in erro_str or '403' in erro_str or '400' in erro_str:
      return (
          False,
          '❌ API Key inválida. Verifique a chave gerada no Google AI Studio.',
      )
    else:
      return False, f'❌ Erro ao testar conexão: {erro_str[:120]}'


# ==============================================================================
# 2. BARRA LATERAL (SIDEBAR)
# ==============================================================================
st.sidebar.header('⚙️ Configurações & API')
api_key = st.sidebar.text_input(
    'Chave API Gemini (Google AI)',
    type='password',
    help='Insira sua chave do Google AI Studio',
)

if st.sidebar.button('🔍 Testar Conexão da API Key', use_container_width=True):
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
componente_sel = st.sidebar.selectbox(
    'Componente Curricular', ['História', 'Geografia', 'Filosofia', 'Sociologia']
)
ano_serie_sel = st.sidebar.selectbox(
    'Ano / Série',
    ['8º Ano (EF)', '1ª Série (EM)', '2ª Série (EM)', '3ª Série (EM)'],
)
trimestre_sel = st.sidebar.selectbox(
    'Trimestre', ['1º Trimestre', '2º Trimestre', '3º Trimestre']
)
# ==============================================================================
# 3. ABA 1: PLANO DE AULA & AULA DIALOGADA (COL1 E COL2)
# ==============================================================================
aba1, aba2, aba3, aba4 = st.tabs([
    '📖 Aba 1: Plano & Aula Dialogada',
    '📝 Aba 2: Avaliações & PAEE',
    '🏛️ Aba 3: Jogo POLIS',
    '🗓️ Aba 4: Projetos & Datas',
])

with aba1:
  st.subheader('📖 Gerador de Plano de Aula & Roteiro Dialogado com RCO')
  col1, col2 = st.columns([1, 1.2])

  with col1:
    st.markdown('### 📝 1. Definições da Aula')
    tema_aula = st.text_input(
        'Tema / Título da Aula',
        value='A Revolução Industrial e a Reorganização do Trabalho',
    )
    hab_codigo = st.text_input(
        'Código da Habilidade (BNCC / CREP)', value='EM13CHS401 / EF08HI03'
    )
    obj_conhecimento = st.text_area(
        'Objeto de Conhecimento',
        value=(
            'Mudanças no processo produtivo, pioneirismo inglês e emergência'
            ' da classe operária.'
        ),
    )
    duracao_min = st.slider('Duração da Aula (minutos)', 45, 100, 50)

    metodologia_pref = st.multiselect(
        'Metodologias Ativas e Recursos',
        [
            'Aula Dialogada',
            'Análise de Fontes Históricas/Mapas',
            'Debate em Grupos',
            'Estudo de Caso',
            'Pensamento Crítico',
        ],
        default=['Aula Dialogada', 'Análise de Fontes Históricas/Mapas'],
    )

    btn_gerar_aba1 = st.button(
        '🚀 Gerar Aula Dialogada & RCO (Gemini 3.5-Flash-Lite)',
        type='primary',
        use_container_width=True,
    )

  with col2:
    st.markdown('### 🗣️ 2. Roteiro Dialogado, Quadro & RCO')

    if btn_gerar_aba1:
      prompt_aba1 = f"""
            Atue como um professor especialista e excelente contador de histórias da rede pública do Paraná (Seed-PR).
            NÃO RESUMA A AULA. Escreva o ROTEIRO INTEGRAL E DETALHADO de uma aula de {duracao_min} minutos, frase por frase, exatamente como o professor deve falar em sala de aula, com linguagem leve, envolvente, acessível e cheia de curiosidades reais pesquisadas no Google.

            DADOS DA AULA:
            - Componente: {componente_sel} ({ano_serie_sel})
            - Trimestre: {trimestre_sel}
            - Tema: {tema_aula}
            - Habilidade: {hab_codigo}
            - Objeto de Conhecimento: {obj_conhecimento}
            - Metodologias: {', '.join(metodologia_pref)}

            REGRAS OBRIGATÓRIAS:
            1. Escreva o roteiro dividido por blocos de tempo (Abertura e Curiosidade; Explicação Dialogada Parte 1; Explicação Dialogada Parte 2; Debate/Investigação; Fechamento).
            2. Inclua NO MÍNIMO 12 falas longas e naturais do Professor (explicando conceitos com analogias do cotidiano dos jovens e dados reais).
            3. Após CADA pergunta do professor, escreva: 'Espaço para a resposta dos alunos: (Espera-se que...)'.
            4. Indique o momento exato de passar o esquema no quadro.

            Forneça a resposta dividida EXATAMENTE nestas 3 seções:

            ---SECAO1---
            ### 1. Roteiro Integral de Aula Dialogada (Frase a Frase)
            (Escreva aqui todas as falas longas do professor, as curiosidades/dados reais e os espaços de resposta dos alunos).

            ---SECAO2---
            ### 2. Texto para o Quadro (Esquema Sintético para a Lousa)
            (Escreva o resumo estruturado em tópicos claros para os alunos copiarem no caderno).

            ---SECAO3---
            ### 3. Registro RCO (Registro de Classe Online)
            (Forneça a síntese oficial objetiva, sem asteriscos, pronta para copiar e colar no RCO).
            """

      with st.spinner(
          'Conectando à Gemini API 3.5-Flash-Lite com Busca Google...'
      ):
        resposta_txt, erro = gerar_conteudo_gemini(prompt_aba1, api_key)

        if erro:
          st.warning(erro)
          st.info('💡 Exibindo estrutura de demonstração pré-carregada:')
          sec1 = (
              '**Momento Inicial (10 min)**: O professor exibe a imagem de uma'
              ' manufatura e de uma fábrica a vapor.\n\n**Diálogo'
              " Mediado**:\n• **[Professor]**: 'Pessoal, ao olhar para a fábrica"
              ' do século XIX, qual a principal diferença no ritmo de trabalho'
              " comparado ao campo?'\n• **[Alunos (Resposta Esperada)]**: 'No"
              ' campo dependia do sol e das estações. Na fábrica, quem dita o'
              " ritmo é a máquina e o relógio.'\n• **[Professor]**:"
              " 'Exatamente! Isso é a disciplina do tempo no capitalismo"
              ' industrial. E como ficavam as condições dos operários?'
              " **[Alunos (Resposta Esperada)]**: 'Trabalhavam muitas horas, em"
              " locais insalubres e recebendo baixos salários.'"
          )
          sec2 = (
              'REVOLUÇÃO INDUSTRIAL E O MUNDO DO TRABALHO\n1. Pioneirismo'
              ' Inglês: Carvão, ferro, capital acumulado e cercamentos.\n2.'
              ' Mudança no Processo: Manufatura ➔ Maquinofatura.\n3. Nova'
              ' Estrutura Social: Burguesia Industrial vs. Proletariado'
              ' Operário.\n4. Resistência Operária: Ludismo e Cartismo.'
          )
          sec3 = (
              'Desenvolvimento do conteúdo sobre a Revolução Industrial,'
              ' abordando o pioneirismo inglês, a transição da manufatura para'
              ' a maquinofatura, a introdução da disciplina fabril e as'
              ' primeiras formas de organização operária.'
          )
        else:
          partes = resposta_txt.split('---SECAO')
          sec1 = (
              partes[1].replace('1---', '').strip()
              if len(partes) > 1
              else resposta_txt
          )
          sec2 = (
              partes[2].replace('2---', '').strip()
              if len(partes) > 2
              else 'Texto do quadro gerado.'
          )
          sec3 = (
              partes[3].replace('3---', '').strip()
              if len(partes) > 3
              else 'Registro RCO gerado.'
          )

        st.session_state['aba1_sec1'] = sec1
        st.session_state['aba1_sec2'] = sec2
        st.session_state['aba1_sec3'] = sec3

    if 'aba1_sec1' in st.session_state:
      st.markdown('#### 💬 Fala do Professor & Resposta Esperada')
      st.markdown(st.session_state['aba1_sec1'])

      st.markdown('#### 📌 Texto para o Quadro')
      st.code(st.session_state['aba1_sec2'], language='markdown')

      st.markdown('#### 📝 Registro RCO (Pronto para copiar)')
      st.success(st.session_state['aba1_sec3'])

      docx_bytes = criar_docx_profissional(
          titulo=tema_aula,
          disciplina=componente_sel,
          ano_serie=ano_serie_sel,
          trimestre=trimestre_sel,
          habilidade=hab_codigo,
          objeto=obj_conhecimento,
          conteudo_detalhado=st.session_state['aba1_sec1'],
          texto_quadro=st.session_state['aba1_sec2'],
          registro_rco=st.session_state['aba1_sec3'],
      )

      st.download_button(
          label='📥 Baixar Plano Completo em .DOCX Profissional',
          data=docx_bytes,
          file_name=f'Plano_Aula_{componente_sel}_{ano_serie_sel}.docx',
          mime=(
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
          ),
          use_container_width=True,
      )
    else:
      st.info(
          '👈 Preencha as definições na Coluna 1 e clique em "Gerar Aula'
          ' Dialogada" para visualizar o roteiro.'
      )

# ==============================================================================
# 4. ABA 2: AVALIAÇÕES & ADAPTAÇÕES PAEE
# ==============================================================================
with aba2:
  st.subheader('📝 Gerador de Avaliações Alinhadas & Adaptações PAEE')
  st.markdown(
      'Crie instrumentos avaliativos padronizados e adaptados para o'
      ' Atendimento Educacional Especializado (PAEE).'
  )

  col_av1, col_av2 = st.columns([1, 1])

  with col_av1:
    st.markdown('### 📄 Configuração da Avaliação Regular')
    tipo_av = st.selectbox(
        'Tipo de Avaliação',
        [
            'Formativa / Atividade Integrada',
            'Sumativa / Prova Trimestral',
            'Diagnóstica',
        ],
    )
    num_objetivas = st.slider(
        'Número de Questões Objetivas (Múltipla Escolha)', 1, 5, 3
    )
    num_discursivas = st.slider('Número de Questões Discursivas', 1, 4, 2)
    nivel_dificuldade = st.select_slider(
        'Nível de Complexidade Cognitiva',
        options=[
            'Fácil (Compreensão)',
            'Médio (Análise)',
            'Avançado (Síntese/Avaliação)',
        ],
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
    )
    estrategias_paee = st.text_area(
        'Estratégias Específicas Adicionais',
        value=(
            'Usar apoio visual, frases curtas, destacar palavras-chave em'
            ' negrito e evitar ambiguidades.'
        ),
    )

  btn_gerar_aba2 = st.button(
      '🚀 Gerar Avaliação Regular e Versão Adaptada PAEE', type='primary'
  )

  if btn_gerar_aba2:
    prompt_aba2 = f"""
        Elabore um instrumento de avaliação completo sobre {tema_aula} ({componente_sel} - {ano_serie_sel}) alinhado à habilidade {hab_codigo}.
        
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

# ==============================================================================
# 5. ABA 3: JOGO POLIS (GAMIFICAÇÃO PEDAGÓGICA INTERATIVA)
# ==============================================================================
with aba3:
  st.subheader(
      '🏛️ Jogo POLIS: Simulação & Tomada de Decisão em Ciências Humanas'
  )
  st.markdown(
      'Um jogo educativo gamificado onde os estudantes assumem o papel de'
      ' conselheiros da **Polis (Cidade-Estado)** e tomam decisões históricas,'
      ' políticas e éticas.'
  )

  if 'polis_pontos' not in st.session_state:
    st.session_state['polis_pontos'] = 100
    st.session_state['polis_cidadania'] = 75
    st.session_state['polis_ambiente'] = 80
    st.session_state['polis_rodada'] = 1

  col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)
  col_stat1.metric(
      '💰 Tesouro da Polis', f"{st.session_state['polis_pontos']} moedas"
  )
  col_stat2.metric(
      '👥 Índice de Cidadania', f"{st.session_state['polis_cidadania']}%"
  )
  col_stat3.metric(
      '🌿 Sustentabilidade', f"{st.session_state['polis_ambiente']}%"
  )
  col_stat4.metric('🔄 Rodada Atual', f"Nível {st.session_state['polis_rodada']}")

  st.markdown('---')
  st.markdown('### 📜 Dilema Histórico-Social da Rodada:')

  dilemas = [
      {
          'titulo': (
              'A Instalação das Primeiras Fábricas e a Poluição dos Rios (Século'
              ' XIX)'
          ),
          'contexto': (
              'Empresários industriais querem construir fábricas na margem do'
              ' rio principal da cidade. Isso trará empregos, mas destruirá a'
              ' água da comunidade agrícola.'
          ),
          'opcaoA': (
              'Permitir as fábricas sem restrições ambientais (Aumenta'
              ' Tesouro, Reduz Sustentabilidade).'
          ),
          'opcaoB': (
              'Exigir regulamentação e jornada máxima de 8h para proteger a'
              ' população (Aumenta Cidadania).'
          ),
          'efeitoA': (-15, +30, -25),
          'efeitoB': (+15, -10, +10),
      },
      {
          'titulo': 'A Votação da Lei de Emancipação e Direitos Fundamentais',
          'contexto': (
              'Um grupo de cidadãos exige a ampliação do direito de voto para'
              ' trabalhadores e mulheres e a libertação de todos os'
              ' escravizados.'
          ),
          'opcaoA': (
              'Aprovar a reforma cidadã completa (Aumenta Cidadania ao'
              ' máximo).'
          ),
          'opcaoB': (
              'Manter o voto censitário limitado aos proprietários de terras'
              ' (Status Quo).'
          ),
          'efeitoA': (+30, -5, +5),
          'efeitoB': (-20, +15, -10),
      },
  ]

  idx_dilema = (st.session_state['polis_rodada'] - 1) % len(dilemas)
  dilema_atual = dilemas[idx_dilema]

  st.markdown(f"#### 🏛️ {dilema_atual['titulo']}")
  st.write(dilema_atual['contexto'])

  col_optA, col_optB = st.columns(2)

  with col_optA:
    if st.button(f"Opção A: {dilema_atual['opcaoA']}", use_container_width=True):
      eff_cid, eff_pts, eff_amb = dilema_atual['efeitoA']
      st.session_state['polis_cidadania'] = max(
          0, min(100, st.session_state['polis_cidadania'] + eff_cid)
      )
      st.session_state['polis_pontos'] += eff_pts
      st.session_state['polis_ambiente'] = max(
          0, min(100, st.session_state['polis_ambiente'] + eff_amb)
      )
      st.session_state['polis_rodada'] += 1
      st.rerun()

  with col_optB:
    if st.button(f"Opção B: {dilema_atual['opcaoB']}", use_container_width=True):
      eff_cid, eff_pts, eff_amb = dilema_atual['efeitoB']
      st.session_state['polis_cidadania'] = max(
          0, min(100, st.session_state['polis_cidadania'] + eff_cid)
      )
      st.session_state['polis_pontos'] += eff_pts
      st.session_state['polis_ambiente'] = max(
          0, min(100, st.session_state['polis_ambiente'] + eff_amb)
      )
      st.session_state['polis_rodada'] += 1
      st.rerun()

  if st.button('🔄 Reiniciar Simulação POLIS'):
    st.session_state['polis_pontos'] = 100
    st.session_state['polis_cidadania'] = 75
    st.session_state['polis_ambiente'] = 80
    st.session_state['polis_rodada'] = 1
    st.rerun()

# ==============================================================================
# 6. ABA 4: PROJETOS INTERDISCIPLINARES & DATAS COMEMORATIVAS
# ==============================================================================
with aba4:
  st.subheader('🗓️ Gerador de Projetos Interdisciplinares & Datas Comemorativas')
  st.markdown(
      'Desenvolva projetos pedagógicos alinhados aos Temas Contemporâneos'
      ' Transversais da BNCC e ao calendário escolar.'
  )

  col_proj1, col_proj2 = st.columns([1, 1])

  with col_proj1:
    tema_proj = st.selectbox(
        'Selecione o Tema Transversal ou Data Comemorativa:',
        [
            (
                '20 de Novembro - Dia Nacional da Consciência Negra (Lei'
                ' 10.639/03)'
            ),
            'Semana do Meio Ambiente e Justiça Climática (ODS 13)',
            'Combate ao Bullying e Cultura da Paz na Escola (Lei 13.185/15)',
            '19 de Dezembro - Emancipação Política do Paraná (História Regional)',
            '8 de Março - História das Lutas das Mulheres e Igualdade de Gênero',
        ],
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
    )
    duracao_proj = st.radio(
        'Duração Estimada do Projeto:',
        ['1 Semana (Curto)', '1 Mês (Médio Prazo)', 'Trimestral'],
        horizontal=True,
    )

  btn_gerar_proj = st.button(
      '🚀 Gerar Projeto Interdisciplinar Completo', type='primary'
  )

  if btn_gerar_proj:
    prompt_aba4 = f"""
        Crie um Projeto Pedagógico Interdisciplinar completo para o tema: {tema_proj}.
        - Componentes envolvidos: {', '.join(componentes_envolvidos)}
        - Produto final: {produto_final}
        - Duração: {duracao_proj}
        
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
