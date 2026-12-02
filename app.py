import streamlit as st
import pandas as pd
import os, io, re, requests, feedparser
from datetime import datetime
from docx import Document
from docx.shared import Inches
from google import genai
from youtube_transcript_api import YouTubeTranscriptApi

st.set_page_config(page_title="Gerador Pedagógico Seed-PR", page_icon="📚", layout="wide")

def gerar_planilha_modelo():
    buffer = io.BytesIO()
    df_plan = pd.DataFrame([
        {"Disciplina": "História", "Ano_Serie": "8º Ano", "Trimestre": "1º Trimestre", "Tema": "Revoluções Burguesas", "Conteudo": "Revolução Industrial e suas consequências sociais", "Objetivo": "Analisar os impactos da mecanização e das condições de trabalho na Inglaterra do século XVIII (EF08HI03)."},
        {"Disciplina": "História", "Ano_Serie": "9º Ano", "Trimestre": "2º Trimestre", "Tema": "Era Vargas", "Conteudo": "O Estado Novo e a propaganda política (DIP)", "Objetivo": "Compreender os mecanismos de controle social, censura e trabalhismo durante o governo Vargas (EF09HI06)."},
        {"Disciplina": "Filosofia", "Ano_Serie": "2º Ano", "Trimestre": "1º Trimestre", "Tema": "Teoria do Conhecimento", "Conteudo": "Racionalismo e Empirismo (Descartes e Locke)", "Objetivo": "Diferenciar as fontes do conhecimento humano segundo a tradição racionalista e empirista."},
        {"Disciplina": "Sociologia", "Ano_Serie": "2º Ano", "Trimestre": "2º Trimestre", "Tema": "Trabalho e Sociedade", "Conteudo": "Precarização do trabalho e uberização", "Objetivo": "Analisar as transformações contemporâneas no mundo do trabalho e os impactos nos direitos sociais."}
    ])
    df_pei = pd.DataFrame([
        {"Turma": "8º Ano B", "Condicao_Laudo": "TEA Nível 1", "Estrategias_PEI_PDI": "Enunciados curtos e diretos, evitar duplo sentido, previsibilidade da rotina e apoio visual."},
        {"Turma": "9º Ano A", "Condicao_Laudo": "TDAH", "Estrategias_PEI_PDI": "Dividir a aula em blocos de 15 minutos, destacar palavras-chave em negrito e dar função prática nas dinâmicas."},
        {"Turma": "2º Ano B", "Condicao_Laudo": "Deficiência Intelectual", "Estrategias_PEI_PDI": "Focar no conceito central, usar associação visual e reduzir alternativas de prova para 3 opções."}
    ])
    df_pod = pd.DataFrame([{"Nome_Podcast": "História em Meia Hora", "Area": "História", "Link_RSS": "https://anchor.fm"}])
    df_yt = pd.DataFrame([{"Nome_Canal": "Parabólica", "Area": "Humanas", "Link_Canal": "https://youtube.com"}])
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_plan.to_excel(writer, sheet_name="Planejamento", index=False)
        df_pei.to_excel(writer, sheet_name="Inclusao_PEI_PDI", index=False)
        df_pod.to_excel(writer, sheet_name="Podcasts", index=False)
        df_yt.to_excel(writer, sheet_name="YouTube", index=False)
    buffer.seek(0)
    return buffer

def buscar_rss(url_rss, termo):
    try:
        feed = feedparser.parse(url_rss)
        achados = [f"Episódio: {e.title}\nResumo: {e.get('summary', '')[:350]}" for e in feed.entries[:30] if termo.lower() in e.title.lower() or termo.lower() in e.get('summary', '').lower()]
        return "\n\n".join(achados[:2]) if achados else "Nenhum episódio encontrado com esse termo."
    except Exception as e:
        return f"Erro RSS: {e}"

def buscar_yt(url_video):
    try:
        m = re.search(r"(?:v=|\/)([0-9A-Za-z_-]{11}).*", url_video)
        if not m: return ""
        tr = YouTubeTranscriptApi.get_transcript(m.group(1), languages=['pt', 'pt-BR'])
        return " ".join([t['text'] for t in tr])[:4000]
    except Exception as e:
        return f"Erro legenda YouTube: {e}"

def criar_docx(titulo, texto, img_bytes=None):
    doc = Document()
    doc.add_heading(titulo, level=1)
    if img_bytes:
        doc.add_picture(io.BytesIO(img_bytes), width=Inches(4.5))
    for linha in texto.split("\n"):
        l = linha.replace("**", "").replace("###", "").strip()
        if l: doc.add_paragraph(l)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf
with st.sidebar:
    st.header("⚙️ Configurações & Base")
    api_key = st.text_input("Chave API Gemini", type="password", value=st.secrets.get("GEMINI_API_KEY", ""))
    st.download_button("📥 Baixar Planilha Modelo", gerar_planilha_modelo(), "Base_Gerador_Aulas.xlsx")
    arquivo_planilha = st.file_uploader("Subir sua Planilha (.xlsx)", type=["xlsx"])
    
    df_plan, df_pei, df_pod = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    if arquivo_planilha:
        xls = pd.ExcelFile(arquivo_planilha)
        if "Planejamento" in xls.sheet_names: df_plan = pd.read_excel(xls, "Planejamento")
        if "Inclusao_PEI_PDI" in xls.sheet_names: df_pei = pd.read_excel(xls, "Inclusao_PEI_PDI")
        if "Podcasts" in xls.sheet_names: df_pod = pd.read_excel(xls, "Podcasts")

st.title("📚 Gerador Pedagógico Inteligente (Seed-PR)")
aba1, aba2, aba3 = st.tabs(["📝 Plano de Aula & RCO", "📄 Avaliações & Adaptação PAEE", "🏛️ Jogo POLIS (Missões & Gazeta)"])

with aba1:
    col1, col2 = st.columns([1, 1.3])
    with col1:
        disc = st.selectbox("Disciplina", ["História", "Filosofia", "Sociologia", "Outra"])
        serie = st.selectbox("Ano / Série", ["8º Ano", "9º Ano", "1º Ano EM", "2º Ano EM", "3º Ano EM"])
        trim = st.selectbox("Trimestre", ["1º Trimestre", "2º Trimestre", "3º Trimestre"])
        aulas = st.number_input("Nº de Aulas", 1, 10, 2)
        
        tema_padrao, cont_padrao, obj_padrao = "", "", ""
        if not df_plan.empty:
            filtro = df_plan[(df_plan["Disciplina"] == disc) & (df_plan["Ano_Serie"] == serie)]
            if not filtro.empty:
                sel = st.selectbox("Puxar da Planilha:", filtro["Conteudo"].tolist())
                linha = filtro[filtro["Conteudo"] == sel].iloc[0]
                tema_padrao, cont_padrao, obj_padrao = linha["Tema"], linha["Conteudo"], linha["Objetivo"]
        
        tema = st.text_input("Tema", value=tema_padrao)
        conteudo = st.text_input("Conteúdo Específico", value=cont_padrao)
        objetivo = st.text_area("Objetivo (BNCC/CREP)", value=obj_padrao, height=70)
        contexto = st.text_area("Contexto da Turma", placeholder="Ex: Turma agitada, dificuldade de leitura, aula na TV Multimídia...")
        
        st.subheader("♿ Inclusão & PEI/PDI")
        laudos = st.multiselect("Condições na turma:", ["TEA (Autismo)", "TDAH", "Deficiência Intelectual (DI)", "Dislexia / Baixa Visão"])
        pei_txt = ""
        if not df_pei.empty:
            turma_pei = st.selectbox("Puxar PEI cadastrado:", ["Nenhum"] + df_pei["Turma"].tolist())
            if turma_pei != "Nenhum":
                pei_txt = df_pei[df_pei["Turma"] == turma_pei].iloc[0]["Estrategias_PEI_PDI"]
        pei_manual = st.text_area("Observações específicas do PEI/PDI:", value=pei_txt, height=60)
        
        st.subheader("🎧 Mídia, Atualidades & POLIS")
        usar_polis = st.checkbox("Integrar Gamificação POLIS nesta aula")
        buscar_atualidades = st.checkbox("Incluir curiosidades e atualidades confiáveis")
        yt_link = st.text_input("Link vídeo YouTube (ex: Parabólica) para extrair conteúdo:")
        pod_termo = st.text_input("Buscar episódio Podcast (História em Meia Hora) por termo:")
        img_upload = st.file_uploader("Anexar imagem/charge para o Word (opcional)", type=["png", "jpg", "jpeg"])

    with col2:
        if st.button("✨ Gerar Plano de Aula Completo", type="primary", use_container_width=True):
            if not api_key or not conteudo:
                st.warning("Preencha a Chave API na barra lateral e o Conteúdo da aula.")
            else:
                with st.spinner("Consultando fontes e estruturando aula..."):
                    extras = ""
                    if yt_link: extras += f"\nCONTEÚDO VÍDEO YOUTUBE:\n{buscar_yt(yt_link)}\n"
                    if pod_termo: extras += f"\nPODCAST HISTÓRIA EM MEIA HORA:\n{buscar_rss('https://anchor.fm', pod_termo)}\n"
                    if buscar_atualidades: extras += "\nInclua 1 ou 2 fatos/curiosidades reais e confiáveis para a problematização inicial.\n"
                    
                    paradigma = "Foco em letramento, leitura guiada, glossário de 4 palavras e escrita estruturada." if "8º" in serie or "9º" in serie else "Foco em pensamento crítico na era da IA, investigação, debate socrático e análise de argumentos."
                    prompt = f"""Atue como professor da rede pública do Paraná (Seed-PR). Crie um plano de aula dialogado e acessível.
                    Disciplina: {disc} | Série: {serie} | Trimestre: {trim} | Aulas: {aulas}
                    Tema: {tema} | Conteúdo: {conteudo} | Objetivo: {objetivo} | Contexto: {contexto}
                    Paradigma Pedagógico: {paradigma}
                    Inclusão ({laudos}): {pei_manual}
                    {'Incluir dinâmica do jogo de Cidades-Estado POLIS (ECO/SOC/POL) e criar a Missão pronta ao final.' if usar_polis else ''}
                    {extras}
                    Separe a resposta exatamente em duas partes:
                    === TEXTO RCO ===
                    (Resumo limpo, sem asteriscos, pronto para colar no RCO)
                    === PLANO COMPLETO ===
                    (1. Objetivos/Conteúdos; 2. Curiosidade/Problematização; 3. Encaminhamento Dialogado em 3 momentos; 4. Metodologia Ativa custo zero; 5. Recursos; 6. Avaliação; 7. Adaptação PAEE)"""
                    
                    client = genai.Client(api_key=api_key.strip())
                    resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt).text
                    partes = resp.split("=== PLANO COMPLETO ===")
                    rco_txt = partes[0].replace("=== TEXTO RCO ===", "").strip()
                    plano_txt = partes[1].strip() if len(partes) > 1 else resp
                    
                    st.subheader("📋 Texto Pronto para o RCO")
                    st.code(rco_txt, language=None)
                    st.subheader("📖 Plano de Aula Detalhado")
                    st.markdown(plano_txt)
                    img_b = img_upload.read() if img_upload else None
                    st.download_button("📄 Baixar Plano em Word (.docx)", criar_docx(f"Plano de Aula - {conteudo}", plano_txt, img_b), f"Plano_{serie}.docx")

with aba2:
    st.subheader("📝 Gerador de Atividades e Avaliações (Regular + Adaptada PAEE)")
    conteudos_avaliacao = st.text_area("Cole ou liste os conteúdos estudados que entrarão na atividade:")
    serie_av = st.selectbox("Série da Avaliação:", ["8º Ano", "9º Ano", "1º Ano EM", "2º Ano EM", "3º Ano EM"], key="av_s")
    adaptar_av = st.checkbox("Gerar também a versão Adaptada (TEA / TDAH / DI - enunciados curtos, 3 alternativas)")
    if st.button("Gerar Avaliação e Gabarito"):
        if api_key and conteudos_avaliacao:
            with st.spinner("Elaborando questões..."):
                client = genai.Client(api_key=api_key.strip())
                p_av = f"Crie uma avaliação com 5 questões (múltipla escolha e discursiva) + Gabarito Comentado para {serie_av} sobre: {conteudos_avaliacao}. Linguagem acessível e contextualizada. {'Ao final, crie uma VERSÃO ADAPTADA PAEE das mesmas questões com enunciados diretos e 3 alternativas.' if adaptar_av else ''}"
                res_av = client.models.generate_content(model="gemini-3.5-flash-lite", contents=p_av).text
                st.markdown(res_av)
                st.download_button("📄 Baixar Avaliação em Word", criar_docx("Avaliação", res_av), "Avaliacao.docx")

with aba3:
    st.subheader("🏛️ Estúdio de Gamificação POLIS (Glide)")
    tipo_polis = st.radio("O que deseja gerar?", ["Nova Missão (Dilema + Opções A/B)", "Edição da Gazeta da Pólis (Consequências)", "Avaliar Justificativa de Casus Belli / Acordo"])
    entrada_polis = st.text_area("Informe o tema curricular/filósofo (para Missão) ou a escolha/justificativa da turma:")
    if st.button("Gerar Conteúdo POLIS"):
        if api_key and entrada_polis:
            with st.spinner("Consultando o Conselho da Pólis..."):
                client = genai.Client(api_key=api_key.strip())
                p_pol = f"Você é o narrador do jogo educativo POLIS (Cidades-Estado com indicadores ECO, SOC, POL). Tarefa: {tipo_polis}. Baseado em: {entrada_polis}. Use pensadores da Filosofia/Sociologia/História e entregue o texto pronto para colar no app Glide."
                res_pol = client.models.generate_content(model="gemini-3.5-flash-lite", contents=p_pol).text
                st.markdown(res_pol)
