import streamlit as st
import pandas as pd
import os, io, re, requests, feedparser
from docx import Document
from docx.shared import Inches
from google import genai
from google.genai import types
from youtube_transcript_api import YouTubeTranscriptApi

st.set_page_config(page_title="Gerador Pedagógico Seed-PR", page_icon="📚", layout="wide")

@st.cache_data
def carregar_bases():
    plan = pd.read_csv("planejamento_anual.csv") if os.path.exists("planejamento_anual.csv") else pd.DataFrame()
    crep_hi = pd.read_csv("crep_pr_historia_anos_finais_2025.csv") if os.path.exists("crep_pr_historia_anos_finais_2025.csv") else pd.DataFrame()
    crep_em = pd.read_csv("crep_pr_humanas_em.csv", sep=";") if os.path.exists("crep_pr_humanas_em.csv") else pd.DataFrame()
    bncc_ef = pd.read_csv("habilidades-ef.csv") if os.path.exists("habilidades-ef.csv") else pd.DataFrame()
    bncc_em = pd.read_csv("habilidades-em.csv") if os.path.exists("habilidades-em.csv") else pd.DataFrame()
    return plan, crep_hi, crep_em, bncc_ef, bncc_em

df_plan, df_crep_hi, df_crep_em, df_bncc_ef, df_bncc_em = carregar_bases()

def cruzar_curriculo(disciplina, serie, trimestre, conteudo, objetivo):
    codigos = re.findall(r"(EF\d{2}[A-Z]{2}\d{2}|EM13[A-Z]{3}\d{3})", f"{conteudo} {objetivo}")
    palavras = [p.lower() for p in re.findall(r"\w{5,}", f"{conteudo} {objetivo}")][:4]
    achados = []

    if "Ano" in serie and "EM" not in serie and not df_crep_hi.empty:
        sub = df_crep_hi[df_crep_hi["Ano"].str.lower() == serie.lower()]
        for _, r in sub.iterrows():
            txt = f"{r['Codigo_BNCC']} {r['Habilidade']} {r['Objetos_Conhecimento_PR']}".lower()
            if any(c.lower() in txt for c in codigos) or any(p in txt for p in palavras):
                achados.append(f"[CREP-PR] {r['Codigo_BNCC']}: {r['Habilidade']} | Objetos PR: {r['Objetos_Conhecimento_PR']}")
                codigos.append(r['Codigo_BNCC'])

    if "EM" in serie and not df_crep_em.empty:
        sub = df_crep_em[df_crep_em["Componente"].str.lower() == disciplina.lower()]
        for _, r in sub.iterrows():
            txt = f"{r['Codigo_Habilidade']} {r['Objeto_Conhecimento']} {r['Objetivo_Aprendizagem']}".lower()
            if any(c.lower() in txt for c in codigos) or any(p in txt for p in palavras):
                achados.append(f"[CREP-PR EM] {r['Codigo_Habilidade']}: {r['Objetivo_Aprendizagem']} | Objetos: {r['Objeto_Conhecimento']}")
                codigos.append(r['Codigo_Habilidade'])

    base_bncc = df_bncc_em if "EM" in serie else df_bncc_ef
    if not base_bncc.empty and codigos:
        for c in set(codigos):
            m = base_bncc[base_bncc["codigo"] == c]
            for _, r in m.iterrows():
                achados.append(f"[BNCC Oficial] {r['codigo']}: {r['texto']}")

    return "\n".join(list(dict.fromkeys(achados))[:5]) or "Alinhamento geral conforme currículo estadual."

def buscar_rss(url_rss, termo):
    try:
        feed = feedparser.parse(url_rss)
        achados = [f"Episódio: {e.title}\nResumo: {e.get('summary', '')[:350]}" for e in feed.entries[:30] if termo.lower() in e.title.lower() or termo.lower() in e.get('summary', '').lower()]
        return "\n\n".join(achados[:2]) if achados else "Nenhum episódio encontrado."
    except Exception as e:
        return f"Erro RSS: {e}"

def buscar_yt(url_video):
    try:
        m = re.search(r"(?:v=|\/)([0-9A-Za-z_-]{11}).*", url_video)
        if not m: return ""
        tr = YouTubeTranscriptApi.get_transcript(m.group(1), languages=['pt', 'pt-BR'])
        return " ".join([t['text'] for t in tr])[:4000]
    except Exception as e:
        return f"Erro legenda: {e}"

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
    st.success(f"📊 Bases carregadas: {len(df_plan)} aulas no planejamento.")
    arquivo_pei = st.file_uploader("Subir PEI/PDI da turma (.xlsx/.csv - opcional)", type=["xlsx", "csv"])

st.title("📚 Gerador Pedagógico Inteligente (Seed-PR)")
aba1, aba2, aba3 = st.tabs(["📝 Plano de Aula & RCO", "📄 Avaliações & Adaptação PAEE", "🏛️ Jogo POLIS (Missões & Gazeta)"])

with aba1:
    col1, col2 = st.columns([1, 1.3])
    with col1:
        disc = st.selectbox("Disciplina", ["História", "Filosofia", "Sociologia", "Geografia"])
        serie = st.selectbox("Ano / Série", ["8º Ano", "9º Ano", "1ª Série EM", "2ª Série EM", "3ª Série EM"])
        trim = st.selectbox("Trimestre", ["1º Trimestre", "2º Trimestre", "3º Trimestre"])
        aulas = st.number_input("Nº de Aulas", 1, 10, 2)

        aula_sel, cont_padrao, obj_padrao = "", "", ""
        if not df_plan.empty:
            serie_busca = serie.replace(" EM", "")
            filtro = df_plan[(df_plan["Disciplina"].str.lower() == disc.lower()) &
                             (df_plan["Ano_Serie"].str.lower() == serie_busca.lower()) &
                             (df_plan["Trimestre"].str.lower() == trim.lower())]
            if not filtro.empty:
                opcoes = [f"{r['Aula_Dia']} - {r['Conteudo']}" for _, r in filtro.iterrows()]
                escolha = st.selectbox("📅 Selecione a Aula do Dia (Planejamento Seed):", opcoes)
                idx = opcoes.index(escolha)
                linha = filtro.iloc[idx]
                aula_sel, cont_padrao, obj_padrao = linha["Aula_Dia"], linha["Conteudo"], linha["Objetivo"]
            else:
                st.info("Nenhuma aula cadastrada para este filtro específico no CSV; preencha abaixo ou amplie o planejamento.")

        conteudo = st.text_input("Conteúdo Específico", value=cont_padrao)
        objetivo = st.text_area("Objetivo de Aprendizagem", value=obj_padrao, height=70)

        if conteudo:
            alinhamento_oficial = cruzar_curriculo(disc, serie, trim, conteudo, objetivo)
            with st.expander("🔍 Habilidades BNCC & CREP vinculadas automaticamente", expanded=True):
                st.caption(alinhamento_oficial)
        else:
            alinhamento_oficial = ""

        contexto = st.text_area("Contexto da Turma", placeholder="Ex: Turma agitada, dificuldade de leitura, aula na TV Multimídia...")

        st.subheader("♿ Inclusão & PEI/PDI")
        laudos = st.multiselect("Condições na turma:", ["TEA (Autismo)", "TDAH", "Deficiência Intelectual (DI)", "Dislexia / Baixa Visão"])
        pei_manual = st.text_area("Diretrizes do PEI/PDI:", height=60)

        st.subheader("🔬 Modo Investigador, Mídia & POLIS")
        modo_investigador = st.checkbox("🔍 Ativar Modo Investigador (Buscar notícias e dados reais atuais)", value=True)
        usar_polis = st.checkbox("🏛️ Integrar Gamificação POLIS nesta aula")
        yt_link = st.text_input("Link vídeo YouTube (ex: Parabólica):")
        pod_termo = st.text_input("Buscar episódio Podcast (História em Meia Hora):")
        img_upload = st.file_uploader("Anexar imagem/charge para o Word", type=["png", "jpg", "jpeg"])

    with col2:
        if st.button("✨ Gerar Plano de Aula Completo", type="primary", use_container_width=True):
            if not api_key or not conteudo:
                st.warning("Preencha a Chave API e o Conteúdo da aula.")
            else:
                with st.spinner("Cruzando BNCC/CREP, buscando dados reais e montando aula..."):
                    extras = ""
                    if yt_link: extras += f"\nVÍDEO YOUTUBE:\n{buscar_yt(yt_link)}\n"
                    if pod_termo: extras += f"\nPODCAST HISTÓRIA EM MEIA HORA:\n{buscar_rss('https://anchor.fm', pod_termo)}\n"

                    investigador_txt = """
                    MODO INVESTIGADOR ATIVO (DADOS REAIS E ATUALIDADES):
                    - Pesquise notícias recentes, pesquisas ou dados estatísticos reais e confiáveis (IBGE, IPEA, Agência Brasil, Nexo, BBC, Scielo) ligados ao tema.
                    - Crie um 'DOSSIÊ DE INVESTIGAÇÃO' para os alunos analisarem como investigadores (com fontes citadas e perguntas de checagem/interpretação).
                    """ if modo_investigador else ""

                    paradigma = "Anos Finais: foco em letramento, leitura guiada, glossário inicial de 4 palavras e escrita estruturada." if "8º" in serie or "9º" in serie else "Ensino Médio (Era da IA): foco em pensamento crítico, investigação, análise de vieses, debate socrático e protagonismo."

                    prompt = f"""Atue como professor especialista da rede pública do Paraná (Seed-PR). Crie um plano de aula dialogado e acessível.
                    Disciplina: {disc} | Série: {serie} | Trimestre: {trim} | Aula: {aula_sel} | Nº Aulas: {aulas}
                    Conteúdo: {conteudo} | Objetivo: {objetivo} | Contexto: {contexto}
                    ALINHAMENTO OFICIAL (BNCC E CREP-PR):
                    {alinhamento_oficial}
                    Paradigma: {paradigma}
                    Inclusão ({laudos}): {pei_manual}
                    {investigador_txt}
                    {'Incluir dinâmica do jogo POLIS (ECO/SOC/POL) e criar a Missão pronta ao final.' if usar_polis else ''}
                    {extras}
                    Separe a resposta exatamente em duas partes:
                    === TEXTO RCO ===
                    (Resumo limpo, sem asteriscos, com códigos BNCC/CREP, pronto para colar no RCO)
                    === PLANO COMPLETO ===
                    (1. Objetivos e Habilidades BNCC/CREP; 2. Dossiê Investigador / Atualidades Reais; 3. Encaminhamento Dialogado em 3 momentos; 4. Metodologia Ativa custo zero; 5. Recursos; 6. Avaliação; 7. Adaptação PAEE)"""

