import streamlit as st
import pandas as pd
import os, io, re, requests, feedparser
from docx import Document
from docx.shared import Inches
from google import genai
from youtube_transcript_api import YouTubeTranscriptApi

st.set_page_config(page_title="Gerador Pedagógico Seed-PR", page_icon="📚", layout="wide")

@st.cache_data
def carregar_bases():
    plan = pd.read_csv("planejamento_anual.csv") if os.path.exists("planejamento_anual.csv") else pd.DataFrame()
    crep_em = pd.read_csv("crep_pr_humanas_em.csv", sep=";") if os.path.exists("crep_pr_humanas_em.csv") else pd.DataFrame()
    crep_ef = pd.read_csv("crep_pr_historia_anos_finais_2025.csv") if os.path.exists("crep_pr_historia_anos_finais_2025.csv") else pd.DataFrame()
    bncc_ef = pd.read_csv("habilidades-ef.csv") if os.path.exists("habilidades-ef.csv") else pd.DataFrame()
    bncc_em = pd.read_csv("habilidades-em.csv") if os.path.exists("habilidades-em.csv") else pd.DataFrame()
    return plan, crep_em, crep_ef, bncc_ef, bncc_em

df_plan_anual, df_crep_em, df_crep_ef, df_bncc_ef, df_bncc_em = carregar_bases()

def cruzar_bncc_crep(disc, serie, trim, conteudo, objetivo):
    achados = []
    palavras = [p.lower() for p in re.findall(r'\w+', f"{conteudo} {objetivo}") if len(p) > 4]
    if "Ano" in serie:
        if not df_crep_ef.empty:
            f = df_crep_ef[(df_crep_ef["Ano"].str.lower() == serie.lower()) & (df_crep_ef["Trimestre"].str.lower() == trim.lower())]
            for _, r in f.iterrows():
                if any(p in str(r["Objetos_Conhecimento_PR"]).lower() or p in str(r["Habilidade"]).lower() for p in palavras):
                    achados.append(f"• [CREP-PR / {r['Codigo_BNCC']}]: {r['Habilidade']} (Objeto: {r['Objetos_Conhecimento_PR']})")
    else:
        if not df_crep_em.empty:
            f = df_crep_em[(df_crep_em["Componente"].str.lower() == disc.lower()) & (df_crep_em["Ano_Serie"].str.lower() == serie.lower())]
            for _, r in f.iterrows():
                if any(p in str(r["Objeto_Conhecimento"]).lower() for p in palavras):
                    achados.append(f"• [CREP-PR EM / {r['Codigo_Habilidade']}]: {r['Objetivo_Aprendizagem']} (Objeto: {r['Objeto_Conhecimento']})")
    return "\n".join(achados[:4])

def gerar_planilha_modelo():
    buffer = io.BytesIO()
    df_pei = pd.DataFrame([
        {"Turma": "8º Ano B", "Condicao_Laudo": "TEA Nível 1", "Estrategias_PEI_PDI": "Enunciados curtos e diretos, evitar duplo sentido, previsibilidade da rotina e apoio visual."},
        {"Turma": "9º Ano A", "Condicao_Laudo": "TDAH", "Estrategias_PEI_PDI": "Dividir a aula em blocos de 15 minutos, destacar palavras-chave em negrito e dar função prática nas dinâmicas."},
        {"Turma": "2ª Série B", "Condicao_Laudo": "Deficiência Intelectual", "Estrategias_PEI_PDI": "Focar no conceito central, usar associação visual e reduzir alternativas de prova para 3 opções."}
    ])
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_pei.to_excel(writer, sheet_name="Inclusao_PEI_PDI", index=False)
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
        st.success("✅ Bases BNCC, CREP e Planejamento conectadas!")
        st.download_button("📥 Baixar Planilha PEI/Mídia Modelo", gerar_planilha_modelo(), "Base_Extras.xlsx")
        arquivo_extras = st.file_uploader("Subir PEI/Mídia (.xlsx - opcional)", type=["xlsx"])
        
        df_pei = pd.DataFrame()
        if arquivo_extras:
            xls = pd.ExcelFile(arquivo_extras)
            if "Inclusao_PEI_PDI" in xls.sheet_names:
                df_pei = pd.read_excel(xls, "Inclusao_PEI_PDI")

df_pei = df_pei if 'df_pei' in locals() else pd.DataFrame()
api_key = api_key if 'api_key' in locals() and api_key else st.secrets.get("GEMINI_API_KEY", "")
st.title("📚 Gerador Pedagógico Inteligente (Seed-PR)")
aba1, aba2, aba3 = st.tabs(["📝 Plano de Aula & RCO", "📄 Avaliações & Adaptação PAEE", "🏛️ Jogo POLIS (Missões & Gazeta)"])

with aba1:
    col1, col2 = st.columns([1, 1.3])
    with col1:
        disc = st.selectbox("Disciplina", ["História", "Filosofia", "Sociologia", "Geografia", "Outra"])
        serie = st.selectbox("Ano / Série", ["8º Ano", "9º Ano", "1ª Série", "2ª Série", "3ª Série"])
        trim = st.selectbox("Trimestre", ["1º Trimestre", "2º Trimestre", "3º Trimestre"])
        aulas = st.number_input("Nº de Aulas", 1, 10, 2)
        
        cont_padrao, obj_padrao, aula_sel = "", "", "Aula Avulsa"
        if not df_plan_anual.empty:
            f_plan = df_plan_anual[
                (df_plan_anual["Disciplina"].str.lower() == disc.lower()) &
                (df_plan_anual["Ano_Serie"].str.lower() == serie.lower()) &
                (df_plan_anual["Trimestre"].str.lower() == trim.lower())
            ]
            if not f_plan.empty:
                opcoes_aula = [f"{r['Aula_Dia']} - {r['Conteudo']}" for _, r in f_plan.iterrows()]
                escolha = st.selectbox("📅 Selecione a Aula do Dia (Planejamento):", opcoes_aula)
                idx = opcoes_aula.index(escolha)
                linha = f_plan.iloc[idx]
                aula_sel = linha["Aula_Dia"]
                cont_padrao = str(linha["Conteudo"])
                obj_padrao = str(linha["Objetivo"])
        
        conteudo = st.text_input("Conteúdo Específico", value=cont_padrao)
        objetivo = st.text_area("Objetivo de Aprendizagem", value=obj_padrao, height=70)
        
        hab_encontrada = cruzar_bncc_crep(disc, serie, trim, conteudo, objetivo)
        if hab_encontrada:
            with st.expander("🔍 Habilidades BNCC & CREP vinculadas automaticamente", expanded=True):
                st.info(hab_encontrada)
        
        contexto = st.text_area("Contexto da Turma", placeholder="Ex: Turma agitada, dificuldade de leitura, aula na TV Multimídia...")
        
        st.subheader("♿ Inclusão & PEI/PDI")
        laudos = st.multiselect("Condições na turma:", ["TEA (Autismo)", "TDAH", "Deficiência Intelectual (DI)", "Dislexia / Baixa Visão"])
        pei_txt = ""
        if not df_pei.empty:
            turma_pei = st.selectbox("Puxar PEI cadastrado:", ["Nenhum"] + df_pei["Turma"].tolist())
            if turma_pei != "Nenhum":
                pei_txt = df_pei[df_pei["Turma"] == turma_pei].iloc[0]["Estrategias_PEI_PDI"]
        pei_manual = st.text_area("Observações específicas do PEI/PDI:", value=pei_txt, height=60)
        
        st.subheader("🔍 Investigação, Mídia & POLIS")
        modo_investigador = st.checkbox("Ativar Modo Investigador (Dados reais, pesquisas e notícias confiáveis)", value=True)
        usar_polis = st.checkbox("Integrar Gamificação POLIS nesta aula")
        yt_link = st.text_input("Link vídeo YouTube (ex: Parabólica) para extrair conteúdo:")
        pod_termo = st.text_input("Buscar episódio Podcast (História em Meia Hora) por termo:")
        img_upload = st.file_uploader("Anexar imagem/charge para o Word (opcional)", type=["png", "jpg", "jpeg"])
    with col2:
        if st.button("✨ Gerar Plano de Aula Completo", type="primary", use_container_width=True):
            if not api_key or not conteudo:
                st.warning("Preencha a Chave API na barra lateral e o Conteúdo da aula.")
            else:
                with st.spinner("Consultando BNCC, CREP, fontes reais e estruturando aula..."):
                    try:
                        extras = ""
                        if yt_link: extras += f"\nCONTEÚDO VÍDEO YOUTUBE:\n{buscar_yt(yt_link)}\n"
                        if pod_termo: extras += f"\nPODCAST HISTÓRIA EM MEIA HORA:\n{buscar_rss('https://anchor.fm', pod_termo)}\n"
                        
                        investigador_txt = ""
                        if modo_investigador:
                            investigador_txt = """
                            MODO INVESTIGADOR OBRIGATÓRIO:
                            - Traga dados reais, estatísticas confiáveis (IBGE, IPEA, UNESCO, pesquisas acadêmicas) ou notícias recentes verificadas relacionadas ao tema.
                            - Crie um 'Dossiê de Investigação' para os alunos analisarem, interpretarem e cruzarem evidências como investigadores da disciplina.
                            """
                        
                        paradigma = "Foco em letramento, leitura guiada, glossário inicial de 4 palavras e escrita estruturada." if "8º" in serie or "9º" in serie else "Foco em pensamento crítico na era da IA, investigação, debate socrático e análise de argumentos."
                        prompt = f"""Atue como professor especialista da rede pública do Paraná (Seed-PR). Crie um plano de aula dialogado e acessível.
                        Disciplina: {disc} | Série: {serie} | Trimestre: {trim} | Aula: {aula_sel} | Nº Aulas: {aulas}
                        Conteúdo: {conteudo} | Objetivo: {objetivo} | Contexto: {contexto}
                        Currículo Oficial Vinculado (BNCC/CREP):
                        {hab_encontrada}
                        Paradigma Pedagógico: {paradigma}
                        Inclusão ({laudos}): {pei_manual}
                        {investigador_txt}
                        {'Incluir dinâmica do jogo de Cidades-Estado POLIS (ECO/SOC/POL) e criar a Missão pronta ao final.' if usar_polis else ''}
                        {extras}
                        Separe a resposta exatamente em duas partes:
                        === TEXTO RCO ===
                        (Resumo limpo, sem asteriscos, citando o código da habilidade BNCC/CREP, pronto para colar no RCO)
                        === PLANO COMPLETO ===
                        (1. Objetivos e Habilidades BNCC/CREP; 2. Dossiê Investigador / Atualidades Reais; 3. Encaminhamento Dialogado em 3 momentos; 4. Metodologia Ativa custo zero; 5. Recursos; 6. Avaliação; 7. Adaptação PAEE)"""
                        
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
                    except Exception as e:
                        st.error(f"Erro ao gerar aula: {e}")

with aba2:
    st.subheader("📝 Gerador de Atividades e Avaliações (Regular + Adaptada PAEE)")
    conteudos_avaliacao = st.text_area("Cole ou liste os conteúdos estudados que entrarão na atividade:")
    serie_av = st.selectbox("Série da Avaliação:", ["8º Ano", "9º Ano", "1ª Série", "2ª Série", "3ª Série"], key="av_s")
    adaptar_av = st.checkbox("Gerar também a versão Adaptada (TEA / TDAH / DI - enunciados curtos, 3 alternativas)")
    if st.button("Gerar Avaliação e Gabarito"):
        if api_key and conteudos_avaliacao:
            with st.spinner("Elaborando questões..."):
                try:
                    client = genai.Client(api_key=api_key.strip())
                    p_av = f"Crie uma avaliação com 5 questões (múltipla escolha e discursiva) + Gabarito Comentado para {serie_av} sobre: {conteudos_avaliacao}. Linguagem acessível, baseada em interpretação de fontes/dados reais. {'Ao final, crie uma VERSÃO ADAPTADA PAEE das mesmas questões com enunciados diretos e 3 alternativas.' if adaptar_av else ''}"
                    res_av = client.models.generate_content(model="gemini-3.5-flash-lite", contents=p_av).text
                    st.markdown(res_av)
                    st.download_button("📄 Baixar Avaliação em Word", criar_docx("Avaliação", res_av), "Avaliacao.docx")
                except Exception as e:
                    st.error(f"Erro ao gerar avaliação: {e}")
        else:
            st.warning("Preencha a Chave API na barra lateral e os conteúdos da avaliação.")

with aba3:
    st.subheader("🏛️ Estúdio de Gamificação POLIS (Glide)")
    tipo_polis = st.radio("O que deseja gerar?", ["Nova Missão (Dilema + Opções A/B)", "Edição da Gazeta da Pólis (Consequências)", "Avaliar Justificativa de Casus Belli / Acordo"])
    entrada_polis = st.text_area("Informe o tema curricular/filósofo (para Missão) ou a escolha/justificativa da turma:")
    if st.button("Gerar Conteúdo POLIS"):
        if api_key and entrada_polis:
            with st.spinner("Consultando o Conselho da Pólis..."):
                try:
                    client = genai.Client(api_key=api_key.strip())
                    p_pol = f"Você é o narrador do jogo educativo POLIS (Cidades-Estado com indicadores ECO, SOC, POL). Tarefa: {tipo_polis}. Baseado em: {entrada_polis}. Use pensadores da Filosofia/Sociologia/História e entregue o texto pronto para colar no app Glide."
                    res_pol = client.models.generate_content(model="gemini-3.5-flash-lite", contents=p_pol).text
                    st.markdown(res_pol)
                except Exception as e:
                    st.error(f"Erro ao gerar conteúdo POLIS: {e}")
        else:
            st.warning("Preencha a Chave API na barra lateral e as informações da missão.")
