import os
import io
import re
import base64
import logging
import streamlit as st
import pandas as pd
import importlib
import datetime
from dotenv import load_dotenv

# Setup basic logging (OWASP A09: Security Logging and Monitoring Failures)
logging.basicConfig(
    filename='app.log',
    level=logging.ERROR,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

def secure_filename_custom(filename):
    """Sanitize filename to prevent Path Traversal attacks."""
    return re.sub(r'[^a-zA-Z0-9_.-]', '_', os.path.basename(filename))

load_dotenv()
import src.extrator_pdf
import src.classificador_rubricas
import src.gerador_excel
import src.resumo_contabilizacao
import src.gerador_contabilizacao
import src.gerar_consignados
import src.gerador_contabilizacao_13
import src.gerar_consignados_13

importlib.reload(src.extrator_pdf)
importlib.reload(src.classificador_rubricas)
importlib.reload(src.gerador_excel)
importlib.reload(src.resumo_contabilizacao)
importlib.reload(src.gerador_contabilizacao)
importlib.reload(src.gerar_consignados)
importlib.reload(src.gerador_contabilizacao_13)
importlib.reload(src.gerar_consignados_13)

from src.extrator_pdf import extrair_dados_pdf
from src.classificador_rubricas import classificar_rubricas
from src.gerador_excel import gerar_excel_extraido
from src.gerador_contabilizacao import parse_and_fill_contabilizacao, extrair_mes_ano_nome_arquivo, MESES_MAP
from src.gerar_consignados import gerar_consignados_excel
from src.gerador_contabilizacao_13 import (
    parse_and_fill_contabilizacao_13,
    extrair_competencia_13,
    CONFIG_BLOCOS_13,
    DOTACOES_PADRAO_BLOCOS_13
)
from src.gerar_consignados_13 import gerar_consignados_13_excel

# Garantir que as pastas existam
os.makedirs("temp", exist_ok=True)
os.makedirs("outputs", exist_ok=True)

st.set_page_config(page_title="Extrator de Folha SMED", page_icon="💹", layout="wide", initial_sidebar_state="collapsed")

# Custom CSS for UI/UX improvements (Dark Premium Theme)
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Outfit', sans-serif;
    }
    
    /* Dark Premium Background */
    .stApp {
        background-color: #0B0F19;
        background-image: radial-gradient(circle at 50% 0%, #17243b 0%, #0B0F19 70%);
        color: #E2E8F0;
    }
    
    /* Headers */
    h1, h2, h3 {
        color: #F8FAFC !important;
        font-weight: 800 !important;
        letter-spacing: -0.02em;
    }
    
    /* Paragraphs */
    .stMarkdown p {
        color: #94A3B8;
        font-size: 1.05rem;
        font-weight: 300;
    }
    
    /* Stylish Buttons */
    .stButton>button {
        background: linear-gradient(135deg, #10B981 0%, #059669 100%);
        color: #ffffff !important;
        border-radius: 12px;
        border: 1px solid rgba(16, 185, 129, 0.3);
        padding: 0.6rem 1.2rem;
        font-weight: 600;
        letter-spacing: 0.02em;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: 0 4px 20px -2px rgba(16, 185, 129, 0.4);
    }
    .stButton>button p {
        color: #ffffff !important;
        font-weight: 600;
    }
    .stButton>button:hover {
        transform: translateY(-3px) scale(1.02);
        box-shadow: 0 10px 25px -3px rgba(16, 185, 129, 0.6);
        border: 1px solid rgba(16, 185, 129, 0.5);
    }
    .stButton>button:active {
        transform: translateY(1px);
    }
    
    /* Metrics Styling */
    div[data-testid="stMetricValue"] {
        color: #34D399;
        font-size: 2.5rem;
        font-weight: 800;
        text-shadow: 0 2px 10px rgba(52, 211, 153, 0.2);
    }
    div[data-testid="stMetricLabel"] {
        color: #94A3B8 !important;
        font-weight: 600;
        font-size: 1rem;
    }
    
    /* Alerts & Notifications */
    .stAlert {
        background-color: rgba(30, 41, 59, 0.7) !important;
        border-radius: 12px;
        border: 1px solid rgba(255, 255, 255, 0.05);
        backdrop-filter: blur(10px);
        box-shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.2);
        color: #E2E8F0;
    }
    
    /* File Uploader Glassmorphism */
    div[data-testid="stFileUploader"] {
        background-color: rgba(15, 23, 42, 0.6);
        backdrop-filter: blur(12px);
        border-radius: 16px;
        padding: 25px;
        border: 2px dashed rgba(16, 185, 129, 0.4);
        box-shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.2);
        transition: all 0.3s ease;
    }
    div[data-testid="stFileUploader"]:hover {
        border-color: rgba(16, 185, 129, 0.8);
        background-color: rgba(15, 23, 42, 0.8);
    }
    
    /* Dataframes/Tables */
    [data-testid="stDataFrame"] {
        background-color: rgba(15, 23, 42, 0.8);
        border-radius: 12px;
        padding: 10px;
        border: 1px solid rgba(255, 255, 255, 0.05);
    }
    
    /* Input Fields */
    div[data-baseweb="input"] {
        background-color: rgba(15, 23, 42, 0.8) !important;
        border: 1px solid rgba(255, 255, 255, 0.1) !important;
        border-radius: 10px !important;
        color: white !important;
    }
    div[data-baseweb="input"]:focus-within {
        border-color: #10B981 !important;
        box-shadow: 0 0 0 1px #10B981 !important;
    }
    .stTextInput input {
        color: white !important;
        background-color: transparent !important;
    }

    /* Tabs Styling */
    div[data-baseweb="tab-list"] {
        gap: 0.75rem;
        border-bottom: 1px solid rgba(255, 255, 255, 0.1);
        margin-bottom: 1.25rem;
    }
    button[data-baseweb="tab"] {
        background-color: rgba(15, 23, 42, 0.65) !important;
        color: #94A3B8 !important;
        border-radius: 10px 10px 0 0 !important;
        border: 1px solid rgba(255, 255, 255, 0.08) !important;
        border-bottom: none !important;
        padding: 0.65rem 1.35rem !important;
        font-weight: 600 !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, rgba(16, 185, 129, 0.22) 0%, rgba(5, 150, 105, 0.16) 100%) !important;
        color: #34D399 !important;
        border-color: rgba(16, 185, 129, 0.5) !important;
    }
    div[data-baseweb="tab-highlight"] {
        background-color: #10B981 !important;
    }
</style>
""", unsafe_allow_html=True)

# Authentication State
if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False
if "login_attempts" not in st.session_state:
    st.session_state["login_attempts"] = 0

# Login Flow
if not st.session_state["authenticated"]:
    st.markdown("<h1 style='text-align: center; margin-top: 10vh;'>🔐 Acesso Restrito</h1>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center;'>Por favor, insira a senha para acessar o Extrator de Folha SMED.</p>", unsafe_allow_html=True)
    
    # Brute Force Protection (OWASP A07)
    if st.session_state["login_attempts"] >= 5:
        st.error("Muitas tentativas falhas. Acesso bloqueado temporariamente por segurança.")
        logger.warning("Bloqueio temporário de segurança ativado devido a múltiplas falhas de login.")
        st.stop()
        
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        with st.form("login_form"):
            senha = st.text_input("Senha", type="password", placeholder="Digite sua senha aqui")
            submit = st.form_submit_button("Acessar Sistema", use_container_width=True)
            
            if submit:
                # Require env var to be properly set
                env_pass = os.getenv("APP_PASSWORD")
                if env_pass and senha == env_pass:
                    st.session_state["authenticated"] = True
                    st.session_state["login_attempts"] = 0
                    st.rerun()
                else:
                    st.session_state["login_attempts"] += 1
                    logger.warning(f"Tentativa de login falha. Total: {st.session_state['login_attempts']}")
                    st.error("Senha incorreta. Acesso negado.")
    st.stop()

# Main App Header
st.title("💹 Extrator de Folha SMED")
st.markdown("<p style='margin-bottom: 1.5rem;'>Selecione o tipo de folha e faça upload do PDF consolidado para gerar as planilhas extraídas, contabilização e consignados.</p>", unsafe_allow_html=True)

DOTACOES_PADRAO_BLOCOS = {
    ("OUTROS SMED", "EFETIVO"): "DOTAÇÃO EXTRA 25%",
    ("OUTROS SMED", "CONTRATADO"): "DOTAÇÃO EXTRA 25%",
    ("OUTROS SMED", "COMISSIONADOS"): "DOTAÇÃO EXTRA 25%",
    ("OUTROS SMED", "AGENTE POLÍTICO"): "DOTAÇÃO EXTRA 25%",
    ("RESTANTE DA SMED 30%", "COMISSIONADOS"): "DOTAÇÃO 25%",
    ("RESTANTE DA SMED 30%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("RESTANTE DA SMED 30%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("ED.FUNDAMENTAL 70%", "COMISSIONADOS"): "DOTAÇÃO FUNDEB",
    ("ED.FUNDAMENTAL 70%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("ED.FUNDAMENTAL 70%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("ENSINO FUNDAMENTAL 30%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("ENSINO FUNDAMENTAL 30%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL PRE ESCOLA 70%", "EFETIVO"): "DOTAÇÃO 25%",
    ("ED.INFANTIL PRE ESCOLA 70%", "CONTRATADO"): "DOTAÇÃO 25%",
    ("ED.INFANTIL PRE ESCOLA 30%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL PRE ESCOLA 30%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL CRECHE 70%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL CRECHE 70%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL CRECHE 30%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("ED.INFANTIL CRECHE 30%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("EDUCAÇÃO ESPECIAL 70%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("EDUCAÇÃO ESPECIAL 70%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
    ("EDUCAÇÃO ESPECIAL 70%", "COMISSIONADOS"): "DOTAÇÃO FUNDEB",
    ("EJA 70%", "EFETIVO"): "DOTAÇÃO FUNDEB",
    ("EJA 70%", "CONTRATADO"): "DOTAÇÃO FUNDEB",
}


def _detectar_competencia_mensal(nome_arquivo):
    mes_ano_detectado = extrair_mes_ano_nome_arquivo(nome_arquivo)
    if not mes_ano_detectado:
        agora = datetime.datetime.now()
        mes_ano_detectado = f"{MESES_MAP.get(agora.month, 'MÊS')}/{agora.year}"
    return mes_ano_detectado


def _carregar_modelo_contabilizacao(modelo_env_vars, modelo_paths):
    for env_var in modelo_env_vars:
        modelo_b64 = os.getenv(env_var)
        if modelo_b64:
            return base64.b64decode(modelo_b64)
    for path in modelo_paths:
        if os.path.exists(path):
            return path
    return modelo_paths[-1]


def renderizar_contabilizador(
    prefixo: str,
    titulo_secao: str,
    subtitulo_secao: str,
    config_blocos: dict,
    dotacoes_padrao: dict,
    caminho_tabela_verbas,
    fn_competencia,
    label_competencia: str,
    fn_contabilizacao,
    fn_consignados,
    modelo_env_vars: list,
    modelo_paths: list,
    sufixo_arquivo: str = ""
):
    st.subheader(titulo_secao)
    st.markdown(f"<p style='margin-bottom: 1.5rem;'>{subtitulo_secao}</p>", unsafe_allow_html=True)

    uploaded_file = st.file_uploader(
        "📥 Arraste ou selecione o PDF da folha",
        type=["pdf"],
        key=f"{prefixo}_uploader"
    )

    competencia_selecionada = ""
    if uploaded_file is not None:
        key_ultimo_nome = f"{prefixo}_ultimo_arquivo_nome"
        key_comp_input = f"{prefixo}_competencia_input"
        if st.session_state.get(key_ultimo_nome) != uploaded_file.name:
            st.session_state[key_ultimo_nome] = uploaded_file.name
            st.session_state[key_comp_input] = fn_competencia(uploaded_file.name)

        competencia_selecionada = st.text_input(
            label_competencia,
            value=st.session_state.get(key_comp_input, ''),
            key=key_comp_input,
            help="Extraído automaticamente do nome do arquivo enviado. Usado no cabeçalho da planilha de contabilização."
        )

    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown("### ⚙️ Configuração de Dotações")
    st.markdown("Selecione a dotação para cada grupo. O sistema salvará suas escolhas.")

    key_dot_keys = f"{prefixo}_dotacoes_keys"
    if key_dot_keys not in st.session_state:
        seen = set()
        keys = []
        for _, v in config_blocos.items():
            dc = v.get("Dotacao_CCusto")
            dr = v.get("Dotacao_Regime")
            if dc and dr:
                comb = (dc, dr)
                if comb not in seen:
                    seen.add(comb)
                    keys.append(comb)
        st.session_state[key_dot_keys] = keys

    config_dotacoes_dict = {}

    with st.expander("📋 Abrir Painel de Dotações por Bloco", expanded=True):
        keys = st.session_state[key_dot_keys]
        opcoes_dotacao = ["DOTAÇÃO 25%", "DOTAÇÃO FUNDEB", "DOTAÇÃO EXTRA 25%"]

        for dc, dr in keys:
            ss_key = f"{prefixo}_dotacao_{dc}_{dr}"

            if ss_key not in st.session_state:
                st.session_state[ss_key] = dotacoes_padrao.get((dc, dr), "DOTAÇÃO 25%")

            valor_atual = st.session_state.get(ss_key, "DOTAÇÃO 25%")
            idx_padrao = opcoes_dotacao.index(valor_atual) if valor_atual in opcoes_dotacao else 0

            selecao = st.selectbox(
                f"{dc} | {dr}",
                opcoes_dotacao,
                index=idx_padrao,
                key=ss_key
            )
            config_dotacoes_dict[f"{dc.strip().upper()}_{dr.strip().upper()}"] = selecao

    key_concluido = f"{prefixo}_processamento_concluido"
    if key_concluido not in st.session_state:
        st.session_state[key_concluido] = False

    if st.button("🚀 Iniciar Processamento", use_container_width=True, key=f"{prefixo}_processar_btn"):
        if uploaded_file is None:
            st.warning("Por favor, faça o upload de um arquivo PDF antes de processar.")
        else:
            # Prevenção DoS: Verifica tamanho do arquivo (Max 50MB)
            if uploaded_file.size > 50 * 1024 * 1024:
                st.error("O arquivo excedeu o limite de segurança de 50MB. Operação cancelada.")
                st.stop()

            # Sanitização: Path Traversal Protection
            safe_filename = secure_filename_custom(uploaded_file.name)
            base_name = re.sub(r'\.pdf$', '', safe_filename, flags=re.IGNORECASE)

            # Salva arquivo temporário com prefixo para isolar uploads concorrentes
            temp_pdf_path = os.path.join("temp", f"{prefixo}_{safe_filename}")
            with open(temp_pdf_path, "wb") as f:
                f.write(uploaded_file.getbuffer())

            try:
                with st.spinner("Extraindo dados do PDF... Isso pode demorar alguns minutos dependendo do tamanho do arquivo."):
                    df_original = extrair_dados_pdf(temp_pdf_path)

                if df_original is None or df_original.empty:
                    st.error("Nenhum dado pôde ser extraído. O PDF pode não conter texto extraível ou não estar no formato esperado.")
                else:
                    with st.spinner("Classificando rubricas..."):
                        df_classificado = classificar_rubricas(df_original, caminho_tabela_verbas=caminho_tabela_verbas)

                    qtd_linhas_extraidas = len(df_original)

                    if "Página" in df_original.columns:
                        qtd_paginas = df_original["Página"].nunique()
                    elif "Pagina" in df_original.columns:
                        qtd_paginas = df_original["Pagina"].nunique()
                    else:
                        qtd_paginas = 0

                    df_pendencias = df_classificado[df_classificado["Status"] == "Pendente"]
                    qtd_pendencias = len(df_pendencias)
                    qtd_classificadas = qtd_linhas_extraidas - qtd_pendencias

                    st.session_state[f'{prefixo}_metrics'] = {
                        'paginas': qtd_paginas,
                        'linhas': qtd_linhas_extraidas,
                        'classificadas': qtd_classificadas,
                        'pendentes': qtd_pendencias
                    }
                    st.session_state[f'{prefixo}_df_classificado'] = df_classificado
                    st.session_state[f'{prefixo}_df_pendencias'] = df_pendencias

                    # Gera o arquivo Excel
                    with st.spinner("Gerando arquivo Excel..."):
                        excel_bytes = gerar_excel_extraido(df_classificado, df_original)
                        excel_filename = f"{base_name}{sufixo_arquivo}_classificado.xlsx"
                        excel_path = os.path.join("outputs", excel_filename)
                        try:
                            with open(excel_path, "wb") as f:
                                f.write(excel_bytes)
                        except Exception:
                            pass

                        st.session_state[f'{prefixo}_excel_bytes'] = excel_bytes
                        st.session_state[f'{prefixo}_excel_filename'] = excel_filename

                    # Preparar Contabilização
                    with st.spinner("Gerando arquivo de Contabilização..."):
                        try:
                            df_resumo = pd.read_excel(io.BytesIO(excel_bytes), sheet_name='Resumo Geral')
                            modelo_source = _carregar_modelo_contabilizacao(modelo_env_vars, modelo_paths)
                            comp_final = competencia_selecionada or st.session_state.get(f'{prefixo}_competencia_input')
                            contabilizacao_bytes = fn_contabilizacao(
                                df_resumo,
                                modelo_source,
                                config_dotacoes_dict,
                                nome_arquivo=uploaded_file.name,
                                competencia=comp_final
                            )
                            contabilizacao_filename = f"{base_name}{sufixo_arquivo}_contabilizacao.xlsx"
                            contabilizacao_path = os.path.join("outputs", contabilizacao_filename)

                            try:
                                with open(contabilizacao_path, "wb") as f:
                                    f.write(contabilizacao_bytes)
                            except Exception:
                                pass

                            st.session_state[f'{prefixo}_contabilizacao_bytes'] = contabilizacao_bytes
                            st.session_state[f'{prefixo}_contabilizacao_filename'] = contabilizacao_filename
                        except Exception as e:
                            logger.error(f"Erro ao gerar contabilizacao ({prefixo}): {str(e)}", exc_info=True)
                            st.error("Ocorreu um erro interno ao gerar o arquivo de contabilização.")
                            st.session_state[f'{prefixo}_contabilizacao_bytes'] = None

                    # Preparar Consignados
                    with st.spinner("Gerando arquivo de Consignados..."):
                        try:
                            consignados_bytes = fn_consignados(df_resumo)
                            consignados_filename = f"{base_name}{sufixo_arquivo}_consignados.xlsx"
                            consignados_path = os.path.join("outputs", consignados_filename)

                            try:
                                with open(consignados_path, "wb") as f:
                                    f.write(consignados_bytes)
                            except Exception:
                                pass

                            st.session_state[f'{prefixo}_consignados_bytes'] = consignados_bytes
                            st.session_state[f'{prefixo}_consignados_filename'] = consignados_filename
                        except Exception as e:
                            logger.error(f"Erro ao gerar consignados ({prefixo}): {str(e)}", exc_info=True)
                            st.error("Ocorreu um erro interno ao gerar o arquivo de consignados.")
                            st.session_state[f'{prefixo}_consignados_bytes'] = None

                    st.session_state[key_concluido] = True

            except Exception as e:
                logger.error(f"Erro geral no processamento ({prefixo}): {str(e)}", exc_info=True)
                st.error("Ocorreu um erro inesperado no processamento do arquivo. Consulte o log do sistema ou contate o suporte.")

            finally:
                try:
                    if os.path.exists(temp_pdf_path):
                        os.remove(temp_pdf_path)
                except Exception:
                    pass

    # Exibição dos resultados e botões (fora do bloco if st.button para persistir após download)
    if st.session_state.get(key_concluido):
        st.success("✅ Extração e Classificação concluídas com sucesso!")

        st.markdown("### 📊 Visão Geral")
        m = st.session_state[f'{prefixo}_metrics']
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Páginas", m['paginas'])
        col2.metric("Total Linhas", m['linhas'])
        col3.metric("Classificadas", m['classificadas'])
        col4.metric("Pendentes", m['pendentes'])

        st.markdown("<hr style='margin: 2rem 0;'>", unsafe_allow_html=True)
        st.markdown("### 🏷️ Classificação de Rubricas")

        qtd_pend = m['pendentes']
        if qtd_pend == 0:
            st.success("Todas as rubricas foram classificadas.")
        else:
            st.warning(f"Existem {qtd_pend} rubricas pendentes de classificação.")

        with st.expander("Prévia das Rubricas Classificadas", expanded=True):
            st.dataframe(st.session_state[f'{prefixo}_df_classificado'], width="stretch")

        with st.expander("Pendências", expanded=(qtd_pend > 0)):
            if qtd_pend > 0:
                st.dataframe(st.session_state[f'{prefixo}_df_pendencias'], width="stretch")
            else:
                st.info("Nenhuma pendência encontrada.")

        st.markdown("### 📥 Baixar Arquivos Gerados")
        st.markdown("<br>", unsafe_allow_html=True)
        col_btn1, col_btn2, col_btn3 = st.columns(3)

        with col_btn1:
            st.download_button(
                label="⬇️ Baixar Excel Completo",
                data=st.session_state[f'{prefixo}_excel_bytes'],
                file_name=st.session_state[f'{prefixo}_excel_filename'],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"{prefixo}_dl_excel"
            )

        with col_btn2:
            if st.session_state.get(f'{prefixo}_contabilizacao_bytes'):
                st.download_button(
                    label="⬇️ Baixar Contabilização",
                    data=st.session_state[f'{prefixo}_contabilizacao_bytes'],
                    file_name=st.session_state[f'{prefixo}_contabilizacao_filename'],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"{prefixo}_dl_contabilizacao"
                )
            else:
                st.info("A contabilização não pôde ser gerada.")

        with col_btn3:
            if st.session_state.get(f'{prefixo}_consignados_bytes'):
                st.download_button(
                    label="⬇️ Baixar Consignados",
                    data=st.session_state[f'{prefixo}_consignados_bytes'],
                    file_name=st.session_state[f'{prefixo}_consignados_filename'],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"{prefixo}_dl_consignados"
                )
            else:
                st.info("Consignados não gerado.")


tab_mensal, tab_13 = st.tabs(["📄 Folha Mensal", "🎄 13º Salário"])

with tab_mensal:
    renderizar_contabilizador(
        prefixo="mensal",
        titulo_secao="📄 Contabilizador — Folha Mensal",
        subtitulo_secao="Processamento padrão da folha mensal com a tabela de verbas e dotações mensais.",
        config_blocos=src.gerador_contabilizacao.CONFIG_BLOCOS,
        dotacoes_padrao=DOTACOES_PADRAO_BLOCOS,
        caminho_tabela_verbas=None,
        fn_competencia=_detectar_competencia_mensal,
        label_competencia="📅 Mês/Ano da Folha (Competência)",
        fn_contabilizacao=parse_and_fill_contabilizacao,
        fn_consignados=gerar_consignados_excel,
        modelo_env_vars=["MODELO_XLSX_B64"],
        modelo_paths=["modelo_contabilização.xlsx"],
        sufixo_arquivo=""
    )

with tab_13:
    renderizar_contabilizador(
        prefixo="decimo_terceiro",
        titulo_secao="🎄 Contabilizador — 13º Salário",
        subtitulo_secao="Processamento exclusivo do 13º salário com tabela de verbas, dotações e regras próprias.",
        config_blocos=CONFIG_BLOCOS_13,
        dotacoes_padrao=DOTACOES_PADRAO_BLOCOS_13,
        caminho_tabela_verbas="tabela_verbas_13.json",
        fn_competencia=extrair_competencia_13,
        label_competencia="📅 Competência do 13º Salário",
        fn_contabilizacao=parse_and_fill_contabilizacao_13,
        fn_consignados=gerar_consignados_13_excel,
        modelo_env_vars=["MODELO_13_XLSX_B64", "MODELO_XLSX_B64"],
        modelo_paths=["modelo_contabilizacao_13.xlsx", "modelo_contabilização.xlsx"],
        sufixo_arquivo="_13"
    )
