import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import simplekml
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
import re
import os
import io
import json
import requests
from datetime import datetime
import streamlit.components.v1 as components

try:
    import google.generativeai as genai
except ImportError:
    genai = None

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E PALETA AERONÁUTICA
# ==========================================
st.set_page_config(
    page_title="AeroTelemetry | Flight Data Monitoring",
    page_icon="✈️",
    layout="wide",
    initial_sidebar_state="expanded"
)

if "tema_ui" not in st.session_state:
    st.session_state.tema_ui = "Escuro (Cockpit)"

def obter_paleta_cores():
    modo_claro = "Claro" in st.session_state.tema_ui
    if modo_claro:
        return {
            "modo": "light",
            "bg_solid": "#e6f2ff",
            "bg_app": "linear-gradient(180deg, #dbeafe 0%, #f0f9ff 45%, #e0f2fe 100%)",
            "bg_sidebar": "#d9eaff",
            "bg_card": "#ffffff",
            "bg_card_grad": "linear-gradient(180deg, #ffffff 0%, #f8fbff 100%)",
            "bg_header": "linear-gradient(90deg, #172554 0%, #1e40af 50%, #1d4ed8 100%)",
            "txt_header": "#ffffff",
            "sub_header": "#bae6fd",
            "bg_badge_header": "rgba(255, 255, 255, 0.16)",
            "bg_input": "#ffffff",
            "txt_main": "#0f172a",
            "txt_sec": "#1e3a8a",
            "txt_muted": "#475569",
            "border": "#93c5fd",
            "accent": "#1d4ed8",
            "accent_light": "#0284c7",
            "plotly_template": "plotly_white",
            "plotly_bg": "#ffffff",
            "map_style": "carto-positron",
            "tab_bg": "#cfe3ff",
            "tab_txt": "#000000"
        }
    else:
        return {
            "modo": "dark",
            "bg_solid": "#0b192c",
            "bg_app": "linear-gradient(180deg, #091526 0%, #0d213a 50%, #0b192c 100%)",
            "bg_sidebar": "#081220",
            "bg_card": "#102542",
            "bg_card_grad": "linear-gradient(160deg, #132c4e 0%, #0d1f38 100%)",
            "bg_header": "linear-gradient(90deg, #0f294a 0%, #1d4ed8 50%, #0f294a 100%)",
            "txt_header": "#f8fafc",
            "sub_header": "#93c5fd",
            "bg_badge_header": "rgba(11, 25, 44, 0.65)",
            "bg_input": "#0f243e",
            "txt_main": "#f1f5f9",
            "txt_sec": "#cbd5e1",
            "txt_muted": "#94a3b8",
            "border": "#1e3a5f",
            "accent": "#38bdf8",
            "accent_light": "#60a5fa",
            "plotly_template": "plotly_dark",
            "plotly_bg": "#0f243e",
            "map_style": "carto-darkmatter",
            "tab_bg": "#0f243e",
            "tab_txt": "#ffffff"
        }

T = obter_paleta_cores()

def injetar_estilo_profissional(t):
    esquema_cor = "light" if t['modo'] == 'light' else "dark"
    bg_barra_abas = t['bg_header'] if t['modo'] == 'light' else t['tab_bg']
    cor_aba_txt = "#000000" if t['modo'] == 'light' else "#ffffff"
    css = f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500;600;700&display=swap');
:root, html, body, [data-testid="stApp"] {{
    color-scheme: {esquema_cor} !important;
    --primary-color: {t['accent']} !important;
    --background-color: {t['bg_solid']} !important;
    --secondary-background-color: {t['bg_sidebar']} !important;
    --text-color: {t['txt_main']} !important;
}}
html, body, [data-testid="stApp"], .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
    font-family: 'Inter', 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    background-color: {t['bg_solid']} !important;
    background: {t['bg_app']} !important;
    color: {t['txt_main']} !important;
}}
#MainMenu, [data-testid="stToolbarActions"], [data-testid="stMainMenu"], [data-testid="stAppDeployButton"], [data-testid="stDecoration"], footer {{
    display: none !important;
    visibility: hidden !important;
}}
[data-testid="stHeader"] {{
    background-color: transparent !important;
    z-index: 999990 !important;
}}
[data-testid="stExpandSidebarButton"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"] {{
    display: flex !important;
    visibility: visible !important;
    opacity: 1 !important;
    z-index: 999999 !important;
}}
[data-testid="stExpandSidebarButton"],
[data-testid="stSidebarCollapsedControl"] button,
[data-testid="collapsedControl"] button {{
    background: linear-gradient(135deg, #1d4ed8 0%, #1e40af 100%) !important;
    border: 1px solid #60a5fa !important;
    border-radius: 8px !important;
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    box-shadow: 0 2px 10px rgba(29, 78, 216, 0.45) !important;
}}
[data-testid="stExpandSidebarButton"] *,
[data-testid="stSidebarCollapsedControl"] *,
[data-testid="collapsedControl"] *,
[data-testid="stExpandSidebarButton"] svg,
[data-testid="stSidebarCollapsedControl"] svg,
[data-testid="collapsedControl"] svg,
[data-testid="stExpandSidebarButton"] span,
[data-testid="stSidebarCollapsedControl"] span,
[data-testid="collapsedControl"] span {{
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    fill: #ffffff !important;
    opacity: 1 !important;
}}
[data-testid="stSidebarCollapseButton"] *,
[data-testid="stSidebarHeader"] button * {{
    color: {t['txt_main']} !important;
    -webkit-text-fill-color: {t['txt_main']} !important;
    fill: {t['txt_main']} !important;
}}
.block-container {{
    padding-top: 2.2rem !important;
    padding-bottom: 3rem !important;
    max-width: 96% !important;
}}
html body section[data-testid="stSidebar"],
html body section[data-testid="stSidebar"] > div,
html body [data-testid="stSidebarContent"],
html body [data-testid="stSidebarUserContent"] {{
    background-color: {t['bg_sidebar']} !important;
    background: {t['bg_sidebar']} !important;
    border-right: 1px solid {t['border']} !important;
}}
html body section[data-testid="stSidebar"] * {{
    color: {t['txt_main']} !important;
}}
label, .stMarkdown p, .stRadio label, [data-testid="stWidgetLabel"] p {{
    color: {t['txt_main']} !important;
    font-weight: 600 !important;
}}
/* Abas */
.stTabs [data-baseweb="tab-list"],
div[role="tablist"] {{
    gap: 8px !important;
    background: {bg_barra_abas} !important;
    padding: 8px 10px !important;
    border-radius: 10px !important;
    border: 1px solid {t['border']} !important;
}}
.stTabs button[data-baseweb="tab"],
div[role="tablist"] button[role="tab"],
button[data-baseweb="tab"],
button[role="tab"] {{
    height: 42px !important;
    border-radius: 7px !important;
    padding: 0 18px !important;
    background-color: {t['bg_card']} !important;
    border: 1px solid {t['border']} !important;
    color: {cor_aba_txt} !important;
    -webkit-text-fill-color: {cor_aba_txt} !important;
    font-weight: 700 !important;
    font-size: 12.5px !important;
}}
.stTabs button[data-baseweb="tab"] *,
div[role="tablist"] button[role="tab"] *,
button[data-baseweb="tab"] p,
button[data-baseweb="tab"] span,
button[data-baseweb="tab"] div,
button[role="tab"] p,
button[role="tab"] span,
button[role="tab"] div {{
    color: {cor_aba_txt} !important;
    -webkit-text-fill-color: {cor_aba_txt} !important;
    font-weight: 700 !important;
}}
.stTabs button[data-baseweb="tab"][aria-selected="true"],
div[role="tablist"] button[role="tab"][aria-selected="true"],
button[data-baseweb="tab"][aria-selected="true"],
button[role="tab"][aria-selected="true"] {{
    background: linear-gradient(135deg, #1d4ed8 0%, #1e40af 100%) !important;
    border: 1px solid #1e3a8a !important;
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}}
.stTabs button[data-baseweb="tab"][aria-selected="true"] *,
div[role="tablist"] button[role="tab"][aria-selected="true"] *,
button[data-baseweb="tab"][aria-selected="true"] p,
button[role="tab"][aria-selected="true"] p {{
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}}
.stTabs [data-baseweb="tab-highlight"],
.stTabs [data-baseweb="tab-border"],
div[data-baseweb="tab-highlight"],
div[data-baseweb="tab-border"] {{
    display: none !important;
}}
/* Botões Principais */
.stButton > button, .stDownloadButton > button {{
    background: linear-gradient(135deg, #1d4ed8 0%, #1e40af 100%) !important;
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    border: 1px solid #1e3a8a !important;
    border-radius: 8px !important;
    padding: 0.55rem 1.2rem !important;
    font-weight: 600 !important;
    font-size: 13px !important;
}}
.stButton > button *, .stDownloadButton > button * {{
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}}
/* File Uploader */
[data-testid="stFileUploader"] {{
    background-color: {t['bg_card']} !important;
    border: 1.5px dashed {t['accent']} !important;
    border-radius: 10px;
    padding: 10px;
}}
[data-testid="stFileUploader"] section,
[data-testid="stFileUploader"] ul,
[data-testid="stFileUploader"] li,
[data-testid="stFileUploader"] [role="listitem"],
[data-testid="stFileUploaderFile"] {{
    background-color: {t['bg_input']} !important;
    color: {t['txt_main']} !important;
    border-radius: 8px !important;
}}
[data-testid="stFileUploader"] li *,
[data-testid="stFileUploader"] section * {{
    color: {t['txt_main']} !important;
    -webkit-text-fill-color: {t['txt_main']} !important;
}}
[data-testid="stFileUploader"] button {{
    background-color: {t['accent']} !important;
    color: #ffffff !important;
    border: none !important;
}}
[data-testid="stFileUploader"] button * {{
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}}
/* Perfil de Envelope na barra lateral: fundo azul-marinho e texto BRANCO */
section[data-testid="stSidebar"] [data-baseweb="select"] > div {{
    background-color: #1e3a8a !important;
    border: 1px solid #1d4ed8 !important;
    border-radius: 8px !important;
}}
section[data-testid="stSidebar"] [data-baseweb="select"] *,
section[data-testid="stSidebar"] [data-baseweb="select"] div,
section[data-testid="stSidebar"] [data-baseweb="select"] span,
section[data-testid="stSidebar"] [data-baseweb="select"] svg {{
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    fill: #ffffff !important;
}}
/* Inputs, Senha, Autofill e TextAreas */
.stTextInput > div > div, .stTextInput > div > div > input,
.stNumberInput > div > div > input,
.stTextArea > div > div, .stTextArea > div > div > textarea {{
    background-color: {t['bg_input']} !important;
    border-color: {t['border']} !important;
    color: {t['txt_main']} !important;
    -webkit-text-fill-color: {t['txt_main']} !important;
    border-radius: 8px !important;
    font-weight: 500 !important;
}}
input:-webkit-autofill, input:-webkit-autofill:hover, input:-webkit-autofill:focus {{
    -webkit-box-shadow: 0 0 0 1000px {t['bg_input']} inset !important;
    -webkit-text-fill-color: {t['txt_main']} !important;
}}
[data-testid="stExpander"], .streamlit-expanderHeader {{
    background-color: {t['bg_card']} !important;
    border: 1px solid {t['border']} !important;
    color: {t['txt_main']} !important;
    border-radius: 8px !important;
}}
h1, h2, h3, h4 {{
    color: {t['txt_main']} !important;
    font-weight: 700 !important;
}}
hr {{
    border-color: {t['border']} !important;
    margin: 1.4rem 0 !important;
}}
</style>"""
    st.markdown(css, unsafe_allow_html=True)

    st.markdown("""<style>
/* Força todas as abas (Login e Painel) para BRANCO PURO (#ffffff) no Claro e no Escuro */
button[data-baseweb="tab"],
button[data-baseweb="tab"] [data-testid="stMarkdownContainer"],
button[data-baseweb="tab"] [data-testid="stMarkdownContainer"] p,
button[role="tab"],
button[role="tab"] p,
button[role="tab"] span {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    opacity: 1 !important;
    font-weight: 600 !important;
}
button[data-baseweb="tab"][aria-selected="true"] [data-testid="stMarkdownContainer"] p,
button[role="tab"][aria-selected="true"] p {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    font-weight: 700 !important;
}
</style>""", unsafe_allow_html=True)

    if t['modo'] == 'light':
        st.markdown("""<style>
[data-testid="stFileUploaderFile"],
[data-testid="stFileUploaderFile"] div,
[data-testid="stFileUploaderFileData"],
[data-testid="stFileUploader"] ul li,
[data-testid="stFileUploader"] ul li div {
    background-color: #ffffff !important;
    background: #ffffff !important;
    color: #0f172a !important;
    -webkit-text-fill-color: #0f172a !important;
}
[data-testid="stFileUploaderFile"] {
    border: 1px solid #93c5fd !important;
    border-radius: 8px !important;
    padding: 4px 8px !important;
}
section[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"],
section[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
section[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div > div {
    background-color: #ffffff !important;
    background: #ffffff !important;
    border-color: #93c5fd !important;
    color: #0f172a !important;
    -webkit-text-fill-color: #0f172a !important;
}
section[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] svg {
    fill: #0f172a !important;
    color: #0f172a !important;
}
[data-testid="stTextArea"] [data-baseweb="textarea"],
[data-testid="stTextArea"] [data-baseweb="base-input"],
[data-testid="stTextArea"] textarea,
textarea {
    background-color: #ffffff !important;
    background: #ffffff !important;
    color: #0f172a !important;
    -webkit-text-fill-color: #0f172a !important;
    caret-color: #0f172a !important;
    border-color: #93c5fd !important;
    border-radius: 8px !important;
}
[data-testid="InputInstructions"] {
    color: #475569 !important;
    -webkit-text-fill-color: #475569 !important;
}
</style>""", unsafe_allow_html=True)

injetar_estilo_profissional(T)
st.markdown("""<style>
[data-baseweb="tab-list"] * {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    opacity: 1 !important;
}
[data-baseweb="tab-highlight"] {
    background-color: #ffffff !important;
}
</style>""", unsafe_allow_html=True)


# ==========================================
# PERSISTÊNCIA EM NUVEM (GITHUB GIST SECRETO)
# ==========================================
def _obter_config_gist():
    try:
        if "GITHUB_TOKEN" in st.secrets and "GIST_ID" in st.secrets:
            token = str(st.secrets["GITHUB_TOKEN"]).strip()
            gist_id = str(st.secrets["GIST_ID"]).strip()
            if token and gist_id:
                return token, gist_id
    except Exception:
        pass
    return None, None

def ler_json_nuvem(nome_arquivo, padrao_fn):
    if "_cloud_cache" not in st.session_state:
        st.session_state["_cloud_cache"] = {}
    if nome_arquivo in st.session_state["_cloud_cache"]:
        return json.loads(json.dumps(st.session_state["_cloud_cache"][nome_arquivo]))

    token, gist_id = _obter_config_gist()
    if token and gist_id:
        try:
            headers = {
                "Authorization": f"Bearer {token}",
                "Accept": "application/vnd.github+json"
            }
            resp = requests.get(f"https://api.github.com/gists/{gist_id}", headers=headers, timeout=10)
            if resp.status_code == 200:
                files = resp.json().get("files", {})
                if nome_arquivo in files and files[nome_arquivo].get("content"):
                    dados = json.loads(files[nome_arquivo]["content"])
                    if isinstance(dados, dict) and dados:
                        st.session_state["_cloud_cache"][nome_arquivo] = dados
                        return json.loads(json.dumps(dados))
        except Exception:
            pass

    if os.path.exists(nome_arquivo):
        try:
            with open(nome_arquivo, "r", encoding="utf-8") as f:
                dados_local = json.load(f)
            if isinstance(dados_local, dict) and dados_local:
                st.session_state["_cloud_cache"][nome_arquivo] = dados_local
                return json.loads(json.dumps(dados_local))
        except Exception:
            pass

    padrao = padrao_fn()
    st.session_state["_cloud_cache"][nome_arquivo] = json.loads(json.dumps(padrao))
    return padrao

def salvar_json_nuvem(nome_arquivo, dados):
    if "_cloud_cache" not in st.session_state:
        st.session_state["_cloud_cache"] = {}
    st.session_state["_cloud_cache"][nome_arquivo] = json.loads(json.dumps(dados))

    try:
        with open(nome_arquivo, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=4, ensure_ascii=False)
    except Exception:
        pass

    token, gist_id = _obter_config_gist()
    if token and gist_id:
        try:
            headers = {
                "Authorization": f"Bearer {token}",
                "Accept": "application/vnd.github+json"
            }
            payload = {
                "files": {
                    nome_arquivo: {
                        "content": json.dumps(dados, indent=4, ensure_ascii=False)
                    }
                }
            }
            resp = requests.patch(f"https://api.github.com/gists/{gist_id}", headers=headers, json=payload, timeout=15)
            return resp.status_code == 200
        except Exception:
            return False
    return False


# ==========================================
# CONFIGURAÇÃO DA INTELIGÊNCIA ARTIFICIAL
# ==========================================
PADRAO_API_KEY = ""

SYSTEM_PROMPT_FDM = """Você é um Engenheiro Chefe de Ensaios em Voo e Especialista Sênior em Telemetria Aeronáutica (FDM) e Diagnóstico de Propulsão (Turboélices e Motores a Pistão).
Seu padrão de entrega é o de um Laudo Técnico de Excelência: preciso, objetivo, causal, quantificado e 100% livre de contradições.

REGRAS INVIOLÁVEIS DE RIGOR TÉCNICO:
1. FIDELIDADE ABSOLUTA AOS DADOS: Use EXCLUSIVAMENTE os números, horários, coordenadas e eventos fornecidos no prompt. PROIBIDO inventar correlações condicionais não calculadas (ex.: jamais afirme que "quando a separação caiu abaixo de 50 m o torque subiu X%" se esse cruzamento não foi fornecido). Nunca invente clima, hPa, peso/toneladas ou sensores ausentes.
2. UNIDADES PERMITIDAS EXCLUSIVAMENTE: ft, kt, fpm, G, º (Pitch/Roll), lb.ft (Torque), ºC (T5/ITT e OilT Turbina), ºF (EGT, CHT e OilT Pistão), RPM, inHg (MAP), % (Ng e Nh), PSI (OilP e FPres), V (Volts), A (Amps), L ou L/h e m (metros na formatura). Nunca misture unidades (ex.: jamais coloque "ft" depois de um horário).
3. TERMOS PROIBIDOS: É estritamente proibido mencionar ou calcular kW, HP, potência elétrica, desempenho aeroelétrico, kg/s, toneladas, hPa ou OAT/temperatura ambiente.
4. PROFUNDIDADE CAUSAL E FÍSICA AERONÁUTICA INVIOLÁVEL:
   - Explique sempre a relação causal real: demanda de potência (Torque / MAP / FPres) -> resposta termodinâmica/rotacional (T5/ITT, Ng, Nh ou EGT 1–6, CHT 1–6, RPM) -> resposta energética/aerodinâmica (Altitude, IAS, VSpd, Força G).
   - Em motores a pistão (Lycoming IO-540 boxer 6 cilindros: Banco Esquerdo = pares 2, 4, 6; Banco Direito = ímpares 1, 3, 5): cruze SEMPRE EGT com CHT (queda simultânea confirma perda real de combustão e descarta falha isolada de sonda); hélice de velocidade constante tem overspeed (>2700 RPM) associado a transientes de manobra/picada/governador, e NÃO a "densidade do ar exigindo mais torque".
   - Em turboélices (PT6A / T-27M): ALTITUDE MENOR = AR MAIS DENSO (permite o mesmo torque com MENOR T5/ITT e MENOR Ng); ALTITUDE MAIOR = AR MAIS RAREFEITO (exige MAIOR T5/ITT e MAIOR Ng para o mesmo torque). Queda de Ng em voo de menor Torque médio e menor IAS é causada pela MENOR DEMANDA DE POTÊNCIA, nunca por "menor densidade do ar". Jamais inverta essa física em nenhuma frase.
5. COERÊNCIA LÓGICA E AUDITORIA IMPLACÁVEL (ZERO AUTOCONTRADIÇÃO):
   - Antes de redigir a síntese e o parecer final, valide contra o bloco de VEREDITO PRÉ-AUDITADO DE LIMITES: se existir QUALQUER item de LINHA VERMELHA (inclusive Nh > 100% ou RPM > 2700), é ESTRITAMENTE PROIBIDO escrever "nenhum parâmetro ultrapassou a red line", "não resultaram em violação da red line" ou "dentro dos limites operacionais".
   - Sempre quantifique margens residuais (ex.: "163 lb.ft abaixo de 1795 lb.ft") ou ultrapassagens (ex.: "+2.0% acima de 100.0%").
   - Distinga claramente eventos NO SOLO (Vel: 0 kt) de eventos EM VOO.
6. FRONTEIRA DE MANUTENÇÃO E ZERO META-COMENTÁRIOS:
   - PROIBIDO prescrever ou sugerir manutenção, inspeção mecânica, revisão, boroscopia, troca de peças ou frases como "monitoramento de vibração é recomendado", "recomendação de monitoramento", "indica necessidade de inspeção mecânica", "nota de integridade" ou "nenhuma suposição externa foi introduzida".
7. FORMATO RÍGIDO DE TABELAS E ESTILO EXECUTIVO:
   - Respeite EXATAMENTE a estrutura, numeração e quantidade de colunas das tabelas do modelo (nunca expanda tabelas para 8 ou 9 colunas; se houver uma tabela pré-preenchida no prompt, copie-a integralmente).
   - Inicie cada tópico interpretativo com um rótulo temático real em negrito (ex.: `* **Margem Térmica T5/ITT:** ...`, `* **Comportamento do Cilindro 6:** ...`). NUNCA escreva literalmente as palavras "Título Técnico".
   - Se `Voo invertido` for `0s` e a Força G mínima for positiva (> 0G), NUNCA afirme que houve voo invertido sustentado (trata-se de manobras acrobáticas/alta atitude sob carga G positiva).
   - Em motor a pistão aspirado (Lycoming IO-540), a altitude maior REDUZ a pressão atmosférica máxima disponível na admissão (MAP), nunca diga que "altitude alta exigiu aumento de MAP".
   - Use apenas espaços e hifens normais (sem caracteres invisíveis), sem linhas '---', sem tags HTML (<br>) e sem emojis."""

def obter_credencial_ia():
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass
    return PADRAO_API_KEY.strip()

def gerar_parecer_contingencia(max_g, min_g, pico_tq, pico_itt, pico_ng, pico_nh, alertas):
    """Gera análise descritiva estruturada automaticamente caso esteja offline ou sem chave ativa."""
    status_geral = "OPERAÇÃO INTEGRAL DENTRO DO ENVELOPE NOMINAL" if not alertas else "REGISTRO DE EXCEDÊNCIA OPERACIONAL NO PERFIL"
    bloco_alertas = "\n".join([f"* {a}" for a in alertas]) if alertas else "* **Sem Ocorrências:** Todos os sensores de célula e motor mantiveram-se dentro dos limites previstos para o perfil configurado."

    return f"""# ANÁLISE TÉCNICA DETALHADA DE VOO E PERFORMANCE (SOLO)
## 1. PERFIL OPERACIONAL E SÍNTESE DO VOO
* **Enquadramento Global:** **{status_geral}**
* **Envelope Estrutural (Força G):** A aeronave operou entre fator de carga mínimo de **{min_g:.2f}G** e máximo de **+{max_g:.2f}G** durante a missão.

## 2. PERFORMANCE DO GRUPO MOTOPROPULSOR
* **Torque e Propulsão:** Pico registrado de **{pico_tq:.0f} lb.ft** de Torque e rotação máxima de hélice (**Nh**) de **{pico_nh:.1f}%**.
* **Regime Termodinâmico:** Temperatura inter-turbinas (**T5/ITT**) atingiu pico de **{pico_itt:.0f} ºC**, acompanhada por rotação máxima do gerador de gás (**Ng**) de **{pico_ng:.1f}%**.

## 3. EVENTOS E EXCEDÊNCIAS REGISTRADAS
{bloco_alertas}"""

def gerar_parecer_contingencia_pistao(max_g, min_g, pico_rpm, pico_map, pico_cht, pico_egt, spread_egt, alertas):
    """Gera análise descritiva estruturada automaticamente para motor a pistão (T-25M) caso esteja offline."""
    status_geral = "OPERAÇÃO INTEGRAL DENTRO DO ENVELOPE NOMINAL" if not alertas else "REGISTRO DE EXCEDÊNCIA / ANOMALIA OPERACIONAL"
    bloco_alertas = "\n".join([f"* {a}" for a in alertas]) if alertas else "* **Sem Ocorrências:** Todos os sensores de célula e motor mantiveram-se dentro dos limites previstos."

    return f"""# ANÁLISE TÉCNICA DETALHADA DE VOO E PERFORMANCE - T-25M (PISTÃO)
## 1. PERFIL OPERACIONAL E SÍNTESE DO VOO
* **Enquadramento Global:** **{status_geral}**
* **Envelope Estrutural (Força G):** A aeronave operou entre fator de carga mínimo de **{min_g:.2f}G** e máximo de **+{max_g:.2f}G** durante a missão.

## 2. PERFORMANCE DO MOTOR LYCOMING IO-540 (6 CILINDROS)
* **Rotação e Admissão:** Pico registrado de **{pico_rpm:.0f} RPM** e pressão de admissão (**MAP**) máxima de **{pico_map:.1f} inHg**.
* **Regime Térmico dos Cilindros:** Pico de **CHT** de **{pico_cht:.0f} ºF**, pico de **EGT** de **{pico_egt:.0f} ºF** e dispersão máxima entre cilindros (*Spread EGT*) de **{spread_egt:.0f} ºF**.

## 3. EVENTOS, ANOMALIAS E EXCEDÊNCIAS REGISTRADAS
{bloco_alertas}"""

def gerar_texto_ia(prompt_texto):
    credencial = obter_credencial_ia()
    if not credencial:
        raise RuntimeError("Chave de API não configurada em st.secrets['GEMINI_API_KEY'].")

    if credencial.startswith("gsk_"):
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {credencial}"
        }
        modelos_preferidos = [
            "llama-3.3-70b-versatile",
            "meta-llama/llama-4-maverick-17b-128e-instruct",
            "meta-llama/llama-4-scout-17b-16e-instruct",
            "qwen/qwen3-32b",
            "openai/gpt-oss-120b",
            "llama3-70b-8192",
            "llama-3.1-8b-instant"
        ]
        try:
            r_mod = requests.get("https://api.groq.com/openai/v1/models", headers=headers, timeout=10)
            if r_mod.status_code == 200:
                bloqueados = ["whisper", "guard", "tts", "vision", "embed", "playai", "allam", "compound"]
                ativos = [
                    m["id"] for m in r_mod.json().get("data", [])
                    if not any(x in m["id"].lower() for x in bloqueados)
                ]
                ordenados = [m for m in modelos_preferidos if m in ativos]
                restantes_grandes = [
                    m for m in ativos
                    if m not in ordenados and not any(p in m.lower() for p in ["8b", "9b", "7b", "3b", "1b"])
                ]
                restantes_pequenos = [m for m in ativos if m not in ordenados and m not in restantes_grandes]
                if ordenados or restantes_grandes or restantes_pequenos:
                    modelos_preferidos = ordenados + restantes_grandes + restantes_pequenos
        except Exception:
            pass

        ultimo_erro_groq = ""
        url = "https://api.groq.com/openai/v1/chat/completions"

        for mod in modelos_preferidos:
            payload = {
                "model": mod,
                "messages": [
                    {"role": "system", "content": SYSTEM_PROMPT_FDM},
                    {"role": "user", "content": prompt_texto}
                ],
                "temperature": 0.15,
                "max_tokens": 8192
            }
            if "gpt-oss" in mod.lower():
                payload["reasoning_effort"] = "low"
            elif "qwen" in mod.lower():
                payload["reasoning_effort"] = "none"
            resp = requests.post(url, headers=headers, json=payload, timeout=90)
            if resp.status_code == 400:
                # Fallback limpo caso o modelo não aceite reasoning_effort ou 8192 tokens
                payload.pop("reasoning_effort", None)
                payload["max_tokens"] = 4096
                resp = requests.post(url, headers=headers, json=payload, timeout=90)
            if resp.status_code == 200:
                st.session_state["ultimo_modelo_ia"] = mod
                txt_out = resp.json()["choices"][0]["message"]["content"]
                txt_out = re.sub(r'<think>.*?</think>', '', txt_out, flags=re.DOTALL).strip()
                txt_out = txt_out.replace('\u202f', ' ').replace('\u00a0', ' ').replace('\u2011', '-')
                return txt_out
            ultimo_erro_groq = f"Erro na Groq ({resp.status_code}) [{mod}]: {resp.text}"

        raise RuntimeError(ultimo_erro_groq)

    modelos_tentativa = ["gemini-2.5-flash", "gemini-2.5-pro", "gemini-2.0-flash"]
    payload = {
        "systemInstruction": {"parts": [{"text": SYSTEM_PROMPT_FDM}]},
        "contents": [{"parts": [{"text": prompt_texto}]}],
        "generationConfig": {"temperature": 0.15, "maxOutputTokens": 8192}
    }
    ultimo_erro = ""

    for mod in modelos_tentativa:
        url_key = f"https://generativelanguage.googleapis.com/v1beta/models/{mod}:generateContent?key={credencial}"
        resp = requests.post(url_key, headers={"Content-Type": "application/json"}, json=payload, timeout=60)
        if resp.status_code == 200:
            st.session_state["ultimo_modelo_ia"] = mod
            txt_out = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
            txt_out = txt_out.replace('\u202f', ' ').replace('\u00a0', ' ').replace('\u2011', '-')
            return txt_out
        if credencial.startswith("AQ."):
            url_bearer = f"https://generativelanguage.googleapis.com/v1beta/models/{mod}:generateContent"
            headers_b = {"Content-Type": "application/json", "Authorization": f"Bearer {credencial}"}
            resp_b = requests.post(url_bearer, headers=headers_b, json=payload, timeout=60)
            if resp_b.status_code == 200:
                st.session_state["ultimo_modelo_ia"] = mod
                return resp_b.json()["candidates"][0]["content"]["parts"][0]["text"]
        ultimo_erro = f"Status {resp.status_code} [{mod}]: {resp.text}"

    raise RuntimeError(f"Não foi possível autenticar na API. Detalhe: {ultimo_erro}")

def sanitizar_bloco_ia(texto):
    if not texto:
        return ""
    txt = re.sub(r'<think>.*?</think>', '', str(texto), flags=re.DOTALL)
    txt = txt.replace('\u202f', ' ').replace('\u00a0', ' ').replace('\u2011', '-')
    linhas_ok = []
    proibidos_meta = (
        "recomendação de vigilância", "recomendacao de vigilancia",
        "recomendação de monitoramento", "recomendacao de monitoramento",
        "nota de integridade", "conforme política de auditoria",
        "conforme politica de auditoria", "nenhuma suposição externa"
    )
    for ln in txt.splitlines():
        s = ln.strip()
        if not s:
            continue
        # Remove linhas de tabela Markdown ou separadores caso o modelo tente repetir tabelas
        if (s.startswith("|") and s.count("|") >= 2) or s.startswith("---") or s.startswith("#"):
            continue
        s_low = s.lower()
        if any(p in s_low for p in proibidos_meta):
            continue
        s = re.sub(r'(?i)t[ií]tulo\s+t[eé]cnico\s*[:–—-]\s*', '', s)
        # Remove vazamento de nomes de tags internas (ex: "já descritos em [[SEC3]]")
        s = re.sub(r'(?i),?\s*(?:já\s+descrit[oa]s?|conforme|detalhad[oa]s?)?\s*(?:em|na|no)\s*\[\[\s*(?:SEC\d+|SINTESE)\s*\]\]', '', s)
        s = re.sub(r'\[\[\s*(?:SEC\d+|SINTESE)\s*\]\]', '', s, flags=re.IGNORECASE)
        # Remove cláusulas finais de meta-comentário sobre manutenção
        s = re.sub(r'(?i),?\s*sem necessidade de (?:inferir|sugerir|prescrever) manutenção(?:\s+adicional)?(?:\s+neste\s+(?:relatório|laudo))?', '', s)
        s = re.sub(r'\s+([.,;:])', r'\1', s)
        s = re.sub(r'\s{2,}', ' ', s).strip()
        if s:
            linhas_ok.append(s)
    return "\n".join(linhas_ok).strip()

def extrair_secoes_ia(texto_bruto, tags, fallbacks=None):
    """Extrai blocos delimitados por [[TAG]] da resposta enxuta da IA e aplica sanitização e fallback."""
    fallbacks = fallbacks or {}
    txt = re.sub(r'<think>.*?</think>', '', str(texto_bruto), flags=re.DOTALL).strip()
    resultado = {}
    padrao = re.compile(r'(?:^|\n)\s*(?:#+\s*)?(?:\*\*)?\[\[\s*([A-Z0-9_]+)\s*\]\](?:\*\*)?\s*:?\s*', re.IGNORECASE)
    matches = list(padrao.finditer(txt))
    encontrados = {}
    for idx, m in enumerate(matches):
        chave = m.group(1).upper().replace("_", "")
        ini = m.end()
        fim = matches[idx + 1].start() if idx + 1 < len(matches) else len(txt)
        encontrados[chave] = sanitizar_bloco_ia(txt[ini:fim])

    for tg in tags:
        k_norm = tg.upper().replace("_", "")
        val = encontrados.get(k_norm, "").strip()
        resultado[tg] = val if val else fallbacks.get(tg, "")
    return resultado


# ==========================================
# 0. SISTEMA DE AUTENTICAÇÃO
# ==========================================
ARQUIVO_USUARIOS = "banco_usuarios.json"

def criar_admin_padrao():
    return {
        "Filipe_Iack": {
            "senha": "210772",
            "nome": "Filipe Iack",
            "email": "admin@telemetria.com",
            "organizacao": "AFA - Master"
        }
    }

def carregar_usuarios():
    dados = ler_json_nuvem(ARQUIVO_USUARIOS, criar_admin_padrao)
    if not isinstance(dados, dict) or not dados:
        dados = criar_admin_padrao()
    if "Filipe_Iack" not in dados:
        dados["Filipe_Iack"] = criar_admin_padrao()["Filipe_Iack"]
    return dados

def salvar_usuarios(usuarios):
    return salvar_json_nuvem(ARQUIVO_USUARIOS, usuarios)

usuarios_permitidos = carregar_usuarios()

if "usuario_logado" not in st.session_state:
    st.session_state.usuario_logado = None
if "nome_logado" not in st.session_state:
    st.session_state.nome_logado = None

if st.session_state.usuario_logado is None:
    st.markdown("<br>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1.2, 1.8, 1.2])

    with col2:
        def _trocar_tema_login():
            st.session_state.tema_ui = st.session_state.radio_tema_login

        st.radio(
            "Tema Visual:",
            ["Claro (Diurno)", "Escuro (Cockpit)"],
            index=0 if "Claro" in st.session_state.tema_ui else 1,
            horizontal=True,
            label_visibility="collapsed",
            key="radio_tema_login",
            on_change=_trocar_tema_login
        )

        st.markdown(f"""
        <div style="background: {T['bg_card_grad']}; border: 1px solid {T['border']}; border-top: 4px solid {T['accent']}; border-radius: 14px; padding: 30px 32px; box-shadow: 0 12px 30px rgba(0,0,0,0.12); text-align: center; margin-bottom: 20px;">
            <div style="display: inline-block; background: rgba(29, 78, 216, 0.12); border: 1px solid rgba(29, 78, 216, 0.3); color: {T['accent']}; font-size: 11px; font-weight: 700; letter-spacing: 1.5px; padding: 4px 12px; border-radius: 20px; margin-bottom: 12px;">
                FLIGHT DATA MONITORING SYSTEM
            </div>
            <div style="margin: 0; color: {T['txt_main']}; font-size: 26px; font-weight: 700;">AeroTelemetry Tactical</div>
            <p style="margin: 6px 0 0 0; color: {T['txt_sec']}; font-size: 13.5px;">Plataforma Integrada de Análise de Voo, Motores e Inspetoria Técnica</p>
        </div>
        """, unsafe_allow_html=True)

        aba_login, aba_cadastro = st.tabs(["ACESSAR CREDENCIAIS", "CADASTRAR OPERADOR"])

        with aba_login:
            st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
            usuario_input = st.text_input("Identificação de Usuário (ID)", key="log_user", placeholder="Ex: Filipe_Iack")
            senha_input = st.text_input("Chave de Segurança (Senha)", type="password", key="log_pass", placeholder="••••••••")
            st.markdown("<div style='height: 6px'></div>", unsafe_allow_html=True)

            if st.button("AUTENTICAR NO SISTEMA", use_container_width=True):
                if usuario_input in usuarios_permitidos:
                    dados_usuario = usuarios_permitidos[usuario_input]
                    senha_correta = False
                    if isinstance(dados_usuario, str) and dados_usuario == senha_input:
                        senha_correta = True
                        st.session_state.nome_logado = usuario_input
                    elif isinstance(dados_usuario, dict) and dados_usuario.get("senha") == senha_input:
                        senha_correta = True
                        st.session_state.nome_logado = dados_usuario.get("nome", usuario_input)

                    if senha_correta:
                        st.session_state.usuario_logado = usuario_input
                        st.session_state["_abrir_sidebar"] = True
                        st.rerun()
                    else:
                        st.error("Credenciais inválidas. Verifique seu ID e Senha.")
                else:
                    st.error("Operador não localizado na base de dados.")

        with aba_cadastro:
            st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
            novo_nome = st.text_input("Nome e Posto / Graduação", key="cad_nome")
            novo_email = st.text_input("E-mail Institucional / Contato", key="cad_email")
            nova_org = st.text_input("Esquadrão / Unidade Aérea", key="cad_org")

            c_cad1, c_cad2 = st.columns(2)
            with c_cad1:
                novo_usuario = st.text_input("ID de Login", key="cad_user")
            with c_cad2:
                nova_senha = st.text_input("Definir Senha", type="password", key="cad_pass")

            if st.button("REGISTRAR OPERADOR", use_container_width=True):
                if novo_usuario in usuarios_permitidos:
                    st.warning("Este ID de usuário já está em uso.")
                elif not novo_usuario or not nova_senha or not novo_nome or not novo_email:
                    st.warning("Preencha todos os campos obrigatórios.")
                else:
                    usuarios_permitidos[novo_usuario] = {
                        "senha": nova_senha,
                        "nome": novo_nome,
                        "email": novo_email,
                        "organizacao": nova_org,
                        "data_cadastro": datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    }
                    salvou_nuvem = salvar_usuarios(usuarios_permitidos)
                    st.success(f"Credencial de {novo_nome} habilitada{' na nuvem' if salvou_nuvem else ''}. Acesse pela aba de Login.")

    st.stop()


# ==========================================
# 1. GERENCIADOR DE PERFIS (COM PERSISTÊNCIA EM NUVEM)
# ==========================================
_user_safe = re.sub(r'[^a-zA-Z0-9_-]', '_', str(st.session_state.usuario_logado))
ARQUIVO_PERFIS = f"perfis_{_user_safe}.json"

PERFIS_PADRAO = {
    "T-27M (Oficial)": {
        "tipo_motor": "Turbina / Turboélice",
        "tipo_aeronave": "Asa Fixa",
        "qtd_motores": 1,
        "g_max": 6.0, "g_min": -3.0,
        "tq_red": 1795.0, "tq_yel": 1795.0,
        "itt_red": 790.0, "itt_yel": 740.0,
        "ng_red": 101.5, "ng_yel": 100.0,
        "nh_red": 100.0, "nh_yel": 100.0,
        "oilt_red": 99.0, "oilt_min_green": 10.0,
        "oilp_red": 95.0, "oilp_min_green": 40.0
    },
    "T-25M (Oficial)": {
        "tipo_motor": "Pistão (6 Cilindros)",
        "tipo_aeronave": "Asa Fixa",
        "qtd_motores": 1,
        "g_max": 6.0, "g_min": -3.0,
        "rpm_red": 2700.0, "rpm_yel": 2700.0,
        "map_red": 30.0, "map_yel": 30.0,
        "cht_red": 475.0, "cht_yel": 435.0,
        "egt_red": 1650.0, "egt_yel": 1550.0,
        "oilt_red": 240.0, "oilt_min_green": 140.0,
        "oilp_red": 101.0, "oilp_min_green": 25.0,
        "fpres_red": 11.0, "fpres_min_green": 1.0,
        "volt_min": 20.0
    },
    "Multi-Motor (Padrão)": {
        "tipo_motor": "Turbina / Turboélice",
        "tipo_aeronave": "Asa Fixa",
        "qtd_motores": 2,
        "g_max": 2.5, "g_min": 0.0,
        "tq_red": 1500.0, "tq_yel": 1400.0,
        "itt_red": 850.0, "itt_yel": 800.0,
        "ng_red": 100.0, "ng_yel": 98.0,
        "nh_red": 100.0, "nh_yel": 98.0,
        "oilt_red": 100.0, "oilt_min_green": 20.0,
        "oilp_red": 90.0, "oilp_min_green": 60.0
    }
}

def carregar_perfis():
    dados = ler_json_nuvem(ARQUIVO_PERFIS, lambda: json.loads(json.dumps(PERFIS_PADRAO)))
    if not isinstance(dados, dict) or not dados:
        dados = json.loads(json.dumps(PERFIS_PADRAO))
    precisa_salvar = False
    for k_of in ["T-27M (Oficial)", "T-25M (Oficial)"]:
        if k_of not in dados:
            dados[k_of] = PERFIS_PADRAO[k_of].copy()
            precisa_salvar = True
    for k_p, v_p in dados.items():
        if "tipo_motor" not in v_p:
            v_p["tipo_motor"] = "Pistão (6 Cilindros)" if "T-25" in k_p.upper() else "Turbina / Turboélice"
    # Auto-saneamento do perfil oficial T-25M caso tenha herdado limites antigos em °C/PSI do T-27M na nuvem
    p_t25 = dados.get("T-25M (Oficial)", {})
    def _fval(d, k, pad):
        try:
            v = d.get(k, "")
            return float(v) if str(v).strip() != "" else pad
        except Exception:
            return pad
    if (
        p_t25.get("tipo_motor") != "Pistão (6 Cilindros)"
        or _fval(p_t25, "oilt_red", 0) < 150.0
        or _fval(p_t25, "oilt_min_green", 0) < 50.0
        or _fval(p_t25, "oilp_red", 0) < 100.0
        or _fval(p_t25, "oilp_min_green", 99) > 30.0
        or _fval(p_t25, "rpm_red", 0) < 2000.0
    ):
        dados["T-25M (Oficial)"] = PERFIS_PADRAO["T-25M (Oficial)"].copy()
        precisa_salvar = True
    if precisa_salvar:
        try:
            salvar_json_nuvem(ARQUIVO_PERFIS, dados)
        except Exception:
            pass
    # Mantém T-27M (Oficial) e T-25M (Oficial) sempre no topo do seletor
    ordenados = {}
    for k_of in ["T-27M (Oficial)", "T-25M (Oficial)"]:
        if k_of in dados:
            ordenados[k_of] = dados[k_of]
    for k_p, v_p in dados.items():
        if k_p not in ordenados:
            ordenados[k_p] = v_p
    return ordenados

def salvar_perfis(perfis):
    return salvar_json_nuvem(ARQUIVO_PERFIS, perfis)

perfis_salvos = carregar_perfis()


# ==========================================
# 2. INICIALIZAÇÃO DE VARIÁVEIS DE SESSÃO E SINCRONIZAÇÃO DE IA
# ==========================================
obs_keys = [
    'obs_resumo',
    'obs_egt',
    'obs_graficos',
    'obs_manobras',
    'obs_distancia',
    'obs_comparativo',
    'obs_3d'
]

for k in obs_keys:
    if k not in st.session_state:
        st.session_state[k] = ""

for sk in ["status_ia_solo", "status_ia_form", "status_ia_trend"]:
    if sk not in st.session_state:
        st.session_state[sk] = None

# Sincroniza as keys dos st.text_area ANTES de os widgets serem desenhados na tela
if st.session_state.pop("_sync_solo_ia", False):
    st.session_state["k_graf_rel"] = st.session_state.obs_graficos
    st.session_state["k_graf_manual"] = st.session_state.obs_graficos

if st.session_state.pop("_sync_form_ia", False):
    st.session_state["k_form_rel_ia"] = st.session_state.obs_comparativo
    st.session_state["k_comp"] = st.session_state.obs_comparativo

if st.session_state.pop("_sync_trend_ia", False):
    st.session_state["k_trend_rel_ia"] = st.session_state.obs_graficos
    st.session_state["k_comp_graficos"] = st.session_state.obs_graficos

for _wk, _orig in [
    ("k_graf_rel", "obs_graficos"),
    ("k_graf_manual", "obs_graficos"),
    ("k_form_rel_ia", "obs_comparativo"),
    ("k_comp", "obs_comparativo"),
    ("k_trend_rel_ia", "obs_graficos"),
    ("k_comp_graficos", "obs_graficos"),
]:
    if _wk not in st.session_state:
        st.session_state[_wk] = st.session_state[_orig]


# ==========================================
# 3. BARRA LATERAL (PAINEL DE COMANDO E INGESTÃO)
# ==========================================
if st.session_state.pop("_abrir_sidebar", False):
    components.html("""
    <script>
    (function() {
        function abrirSidebar() {
            try {
                const doc = window.parent.document;
                const sb = doc.querySelector('section[data-testid="stSidebar"]');
                if (sb && sb.getAttribute('aria-expanded') === 'true') return true;
                const btn = doc.querySelector(
                    '[data-testid="stExpandSidebarButton"] button, ' +
                    'button[data-testid="stExpandSidebarButton"], ' +
                    '[data-testid="stSidebarCollapsedControl"] button, ' +
                    '[data-testid="collapsedControl"] button, ' +
                    '[data-testid="stExpandSidebarButton"]'
                );
                if (btn) {
                    btn.click();
                    return true;
                }
            } catch (e) {}
            return false;
        }
        [100, 300, 700, 1200].forEach(function(ms) {
            setTimeout(abrirSidebar, ms);
        });
    })();
    </script>
    """, height=0)
_nuvem_ativa = _obter_config_gist()[0] is not None
_badge_nuvem = "<span style='color: #10b981; font-weight: 700;'>● Operacional (Nuvem)</span>" if _nuvem_ativa else "<span style='color: #10b981; font-weight: 700;'>● Operacional</span>"

st.sidebar.markdown(f"""
<div style="background: {T['bg_card_grad']}; border: 1px solid {T['border']}; border-left: 4px solid {T['accent']}; border-radius: 10px; padding: 14px 16px; margin-bottom: 12px; box-shadow: 0 2px 6px rgba(0,0,0,0.05);">
    <div style="font-size: 10px; font-weight: 700; color: {T['accent']}; letter-spacing: 1.2px; text-transform: uppercase;">INSPETOR CONECTADO</div>
    <div style="font-size: 15px; font-weight: 700; color: {T['txt_main']}; margin-top: 3px;">{st.session_state.nome_logado}</div>
    <div style="font-size: 11px; color: {T['txt_sec']}; margin-top: 2px;">Status: {_badge_nuvem}</div>
</div>
""", unsafe_allow_html=True)

if st.sidebar.button("ENCERRAR SESSÃO", use_container_width=True):
    st.session_state.usuario_logado = None
    st.session_state.nome_logado = None
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.markdown(f"<div style='font-size: 11px; font-weight: 700; color: {T['txt_sec']}; letter-spacing: 1px; text-transform: uppercase; margin-bottom: 6px;'>INGESTÃO DE TELEMETRIA (.CSV)</div>", unsafe_allow_html=True)
arquivos_up = st.sidebar.file_uploader(
    "Importar Log(s) Garmin:",
    type=['csv'],
    accept_multiple_files=True,
    label_visibility="collapsed"
)

st.sidebar.markdown("---")
st.sidebar.markdown(f"<div style='font-size: 11px; font-weight: 700; color: {T['txt_sec']}; letter-spacing: 1px; text-transform: uppercase; margin-bottom: 6px;'>CONFIGURAÇÃO DA AERONAVE</div>", unsafe_allow_html=True)

lista_perfis = list(perfis_salvos.keys())
prox_perfil = st.session_state.pop("_proximo_perfil", None)
if prox_perfil and prox_perfil in lista_perfis:
    st.session_state["perfil_ativo_sel"] = prox_perfil
elif "perfil_ativo_sel" in st.session_state and st.session_state["perfil_ativo_sel"] not in lista_perfis:
    st.session_state["perfil_ativo_sel"] = lista_perfis[0]

projeto_atual = st.sidebar.selectbox("Perfil de Envelope:", lista_perfis, key="perfil_ativo_sel")
p_dados = perfis_salvos[projeto_atual]

tipo_motor = p_dados.get("tipo_motor", "Pistão (6 Cilindros)" if "T-25" in projeto_atual.upper() else "Turbina / Turboélice")
e_pistao = (tipo_motor == "Pistão (6 Cilindros)")
tipo_projeto = p_dados.get("tipo_aeronave", "Asa Fixa")
qtd_motores_config = int(p_dados.get("qtd_motores", 1))

st.sidebar.markdown(f"""
<div style="display: flex; gap: 8px; margin-top: 6px; margin-bottom: 10px;">
    <div style="flex: 1; background: {T['bg_card']}; border: 1px solid {T['border']}; border-radius: 8px; padding: 8px 10px; text-align: center;">
        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 600; text-transform: uppercase;">Arquitetura</div>
        <div style="font-size: 12px; font-weight: 700; color: {T['txt_main']}; margin-top: 2px;">{"Pistão 6 Cil." if e_pistao else tipo_projeto}</div>
    </div>
    <div style="flex: 1; background: {T['bg_card']}; border: 1px solid {T['border']}; border-radius: 8px; padding: 8px 10px; text-align: center;">
        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 600; text-transform: uppercase;">Propulsão</div>
        <div style="font-size: 12px; font-weight: 700; color: {T['accent']}; margin-top: 2px;">{qtd_motores_config} Motor(es)</div>
    </div>
</div>
""", unsafe_allow_html=True)

st.sidebar.markdown("---")
st.sidebar.markdown(f"<div style='font-size: 11px; font-weight: 700; color: {T['txt_sec']}; letter-spacing: 1px; text-transform: uppercase; margin-bottom: 6px;'>MODO DE MISSÃO</div>", unsafe_allow_html=True)
modo_analise = st.sidebar.radio(
    "Selecione o perfil de análise:",
    ["Voo Solo / Trend Monitoring", "Voo em Formatura (Líder e Ala)"],
    label_visibility="collapsed"
)

st.sidebar.markdown("---")
st.sidebar.markdown(f"<div style='font-size: 11px; font-weight: 700; color: {T['txt_sec']}; letter-spacing: 1px; text-transform: uppercase; margin-bottom: 6px;'>APARÊNCIA DO PAINEL</div>", unsafe_allow_html=True)
escolha_tema = st.sidebar.radio(
    "Tema Visual:",
    ["Claro (Diurno)", "Escuro (Cockpit)"],
    index=0 if "Claro" in st.session_state.tema_ui else 1,
    label_visibility="collapsed"
)
if escolha_tema != st.session_state.tema_ui:
    st.session_state.tema_ui = escolha_tema
    st.rerun()

st.sidebar.markdown("---")

with st.sidebar.expander("Cadastrar Nova Aeronave", expanded=False):
    novo_projeto = st.text_input("Designação da Aeronave:", key="cad_anv_nome").strip()
    novo_tipo_mot = st.selectbox("Padrão de Motorização:", ["Turbina / Turboélice", "Pistão (6 Cilindros)"], key="cad_anv_tmot")
    nova_classe = st.selectbox("Categoria:", ["Asa Fixa", "Asa Rotativa"], key="cad_anv_classe")
    qtd_mot_novo = st.number_input("Nº de Motores:", min_value=1, max_value=6, value=1, key="cad_anv_mot")
    if st.button("Salvar Novo Perfil", use_container_width=True):
        if not novo_projeto:
            st.warning("Informe a designação da aeronave.")
        elif novo_projeto in perfis_salvos:
            st.warning("Já existe um perfil com esse nome.")
        else:
            base_modelo = "T-25M (Oficial)" if novo_tipo_mot == "Pistão (6 Cilindros)" else "T-27M (Oficial)"
            novo_dict = PERFIS_PADRAO[base_modelo].copy()
            novo_dict["tipo_motor"] = novo_tipo_mot
            novo_dict["tipo_aeronave"] = nova_classe
            novo_dict["qtd_motores"] = int(qtd_mot_novo)
            perfis_salvos[novo_projeto] = novo_dict
            salvar_perfis(perfis_salvos)
            st.session_state["_proximo_perfil"] = novo_projeto
            st.rerun()

with st.sidebar.expander("Editar / Excluir Perfil Ativo", expanded=False):
    st.caption("Renomeie, ajuste limites ou exclua o perfil selecionado acima.")
    e_perfil_oficial = projeto_atual in ["T-27M (Oficial)", "T-25M (Oficial)"]

    nome_editado = st.text_input(
        "Nome do Perfil:",
        value=projeto_atual,
        disabled=e_perfil_oficial,
        key=f"edit_nome_{projeto_atual}"
    ).strip()

    novo_tipo_aeronave = st.selectbox(
        "Categoria Atual:",
        ["Asa Fixa", "Asa Rotativa"],
        index=0 if tipo_projeto == "Asa Fixa" else 1,
        key=f"edit_cat_{projeto_atual}"
    )
    nova_qtd_mot = st.number_input(
        "Quantidade de Motores Atual:",
        min_value=1,
        max_value=6,
        value=qtd_motores_config,
        key=f"edit_mot_{projeto_atual}"
    )
    st.markdown("---")

    def ler_limite(label, chave, default_val=""):
        val_ini = p_dados.get(chave, default_val)
        val = st.text_input(
            label,
            value="" if val_ini is None else str(val_ini),
            key=f"lim_{projeto_atual}_{chave}"
        )
        try:
            return float(val) if val.strip() != "" else None
        except:
            return None

    l_g_max = ler_limite("Força G Máxima (+)", "g_max")
    l_g_min = ler_limite("Força G Mínima (-)", "g_min")

    if e_pistao:
        l_rpm_red = ler_limite("RPM Red Line (Máx)", "rpm_red", 2700.0)
        l_rpm_yel = ler_limite("RPM Início Arco Amarelo", "rpm_yel", 2700.0)
        l_map_red = ler_limite("MAP Red Line (inHg)", "map_red", 30.0)
        l_map_yel = ler_limite("MAP Início Arco Amarelo (inHg)", "map_yel", 30.0)
        l_cht_red = ler_limite("CHT Red Line (ºF)", "cht_red", 475.0)
        l_cht_yel = ler_limite("CHT Início Arco Amarelo (ºF)", "cht_yel", 435.0)
        l_egt_red = ler_limite("EGT Máx Referência (ºF)", "egt_red", 1650.0)
        l_egt_yel = ler_limite("EGT Alerta Alto (ºF)", "egt_yel", 1550.0)
        l_oilt_red = ler_limite("Temp Óleo Red Line (ºF)", "oilt_red", 240.0)
        l_oilt_min = ler_limite("Temp Óleo Mínima Arco Verde (ºF)", "oilt_min_green", 140.0)
        l_oilp_red = ler_limite("Pressão Óleo Red Line Máx (PSI)", "oilp_red", 101.0)
        l_oilp_min = ler_limite("Pressão Óleo Mínima (PSI)", "oilp_min_green", 25.0)
        l_fpres_red = ler_limite("Pressão Combustível Máx (PSI)", "fpres_red", 11.0)
        l_fpres_min = ler_limite("Pressão Combustível Mín Voo (PSI)", "fpres_min_green", 1.0)
        l_volt_min = ler_limite("Tensão Mínima Barramento (V)", "volt_min", 20.0)
        l_tq_red = l_tq_yel = l_ng_red = l_ng_yel = l_nh_red = l_nh_yel = l_itt_red = l_itt_yel = None
    else:
        l_tq_red = ler_limite("Torque Red Line", "tq_red")
        l_tq_yel = ler_limite("Torque Início Arco Amarelo", "tq_yel")
        l_ng_red = ler_limite("Ng Red Line", "ng_red")
        l_ng_yel = ler_limite("Ng Início Arco Amarelo", "ng_yel")
        l_nh_red = ler_limite("Nh Red Line", "nh_red")
        l_nh_yel = ler_limite("Nh Início Arco Amarelo", "nh_yel")
        l_itt_red = ler_limite("T5 / ITT Red Line", "itt_red")
        l_itt_yel = ler_limite("T5 / ITT Início Arco Amarelo", "itt_yel")
        l_oilt_red = ler_limite("Temp Óleo Red Line", "oilt_red")
        l_oilt_min = ler_limite("Temp Óleo Mínima (Arco Verde)", "oilt_min_green")
        l_oilp_red = ler_limite("Pressão Óleo Red Line", "oilp_red")
        l_oilp_min = ler_limite("Pressão Óleo Mínima (Luz Press Óleo)", "oilp_min_green")
        l_rpm_red = l_rpm_yel = l_map_red = l_map_yel = l_cht_red = l_cht_yel = l_egt_red = l_egt_yel = l_fpres_red = l_fpres_min = l_volt_min = None

    if st.button("Salvar Alterações do Perfil", use_container_width=True, key="btn_salvar_perfil"):
        nome_destino = projeto_atual if e_perfil_oficial else nome_editado
        if not nome_destino:
            st.warning("O nome do perfil não pode ficar vazio.")
        elif nome_destino != projeto_atual and nome_destino in perfis_salvos:
            st.warning(f"Já existe um perfil chamado '{nome_destino}'.")
        else:
            dados_novos = {
                "tipo_motor": tipo_motor,
                "tipo_aeronave": novo_tipo_aeronave,
                "qtd_motores": int(nova_qtd_mot),
                "g_max": l_g_max,
                "g_min": l_g_min,
                "oilt_red": l_oilt_red,
                "oilt_min_green": l_oilt_min,
                "oilp_red": l_oilp_red,
                "oilp_min_green": l_oilp_min
            }
            if e_pistao:
                dados_novos.update({
                    "rpm_red": l_rpm_red, "rpm_yel": l_rpm_yel,
                    "map_red": l_map_red, "map_yel": l_map_yel,
                    "cht_red": l_cht_red, "cht_yel": l_cht_yel,
                    "egt_red": l_egt_red, "egt_yel": l_egt_yel,
                    "fpres_red": l_fpres_red, "fpres_min_green": l_fpres_min,
                    "volt_min": l_volt_min
                })
            else:
                dados_novos.update({
                    "tq_red": l_tq_red, "tq_yel": l_tq_yel,
                    "itt_red": l_itt_red, "itt_yel": l_itt_yel,
                    "ng_red": l_ng_red, "ng_yel": l_ng_yel,
                    "nh_red": l_nh_red, "nh_yel": l_nh_yel
                })
            dados_novos = {k: (v if v is not None else "") for k, v in dados_novos.items()}
            if nome_destino != projeto_atual:
                del perfis_salvos[projeto_atual]
            perfis_salvos[nome_destino] = dados_novos
            salvar_perfis(perfis_salvos)
            st.session_state["_proximo_perfil"] = nome_destino
            st.rerun()

    st.markdown("---")
    if e_perfil_oficial:
        st.caption("Os perfis oficiais T-27M e T-25M são protegidos e não podem ser excluídos.")
    else:
        conf_del = st.checkbox(
            f"Confirmar exclusão de '{projeto_atual}'",
            key=f"conf_del_{projeto_atual}"
        )
        if st.button(
            "Excluir Perfil Selecionado",
            use_container_width=True,
            disabled=not conf_del,
            key="btn_excluir_perfil"
        ):
            del perfis_salvos[projeto_atual]
            salvar_perfis(perfis_salvos)
            st.session_state["_proximo_perfil"] = "T-27M (Oficial)"
            st.rerun()


# ==========================================
# 4. CABEÇALHO EXECUTIVO E FUNÇÕES MATEMÁTICAS
# ==========================================
st.markdown(f"""
<div style="background: {T['bg_header']}; border: 1px solid {T['border']}; border-bottom: 3px solid #3b82f6; border-radius: 12px; padding: 18px 24px; margin-bottom: 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 15px; box-shadow: 0 4px 15px rgba(0,0,0,0.12);">
    <div>
        <div style="display: flex; align-items: center; gap: 10px;">
            <span style="background: #2563eb; color: #fff; font-size: 10px; font-weight: 800; padding: 3px 8px; border-radius: 4px; letter-spacing: 1px;">GARMIN G1000 / G3000 / TXi</span>
            <span style="color: {T['sub_header']}; font-size: 12px; font-family: 'JetBrains Mono', Consolas, monospace;">FDM ENGINE v4.2 • HÍBRIDO AUDITADO</span>
        </div>
        <div style="margin: 6px 0 0 0; font-size: 26px; font-weight: 700; color: {T['txt_header']}; letter-spacing: -0.3px;">Centro de Telemetria e Inspetoria de Voo</div>
    </div>
    <div style="display: flex; gap: 12px; align-items: center;">
        <div style="background: {T['bg_badge_header']}; border: 1px solid rgba(255,255,255,0.2); border-radius: 8px; padding: 8px 16px; text-align: right;">
            <div style="font-size: 10px; color: {T['sub_header']}; text-transform: uppercase; letter-spacing: 0.8px;">Aeronave Ativa</div>
            <div style="font-size: 15px; font-weight: 700; color: #ffffff; font-family: 'JetBrains Mono', Consolas, monospace;">{projeto_atual}</div>
        </div>
        <div style="background: {T['bg_badge_header']}; border: 1px solid rgba(255,255,255,0.2); border-radius: 8px; padding: 8px 16px; text-align: right;">
            <div style="font-size: 10px; color: {T['sub_header']}; text-transform: uppercase; letter-spacing: 0.8px;">Modo Operacional</div>
            <div style="font-size: 14px; font-weight: 600; color: #ffffff;">{"Formatura Tática" if "Formatura" in modo_analise else "Solo / Trend Monitoring"}</div>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

def formatar_duracao(td):
    total_seg = int(td.total_seconds())
    if total_seg < 0:
        return "00:00:00"
    horas = total_seg // 3600
    minutos = (total_seg % 3600) // 60
    segundos = total_seg % 60
    return f"{horas:02d}:{minutos:02d}:{segundos:02d}"

@st.cache_data
def processar_dados(file_bytes, e_pistao=False):
    df = pd.read_csv(io.BytesIO(file_bytes), skiprows=2, low_memory=False)
    df.columns = df.columns.str.strip()

    if 'Lcl Date' in df.columns:
        df['Lcl Date'] = df['Lcl Date'].astype(str).str.strip()
    if 'Lcl Time' in df.columns:
        df['Lcl Time'] = df['Lcl Time'].astype(str).str.strip()

    if 'Lcl Date' in df.columns and 'Lcl Time' in df.columns:
        df['Datetime'] = pd.to_datetime(df['Lcl Date'] + ' ' + df['Lcl Time'], errors='coerce')
    else:
        df['Datetime'] = pd.to_datetime(df['Lcl Time'], errors='coerce')

    colunas_numericas = [
        'AltMSL', 'AltB', 'IAS', 'GndSpd', 'VSpd', 'Pitch', 'Roll', 'NormAc', 'LatAc',
        'Latitude', 'Longitude', 'volt1', 'volt2', 'bus1volts', 'bus2volts',
        'amp1', 'amp2', 'alt1amps', 'alt2amps',
        'FQtyL', 'FQtyC', 'FQtyR', 'FQtyAux1', 'FQtyAux2'
    ]

    for i in range(1, 7):
        colunas_numericas.extend([
            f'E{i} Torq ft lbs', f'E{i} ITT', f'E{i} NP %',
            f'E{i} NG', f'E{i} FFlow', f'E{i} FPres', f'E{i} OilP', f'E{i} OilT',
            f'E{i} MAP', f'E{i} RPM', f'E{i} %Pwr', f'E{i} PEGT'
        ])
        for cil in range(1, 7):
            colunas_numericas.extend([f'E{i} EGT{cil}', f'E{i} CHT{cil}'])

    for col in colunas_numericas:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # Normaliza NormAc do GDU TXi (aceleração incremental com 0.0G no solo) para Fator de Carga total (1.0G)
    if 'NormAc' in df.columns and 'IAS' in df.columns:
        solo_g = df[df['IAS'] < 5]['NormAc'].dropna()
        if not solo_g.empty and -0.25 <= solo_g.median() <= 0.25:
            df['NormAc'] = df['NormAc'] + 1.0

    for i in range(1, 7):
        if f'E{i} OilT' in df.columns:
            df[f'E{i} OilT_Celsius'] = (df[f'E{i} OilT'] - 32) / 1.8
        if f'E{i} FFlow' in df.columns:
            df[f'E{i} FFlow_LPH'] = df[f'E{i} FFlow'] * 3.78541
        egt_cols = [f'E{i} EGT{c}' for c in range(1, 7) if f'E{i} EGT{c}' in df.columns]
        if egt_cols:
            df[f'E{i} EGT_Max'] = df[egt_cols].max(axis=1)
            df[f'E{i} EGT_Min'] = df[egt_cols].min(axis=1)
            df[f'E{i} EGT_Mean'] = df[egt_cols].mean(axis=1)
            df[f'E{i} EGT_Spread'] = df[f'E{i} EGT_Max'] - df[f'E{i} EGT_Min']
        cht_cols = [f'E{i} CHT{c}' for c in range(1, 7) if f'E{i} CHT{c}' in df.columns]
        if cht_cols:
            df[f'E{i} CHT_Max'] = df[cht_cols].max(axis=1)
            df[f'E{i} CHT_Mean'] = df[cht_cols].mean(axis=1)

    for tq_col in ['FQtyL', 'FQtyR', 'FQtyAux1', 'FQtyAux2']:
        if tq_col in df.columns:
            df[f'{tq_col}_LT'] = df[tq_col] * 3.78541

    df = df.dropna(subset=['Datetime']).sort_values('Datetime')
    return df

def formula_haversine(lat1, lon1, lat2, lon2):
    phi1 = np.deg2rad(lat1)
    phi2 = np.deg2rad(lat2)
    dphi = np.deg2rad(lat2 - lat1)
    dlambda = np.deg2rad(lon2 - lon1)

    a = np.sin(dphi / 2.0)**2 + np.cos(phi1) * np.cos(phi2) * np.sin(dlambda / 2.0)**2
    c = 2.0 * np.arctan2(np.sqrt(a), np.sqrt(1.0 - a))

    R = 6371000.0
    return R * c

def verificar_temporizador(df, coluna, limite_valor, segundos_necessarios):
    if coluna not in df.columns:
        return False
    acima_limite = df[coluna] > limite_valor
    consecutivos = acima_limite.groupby((~acima_limite).cumsum()).sum()
    return consecutivos.max() >= segundos_necessarios

def calcular_minutos_voo(df):
    if 'IAS' in df.columns:
        voo = df[df['IAS'] > 40]
        if not voo.empty:
            t0 = voo['Datetime'].iloc[0]
            return (df['Datetime'] - t0).dt.total_seconds() / 60.0
    return (df['Datetime'] - df['Datetime'].iloc[0]).dt.total_seconds() / 60.0
    
def filtrar_janela_voo(df):
    if df.empty or 'Datetime' not in df.columns:
        return df
    gaps = df['Datetime'].diff().dt.total_seconds().abs().fillna(0) > 7200
    bloco_id = gaps.cumsum()
    if 'IAS' in df.columns and (df['IAS'] > 40).any():
        bloco_voo = bloco_id[df['IAS'] > 40].value_counts().idxmax()
    else:
        bloco_voo = bloco_id.value_counts().idxmax()
    return df[bloco_id == bloco_voo].copy()

def analisar_6_egts_pistao(df, voo_ativo, limiar_spread=300.0):
    """Executa diagnóstico térmico automático dos 6 cilindros (EGT e CHT) para aeronaves a pistão (T-25M)."""
    egt_cols = [f'E1 EGT{c}' for c in range(1, 7) if f'E1 EGT{c}' in df.columns]
    cht_cols = [f'E1 CHT{c}' for c in range(1, 7) if f'E1 CHT{c}' in df.columns]
    if len(egt_cols) < 2 or df.empty:
        return None

    df_voo = voo_ativo.copy() if (voo_ativo is not None and not voo_ativo.empty) else df.copy()
    t_to = df_voo['Datetime'].iloc[0]
    t_ldg = df_voo['Datetime'].iloc[-1]

    # Detectar início de anomalia em voo (perda de cilindro por spread ou apagamento total)
    tem_pane = False
    tipo_pane = "OPERAÇÃO EQUILIBRADA"
    t_pane = None
    cil_principal = None

    cond_spread = pd.Series(False, index=df_voo.index)
    if 'E1 EGT_Spread' in df_voo.columns and 'E1 EGT_Max' in df_voo.columns and 'E1 RPM' in df_voo.columns:
        cond_spread = (df_voo['E1 EGT_Spread'] > limiar_spread) & (df_voo['E1 EGT_Max'] > 1000) & (df_voo['E1 RPM'] > 1500)

    cond_apag = pd.Series(False, index=df_voo.index)
    if 'E1 EGT_Mean' in df_voo.columns and 'IAS' in df_voo.columns:
        cond_apag = (df_voo['E1 EGT_Mean'] < 650) & (df_voo['IAS'] > 45)

    falha_cil_df = df_voo[cond_spread]
    apag_tot_df = df_voo[cond_apag]

    if len(falha_cil_df) >= 5:
        tem_pane = True
        r0 = falha_cil_df.iloc[0]
        t_disparo = r0['Datetime']
        # Identifica o cilindro mais frio na janela de falha
        medias_falha = {c: float(falha_cil_df[f'E1 EGT{c}'].mean()) for c in range(1, 7) if f'E1 EGT{c}' in falha_cil_df.columns}
        cil_principal = min(medias_falha, key=medias_falha.get) if medias_falha else 1
        # Retrocede até 12s para cravar o segundo exato do início da queda abrupta do cilindro afetado
        win_pre = df_voo[(df_voo['Datetime'] >= t_disparo - pd.Timedelta(seconds=12)) & (df_voo['Datetime'] <= t_disparo)].copy()
        col_cp = f'E1 EGT{cil_principal}'
        if col_cp in win_pre.columns and len(win_pre) >= 3:
            d_egt = win_pre[col_cp].diff()
            quedas = win_pre[d_egt < -35]
            t_pane = quedas['Datetime'].iloc[0] if not quedas.empty else (t_disparo - pd.Timedelta(seconds=2))
        else:
            t_pane = t_disparo
        tipo_pane = f"PERDA DE COMBUSTÃO / ASSIMETRIA TÉRMICA (CILINDRO {cil_principal})"

    if len(apag_tot_df) >= 3:
        t_ap = apag_tot_df['Datetime'].iloc[0]
        if not tem_pane or t_ap < t_pane:
            tem_pane = True
            t_pane = t_ap
            tipo_pane = "APAGAMENTO TOTAL / QUEDA SIMULTÂNEA DOS 6 EGTs"

    # Segmentação: fase normal vs fase da pane + marcha lenta pós-pouso
    if tem_pane and t_pane is not None:
        df_normal = df_voo[df_voo['Datetime'] < (t_pane - pd.Timedelta(seconds=5))].copy()
        if df_normal.empty:
            df_normal = df_voo.head(max(1, len(df_voo) // 2)).copy()
        df_pane = df_voo[df_voo['Datetime'] >= t_pane].copy()
    else:
        df_normal = df_voo.copy()
        df_pane = pd.DataFrame()

    df_pos_pouso = pd.DataFrame()
    if 'IAS' in df.columns and 'E1 RPM' in df.columns:
        df_pos_pouso = df[(df['Datetime'] > t_ldg + pd.Timedelta(seconds=15)) & (df['IAS'] < 10) & (df['E1 RPM'] > 500)].copy()

    # Estatísticas e diagnóstico individual por cilindro
    linhas_tab = []
    cils_info = {}
    cil_quente = None
    max_egt_pane_global = -1.0

    if tem_pane and not df_pane.empty:
        for c in range(1, 7):
            ec = f'E1 EGT{c}'
            if ec in df_pane.columns and not df_pane[ec].dropna().empty:
                mx_p = float(df_pane[ec].max())
                if mx_p > max_egt_pane_global:
                    max_egt_pane_global = mx_p
                    cil_quente = c

    for c in range(1, 7):
        ec, cc = f'E1 EGT{c}', f'E1 CHT{c}'
        if ec not in df_voo.columns:
            continue

        egt_n_med = float(df_normal[ec].mean()) if not df_normal[ec].dropna().empty else np.nan
        egt_n_max = float(df_normal[ec].max()) if not df_normal[ec].dropna().empty else np.nan
        egt_n_min = float(df_normal[ec].min()) if not df_normal[ec].dropna().empty else np.nan
        cht_n_med = float(df_normal[cc].mean()) if (cc in df_normal.columns and not df_normal[cc].dropna().empty) else np.nan
        cht_n_max = float(df_normal[cc].max()) if (cc in df_normal.columns and not df_normal[cc].dropna().empty) else np.nan

        if tem_pane and not df_pane.empty:
            egt_p_min = float(df_pane[ec].min()) if not df_pane[ec].dropna().empty else np.nan
            egt_p_med = float(df_pane[ec].mean()) if not df_pane[ec].dropna().empty else np.nan
            egt_p_max = float(df_pane[ec].max()) if not df_pane[ec].dropna().empty else np.nan
            cht_p_min = float(df_pane[cc].min()) if (cc in df_pane.columns and not df_pane[cc].dropna().empty) else np.nan
            cht_p_max = float(df_pane[cc].max()) if (cc in df_pane.columns and not df_pane[cc].dropna().empty) else np.nan
            cht_drop = (cht_p_max - cht_p_min) if (pd.notna(cht_p_max) and pd.notna(cht_p_min)) else 0.0

            egt_pos = float(df_pos_pouso[ec].mean()) if (not df_pos_pouso.empty and ec in df_pos_pouso.columns and not df_pos_pouso[ec].dropna().empty) else np.nan

            # Classificação diagnóstica automática do cilindro
            if pd.notna(egt_p_min) and pd.notna(egt_n_med) and (egt_p_min < 550 or (egt_p_med < egt_n_med - 400)):
                if pd.notna(egt_pos) and egt_pos < 550:
                    diag = f"CRÍTICO: Perda total permanente (EGT mín {egt_p_min:.0f} ºF; CHT -{cht_drop:.0f} ºF; morto no solo em {egt_pos:.0f} ºF)"
                else:
                    diag = f"CRÍTICO: Colapso de combustão em voo (EGT mín {egt_p_min:.0f} ºF; queda CHT -{cht_drop:.0f} ºF)"
                status_cil = "critico"
            elif pd.notna(egt_p_min) and pd.notna(egt_n_med) and (egt_n_med - egt_p_min > 300) and (egt_p_min < 900) and (cht_drop >= 25):
                diag = f"ALERTA: Queda severa temporária (EGT mín {egt_p_min:.0f} ºF; CHT -{cht_drop:.0f} ºF); recuperou posteriormente"
                status_cil = "alerta"
            elif c == cil_quente and pd.notna(egt_p_max) and egt_p_max >= 1500:
                diag = f"ATENÇÃO: Cilindro mais quente na pane (pico {egt_p_max:.0f} ºF; sobrecarga térmica relativa)"
                status_cil = "atencao"
            else:
                diag = f"Ativo na pane (EGT pico {egt_p_max:.0f} ºF; CHT máx {cht_p_max:.0f} ºF no arco verde)"
                status_cil = "normal"

            linhas_tab.append({
                "Cilindro": f"Cilindro {c}",
                "EGT Normal Méd/Máx (ºF)": f"{egt_n_med:.1f} / {egt_n_max:.1f}",
                "EGT Pane Mín/Méd/Máx (ºF)": f"{egt_p_min:.1f} / {egt_p_med:.1f} / {egt_p_max:.1f}",
                "CHT Normal Méd/Máx (ºF)": f"{cht_n_med:.1f} / {cht_n_max:.1f}" if pd.notna(cht_n_med) else "N/D",
                "CHT Pane Mín/Máx (ºF)": f"{cht_p_min:.1f} / {cht_p_max:.1f}" if pd.notna(cht_p_min) else "N/D",
                "Diagnóstico Automático": diag
            })
            cils_info[c] = {
                "egt_n_med": egt_n_med, "egt_n_max": egt_n_max,
                "egt_p_min": egt_p_min, "egt_p_med": egt_p_med, "egt_p_max": egt_p_max,
                "cht_n_med": cht_n_med, "cht_n_max": cht_n_max,
                "cht_p_min": cht_p_min, "cht_p_max": cht_p_max, "cht_drop": cht_drop,
                "egt_pos": egt_pos, "status": status_cil, "diag": diag
            }
        else:
            status_ok = "Equilibrado (Nominal)"
            linhas_tab.append({
                "Cilindro": f"Cilindro {c}",
                "EGT Mín Voo (ºF)": f"{egt_n_min:.1f}",
                "EGT Média (ºF)": f"{egt_n_med:.1f}",
                "EGT Máx (ºF)": f"{egt_n_max:.1f}",
                "CHT Média (ºF)": f"{cht_n_med:.1f}" if pd.notna(cht_n_med) else "N/D",
                "CHT Máx (ºF)": f"{cht_n_max:.1f}" if pd.notna(cht_n_max) else "N/D",
                "Status": status_ok
            })
            cils_info[c] = {
                "egt_n_min": egt_n_min, "egt_n_med": egt_n_med, "egt_n_max": egt_n_max,
                "cht_n_med": cht_n_med, "cht_n_max": cht_n_max, "status": "normal", "diag": status_ok
            }

    # Linha resumo de Spread EGT
    sp_n_med = float(df_normal['E1 EGT_Spread'].mean()) if 'E1 EGT_Spread' in df_normal.columns else np.nan
    sp_n_max = float(df_normal['E1 EGT_Spread'].max()) if 'E1 EGT_Spread' in df_normal.columns else np.nan
    sp_p_min = float(df_pane['E1 EGT_Spread'].min()) if (tem_pane and not df_pane.empty and 'E1 EGT_Spread' in df_pane.columns) else np.nan
    sp_p_med = float(df_pane['E1 EGT_Spread'].mean()) if (tem_pane and not df_pane.empty and 'E1 EGT_Spread' in df_pane.columns) else np.nan
    sp_p_max = float(df_pane['E1 EGT_Spread'].max()) if (tem_pane and not df_pane.empty and 'E1 EGT_Spread' in df_pane.columns) else sp_n_max

    if tem_pane and not df_pane.empty:
        linhas_tab.append({
            "Cilindro": "Spread EGT (Máx-Mín)",
            "EGT Normal Méd/Máx (ºF)": f"{sp_n_med:.1f} / {sp_n_max:.1f}",
            "EGT Pane Mín/Méd/Máx (ºF)": f"{sp_p_min:.1f} / {sp_p_med:.1f} / {sp_p_max:.1f}",
            "CHT Normal Méd/Máx (ºF)": "—",
            "CHT Pane Mín/Máx (ºF)": "—",
            "Diagnóstico Automático": f"CRÍTICO: Dispersão saltou de {sp_n_med:.0f} ºF para pico de {sp_p_max:.1f} ºF"
        })
    else:
        linhas_tab.append({
            "Cilindro": "Spread EGT (Máx-Mín)",
            "EGT Mín Voo (ºF)": f"{float(df_normal['E1 EGT_Spread'].min()):.1f}" if 'E1 EGT_Spread' in df_normal.columns else "N/D",
            "EGT Média (ºF)": f"{sp_n_med:.1f}",
            "EGT Máx (ºF)": f"{sp_n_max:.1f}",
            "CHT Média (ºF)": "—",
            "CHT Máx (ºF)": "—",
            "Status": "Dentro do equilíbrio esperado"
        })

    df_resumo_cils = pd.DataFrame(linhas_tab)

    # Tabela automática de instantes-chave sincronizados na janela da pane
    marcos_rows = []
    if tem_pane and not df_pane.empty:
        candidatos = []
        # 1. Pré-pane imediato (2s antes)
        pre_df = df_voo[df_voo['Datetime'] <= (t_pane - pd.Timedelta(seconds=1))]
        if not pre_df.empty:
            candidatos.append(("Pré-pane (Nominal)", pre_df.iloc[-1]))
        # 2. Início exato da pane
        candidatos.append(("Início da Pane", df_pane.iloc[0]))
        # 3. Primeiro momento Spread > 300 ºF
        sp300 = df_pane[df_pane['E1 EGT_Spread'] > limiar_spread]
        if not sp300.empty:
            candidatos.append((f"Spread > {limiar_spread:.0f} ºF", sp300.iloc[0]))
        # 4. Queda secundária de outro cilindro (ex: Cil. 4)
        for c_sec, inf_sec in cils_info.items():
            if inf_sec["status"] == "alerta":
                idx_s = df_pane[f'E1 EGT{c_sec}'].idxmin()
                candidatos.append((f"Queda Mín EGT{c_sec}", df_pane.loc[idx_s]))
        # 5. Pico de EGT do cilindro mais quente
        if cil_quente is not None:
            idx_q = df_pane[f'E1 EGT{cil_quente}'].idxmax()
            candidatos.append((f"Pico EGT{cil_quente}", df_pane.loc[idx_q]))
        # 6. Spread Máximo
        idx_sp = df_pane['E1 EGT_Spread'].idxmax()
        candidatos.append(("Spread Máximo", df_pane.loc[idx_sp]))
        # 7. Mínimo absoluto do cilindro principal
        if cil_principal is not None:
            idx_cp = df_pane[f'E1 EGT{cil_principal}'].idxmin()
            candidatos.append((f"Mínimo EGT{cil_principal}", df_pane.loc[idx_cp]))
        # 8. Pico de RPM na pane (se > 2700)
        if 'E1 RPM' in df_pane.columns and df_pane['E1 RPM'].max() > 2700:
            idx_rpm = df_pane['E1 RPM'].idxmax()
            candidatos.append(("Overspeed RPM", df_pane.loc[idx_rpm]))
        # 9. Toque (fim do voo)
        candidatos.append(("Toque (Pouso)", df_pane.iloc[-1]))
        # 10. Marcha lenta pós-pouso no solo
        if not df_pos_pouso.empty:
            candidatos.append(("Solo Pós-Pouso", df_pos_pouso.iloc[len(df_pos_pouso) // 2]))

        # Ordena por tempo e evita duplicar o mesmo segundo exato
        candidatos.sort(key=lambda x: x[1]['Datetime'])
        vistos_t = set()
        for ev_lbl, r_m in candidatos:
            t_str = r_m['Datetime'].strftime('%H:%M:%S')
            if t_str in vistos_t:
                continue
            vistos_t.add(t_str)
            item_m = {
                "Hora": t_str,
                "Marco / Evento": ev_lbl,
                "Alt (ft)": f"{r_m['AltMSL']:.0f}" if pd.notna(r_m.get('AltMSL')) else "-",
                "IAS (kt)": f"{r_m['IAS']:.0f}" if pd.notna(r_m.get('IAS')) else "-",
                "RPM": f"{r_m['E1 RPM']:.0f}" if pd.notna(r_m.get('E1 RPM')) else "-",
                "MAP": f"{r_m['E1 MAP']:.1f}" if pd.notna(r_m.get('E1 MAP')) else "-",
                "FPres": f"{r_m['E1 FPres']:.1f}" if pd.notna(r_m.get('E1 FPres')) else "-",
            }
            for c in range(1, 7):
                ec = f'E1 EGT{c}'
                if ec in r_m.index:
                    item_m[f"EGT{c}"] = f"{r_m[ec]:.0f}" if pd.notna(r_m[ec]) else "-"
            item_m["Spread"] = f"{r_m['E1 EGT_Spread']:.0f}" if pd.notna(r_m.get('E1 EGT_Spread')) else "-"
            if cil_principal is not None and f'E1 CHT{cil_principal}' in r_m.index:
                item_m[f"CHT{cil_principal}"] = f"{r_m[f'E1 CHT{cil_principal}']:.0f}" if pd.notna(r_m[f'E1 CHT{cil_principal}']) else "-"
            marcos_rows.append(item_m)

    df_marcos = pd.DataFrame(marcos_rows)

    # Conclusões técnicas automáticas + bloco de contexto para a IA
    conclusoes = []
    if tem_pane:
        cils_crit = [c for c, v in cils_info.items() if v["status"] == "critico"]
        cils_alert = [c for c, v in cils_info.items() if v["status"] == "alerta"]
        r_ini_p = df_pane.iloc[0]
        if cils_crit:
            c0 = cils_crit[0]
            inf0 = cils_info[c0]
            conclusoes.append(
                f"**Perda real de combustão confirmada no Cilindro {c0} (início às {t_pane.strftime('%H:%M:%S')} | Alt {r_ini_p.get('AltMSL', 0):.0f} ft | Vel {r_ini_p.get('IAS', 0):.0f} kt):** "
                f"EGT{c0} caiu de {inf0['egt_n_med']:.0f} ºF (média normal) para mínimo de **{inf0['egt_p_min']:.0f} ºF**, acompanhado de queda de **CHT{c0} de {inf0['cht_p_max']:.0f} para {inf0['cht_p_min']:.0f} ºF (-{inf0['cht_drop']:.0f} ºF)** — descartando falha isolada de sonda."
            )
            if pd.notna(inf0.get("egt_pos")) and inf0["egt_pos"] < 550:
                conclusoes.append(
                    f"**Persistência no solo pós-pouso:** Em marcha lenta após o pouso, o Cilindro {c0} permaneceu inoperante (EGT{c0} médio de **{inf0['egt_pos']:.0f} ºF**), enquanto os demais cilindros permaneceram queimando normalmente até o corte."
                )
        if cils_alert:
            for cs in cils_alert:
                infs = cils_info[cs]
                conclusoes.append(
                    f"**Reflexo secundário no Cilindro {cs}:** Apresentou queda severa temporária até **{infs['egt_p_min']:.0f} ºF** (CHT -{infs['cht_drop']:.0f} ºF), recuperando combustão após modulação de potência (EGT máx {infs['egt_p_max']:.0f} ºF)."
                )
        if cil_quente is not None:
            infq = cils_info[cil_quente]
            conclusoes.append(
                f"**Sobrecarga térmica relativa no Cilindro {cil_quente}:** Atingiu o maior pico da fase (**{infq['egt_p_max']:.0f} ºF**), elevando o Spread máximo entre cilindros para **{sp_p_max:.1f} ºF**."
            )
        cht_max_pane_all = max([v['cht_p_max'] for v in cils_info.values() if pd.notna(v.get('cht_p_max'))], default=0)
        conclusoes.append(
            f"**Integridade dos cabeçotes (CHTs):** O maior CHT registrado durante a anomalia foi de **{cht_max_pane_all:.1f} ºF** (limite início Arco Amarelo: 435 ºF | Linha Vermelha: 475 ºF)."
        )
    else:
        conclusoes.append(
            f"**Equilíbrio térmico nominal dos 6 cilindros:** Não foi detectada perda de combustão ou assimetria crítica em voo (Spread médio de **{sp_n_med:.1f} ºF** e máximo de **{sp_n_max:.1f} ºF**, abaixo do limiar de {limiar_spread:.0f} ºF)."
        )

    # Monta resumo estruturado para enviar no prompt da IA
    linhas_ia = [f"- Enquadramento 6 Cilindros: {tipo_pane}"]
    if tem_pane and t_pane is not None:
        linhas_ia.append(f"- Início exato da anomalia: {t_pane.strftime('%H:%M:%S')} | Spread Normal (Méd/Máx): {sp_n_med:.1f}/{sp_n_max:.1f} ºF | Spread Pane (Méd/Máx): {sp_p_med:.1f}/{sp_p_max:.1f} ºF")
        for c, inf in cils_info.items():
            linhas_ia.append(
                f"  * Cilindro {c}: Normal EGT {inf['egt_n_med']:.0f}/{inf['egt_n_max']:.0f} ºF | Pane EGT Mín/Méd/Máx {inf['egt_p_min']:.0f}/{inf['egt_p_med']:.0f}/{inf['egt_p_max']:.0f} ºF | "
                f"CHT Pane {inf['cht_p_min']:.0f}–{inf['cht_p_max']:.0f} ºF | {inf['diag']}"
            )
        if not df_marcos.empty:
            linhas_ia.append("- Instantes-chave da anomalia:")
            for _, rm in df_marcos.iterrows():
                linhas_ia.append(
                    f"  * {rm['Hora']} ({rm['Marco / Evento']}): Alt {rm['Alt (ft)']} ft | IAS {rm['IAS (kt)']} kt | RPM {rm['RPM']} | MAP {rm['MAP']} | FPres {rm['FPres']} | "
                    f"EGT1={rm.get('EGT1','-')} EGT4={rm.get('EGT4','-')} EGT5={rm.get('EGT5','-')} EGT6={rm.get('EGT6','-')} | Spread={rm['Spread']} ºF"
                )
    else:
        linhas_ia.append(f"- Spread EGT em voo: Média {sp_n_med:.1f} ºF | Máxima {sp_n_max:.1f} ºF (sem perda de cilindro).")

    return {
        "tem_pane": tem_pane,
        "tipo_pane": tipo_pane,
        "t_pane": t_pane,
        "t_to": t_to,
        "t_ldg": t_ldg,
        "cil_principal": cil_principal,
        "cil_quente": cil_quente,
        "sp_n_med": sp_n_med,
        "sp_n_max": sp_n_max,
        "sp_p_max": sp_p_max,
        "df_normal": df_normal,
        "df_pane": df_pane,
        "df_pos_pouso": df_pos_pouso,
        "df_resumo_cils": df_resumo_cils,
        "df_marcos": df_marcos,
        "cils_info": cils_info,
        "conclusoes": conclusoes,
        "bloco_prompt_ia": "\n".join(linhas_ia)
    }


# ==========================================
# 5. GERADORES DE INTERFACE AVIONICS E RELATÓRIOS (.DOCX)
# ==========================================
def exibir_card_arcos(titulo, pico, red_line, yellow_line, min_green, unidade, formato=":.1f", e_minimo=False):
    cor = "#10b981"
    bg_badge = "rgba(16, 185, 129, 0.14)"
    status = "ARCO VERDE"

    pico_invalido = (pico is None) or (isinstance(pico, (float, np.floating)) and (np.isnan(pico) or not np.isfinite(pico)))
    try:
        if not pico_invalido and pd.isna(pico):
            pico_invalido = True
    except Exception:
        pass

    if pico_invalido:
        cor = "#64748b"
        bg_badge = "rgba(100, 116, 139, 0.15)"
        status = "SEM SENSOR"
        pico_str = "N/D"
        limite_str = ("{"+formato+"}").format(red_line) if red_line is not None else 'N/A'
        pct_barra = 0
    else:
        pico = float(pico)
        if red_line is None:
            cor = "#64748b"
            bg_badge = "rgba(100, 116, 139, 0.15)"
            status = "SEM LIMITE"
        else:
            if e_minimo:
                if pico < red_line:
                    cor, bg_badge, status = "#ef4444", "rgba(239, 68, 68, 0.18)", "LINHA VERMELHA"
                elif yellow_line is not None and pico <= yellow_line:
                    cor, bg_badge, status = "#f59e0b", "rgba(245, 158, 11, 0.18)", "ARCO AMARELO"
                elif min_green is not None and pico < min_green:
                    cor, bg_badge, status = "#f59e0b", "rgba(245, 158, 11, 0.18)", "ARCO AMARELO"
            else:
                if pico >= red_line:
                    cor, bg_badge, status = "#ef4444", "rgba(239, 68, 68, 0.18)", "LINHA VERMELHA"
                elif yellow_line is not None and pico >= yellow_line:
                    cor, bg_badge, status = "#f59e0b", "rgba(245, 158, 11, 0.18)", "ARCO AMARELO"
                elif min_green is not None and pico < min_green:
                    cor, bg_badge, status = "#f59e0b", "rgba(245, 158, 11, 0.18)", "ARCO AMARELO"

        pico_str = ("{"+formato+"}").format(pico)
        limite_str = ("{"+formato+"}").format(red_line) if red_line is not None else 'N/A'

        pct_barra = 50
        if red_line is not None and red_line != 0:
            ratio = (abs(pico) / abs(red_line)) if e_minimo else (pico / red_line)
            if np.isfinite(ratio):
                pct_barra = min(100, max(8, int(ratio * 100)))

    html = f"""
    <div style="background: {T['bg_card_grad']}; padding: 16px 18px; border-radius: 12px; border: 1px solid {T['border']}; border-top: 4px solid {cor}; margin-bottom: 16px; box-shadow: 0 4px 12px rgba(0,0,0,0.08); position: relative; overflow: hidden;">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">
            <span style="font-size: 11.5px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase; letter-spacing: 0.6px;">{titulo}</span>
            <span style="font-size: 10px; color: {cor}; background: {bg_badge}; border: 1px solid {cor}55; padding: 2px 8px; border-radius: 12px; font-weight: 700; letter-spacing: 0.5px;">{status}</span>
        </div>
        <div style="display: flex; align-items: baseline; gap: 6px; margin-bottom: 12px;">
            <span style="color: {T['txt_main']}; font-size: 30px; font-weight: 700; font-family: 'JetBrains Mono', Consolas, monospace; letter-spacing: -0.5px;">{pico_str}</span>
            <span style="color: {T['txt_sec']}; font-size: 13px; font-weight: 600;">{unidade}</span>
        </div>
        <div style="width: 100%; background: {T['border']}; height: 5px; border-radius: 4px; overflow: hidden; margin-bottom: 8px;">
            <div style="width: {pct_barra}%; background: {cor}; height: 100%; border-radius: 4px;"></div>
        </div>
        <div style="display: flex; justify-content: space-between; align-items: center;">
            <span style="font-size: 11px; color: {T['txt_muted']}; font-weight: 600;">Red Line Limit</span>
            <span style="font-size: 11.5px; color: {T['txt_main']}; font-family: 'JetBrains Mono', Consolas, monospace; font-weight: 700;">{limite_str} {unidade}</span>
        </div>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)

def render_html_table(df_formatted, height=420):
    modo_claro = T['modo'] == 'light'
    bg_cont = "#ffffff" if modo_claro else "#0f243e"
    bg_th = "#e6f2ff" if modo_claro else "#091526"
    col_th = "#1e3a8a" if modo_claro else "#93c5fd"
    col_td = "#0f172a" if modo_claro else "#e2e8f0"
    borda_td = "#e2e8f0" if modo_claro else "#1e3a5f"
    even_row = "#f8fbff" if modo_claro else "rgba(19, 44, 78, 0.45)"

    html_table = df_formatted.to_html(index=False, justify='center', border=0, classes='tabela-grande')
    html_completo = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&family=JetBrains+Mono:wght@400;600&display=swap" rel="stylesheet">
    <style>
    body {{ background-color: transparent; color: {col_td}; font-family: 'Inter', 'Segoe UI', sans-serif; margin: 0; }}
    .tabela-container {{ max-height: {height - 20}px; overflow-y: auto; overflow-x: auto; border: 1px solid {T['border']}; border-radius: 10px; background: {bg_cont}; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
    .tabela-container::-webkit-scrollbar {{ width: 8px; height: 8px; }}
    .tabela-container::-webkit-scrollbar-track {{ background: {bg_cont}; }}
    .tabela-container::-webkit-scrollbar-thumb {{ background: #64748b; border-radius: 4px; }}
    .tabela-grande {{ width: 100%; font-size: 13.5px; text-align: center; border-collapse: collapse; white-space: nowrap; }}
    .tabela-grande th {{ background: {bg_th}; color: {col_th}; font-size: 11.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.7px; padding: 13px 14px; position: sticky; top: 0; z-index: 1; border-bottom: 2px solid {T['border']}; }}
    .tabela-grande td {{ padding: 10px 14px; border-bottom: 1px solid {borda_td}; font-family: 'JetBrains Mono', Consolas, monospace; color: {col_td}; font-weight: 500; }}
    .tabela-grande tr:nth-child(even) {{ background-color: {even_row}; }}
    .tabela-grande tr:hover {{ background-color: rgba(59, 130, 246, 0.14); }}
    </style>
    </head>
    <body>
        <div class="tabela-container">{html_table}</div>
    </body>
    </html>
    """
    components.html(html_completo, height=height)

def exibir_tabela_grande(df_view):
    traducao = {
        'Lcl Time': 'Hora Local', 'AltMSL': 'Altitude (ft)', 'IAS': 'Velocidade (kt)',
        'NormAc': 'Força G', 'Pitch': 'Arfagem (º)', 'Roll': 'Rolagem (º)',
        'bus1volts': 'Bus (V)', 'alt1amps': 'Alt (A)'
    }
    for i in range(1, 7):
        traducao[f'E{i} Torq ft lbs'] = f'Torque M{i} (Lbs)'
        traducao[f'E{i} ITT'] = f'T5/ITT M{i} (ºC)'
        traducao[f'E{i} NG'] = f'Ng M{i} (%)'
        traducao[f'E{i} NP %'] = f'Nh M{i} (%)'
        traducao[f'E{i} OilT_Celsius'] = f'T.Óleo M{i} (ºC)'
        traducao[f'E{i} OilT'] = f'T.Óleo M{i} (ºF)'
        traducao[f'E{i} OilP'] = f'P.Óleo M{i} (PSI)'
        traducao[f'E{i} RPM'] = f'RPM M{i}'
        traducao[f'E{i} MAP'] = f'MAP M{i} (inHg)'
        traducao[f'E{i} FPres'] = f'P.Comb M{i} (PSI)'
        traducao[f'E{i} EGT_Max'] = f'EGT Máx (ºF)'
        traducao[f'E{i} EGT_Spread'] = f'Spread EGT (ºF)'
        traducao[f'E{i} CHT_Max'] = f'CHT Máx (ºF)'
        for c in range(1, 7):
            traducao[f'E{i} EGT{c}'] = f'EGT{c} (ºF)'
            traducao[f'E{i} CHT{c}'] = f'CHT{c} (ºF)'

    df_traduzido = df_view.rename(columns=traducao)
    for col in df_traduzido.columns:
        if any(k in col for k in ['Altitude', 'Torque', 'ITT', 'T.Óleo', 'P.Óleo', 'RPM', 'EGT', 'CHT']):
            df_traduzido[col] = df_traduzido[col].apply(lambda x: f"{x:.0f}" if pd.notnull(x) else "-")
        elif any(k in col for k in ['Velocidade', 'Ng', 'Nh', 'Arfagem', 'Rolagem', 'MAP', 'P.Comb', 'Bus', 'Alt (A)']):
            df_traduzido[col] = df_traduzido[col].apply(lambda x: f"{x:.1f}" if pd.notnull(x) else "-")
        elif 'Força G' in col:
            df_traduzido[col] = df_traduzido[col].apply(lambda x: f"{x:.2f}" if pd.notnull(x) else "-")
    render_html_table(df_traduzido)

def injetar_graficos_word(doc, graficos_dict):
    if any(fig is not None for fig in graficos_dict.values()):
        doc.add_heading("ANEXOS GRÁFICOS", level=1)
        for titulo_grafico, fig in graficos_dict.items():
            if fig is not None:
                try:
                    doc.add_heading(titulo_grafico, level=2)
                    img_bytes = fig.to_image(format="png", width=900, height=500, scale=2)
                    doc.add_picture(io.BytesIO(img_bytes), width=Inches(6.0))
                except Exception:
                    doc.add_paragraph(f"[Aviso: Não foi possível exportar a imagem '{titulo_grafico}'].")


# ==========================================
# 6. GERADOR WORD OFICIAL (PADRÃO FAB / LIBREOFFICE)
# ==========================================
def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def adicionar_paragrafo_com_markdown(doc_or_cell, texto, estilo=None, bullet=False):
    if bullet:
        p = doc_or_cell.add_paragraph(style='List Bullet')
    elif estilo:
        p = doc_or_cell.add_paragraph(style=estilo)
    else:
        p = doc_or_cell.add_paragraph()

    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15

    partes = re.split(r'(\*\*.*?\*\*)', texto)
    for parte in partes:
        if parte.startswith('**') and parte.endswith('**'):
            texto_limpo = parte[2:-2]
            run = p.add_run(texto_limpo)
            run.bold = True
        else:
            p.add_run(parte)
    return p

def _estilizar_bordas_tabela(table, cor_borda="CBD5E1"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="1B365D"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="1B365D"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{cor_borda}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{cor_borda}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def _preencher_celula_formatada(cell, texto, alinhamento, cor_texto, tamanho_pt=9.0, forcar_negrito=False):
    p = cell.paragraphs[0]
    p.alignment = alinhamento
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.08

    # Centraliza verticalmente o conteúdo na célula
    tcPr = cell._tc.get_or_add_tcPr()
    v_align = OxmlElement('w:vAlign')
    v_align.set(qn('w:val'), 'center')
    tcPr.append(v_align)

    texto_limpo = re.sub(r'<br\s*/?>', '\n', str(texto), flags=re.IGNORECASE)
    partes = re.split(r'(\*\*.*?\*\*)', texto_limpo)
    for parte in partes:
        if not parte:
            continue
        if parte.startswith('**') and parte.endswith('**'):
            run = p.add_run(parte[2:-2])
            run.bold = True
        else:
            run = p.add_run(parte)
            if forcar_negrito:
                run.bold = True
        run.font.size = Pt(tamanho_pt)
        run.font.color.rgb = cor_texto

def obter_limites_ativos():
    return {
        "e_pistao": e_pistao,
        "g_max": l_g_max, "g_min": l_g_min,
        "tq_red": l_tq_red, "tq_yel": l_tq_yel,
        "itt_red": l_itt_red, "itt_yel": l_itt_yel,
        "ng_red": l_ng_red, "ng_yel": l_ng_yel,
        "nh_red": l_nh_red, "nh_yel": l_nh_yel,
        "rpm_red": l_rpm_red, "rpm_yel": l_rpm_yel,
        "map_red": l_map_red, "map_yel": l_map_yel,
        "cht_red": l_cht_red, "cht_yel": l_cht_yel,
        "egt_red": l_egt_red, "egt_yel": l_egt_yel,
        "oilt_red": l_oilt_red, "oilt_min": l_oilt_min,
        "oilp_red": l_oilp_red, "oilp_min": l_oilp_min,
        "fpres_red": l_fpres_red, "fpres_min": l_fpres_min,
        "volt_min": l_volt_min
    }

def auditar_limites_motor(df_ref, sufixo="", rotulo=""):
    lim = obter_limites_ativos()
    achados = []
    pref = f"{rotulo} - " if rotulo else ""

    def _max_col(c):
        return float(df_ref[c].dropna().max()) if (c in df_ref.columns and not df_ref[c].dropna().empty) else None

    def _min_col(c):
        return float(df_ref[c].dropna().min()) if (c in df_ref.columns and not df_ref[c].dropna().empty) else None

    g_mx, g_mn = _max_col(f"NormAc{sufixo}"), _min_col(f"NormAc{sufixo}")
    if g_mx is not None and lim["g_max"] is not None and g_mx > lim["g_max"]:
        achados.append(f"- [LINHA VERMELHA] {pref}Força G Positiva: pico +{g_mx:.2f}G (Limite: +{lim['g_max']:.1f}G)")
    if g_mn is not None and lim["g_min"] is not None and g_mn < lim["g_min"]:
        achados.append(f"- [LINHA VERMELHA] {pref}Força G Negativa: mínimo {g_mn:.2f}G (Limite: {lim['g_min']:.1f}G)")

    if lim.get("e_pistao"):
        rpm_mx = _max_col(f"E1 RPM{sufixo}")
        if rpm_mx is not None and lim["rpm_red"] is not None and rpm_mx > lim["rpm_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}RPM: pico {rpm_mx:.0f} RPM (Red Line: {lim['rpm_red']:.0f} RPM)")
        map_mx = _max_col(f"E1 MAP{sufixo}")
        if map_mx is not None and lim["map_red"] is not None and map_mx > lim["map_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}MAP: pico {map_mx:.1f} inHg (Red Line: {lim['map_red']:.1f} inHg)")
        cht_mx = _max_col(f"E1 CHT_Max{sufixo}")
        if cht_mx is not None:
            if lim["cht_red"] is not None and cht_mx > lim["cht_red"]:
                achados.append(f"- [LINHA VERMELHA] {pref}CHT Máx: pico {cht_mx:.0f} ºF (Red Line: {lim['cht_red']:.0f} ºF)")
            elif lim["cht_yel"] is not None and cht_mx > lim["cht_yel"]:
                achados.append(f"- [ARCO AMARELO] {pref}CHT Máx: pico {cht_mx:.0f} ºF (Arco Amarelo: >{lim['cht_yel']:.0f} ºF)")

        col_rpm, col_oilt, col_oilp = f"E1 RPM{sufixo}", f"E1 OilT{sufixo}", f"E1 OilP{sufixo}"
        df_on = df_ref[df_ref[col_rpm] > 500] if col_rpm in df_ref.columns else df_ref
        if not df_on.empty:
            if col_oilt in df_on.columns and not df_on[col_oilt].dropna().empty:
                oilt_mx = float(df_on[col_oilt].dropna().max())
                if lim["oilt_red"] is not None and oilt_mx > lim["oilt_red"]:
                    achados.append(f"- [LINHA VERMELHA] {pref}Temp. Óleo (OilT) em regime: pico {oilt_mx:.0f} ºF (Red Line: {lim['oilt_red']:.0f} ºF)")
            if col_oilp in df_on.columns and not df_on[col_oilp].dropna().empty:
                op_mn = float(df_on[col_oilp].dropna().min())
                op_mx = float(df_on[col_oilp].dropna().max())
                if lim["oilp_min"] is not None and op_mn < lim["oilp_min"]:
                    achados.append(f"- [LINHA VERMELHA] {pref}Pressão Óleo (OilP) em regime: mínima {op_mn:.0f} PSI (Mínimo: {lim['oilp_min']:.0f} PSI)")
                if lim["oilp_red"] is not None and op_mx > lim["oilp_red"]:
                    achados.append(f"- [LINHA VERMELHA] {pref}Pressão Óleo (OilP) em regime: pico {op_mx:.0f} PSI (Red Line: {lim['oilp_red']:.0f} PSI)")
        return achados

    tq_mx = _max_col(f"E1 Torq ft lbs{sufixo}")
    if tq_mx is not None:
        if lim["tq_red"] is not None and tq_mx > lim["tq_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}Torque: pico {tq_mx:.0f} lb.ft (Red Line: {lim['tq_red']:.0f} lb.ft)")
        elif lim["tq_yel"] is not None and tq_mx > lim["tq_yel"]:
            achados.append(f"- [ARCO AMARELO] {pref}Torque: pico {tq_mx:.0f} lb.ft (Arco Amarelo: >{lim['tq_yel']:.0f} lb.ft)")

    itt_mx = _max_col(f"E1 ITT{sufixo}")
    if itt_mx is not None:
        if lim["itt_red"] is not None and itt_mx > lim["itt_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}T5/ITT: pico {itt_mx:.0f} ºC (Red Line: {lim['itt_red']:.0f} ºC)")
        elif lim["itt_yel"] is not None and itt_mx > lim["itt_yel"]:
            achados.append(f"- [ARCO AMARELO] {pref}T5/ITT: pico {itt_mx:.0f} ºC (Arco Amarelo: >{lim['itt_yel']:.0f} ºC | Red Line: {lim['itt_red']} ºC)")

    ng_mx = _max_col(f"E1 NG{sufixo}")
    if ng_mx is not None:
        if lim["ng_red"] is not None and ng_mx > lim["ng_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}Ng: pico {ng_mx:.1f}% (Red Line: {lim['ng_red']:.1f}%)")
        elif lim["ng_yel"] is not None and ng_mx > lim["ng_yel"]:
            achados.append(f"- [ARCO AMARELO] {pref}Ng: pico {ng_mx:.1f}% (Arco Amarelo: >{lim['ng_yel']:.1f}% | Red Line: {lim['ng_red']}%)")

    nh_mx = _max_col(f"E1 NP %{sufixo}")
    if nh_mx is not None:
        if lim["nh_red"] is not None and nh_mx > lim["nh_red"]:
            achados.append(f"- [LINHA VERMELHA] {pref}Nh (Hélice): pico {nh_mx:.1f}% (Red Line: {lim['nh_red']:.1f}%)")
        elif lim["nh_yel"] is not None and nh_mx > lim["nh_yel"]:
            achados.append(f"- [ARCO AMARELO] {pref}Nh (Hélice): pico {nh_mx:.1f}% (Arco Amarelo: >{lim['nh_yel']:.1f}%)")

    col_ng, col_oilt, col_oilp = f"E1 NG{sufixo}", f"E1 OilT_Celsius{sufixo}", f"E1 OilP{sufixo}"
    df_on = df_ref[df_ref[col_ng] > 50] if col_ng in df_ref.columns else df_ref
    if not df_on.empty:
        if col_oilt in df_on.columns and not df_on[col_oilt].dropna().empty:
            oilt_mx = float(df_on[col_oilt].dropna().max())
            if lim["oilt_red"] is not None and oilt_mx > lim["oilt_red"]:
                achados.append(f"- [LINHA VERMELHA] {pref}Temp. Óleo (OilT) em regime (Ng>50%): pico {oilt_mx:.0f} ºC (Red Line: {lim['oilt_red']:.0f} ºC)")
        if col_oilp in df_on.columns and not df_on[col_oilp].dropna().empty:
            op_mn = float(df_on[col_oilp].dropna().min())
            op_mx = float(df_on[col_oilp].dropna().max())
            if lim["oilp_min"] is not None and op_mn < lim["oilp_min"]:
                achados.append(f"- [LINHA VERMELHA] {pref}Pressão Óleo (OilP) em regime (Ng>50%): mínima {op_mn:.0f} PSI (Mínimo: {lim['oilp_min']:.0f} PSI)")
            if lim["oilp_red"] is not None and op_mx > lim["oilp_red"]:
                achados.append(f"- [LINHA VERMELHA] {pref}Pressão Óleo (OilP) em regime (Ng>50%): pico {op_mx:.0f} PSI (Red Line: {lim['oilp_red']:.0f} PSI)")

    return achados

def _extrair_numeros_celula(texto):
    limpo = re.sub(r'\*\*', '', str(texto)).strip()
    if not limpo or limpo in ['-', '–', '—', 'N/D', 'N/A']:
        return []
    limpo = limpo.replace('\u2212', '-').replace('\u2011', '-').replace('\u2013', '-')
    limpo = re.sub(r'(\d),(\d)', r'\1.\2', limpo)
    achados = re.findall(r'[+-]?\d+(?:\.\d+)?', limpo)
    return [float(x) for x in achados]

def _identificar_tipo_parametro(texto_param):
    t = re.sub(r'\*\*', '', str(texto_param)).lower()
    if any(p in t for p in ['índice', 'indice', 'razão', 'razao', 'margem', 'banda', 'pouso', 'toque', 'exposição', 'exposicao', 'invertido', 'amostra', 'spread', 'dispersão', 'dispersao']):
        return None
    if 'torque' in t or 'lb.ft' in t:
        return 'torque'
    if 't5' in t or 'itt' in t or 'inter-turbina' in t:
        return 'itt'
    if re.search(r'\bng\b', t) or 'gerador de gás' in t or 'gerador de gas' in t:
        return 'ng'
    if re.search(r'\bnh\b', t) or 'hélice' in t or 'helice' in t:
        return 'nh'
    if re.search(r'\brpm\b', t) or 'rotação do motor' in t or 'rotacao do motor' in t:
        return 'rpm'
    if re.search(r'\bmap\b', t) or 'admissão' in t or 'admissao' in t or 'manifold' in t:
        return 'map'
    if re.search(r'\bcht\b', t) or 'cabeça' in t or 'cabeca' in t:
        return 'cht'
    if re.search(r'\begt\b', t) or 'escape' in t:
        return 'egt'
    if ('oilt' in t) or (('óleo' in t or 'oleo' in t) and 'temp' in t):
        return 'oilt'
    if ('oilp' in t) or (('óleo' in t or 'oleo' in t) and 'press' in t):
        return 'oilp'
    if 'tensão' in t or 'tensao' in t or 'barramento' in t or 'volts' in t:
        return 'volt'
    if 'força g' in t or 'forca g' in t or 'normac' in t or 'fator de carga' in t:
        return 'g'
    return None

def _classificar_arco_celula(tipo_param, cabecalho_col, valor_texto, lim):
    if not tipo_param:
        return None
    h = re.sub(r'\*\*', '', str(cabecalho_col)).lower().strip()
    ignorar_cols = [
        'parâmetro', 'parametro', 'métrica', 'metrica', 'indicador',
        'aeronave', 'oscilação', 'oscilacao', 'std', 'desvio',
        'delta', 'diferença', 'diferenca', 'variação', 'variacao',
        'limite', 'red line', 'faixa', 'destaque', 'observa'
    ]
    if h == 'voo' or any(k in h for k in ignorar_cols):
        return None

    nums = _extrair_numeros_celula(valor_texto)
    if not nums:
        return None

    if tipo_param == 'g':
        g_max, g_min = lim.get('g_max'), lim.get('g_min')
        if (g_max is not None and max(nums) > g_max) or (g_min is not None and min(nums) < g_min):
            return 'red'
        return 'green'

    val = max(nums)
    val_min = min(nums)

    mapa_lim = {
        'torque': ('tq_red', 'tq_yel'),
        'itt': ('itt_red', 'itt_yel'),
        'ng': ('ng_red', 'ng_yel'),
        'nh': ('nh_red', 'nh_yel'),
        'rpm': ('rpm_red', 'rpm_yel'),
        'map': ('map_red', 'map_yel'),
        'cht': ('cht_red', 'cht_yel'),
        'egt': ('egt_red', 'egt_yel'),
    }
    if tipo_param in mapa_lim:
        k_red, k_yel = mapa_lim[tipo_param]
        red, yel = lim.get(k_red), lim.get(k_yel)
        if red is not None and val > red: return 'red'
        if yel is not None and val > yel: return 'yellow'
        return 'green'
    if tipo_param == 'oilt':
        red, mn = lim.get('oilt_red'), lim.get('oilt_min')
        if red is not None and val > red: return 'red'
        if mn is not None and val_min < mn: return 'yellow'
        return 'green'
    if tipo_param == 'oilp':
        red, mn = lim.get('oilp_red'), lim.get('oilp_min')
        if red is not None and val > red: return 'red'
        if mn is not None and val_min < mn: return 'red'
        return 'green'
    if tipo_param == 'volt':
        mn = lim.get('volt_min')
        if mn is not None and val_min < mn: return 'red'
        return 'green'
    return None

def _inserir_legenda_metricas(doc, incluir_p90=False, incluir_motor=True, incluir_cores=False):
    itens = []
    if incluir_motor:
        itens.extend([
            ("Média", "patamar típico do parâmetro considerando toda a missão."),
            ("P95 (Percentil 95)", "valor atingido nos 5% mais exigidos do voo; indica o regime alto sustentado, filtrando picos isolados de 1 segundo."),
            ("Máximo (Máx)", "maior pico absoluto registrado em qualquer instante, utilizado para auditoria de limites operacionais."),
            ("Oscilação / Std (Desvio-Padrão)", "mede o quanto o parâmetro variou ao longo do voo (valores maiores indicam mudanças de regime/manete mais amplas; menores indicam operação mais constante).")
        ])
    if incluir_p90:
        itens.append(
            ("Mediana (P50) e P90", "a Mediana representa a separação típica na metade da missão; o P90 indica a distância abaixo da qual a formatura permaneceu em 90% do tempo.")
        )
    if incluir_cores:
        itens.append(
            ("Cores dos Arcos", "Verde = dentro do envelope normal | Amarelo = faixa de atenção (Arco Amarelo) | Vermelho = excedência de Linha Vermelha.")
        )
    if not itens:
        return

    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(2)
    r_sep = p_sep.add_run("")
    r_sep.font.size = Pt(2)

    tab_leg = doc.add_table(rows=1, cols=1)
    tab_leg.alignment = WD_TABLE_ALIGNMENT.CENTER
    tab_leg.autofit = False

    tblPr = tab_leg._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="1B365D"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    trPr = tab_leg.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:cantSplit'))

    cell = tab_leg.rows[0].cells[0]
    cell.width = Cm(17.0)
    set_cell_background(cell, "F8FAFC")
    set_cell_margins(cell, top=75, bottom=75, left=130, right=120)

    p_tit = cell.paragraphs[0]
    p_tit.paragraph_format.space_before = Pt(0)
    p_tit.paragraph_format.space_after = Pt(3)
    r_tit = p_tit.add_run("LEGENDA DOS INDICADORES E CORES DOS ARCOS")
    r_tit.bold = True
    r_tit.font.size = Pt(8.0)
    r_tit.font.color.rgb = RGBColor(27, 54, 93)

    for nome, desc in itens:
        p_it = cell.add_paragraph()
        p_it.paragraph_format.space_before = Pt(1)
        p_it.paragraph_format.space_after = Pt(1.5)
        p_it.paragraph_format.line_spacing = 1.08
        r_b = p_it.add_run(f"• {nome}: ")
        r_b.bold = True
        r_b.font.size = Pt(8.0)
        r_b.font.color.rgb = RGBColor(30, 41, 59)
        r_d = p_it.add_run(desc)
        r_d.font.size = Pt(8.0)
        r_d.font.color.rgb = RGBColor(71, 85, 105)

def _inserir_tabela_markdown_word(doc, linhas_brutas):
    linhas_limpas = []
    for ln in linhas_brutas:
        if re.match(r'^[\|\s\-:]+$', ln):
            continue
        celulas = [c.strip() for c in ln.strip('|').split('|')]
        if any(celulas):
            linhas_limpas.append(celulas)

    if not linhas_limpas:
        return False, False

    n_cols = max(len(r) for r in linhas_limpas)
    linhas_norm = [r + [""] * (n_cols - len(r)) for r in linhas_limpas]
    cabecalhos = linhas_norm[0]
    limites_ativos = obter_limites_ativos()

    table = doc.add_table(rows=len(linhas_norm), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _estilizar_bordas_tabela(table)

    pesos = []
    for c_idx in range(n_cols):
        tam_med = max(len(re.sub(r'\*\*', '', r[c_idx])) for r in linhas_norm)
        pesos.append(min(max(tam_med, 8), 26))
    soma_pesos = sum(pesos)
    larguras_cm = [max(2.0, (p / soma_pesos) * 17.0) for p in pesos]
    fator = 17.0 / sum(larguras_cm)
    larguras_cm = [w * fator for w in larguras_cm]

    COR_BRANCO = RGBColor(255, 255, 255)
    COR_TEXTO_TAB = RGBColor(30, 41, 59)
    COR_VERDE = RGBColor(21, 128, 61)
    COR_AMARELO = RGBColor(180, 83, 9)
    COR_VERMELHO = RGBColor(185, 28, 28)

    pad_lr = 65 if n_cols >= 5 else 100
    tam_hdr = 9.0 if n_cols >= 5 else 9.5
    tam_body = 8.5 if n_cols >= 5 else 9.0
    usou_cores_arco = False

    for r_idx, linha_dados in enumerate(linhas_norm):
        row = table.rows[r_idx]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))

        e_cabecalho = (r_idx == 0)
        if e_cabecalho:
            trPr.append(OxmlElement('w:tblHeader'))

        tipo_param = None if e_cabecalho else _identificar_tipo_parametro(linha_dados[0])
        bg_padrao = "1B365D" if e_cabecalho else ("F0F4F8" if r_idx % 2 == 0 else "FFFFFF")

        for c_idx, valor in enumerate(linha_dados):
            cell = row.cells[c_idx]
            cell.width = Cm(larguras_cm[c_idx])
            set_cell_margins(cell, top=70, bottom=70, left=pad_lr, right=pad_lr)

            bg_cel = bg_padrao
            cor_txt = COR_BRANCO if e_cabecalho else COR_TEXTO_TAB
            negrito_cel = e_cabecalho

            if not e_cabecalho and c_idx > 0 and tipo_param:
                arco = _classificar_arco_celula(tipo_param, cabecalhos[c_idx], valor, limites_ativos)
                if arco == 'red':
                    bg_cel = "FEE2E2"
                    cor_txt = COR_VERMELHO
                    negrito_cel = True
                    usou_cores_arco = True
                elif arco == 'yellow':
                    bg_cel = "FEF3C7"
                    cor_txt = COR_AMARELO
                    negrito_cel = True
                    usou_cores_arco = True
                elif arco == 'green':
                    cor_txt = COR_VERDE
                    usou_cores_arco = True

            set_cell_background(cell, bg_cel)
            alinh = WD_ALIGN_PARAGRAPH.LEFT if (c_idx == 0 and not e_cabecalho) else WD_ALIGN_PARAGRAPH.CENTER
            _preencher_celula_formatada(
                cell,
                valor,
                alinhamento=alinh,
                cor_texto=cor_txt,
                tamanho_pt=tam_hdr if e_cabecalho else tam_body,
                forcar_negrito=negrito_cel
            )

    texto_tab = " ".join(" ".join(r) for r in linhas_norm).upper()
    tem_motor = ("STD" in texto_tab) or ("OSCILAÇÃO" in texto_tab) or ("OSCILACAO" in texto_tab)
    tem_p90 = ("P90" in texto_tab) or ("MEDIANA" in texto_tab)

    if tem_motor or tem_p90:
        _inserir_legenda_metricas(
            doc,
            incluir_p90=tem_p90,
            incluir_motor=tem_motor,
            incluir_cores=(usou_cores_arco and tem_motor)
        )

    p_esp = doc.add_paragraph()
    p_esp.paragraph_format.space_before = Pt(0)
    p_esp.paragraph_format.space_after = Pt(6)
    return tem_motor, tem_p90

def renderizar_markdown_no_word(doc, texto, cor_titulo=RGBColor(27, 54, 93)):
    """Converte títulos (#, ##, ###), tabelas Markdown (|...|), bullets (*, -) e negrito (**) para formatação nativa do Word."""
    if not str(texto).strip():
        return

    linhas = str(texto).split('\n')
    legenda_motor_ok = False
    i = 0
    while i < len(linhas):
        l_limpa = linhas[i].strip()
        if not l_limpa:
            i += 1
            continue

        if l_limpa.startswith("|") and l_limpa.count("|") >= 2:
            bloco_tab = []
            while i < len(linhas):
                ln_tab = linhas[i].strip()
                if ln_tab.startswith("|") and ln_tab.count("|") >= 2:
                    bloco_tab.append(ln_tab)
                    i += 1
                else:
                    break
            ok_mot, _ = _inserir_tabela_markdown_word(doc, bloco_tab)
            if ok_mot:
                legenda_motor_ok = True
            continue

        if l_limpa.startswith("# "):
            tit = l_limpa[2:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(tit)
            r.bold = True
            r.font.size = Pt(12)
            r.font.color.rgb = cor_titulo

        elif l_limpa.startswith("## "):
            subtit = l_limpa[3:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(subtit)
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.color.rgb = cor_titulo

        elif l_limpa.startswith("### "):
            subtit3 = l_limpa[4:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(subtit3)
            r.bold = True
            r.font.size = Pt(10)
            r.font.color.rgb = cor_titulo

        elif l_limpa.startswith("---"):
            i += 1
            continue

        elif l_limpa.startswith("* ") or l_limpa.startswith("- "):
            conteudo_item = l_limpa[2:].strip().rstrip("|").strip()
            adicionar_paragrafo_com_markdown(doc, conteudo_item, bullet=True)
        else:
            adicionar_paragrafo_com_markdown(doc, l_limpa.rstrip("|").strip())

        i += 1

    texto_upper = str(texto).upper()
    if not legenda_motor_ok and ("P95" in texto_upper or "STD" in texto_upper):
        _inserir_legenda_metricas(doc, incluir_p90=False, incluir_motor=True, incluir_cores=True)
        p_esp = doc.add_paragraph()
        p_esp.paragraph_format.space_after = Pt(6)

def gerar_docx_solo_editado(tempos_dict, alertas_texto, obs_dict, graficos_dict, data_voo_str=None):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    COR_AZUL_FAB = RGBColor(27, 54, 93)
    COR_CINZA_TEXTO = RGBColor(51, 51, 51)
    HEX_CINZA_CLARO = "F0F4F8"

    p_topo = doc.add_paragraph()
    p_topo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_topo1 = p_topo.add_run("COMANDO DA AERONÁUTICA\n")
    r_topo1.bold = True
    r_topo1.font.size = Pt(11)
    r_topo1.font.color.rgb = COR_AZUL_FAB

    r_topo2 = p_topo.add_run("DEPARTAMENTO DE DELEGAÇÃO E INSPEÇÃO TÉCNICA DE MANUTENÇÃO\nESQUADRÃO DE TELEMETRIA E ENSAIOS DE VOO\n")
    r_topo2.font.size = Pt(9)
    r_topo2.font.color.rgb = RGBColor(100, 100, 100)

    p_titulo_doc = doc.add_paragraph()
    p_titulo_doc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_titulo_doc.paragraph_format.space_before = Pt(8)
    p_titulo_doc.paragraph_format.space_after = Pt(14)
    r_tit = p_titulo_doc.add_run("RELATÓRIO TÉCNICO DE TELEMETRIA E INSPETORIA (RTT)")
    r_tit.bold = True
    r_tit.font.size = Pt(14)
    r_tit.font.color.rgb = COR_AZUL_FAB

    tabela_meta = doc.add_table(rows=3, cols=2)
    tabela_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabela_meta.autofit = False

    larguras = [Cm(8.5), Cm(8.5)]
    for row in tabela_meta.rows:
        for i, cell in enumerate(row.cells):
            cell.width = larguras[i]
            set_cell_margins(cell, top=80, bottom=80, left=120, right=120)

    data_voo_real = data_voo_str if data_voo_str else datetime.now().strftime('%d/%m/%Y')
    dados_matriz = [
        [f"**Aeronave/Perfil:** {projeto_atual}", f"**Data do Voo:** {data_voo_real}"],
        [f"**Inspetor / Analista:** {st.session_state.nome_logado}", f"**Tempo de Voo:** {tempos_dict.get('t_voo', 'N/A')}"],
        [f"**Acionamento / Decolagem:** {tempos_dict.get('acionamento', 'N/A')} / {tempos_dict.get('decolagem', 'N/A')}", f"**Pouso / Corte:** {tempos_dict.get('pouso', 'N/A')} / {tempos_dict.get('corte', 'N/A')}"]
    ]

    for r_idx, linha in enumerate(dados_matriz):
        for c_idx, valor in enumerate(linha):
            cell = tabela_meta.rows[r_idx].cells[c_idx]
            set_cell_background(cell, HEX_CINZA_CLARO)
            adicionar_paragrafo_com_markdown(cell, valor)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    p_s1 = doc.add_paragraph()
    p_s1.paragraph_format.space_before = Pt(12)
    p_s1.paragraph_format.space_after = Pt(6)
    r_s1 = p_s1.add_run("1. AUDITORIA DE ALERTAS E TRANSPARÊNCIA OPERACIONAL")
    r_s1.bold = True
    r_s1.font.size = Pt(11)
    r_s1.font.color.rgb = COR_AZUL_FAB

    linhas_alerta = [linha for linha in alertas_texto.split('\n') if linha.strip()]
    if linhas_alerta:
        tab_alertas = doc.add_table(rows=1 + len(linhas_alerta), cols=1)
        tab_alertas.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cell = tab_alertas.rows[0].cells[0]
        hdr_cell.width = Cm(17.0)
        set_cell_background(hdr_cell, "1B365D")
        set_cell_margins(hdr_cell, top=80, bottom=80, left=120, right=120)
        p_hdr = hdr_cell.paragraphs[0]
        r_hdr = p_hdr.add_run(" REGISTRO DE EVENTOS E ULTRAPASSAGENS DE LIMITES DA AERONAVE")
        r_hdr.bold = True
        r_hdr.font.color.rgb = RGBColor(255, 255, 255)
        r_hdr.font.size = Pt(9.5)

        for idx, al in enumerate(linhas_alerta):
            cell_al = tab_alertas.rows[idx + 1].cells[0]
            cell_al.width = Cm(17.0)
            set_cell_margins(cell_al, top=60, bottom=60, left=120, right=120)
            bg_cor = "FFF5F5" if ("[CRÍTICO]" in al or "LINHA VERMELHA" in al) else ("FFFBEB" if "[ALERTA]" in al else "FFFFFF")
            set_cell_background(cell_al, bg_cor)
            adicionar_paragrafo_com_markdown(cell_al, al)
    else:
        adicionar_paragrafo_com_markdown(doc, "**Operação Normal:** Nenhum alerta ou ultrapassagem de parâmetro registrado nesta missão.")

    p_s2 = doc.add_paragraph()
    p_s2.paragraph_format.space_before = Pt(14)
    p_s2.paragraph_format.space_after = Pt(6)
    r_s2 = p_s2.add_run("2. ANÁLISE DE TELEMETRIA E PERFORMANCE DO VOO")
    r_s2.bold = True
    r_s2.font.size = Pt(11)
    r_s2.font.color.rgb = COR_AZUL_FAB

    texto_ia = obs_dict.get("Inspetoria e Graficos", "")
    renderizar_markdown_no_word(doc, texto_ia, COR_AZUL_FAB)

    for chave_extra in ["Resumo de Painel e Rota", "Diagnóstico dos 6 EGTs e CHTs", "Avaliador de Manobras e Pouso"]:
        val_extra = str(obs_dict.get(chave_extra, "")).strip()
        if val_extra:
            p_ex = doc.add_paragraph()
            p_ex.paragraph_format.space_before = Pt(8)
            p_ex.paragraph_format.space_after = Pt(4)
            r_ex = p_ex.add_run(f"Apontamentos Complementares — {chave_extra}")
            r_ex.bold = True
            r_ex.font.size = Pt(10.5)
            r_ex.font.color.rgb = COR_AZUL_FAB
            renderizar_markdown_no_word(doc, val_extra, COR_AZUL_FAB)

    figs_validas = [(t_g, f_g) for t_g, f_g in graficos_dict.items() if f_g is not None]
    if len(figs_validas) == 1:
        titulo_grafico, fig = figs_validas[0]
        p_s3 = doc.add_paragraph()
        p_s3.paragraph_format.space_before = Pt(14)
        p_s3.paragraph_format.space_after = Pt(6)
        r_s3 = p_s3.add_run(f"3. ANEXO DE TELEMETRIA VISUAL ({titulo_grafico.upper()})")
        r_s3.bold = True
        r_s3.font.size = Pt(11)
        r_s3.font.color.rgb = COR_AZUL_FAB
        try:
            img_bytes = fig.to_image(format="png", width=900, height=500, scale=2)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after = Pt(4)
            p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Cm(16.5))
        except Exception:
            doc.add_paragraph(f"[Aviso: Não foi possível exportar a imagem '{titulo_grafico}'].")
    elif len(figs_validas) > 1:
        p_s3 = doc.add_paragraph()
        p_s3.paragraph_format.space_before = Pt(14)
        p_s3.paragraph_format.space_after = Pt(6)
        r_s3 = p_s3.add_run("3. ANEXOS DE TELEMETRIA VISUAL")
        r_s3.bold = True
        r_s3.font.size = Pt(11)
        r_s3.font.color.rgb = COR_AZUL_FAB
        for idx_g, (titulo_grafico, fig) in enumerate(figs_validas, 1):
            p_sg = doc.add_paragraph()
            p_sg.paragraph_format.space_before = Pt(8)
            p_sg.paragraph_format.space_after = Pt(3)
            p_sg.paragraph_format.keep_with_next = True
            r_sg = p_sg.add_run(f"3.{idx_g} {titulo_grafico}")
            r_sg.bold = True
            r_sg.font.size = Pt(10)
            r_sg.font.color.rgb = COR_AZUL_FAB
            try:
                h_exp = 620 if "Zoom" in titulo_grafico else 500
                img_bytes = fig.to_image(format="png", width=950, height=h_exp, scale=2)
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(4)
                p_img.paragraph_format.space_after = Pt(6)
                p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Cm(16.5))
            except Exception:
                doc.add_paragraph(f"[Aviso: Não foi possível exportar a imagem '{titulo_grafico}'].")

    p_esp = doc.add_paragraph()
    p_esp.paragraph_format.space_before = Pt(20)

    for txt_a, sz_a, bld_a, col_a, sp_a in [
        ("_____________________________________________________", 10, True, COR_AZUL_FAB, 2),
        (f"{st.session_state.nome_logado}", 10, True, COR_CINZA_TEXTO, 1),
        ("Inspetor de Telemetria e Manutenção Aeronáutica", 8.5, False, RGBColor(100, 100, 100), 1),
        ("Grupamento Logístico (GLOG-YS) / Academia da Força Aérea (AFA)", 8.5, False, RGBColor(100, 100, 100), 0),
    ]:
        p_a = doc.add_paragraph()
        p_a.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_a.paragraph_format.space_before = Pt(0)
        p_a.paragraph_format.space_after = Pt(sp_a)
        r_a = p_a.add_run(txt_a)
        r_a.bold = bld_a
        r_a.font.size = Pt(sz_a)
        r_a.font.color.rgb = col_a

    io_bytes = io.BytesIO()
    doc.save(io_bytes)
    return io_bytes.getvalue()

def gerar_docx_formatura_editado(arq_lider, arq_ala, obs_dict, graficos_dict, data_voo_str=None):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21.0), Cm(29.7)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(2.0)

    COR_AZUL_FAB = RGBColor(27, 54, 93)
    data_ref = data_voo_str if data_voo_str else datetime.now().strftime('%d/%m/%Y')

    titulo = doc.add_heading("RELATÓRIO TÁTICO DE FORMATURA", 0)
    titulo.alignment = 1
    doc.add_paragraph(f"Perfil: {projeto_atual} | Analista: {st.session_state.nome_logado} | Data do Voo: {data_ref}").alignment = 1

    doc.add_heading("AERONAVES ENVOLVIDAS", level=1)
    adicionar_paragrafo_com_markdown(doc, f"**Aeronave Líder (Nº 1):** {arq_lider}")
    adicionar_paragrafo_com_markdown(doc, f"**Aeronave Ala (Nº 2):** {arq_ala}")

    tem_obs = False
    for titulo_obs, texto in obs_dict.items():
        txt_s = str(texto).strip()
        if txt_s:
            tem_obs = True
            if not txt_s.startswith("#"):
                doc.add_heading(f"{titulo_obs}", level=2)
            renderizar_markdown_no_word(doc, txt_s, COR_AZUL_FAB)
    if not tem_obs:
        doc.add_paragraph("Nenhuma observação inserida no dossiê.")

    injetar_graficos_word(doc, graficos_dict)

    p_esp = doc.add_paragraph()
    p_esp.paragraph_format.space_before = Pt(18)
    for txt_a, bld_a in [("____________________________________________", True), (f"{st.session_state.nome_logado} — Especialista em Telemetria", False)]:
        pa = doc.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pa.paragraph_format.space_after = Pt(2)
        ra = pa.add_run(txt_a)
        ra.bold = bld_a
        ra.font.color.rgb = COR_AZUL_FAB if bld_a else RGBColor(51, 51, 51)

    io_bytes = io.BytesIO()
    doc.save(io_bytes)
    return io_bytes.getvalue()

def gerar_docx_comparativo_editado(arq_a, arq_b, df_metricas, obs_dict, graficos_dict):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21.0), Cm(29.7)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(2.0)

    COR_AZUL_FAB = RGBColor(27, 54, 93)
    COR_BRANCO = RGBColor(255, 255, 255)
    COR_TEXTO = RGBColor(30, 41, 59)

    titulo = doc.add_heading("RELATÓRIO DE TREND MONITORING (PERFORMANCE E DEGRADAÇÃO)", 0)
    titulo.alignment = 1
    data_hoje = datetime.now().strftime('%d/%m/%Y')
    doc.add_paragraph(f"Perfil: {projeto_atual} | Analista: {st.session_state.nome_logado} | Emissão: {data_hoje}").alignment = 1

    doc.add_heading("VOOS AVALIADOS", level=1)
    adicionar_paragrafo_com_markdown(doc, f"**Voo A (Referência / Baseline):** {arq_a}")
    adicionar_paragrafo_com_markdown(doc, f"**Voo B (Recente / Avaliado):** {arq_b}")

    doc.add_heading("MATRIZ COMPARATIVA DE PICOS (DELTAS)", level=1)
    table = doc.add_table(rows=1 + len(df_metricas), cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _estilizar_bordas_tabela(table)
    larg_m = [Cm(7.5), Cm(3.0), Cm(3.0), Cm(3.5)]

    trPr0 = table.rows[0]._tr.get_or_add_trPr()
    trPr0.append(OxmlElement('w:tblHeader'))
    for c_i, h_t in enumerate(['Parâmetro (Picos)', 'Voo A', 'Voo B', 'Variação (Delta)']):
        cell = table.rows[0].cells[c_i]
        cell.width = larg_m[c_i]
        set_cell_background(cell, "1B365D")
        set_cell_margins(cell, top=70, bottom=70, left=80, right=80)
        _preencher_celula_formatada(cell, h_t, WD_ALIGN_PARAGRAPH.CENTER, COR_BRANCO, tamanho_pt=9.0, forcar_negrito=True)

    for r_i, (_, row) in enumerate(df_metricas.iterrows(), start=1):
        bg_r = "F0F4F8" if r_i % 2 == 0 else "FFFFFF"
        vals_r = [str(row['Parâmetro']), str(row['Voo A']), str(row['Voo B']), str(row['Variação (Delta)'])]
        texto_delta = vals_r[3]
        for c_i, val in enumerate(vals_r):
            cell = table.rows[r_i].cells[c_i]
            cell.width = larg_m[c_i]
            set_cell_background(cell, bg_r)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            cor_c = COR_TEXTO
            negr_c = False
            if c_i == 3:
                if "+" in texto_delta and ("Temp" in vals_r[0] or "Torque" in vals_r[0] or "Spread" in vals_r[0]):
                    cor_c, negr_c = RGBColor(185, 28, 28), True
                elif "-" in texto_delta and ("Temp" in vals_r[0] or "Torque" in vals_r[0] or "Spread" in vals_r[0]):
                    cor_c, negr_c = RGBColor(21, 128, 61), True
            alinh_c = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.CENTER
            _preencher_celula_formatada(cell, val, alinh_c, cor_c, tamanho_pt=8.8, forcar_negrito=negr_c)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(6)

    tem_obs = False
    for titulo_obs, texto in obs_dict.items():
        txt_s = str(texto).strip()
        if txt_s:
            tem_obs = True
            if not txt_s.startswith("#"):
                doc.add_heading(f"{titulo_obs}", level=2)
            renderizar_markdown_no_word(doc, txt_s, COR_AZUL_FAB)

    if not tem_obs:
        doc.add_paragraph("Nenhuma observação inserida.")

    injetar_graficos_word(doc, graficos_dict)

    p_esp = doc.add_paragraph()
    p_esp.paragraph_format.space_before = Pt(18)
    for txt_a, bld_a in [("____________________________________________", True), (f"{st.session_state.nome_logado} — Especialista em Telemetria", False)]:
        pa = doc.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pa.paragraph_format.space_after = Pt(2)
        ra = pa.add_run(txt_a)
        ra.bold = bld_a
        ra.font.color.rgb = COR_AZUL_FAB if bld_a else RGBColor(51, 51, 51)

    io_bytes = io.BytesIO()
    doc.save(io_bytes)
    return io_bytes.getvalue()

# ==========================================
# 7. FLUXO PRINCIPAL
# ==========================================
if not arquivos_up:
    st.markdown(f"""
    <div style="background: {T['bg_card_grad']}; border: 1px solid {T['border']}; border-left: 4px solid {T['accent']}; border-radius: 12px; padding: 42px 28px; text-align: center; margin-top: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.06);">
        <div style="font-size: 11px; font-weight: 700; color: {T['accent']}; letter-spacing: 1.5px; text-transform: uppercase; margin-bottom: 8px;">ESTAÇÃO PRONTA PARA RECEBIMENTO</div>
        <div style="margin: 0; color: {T['txt_main']}; font-size: 20px; font-weight: 700;">Aguardando Ingestão de Telemetria (.CSV)</div>
        <p style="color: {T['txt_sec']}; font-size: 13.5px; max-width: 560px; margin: 10px auto 0 auto;">
            Utilize o painel à esquerda em <b>INGESTÃO DE TELEMETRIA (.CSV)</b> para carregar <b>1 arquivo</b> (Auditoria de Voo Solo) ou <b>2 arquivos</b> (Formatura Tática / Trend Monitoring de Motores).
        </p>
    </div>
    """, unsafe_allow_html=True)

if arquivos_up:

    # ---------------------------------------------------------
    # FLUXO 1: VOO EM FORMATURA
    # ---------------------------------------------------------
    if modo_analise == "Voo em Formatura (Líder e Ala)":
        if len(arquivos_up) != 2:
            st.warning("Para o Modo Formatura, carregue exatamente 2 arquivos simultaneamente (Líder e Ala) na barra lateral.")
        else:
            st.markdown("### Designação de Elemento / Esquadrilha")

            nome_arq1 = arquivos_up[0].name
            nome_arq2 = arquivos_up[1].name

            col_lider, col_ala, col_sync = st.columns([1.5, 1.5, 1])
            with col_lider:
                arq_lider = st.selectbox("Aeronave LÍDER (Nº 1):", [nome_arq1, nome_arq2], index=0)
            with col_ala:
                idx_padrao_ala = 1 if arq_lider == nome_arq1 else 0
                arq_ala = st.selectbox("Aeronave ALA (Nº 2):", [nome_arq1, nome_arq2], index=idx_padrao_ala)
            with col_sync:
                ajuste_horas = st.number_input("Offset Fuso Horário Ala (h):", min_value=-12, max_value=12, value=0, step=1, help="Use -3 ou +3 caso uma aeronave esteja em UTC e outra em Hora Local.")

            if arq_lider == arq_ala:
                st.error("Você selecionou o mesmo log para Líder e Ala. Altere um dos seletores acima.")
            else:
                idx_lider = 0 if arq_lider == nome_arq1 else 1
                idx_ala = 1 if idx_lider == 0 else 0

                df1 = processar_dados(arquivos_up[idx_lider].getvalue(), e_pistao=e_pistao)
                df2 = processar_dados(arquivos_up[idx_ala].getvalue(), e_pistao=e_pistao)

                if ajuste_horas != 0:
                    df2['Datetime'] = df2['Datetime'] + pd.Timedelta(hours=ajuste_horas)

                df_merge = pd.merge_asof(
                    df1, df2,
                    on='Datetime',
                    suffixes=('_lider', '_ala'),
                    tolerance=pd.Timedelta(seconds=10),
                    direction='nearest'
                )

                df_merge = df_merge.dropna(subset=['AltMSL_lider', 'AltMSL_ala'])

                if df_merge.empty:
                    st.error("Os relógios não coincidem. Ajuste o 'Offset Fuso Horário Ala' acima para -3 ou +3.")
                else:
                    if all(c in df_merge.columns for c in ['Latitude_lider', 'Longitude_lider', 'Latitude_ala', 'Longitude_ala']):
                        df_merge['Distancia_m'] = formula_haversine(
                            df_merge['Latitude_lider'], df_merge['Longitude_lider'],
                            df_merge['Latitude_ala'], df_merge['Longitude_ala']
                        )
                    else:
                        df_merge['Distancia_m'] = np.nan

                    aba_dist, aba_comp, aba_3d, aba_rel_form = st.tabs([
                        "1. SEPARAÇÃO TÁTICA",
                        "2. COMPARATIVO DINÂMICO",
                        "3. ENVELOPE 3D",
                        "4. DOSSIÊ FINAL"
                    ])

                    fig_dist = None
                    fig_comp = None
                    fig_3d = None

                    with aba_dist:
                        fig_dist = make_subplots(rows=3, cols=1, shared_xaxes=True, vertical_spacing=0.07, subplot_titles=("1. Separação Horizontal Líder-Ala (Metros)", "2. Perfil Vertical de Altitude MSL (ft)", "3. Atitude Longitudinal / Pitch (º)"))
                        fig_dist.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['Distancia_m'], name="Separação (m)", fill='tozeroy', fillcolor='rgba(56, 189, 248, 0.12)', line=dict(color='#0284c7', width=2)), row=1, col=1)
                        if 'AltMSL_lider' in df_merge.columns: fig_dist.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['AltMSL_lider'], name="Alt Líder", line=dict(color='#ea580c', width=2)), row=2, col=1)
                        if 'AltMSL_ala' in df_merge.columns: fig_dist.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['AltMSL_ala'], name="Alt Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=2, col=1)
                        if 'Pitch_lider' in df_merge.columns: fig_dist.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['Pitch_lider'], name="Pitch Líder", line=dict(color='#ea580c', width=2)), row=3, col=1)
                        if 'Pitch_ala' in df_merge.columns: fig_dist.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['Pitch_ala'], name="Pitch Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=3, col=1)
                        fig_dist.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'], height=820, hovermode="x unified", margin=dict(l=15, r=15, t=35, b=15))
                        st.plotly_chart(fig_dist, use_container_width=True)

                        st.subheader("Top 15 Momentos de Maior Afastamento na Formatura")
                        df_top_dist = df_merge.sort_values(by='Distancia_m', ascending=False).head(15).copy()
                        df_formatada = pd.DataFrame()
                        df_formatada['Hora (Líder)'] = df_top_dist['Datetime'].dt.strftime('%H:%M:%S')
                        df_formatada['Distância (m)'] = df_top_dist['Distancia_m'].apply(lambda x: f"{x:.1f} m" if pd.notnull(x) else "-")
                        if 'AltMSL_lider' in df_top_dist.columns: df_formatada['Alt. Líder (ft)'] = df_top_dist['AltMSL_lider'].apply(lambda x: f"{x:.0f}" if pd.notnull(x) else "-")
                        if 'Pitch_lider' in df_top_dist.columns: df_formatada['Arfagem Líder (º)'] = df_top_dist['Pitch_lider'].apply(lambda x: f"{x:.1f}" if pd.notnull(x) else "-")
                        render_html_table(df_formatada)

                        st.divider()
                        st.markdown("**Observações Táticas - Separação e Posicionamento**")
                        obs_dist_tmp = st.text_area("Registar apontamentos sobre manutenção de posição:", value=st.session_state.obs_distancia, key='k_dist')
                        if st.button("SALVAR APONTAMENTO", key="b_dist"):
                            st.session_state.obs_distancia = obs_dist_tmp
                            st.success("Apontamento gravado.")

                    with aba_comp:
                        fig_comp = make_subplots(rows=6, cols=1, shared_xaxes=True, vertical_spacing=0.03, subplot_titles=("1. Altitude MSL (ft)", "2. Fator de Carga (Força G)", "3. Torque (lb.ft)", "4. Temperatura T5 / ITT (ºC)", "5. Rotação Ng (%)", "6. Rotação Hélice Nh (%)"))
                        if 'AltMSL_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['AltMSL_lider'], name="Alt Líder", line=dict(color='#ea580c', width=2)), row=1, col=1)
                        if 'AltMSL_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['AltMSL_ala'], name="Alt Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=1, col=1)
                        if 'NormAc_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['NormAc_lider'], name="G Líder", line=dict(color='#ea580c', width=2)), row=2, col=1)
                        if 'NormAc_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['NormAc_ala'], name="G Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=2, col=1)
                        if 'E1 Torq ft lbs_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 Torq ft lbs_lider'], name="Tq Líder", line=dict(color='#ea580c', width=2)), row=3, col=1)
                        if 'E1 Torq ft lbs_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 Torq ft lbs_ala'], name="Tq Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=3, col=1)
                        if 'E1 ITT_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 ITT_lider'], name="T5 Líder", line=dict(color='#ea580c', width=2)), row=4, col=1)
                        if 'E1 ITT_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 ITT_ala'], name="T5 Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=4, col=1)
                        if 'E1 NG_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 NG_lider'], name="Ng Líder", line=dict(color='#ea580c', width=2)), row=5, col=1)
                        if 'E1 NG_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 NG_ala'], name="Ng Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=5, col=1)
                        if 'E1 NP %_lider' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 NP %_lider'], name="Nh Líder", line=dict(color='#ea580c', width=2)), row=6, col=1)
                        if 'E1 NP %_ala' in df_merge.columns: fig_comp.add_trace(go.Scattergl(x=df_merge['Datetime'], y=df_merge['E1 NP %_ala'], name="Nh Ala", line=dict(color='#2563eb', width=2, dash='dot')), row=6, col=1)
                        fig_comp.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'], height=1150, hovermode="x unified", margin=dict(l=15, r=15, t=35, b=15))
                        st.plotly_chart(fig_comp, use_container_width=True)

                        st.divider()
                        st.markdown("**Observações - Sincronismo de Potência e Motores**")
                        obs_comp_tmp = st.text_area("Escreva aqui:", key='k_comp')
                        if st.button("SALVAR COMENTÁRIO", key="b_comp"):
                            st.session_state.obs_comparativo = obs_comp_tmp
                            st.session_state["_sync_form_ia"] = True
                            st.rerun()

                    with aba_3d:
                        fig_3d = go.Figure()
                        if 'Longitude_lider' in df_merge.columns and 'Latitude_lider' in df_merge.columns:
                            fig_3d.add_trace(go.Scatter3d(x=df_merge['Longitude_lider'], y=df_merge['Latitude_lider'], z=df_merge['AltMSL_lider'], mode='lines', line=dict(color='#ea580c', width=4), name="Líder"))
                        if 'Longitude_ala' in df_merge.columns and 'Latitude_ala' in df_merge.columns:
                            fig_3d.add_trace(go.Scatter3d(x=df_merge['Longitude_ala'], y=df_merge['Latitude_ala'], z=df_merge['AltMSL_ala'], mode='lines', line=dict(color='#2563eb', width=4), name="Ala"))
                        fig_3d.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], height=700, margin=dict(l=0, r=0, b=0, t=20), scene=dict(aspectmode='auto'))
                        st.plotly_chart(fig_3d, use_container_width=True)
                        st.divider()
                        st.markdown("**Observações - Trajetória Espacial 3D**")
                        obs_3d_tmp = st.text_area("Escreva aqui:", value=st.session_state.obs_3d, key='k_3d')
                        if st.button("SALVAR COMENTÁRIO", key="b_3d"):
                            st.session_state.obs_3d = obs_3d_tmp
                            st.success("Salvo com sucesso.")

                    with aba_rel_form:
                        st.subheader("Emissão de Dossiê Tático de Formatura")
                        c1, c2 = st.columns(2)
                        with c1: lider_editado = st.text_input("Designação Líder:", arq_lider)
                        with c2: ala_editado = st.text_input("Designação Ala:", arq_ala)

                        st.divider()
                        st.markdown("**Análise Técnica Detalhada de Formatura por IA**")
                        if st.button("GERAR ANÁLISE COMPLETA DE FORMATURA COM IA", key="btn_ia_form", use_container_width=True):
                            def _sf(col, fn="mean", fmt="{:.1f}", df_src=None):
                                base = df_merge if df_src is None else df_src
                                if col not in base.columns:
                                    return "N/D"
                                s = base[col].dropna()
                                if s.empty:
                                    return "N/D"
                                if fn == "max": val = s.max()
                                elif fn == "min": val = s.min()
                                elif fn == "mean": val = s.mean()
                                elif fn == "median": val = s.median()
                                elif fn == "p90": val = s.quantile(0.90)
                                elif fn == "p95": val = s.quantile(0.95)
                                elif fn == "std": val = s.std()
                                else: val = s.mean()
                                return fmt.format(val)

                            def _diff_la(col_base, fn="mean", fmt="{:+.1f}"):
                                c_l, c_a = f"{col_base}_lider", f"{col_base}_ala"
                                if c_l not in df_merge.columns or c_a not in df_merge.columns:
                                    return "N/D"
                                s_l, s_a = df_merge[c_l].dropna(), df_merge[c_a].dropna()
                                if s_l.empty or s_a.empty:
                                    return "N/D"
                                if fn == "max": v_l, v_a = s_l.max(), s_a.max()
                                elif fn == "min": v_l, v_a = s_l.min(), s_a.min()
                                else: v_l, v_a = s_l.mean(), s_a.mean()
                                return fmt.format(v_l - v_a)

                            dur_sync = formatar_duracao(df_merge['Datetime'].iloc[-1] - df_merge['Datetime'].iloc[0]) if len(df_merge) > 1 else "N/D"

                            if 'Distancia_m' in df_merge.columns and not df_merge['Distancia_m'].dropna().empty:
                                d_s = df_merge['Distancia_m'].dropna()
                                pct_cerrada = (d_s <= 50).mean() * 100
                                pct_media = ((d_s > 50) & (d_s <= 150)).mean() * 100
                                pct_afastada = (d_s > 150).mean() * 100
                            else:
                                pct_cerrada = pct_media = pct_afastada = 0.0

                            diff_alt_med, diff_alt_max = "N/D", "N/D"
                            if 'AltMSL_lider' in df_merge.columns and 'AltMSL_ala' in df_merge.columns:
                                diff_alt = (df_merge['AltMSL_ala'] - df_merge['AltMSL_lider']).abs().dropna()
                                if not diff_alt.empty:
                                    diff_alt_med = f"{diff_alt.mean():.0f} ft"
                                    diff_alt_max = f"{diff_alt.max():.0f} ft"

                            df_on_l = df_merge[df_merge['E1 NG_lider'] > 50] if 'E1 NG_lider' in df_merge.columns else df_merge
                            df_on_a = df_merge[df_merge['E1 NG_ala'] > 50] if 'E1 NG_ala' in df_merge.columns else df_merge

                            # Instantes de maior afastamento e assimetrias pré-calculadas para profundidade forense
                            hora_max_dist = "N/D"
                            if 'Distancia_m' in df_merge.columns and not df_merge['Distancia_m'].dropna().empty:
                                r_md = df_merge.loc[df_merge['Distancia_m'].idxmax()]
                                hora_max_dist = f"{r_md['Datetime'].strftime('%H:%M:%S')} (Alt Líder: {r_md.get('AltMSL_lider', 0):.0f} ft | Pitch Líder: {r_md.get('Pitch_lider', 0):.1f}º)"

                            def _margem_f(col, lim_val, unid):
                                if lim_val is None or col not in df_merge.columns or df_merge[col].dropna().empty:
                                    return "N/D"
                                mx = float(df_merge[col].dropna().max())
                                dif = lim_val - mx
                                if dif >= 0:
                                    return f"margem de {dif:.1f} {unid} abaixo de {lim_val}"
                                return f"EXCEDÊNCIA de +{abs(dif):.1f} {unid} acima de {lim_val}"

                            with st.spinner("Processando geometria tática, dinâmica comparada e carga de motores..."):
                                try:
                                    aud_form = (
                                        auditar_limites_motor(df_merge, "_lider", "Líder") +
                                        auditar_limites_motor(df_merge, "_ala", "Ala")
                                    )
                                    txt_aud_form = "\n".join(aud_form) if aud_form else "- Nenhuma excedência de Arco Amarelo ou Linha Vermelha detectada."

                                    # Tabelas 100% determinísticas montadas em Python (zero erro numérico / zero truncamento)
                                    def _st_lim_f(col_l, col_a, red_v, yel_v=None, df_l=df_merge, df_a=df_merge, is_g=False):
                                        vl = float(df_l[col_l].dropna().max()) if (col_l in df_l.columns and not df_l[col_l].dropna().empty) else np.nan
                                        va = float(df_a[col_a].dropna().max()) if (col_a in df_a.columns and not df_a[col_a].dropna().empty) else np.nan
                                        if is_g:
                                            vlm = float(df_l[col_l].dropna().min()) if (col_l in df_l.columns and not df_l[col_l].dropna().empty) else np.nan
                                            vam = float(df_a[col_a].dropna().min()) if (col_a in df_a.columns and not df_a[col_a].dropna().empty) else np.nan
                                            ex_l = (red_v is not None and pd.notna(vl) and vl > red_v) or (l_g_min is not None and pd.notna(vlm) and vlm < l_g_min)
                                            ex_a = (red_v is not None and pd.notna(va) and va > red_v) or (l_g_min is not None and pd.notna(vam) and vam < l_g_min)
                                            if ex_l and ex_a: return "Linha Vermelha (Líder e Ala)"
                                            if ex_l: return "Linha Vermelha (Líder)"
                                            if ex_a: return "Linha Vermelha (Ala)"
                                            return "Dentro do limite"
                                        res = []
                                        for nm, v in [("Líder", vl), ("Ala", va)]:
                                            if pd.isna(v): continue
                                            if red_v is not None and v > red_v: res.append(f"{nm}: Linha Vermelha")
                                            elif yel_v is not None and v > yel_v: res.append(f"{nm}: Arco Amarelo")
                                        return " / ".join(res) if res else "Dentro do limite"

                                    tab_f1 = f"""| Métrica de Formação | Valor Registrado |
| :--- | :--- |
| Tempo Total Sincronizado | {dur_sync} |
| Separação Horizontal (Mín / Média / Mediana / P90 / Máx) | {_sf('Distancia_m', 'min', '{:.1f}')} / {_sf('Distancia_m', 'mean', '{:.1f}')} / {_sf('Distancia_m', 'median', '{:.1f}')} / {_sf('Distancia_m', 'p90', '{:.1f}')} / {_sf('Distancia_m', 'max', '{:.1f}')} m |
| Momento de Maior Afastamento | {hora_max_dist} |
| Distribuição de Proximidade (<=50m / 50–150m / >150m) | {pct_cerrada:.1f}% / {pct_media:.1f}% / {pct_afastada:.1f}% |
| Diferencial Vertical Absoluto (Médio / Máximo) | {diff_alt_med} / {diff_alt_max} |"""

                                    tab_f2 = f"""| Parâmetro | Líder | Ala | Diferença (Líder - Ala) |
| :--- | :--- | :--- | :--- |
                                    | Altitude MSL Média / Máx (ft) | {_sf('AltMSL_lider', 'mean', '{:.0f}')} / {_sf('AltMSL_lider', 'max', '{:.0f}')} | {_sf('AltMSL_ala', 'mean', '{:.0f}')} / {_sf('AltMSL_ala', 'max', '{:.0f}')} | {_diff_la('AltMSL', 'mean', '{:+.0f}')} / {_diff_la('AltMSL', 'max', '{:+.0f}')} |
| Velocidade IAS Média / Máx (kt) | {_sf('IAS_lider', 'mean', '{:.1f}')} / {_sf('IAS_lider', 'max', '{:.1f}')} | {_sf('IAS_ala', 'mean', '{:.1f}')} / {_sf('IAS_ala', 'max', '{:.1f}')} | {_diff_la('IAS', 'mean', '{:+.1f}')} / {_diff_la('IAS', 'max', '{:+.1f}')} |
| Força G Mín / Máx (G) | {_sf('NormAc_lider', 'min', '{:+.2f}')} / {_sf('NormAc_lider', 'max', '{:+.2f}')} | {_sf('NormAc_ala', 'min', '{:+.2f}')} / {_sf('NormAc_ala', 'max', '{:+.2f}')} | {_diff_la('NormAc', 'min', '{:+.2f}')} / {_diff_la('NormAc', 'max', '{:+.2f}')} |
| Pitch Mín / Máx (º) | {_sf('Pitch_lider', 'min', '{:+.1f}')} / {_sf('Pitch_lider', 'max', '{:+.1f}')} | {_sf('Pitch_ala', 'min', '{:+.1f}')} / {_sf('Pitch_ala', 'max', '{:+.1f}')} | {_diff_la('Pitch', 'min', '{:+.1f}')} / {_diff_la('Pitch', 'max', '{:+.1f}')} |
| Roll Mín / Máx (º) | {_sf('Roll_lider', 'min', '{:+.1f}')} / {_sf('Roll_lider', 'max', '{:+.1f}')} | {_sf('Roll_ala', 'min', '{:+.1f}')} / {_sf('Roll_ala', 'max', '{:+.1f}')} | {_diff_la('Roll', 'min', '{:+.1f}')} / {_diff_la('Roll', 'max', '{:+.1f}')} |""".replace("                                    |", "|")

                                    tab_f3 = f"""| Parâmetro | Aeronave | Média | P95 | Máximo | Oscilação (Std) |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Torque (lb.ft) | Líder | {_sf('E1 Torq ft lbs_lider', 'mean', '{:.0f}')} | {_sf('E1 Torq ft lbs_lider', 'p95', '{:.0f}')} | {_sf('E1 Torq ft lbs_lider', 'max', '{:.0f}')} | {_sf('E1 Torq ft lbs_lider', 'std', '{:.0f}')} |
| Torque (lb.ft) | Ala | {_sf('E1 Torq ft lbs_ala', 'mean', '{:.0f}')} | {_sf('E1 Torq ft lbs_ala', 'p95', '{:.0f}')} | {_sf('E1 Torq ft lbs_ala', 'max', '{:.0f}')} | {_sf('E1 Torq ft lbs_ala', 'std', '{:.0f}')} |
| Temperatura T5 / ITT (ºC) | Líder | {_sf('E1 ITT_lider', 'mean', '{:.0f}')} | {_sf('E1 ITT_lider', 'p95', '{:.0f}')} | {_sf('E1 ITT_lider', 'max', '{:.0f}')} | {_sf('E1 ITT_lider', 'std', '{:.1f}')} |
| Temperatura T5 / ITT (ºC) | Ala | {_sf('E1 ITT_ala', 'mean', '{:.0f}')} | {_sf('E1 ITT_ala', 'p95', '{:.0f}')} | {_sf('E1 ITT_ala', 'max', '{:.0f}')} | {_sf('E1 ITT_ala', 'std', '{:.1f}')} |
| Gerador de Gás Ng (%) | Líder | {_sf('E1 NG_lider', 'mean', '{:.1f}')} | {_sf('E1 NG_lider', 'p95', '{:.1f}')} | {_sf('E1 NG_lider', 'max', '{:.1f}')} | {_sf('E1 NG_lider', 'std', '{:.2f}')} |
| Gerador de Gás Ng (%) | Ala | {_sf('E1 NG_ala', 'mean', '{:.1f}')} | {_sf('E1 NG_ala', 'p95', '{:.1f}')} | {_sf('E1 NG_ala', 'max', '{:.1f}')} | {_sf('E1 NG_ala', 'std', '{:.2f}')} |
| Rotação da Hélice Nh (%) | Líder | {_sf('E1 NP %_lider', 'mean', '{:.1f}')} | - | {_sf('E1 NP %_lider', 'max', '{:.1f}')} | - |
| Rotação da Hélice Nh (%) | Ala | {_sf('E1 NP %_ala', 'mean', '{:.1f}')} | - | {_sf('E1 NP %_ala', 'max', '{:.1f}')} | - |
| Temp. Óleo - OilT (ºC) | Líder | {_sf('E1 OilT_Celsius_lider', 'mean', '{:.0f}', df_on_l)} | {_sf('E1 OilT_Celsius_lider', 'p95', '{:.0f}', df_on_l)} | {_sf('E1 OilT_Celsius_lider', 'max', '{:.0f}', df_on_l)} | {_sf('E1 OilT_Celsius_lider', 'std', '{:.1f}', df_on_l)} |
| Temp. Óleo - OilT (ºC) | Ala | {_sf('E1 OilT_Celsius_ala', 'mean', '{:.0f}', df_on_a)} | {_sf('E1 OilT_Celsius_ala', 'p95', '{:.0f}', df_on_a)} | {_sf('E1 OilT_Celsius_ala', 'max', '{:.0f}', df_on_a)} | {_sf('E1 OilT_Celsius_ala', 'std', '{:.1f}', df_on_a)} |"""

                                    tab_f4 = f"""| Limite Operacional | Referência ({projeto_atual}) | Líder (Pico) | Ala (Pico) | Conformidade |
| :--- | :--- | :--- | :--- | :--- |
| Força G | {l_g_min}G a +{l_g_max}G | {_sf('NormAc_lider', 'max', '{:+.2f}')} G | {_sf('NormAc_ala', 'max', '{:+.2f}')} G | {_st_lim_f('NormAc_lider', 'NormAc_ala', l_g_max, is_g=True)} |
| Torque Red Line | {l_tq_red} lb.ft | {_sf('E1 Torq ft lbs_lider', 'max', '{:.0f}')} lb.ft | {_sf('E1 Torq ft lbs_ala', 'max', '{:.0f}')} lb.ft | {_st_lim_f('E1 Torq ft lbs_lider', 'E1 Torq ft lbs_ala', l_tq_red, l_tq_yel)} |
| T5 / ITT Amarelo / Red | {l_itt_yel} / {l_itt_red} ºC | {_sf('E1 ITT_lider', 'max', '{:.0f}')} ºC | {_sf('E1 ITT_ala', 'max', '{:.0f}')} ºC | {_st_lim_f('E1 ITT_lider', 'E1 ITT_ala', l_itt_red, l_itt_yel)} |
| Ng Amarelo / Red | {l_ng_yel} / {l_ng_red}% | {_sf('E1 NG_lider', 'max', '{:.1f}')}% | {_sf('E1 NG_ala', 'max', '{:.1f}')}% | {_st_lim_f('E1 NG_lider', 'E1 NG_ala', l_ng_red, l_ng_yel)} |
| Nh Red Line | {l_nh_red}% | {_sf('E1 NP %_lider', 'max', '{:.1f}')}% | {_sf('E1 NP %_ala', 'max', '{:.1f}')}% | {_st_lim_f('E1 NP %_lider', 'E1 NP %_ala', l_nh_red, l_nh_yel)} |
| OilT Red Line (Regime) | {l_oilt_red} ºC | {_sf('E1 OilT_Celsius_lider', 'max', '{:.0f}', df_on_l)} ºC | {_sf('E1 OilT_Celsius_ala', 'max', '{:.0f}', df_on_a)} ºC | {_st_lim_f('E1 OilT_Celsius_lider', 'E1 OilT_Celsius_ala', l_oilt_red, None, df_on_l, df_on_a)} |"""

                                    prompt_form = f"""
As tabelas técnicas da missão em formatura ({projeto_atual}: Líder {arq_lider} vs. Ala {arq_ala}) já estão prontas abaixo e serão inseridas automaticamente pelo sistema.
Sua função é escrever EXCLUSIVAMENTE a interpretação técnica de engenharia para cada seção dentro das 5 tags exatas abaixo. NÃO repita tabelas Markdown (`|...|`) e NÃO crie títulos `#`.

=== DADOS CONSOLIDADOS DA FORMATURA ===
[TABELA 1 — GEOMETRIA]
{tab_f1}

[TABELA 2 — DINÂMICA]
{tab_f2}

[TABELA 3 — MOTORES]
{tab_f3}
Margens Líder: Torque {_margem_f('E1 Torq ft lbs_lider', l_tq_red, 'lb.ft')} | T5 {_margem_f('E1 ITT_lider', l_itt_red, 'ºC')} | Ng {_margem_f('E1 NG_lider', l_ng_red, '%')} | Nh {_margem_f('E1 NP %_lider', l_nh_red, '%')}
Margens Ala:   Torque {_margem_f('E1 Torq ft lbs_ala', l_tq_red, 'lb.ft')} | T5 {_margem_f('E1 ITT_ala', l_itt_red, 'ºC')} | Ng {_margem_f('E1 NG_ala', l_ng_red, '%')} | Nh {_margem_f('E1 NP %_ala', l_nh_red, '%')}

[TABELA 4 — EXCEDÊNCIAS PRÉ-AUDITADAS]
{txt_aud_form}

=== REGRAS RÍGIDAS ===
- PROIBIDO inventar correlações condicionais não medidas (ex.: não diga que o torque subiu X% quando a separação ficou <=50 m).
- O Diferencial Vertical Absoluto é módulo (não indica quem voou mais alto); se o Ala teve menor torque médio com maior T5 médio, interprete como diferença de margem térmica intrínseca entre os dois motores.
- Reporte TODAS as excedências de Arco Amarelo e Linha Vermelha sem jamais contradizê-las e sem prescrever manutenção ou revisões.
- NUNCA mencione os nomes das tags (`[[SEC1]]`, `[[SEC3]]`, etc.) dentro do texto.
- Retorne EXCLUSIVAMENTE estas 5 tags preenchidas, respeitando estritamente o assunto de cada tag (1 parágrafo denso em `[[SINTESE]]` e 2 a 3 tópicos `* **Rótulo Real:** ...` em cada seção):

[[SINTESE]]
(Parágrafo executivo global: disciplina da formatura, diferença de carga de trabalho/oscilação entre Líder e Ala e todas as excedências.)

[[SEC1]]
(Comente EXCLUSIVAMENTE a Tabela 1: separação horizontal, distribuição <=50m / 50–150m / >150m, momento de maior afastamento e diferencial vertical.)

[[SEC2]]
(Comente EXCLUSIVAMENTE a Tabela 2: equivalência de Altitude, IAS, Força G, Pitch e Roll entre Líder e Ala.)

[[SEC3]]
(Comente EXCLUSIVAMENTE a Tabela 3: Torque, T5/ITT, Ng, Nh, OilT e oscilação Std de Líder vs. Ala.)

[[SEC4]]
(Comente EXCLUSIVAMENTE a Tabela 4: conformidade de limites, margens residuais e conclusão comparativa final.)
"""
                                    resp_form_raw = gerar_texto_ia(prompt_form)
                                    sec_f = extrair_secoes_ia(resp_form_raw, ["SINTESE", "SEC1", "SEC2", "SEC3", "SEC4"], fallbacks={
                                        "SINTESE": f"Missão sincronizada por {dur_sync} entre {arq_lider} (Líder) e {arq_ala} (Ala), com separação horizontal média de {_sf('Distancia_m', 'mean', '{:.1f}')} m e auditoria de limites consolidada abaixo.",
                                        "SEC4": "* **Auditoria Consolidada:** Todas as excedências e margens operacionais de Líder e Ala constam na tabela acima."
                                    })
                                    texto_ia_form = f"""# ANÁLISE TÉCNICA DETALHADA DE VOO EM FORMATURA
## SÍNTESE EXECUTIVA DA FORMATURA
{sec_f['SINTESE']}

## 1. GEOMETRIA TÁTICA, SEPARAÇÃO E ESTABILIDADE DE POSIÇÃO
{tab_f1}

{sec_f['SEC1']}

## 2. DINÂMICA DE VOO E SINCRONISMO DE MANOBRAS (LÍDER VS ALA)
{tab_f2}

{sec_f['SEC2']}

## 3. PERFORMANCE DOS MOTORES E MODULAÇÃO DE POTÊNCIA (TORQUE, T5/ITT, NG, NH E OILT)
{tab_f3}

{sec_f['SEC3']}

## 4. SÍNTESE COMPARATIVA DE DESEMPENHO E CONFORMIDADE DE LIMITES
{tab_f4}

{sec_f['SEC4']}"""
                                    st.session_state.obs_comparativo = texto_ia_form
                                    st.session_state["_sync_form_ia"] = True
                                    mod_usado = st.session_state.get("ultimo_modelo_ia", "IA")
                                    st.session_state.status_ia_form = ("ok", f"Análise de formatura gerada com sucesso (modelo: {mod_usado}).")
                                    st.rerun()
                                except Exception as e:
                                    dist_med = df_merge['Distancia_m'].mean() if 'Distancia_m' in df_merge.columns else 0
                                    dist_max = df_merge['Distancia_m'].max() if 'Distancia_m' in df_merge.columns else 0
                                    st.session_state.obs_comparativo = (
                                        f"# ANÁLISE TÉCNICA DETALHADA DE VOO EM FORMATURA\n"
                                        f"## 1. GEOMETRIA TÁTICA E SEPARAÇÃO\n"
                                        f"* **Esquadrilha:** Líder **{arq_lider}** e Ala **{arq_ala}** (tempo sincronizado: **{dur_sync}**).\n"
                                        f"* **Separação Horizontal:** Média de **{dist_med:.1f} m** e afastamento máximo de **{dist_max:.1f} m**.\n"
                                        f"* **Diferencial Vertical:** Médio de **{diff_alt_med}** e máximo de **{diff_alt_max}**.\n"
                                        f"## 2. DESEMPENHO DOS MOTORES\n"
                                        f"* **Torque Médio (Líder vs Ala):** **{_sf('E1 Torq ft lbs_lider', 'mean', '{:.0f}')} lb.ft** vs **{_sf('E1 Torq ft lbs_ala', 'mean', '{:.0f}')} lb.ft**.\n"
                                        f"* **T5/ITT Média (Líder vs Ala):** **{_sf('E1 ITT_lider', 'mean', '{:.0f}')} ºC** vs **{_sf('E1 ITT_ala', 'mean', '{:.0f}')} ºC**."
                                    )
                                    st.session_state["_sync_form_ia"] = True
                                    st.session_state.status_ia_form = ("warn", f"API de IA indisponível ({e}). Foi gerado o resumo automático local.")
                                    st.rerun()

                        if st.session_state.status_ia_form:
                            _tp, _tx = st.session_state.status_ia_form
                            if _tp == "ok":
                                st.success(_tx)
                            else:
                                st.warning(_tx)

                        obs_form_edit = st.text_area(
                            "Análise de Formatura (Editável para o Dossiê):",
                            key="k_form_rel_ia",
                            height=280
                        )
                        st.session_state.obs_comparativo = obs_form_edit
                        if st.button("CONFIRMAR TEXTO DO DOSSIÊ", key="b_form_rel_conf"):
                            st.session_state.obs_comparativo = obs_form_edit
                            st.session_state["_sync_form_ia"] = True
                            st.success("Texto salvo para exportação.")

                        obs_formatura_atual = {
                            "Posicionamento e Distância": st.session_state.obs_distancia,
                            "Análise Técnica Comparativa (Voo e Motores)": st.session_state.obs_comparativo,
                            "Trajetória Espacial 3D": st.session_state.obs_3d
                        }

                        graficos_form = {
                            "Análise de Distância Horizontal e Vertical": fig_dist,
                            "Comparativo Dinâmico de Motores": fig_comp
                        }

                        st.divider()
                        data_voo_form = df_merge['Datetime'].iloc[0].strftime('%d/%m/%Y') if (not df_merge.empty and pd.notna(df_merge['Datetime'].iloc[0])) else None
                        docx_bytes_form_edit = gerar_docx_formatura_editado(lider_editado, ala_editado, obs_formatura_atual, graficos_form, data_voo_str=data_voo_form)
                        st.download_button(label="EXPORTAR DOSSIÊ DE FORMATURA (.DOCX)", data=docx_bytes_form_edit, file_name="Dossie_Formatura.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

    # ---------------------------------------------------------
    # FLUXO 2 E 3: VOO SOLO & COMPARATIVO DE MÁQUINA (TREND MONITORING)
    # ---------------------------------------------------------
    else:
        if len(arquivos_up) > 2:
            st.warning("Carregue apenas 1 arquivo para Voo Solo, ou exatamente 2 arquivos para Trend Monitoring.")

        # --- FLUXO COMPARATIVO DE MÁQUINA ---
        elif len(arquivos_up) == 2:
            st.markdown("### Auditoria de Trend Monitoring (Comparativo de Performance)")

            nome_arqA = arquivos_up[0].name
            nome_arqB = arquivos_up[1].name

            # Pré-seleciona automaticamente o voo mais antigo como Voo A (Baseline) e o mais recente como Voo B
            idx_default_a = 0
            try:
                _d0 = processar_dados(arquivos_up[0].getvalue(), e_pistao=e_pistao)
                _d1 = processar_dados(arquivos_up[1].getvalue(), e_pistao=e_pistao)
                if not _d0.empty and not _d1.empty and pd.notna(_d0['Datetime'].iloc[0]) and pd.notna(_d1['Datetime'].iloc[0]):
                    if _d1['Datetime'].iloc[0] < _d0['Datetime'].iloc[0]:
                        idx_default_a = 1
            except Exception:
                pass

            colA, colB = st.columns(2)
            with colA: arq_A = st.selectbox("Voo A (Baseline / Referência):", [nome_arqA, nome_arqB], index=idx_default_a)
            with colB:
                idx_padrao_b = 1 if arq_A == nome_arqA else 0
                arq_B = st.selectbox("Voo B (Recente / Inspecionado):", [nome_arqA, nome_arqB], index=idx_padrao_b)

            if arq_A == arq_B:
                st.error("Você selecionou o mesmo arquivo para Voo A e Voo B.")
            else:
                idx_A = 0 if arq_A == nome_arqA else 1
                idx_B = 1 if idx_A == 0 else 0

                dfA = filtrar_janela_voo(processar_dados(arquivos_up[idx_A].getvalue(), e_pistao=e_pistao))
                dfB = filtrar_janela_voo(processar_dados(arquivos_up[idx_B].getvalue(), e_pistao=e_pistao))

                dfA['Minutos'] = calcular_minutos_voo(dfA)
                dfB['Minutos'] = calcular_minutos_voo(dfB)

                if not dfA.empty and not dfB.empty and pd.notna(dfA['Datetime'].iloc[0]) and pd.notna(dfB['Datetime'].iloc[0]):
                    dt_a_0, dt_b_0 = dfA['Datetime'].iloc[0], dfB['Datetime'].iloc[0]
                    if dt_b_0 < dt_a_0:
                        st.warning(
                            f"Atenção à ordem cronológica: **Voo A (Baseline)** é de **{dt_a_0.strftime('%d/%m/%Y')}** e **Voo B (Avaliado)** é de **{dt_b_0.strftime('%d/%m/%Y')}** (mais antigo). "
                            f"Para Trend Monitoring cronológico, inverta os seletores acima colocando o voo mais antigo como **Voo A**."
                        )

                aba_resumo_comp, aba_graf_comp, aba_rel_comp = st.tabs([
                    "1. MATRIZ DE VARIAÇÃO (DELTAS)",
                    "2. CURVAS SOBREPOSTAS",
                    "3. RELATÓRIO DE TENDÊNCIA"
                ])

                df_metricas = pd.DataFrame(columns=['Parâmetro', 'Voo A', 'Voo B', 'Variação (Delta)'])
                def add_metric(param_name, col_name, is_min=False, e_forca_g=False):
                    if col_name in dfA.columns and col_name in dfB.columns:
                        valA = dfA[col_name].min() if is_min else dfA[col_name].max()
                        valB = dfB[col_name].min() if is_min else dfB[col_name].max()
                        diff = valB - valA
                        sinal = "+" if diff > 0 else ""
                        fmt = "{:.2f}" if e_forca_g else "{:.0f}"
                        if param_name.startswith("Ng") or param_name.startswith("Nh"): fmt = "{:.1f}"
                        df_metricas.loc[len(df_metricas)] = [param_name, fmt.format(valA), fmt.format(valB), f"{sinal}{fmt.format(diff)}"]

                add_metric("Força G Máxima (G)", "NormAc", False, True)
                add_metric("Força G Mínima (G)", "NormAc", True, True)
                if e_pistao:
                    add_metric("RPM Máx Motor 1 (RPM)", "E1 RPM")
                    add_metric("MAP Máx Motor 1 (inHg)", "E1 MAP")
                    add_metric("CHT Máx 6 Cilindros (ºF)", "E1 CHT_Max")
                    add_metric("EGT Máx 6 Cilindros (ºF)", "E1 EGT_Max")
                    add_metric("Spread Máx EGT (ºF)", "E1 EGT_Spread")
                    add_metric("Temp Óleo Máx (ºF)", "E1 OilT")
                    add_metric("Pressão Óleo Máx (PSI)", "E1 OilP")
                else:
                    for i in range(1, qtd_motores_config + 1):
                        add_metric(f"Torque Máx Motor {i} (lb.ft)", f"E{i} Torq ft lbs")
                        add_metric(f"Temp T5/ITT Máx Motor {i} (ºC)", f"E{i} ITT")
                        add_metric(f"Ng Máx Motor {i} (%)", f"E{i} NG")
                        add_metric(f"Nh Máx Motor {i} (%)", f"E{i} NP %")
                        col_ng_tr = f"E{i} NG"
                        col_ot_tr = f"E{i} OilT_Celsius"
                        if col_ot_tr in dfA.columns and col_ot_tr in dfB.columns:
                            dA_ot = dfA[dfA[col_ng_tr] > 50] if (col_ng_tr in dfA.columns and (dfA[col_ng_tr] > 50).any()) else dfA
                            dB_ot = dfB[dfB[col_ng_tr] > 50] if (col_ng_tr in dfB.columns and (dfB[col_ng_tr] > 50).any()) else dfB
                            vA_ot, vB_ot = dA_ot[col_ot_tr].max(), dB_ot[col_ot_tr].max()
                            if pd.notna(vA_ot) and pd.notna(vB_ot):
                                d_ot = vB_ot - vA_ot
                                df_metricas.loc[len(df_metricas)] = [f"Temp Óleo Máx Motor {i} (ºC)", f"{vA_ot:.1f}", f"{vB_ot:.1f}", f"{'+' if d_ot > 0 else ''}{d_ot:.1f}"]

                fig_trend = None

                with aba_resumo_comp:
                    st.markdown("Variações positivas acentuadas (+) em **T5 (ITT)** ou **Ng** para uma mesma faixa de Torque indicam perda de eficiência compressora ou degradação na Seção Quente (*Hot Section*).")
                    render_html_table(df_metricas, height=360)

                    st.divider()
                    st.markdown("**Parecer Técnico - Análise de Deltas**")
                    obs_resumo_tmp = st.text_area("Escreva aqui:", value=st.session_state.obs_resumo, key='k_comp_resumo')
                    if st.button("SALVAR COMENTÁRIO", key="b_comp_res"):
                        st.session_state.obs_resumo = obs_resumo_tmp
                        st.success("Salvo.")

                with aba_graf_comp:
                    corA = '#ea580c'
                    corB = '#0284c7'
                    if e_pistao:
                        fig_trend = make_subplots(rows=4, cols=1, shared_xaxes=True, vertical_spacing=0.04, subplot_titles=("1. Perfil de Altitude MSL (ft)", "2. Rotação do Motor (RPM)", "3. CHT Máximo 6 Cilindros (ºF)", "4. EGT Máximo 6 Cilindros (ºF)"))
                        if 'AltMSL' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['AltMSL'], name="Alt Voo A", line=dict(color=corA, width=2, dash='dot')), row=1, col=1)
                        if 'AltMSL' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['AltMSL'], name="Alt Voo B", line=dict(color=corB, width=2)), row=1, col=1)
                        if 'E1 RPM' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 RPM'], name="RPM Voo A", line=dict(color=corA, width=2)), row=2, col=1)
                        if 'E1 RPM' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 RPM'], name="RPM Voo B", line=dict(color=corB, width=2)), row=2, col=1)
                        if 'E1 CHT_Max' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 CHT_Max'], name="CHT Máx Voo A", line=dict(color=corA, width=2)), row=3, col=1)
                        if 'E1 CHT_Max' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 CHT_Max'], name="CHT Máx Voo B", line=dict(color=corB, width=2)), row=3, col=1)
                        if 'E1 EGT_Max' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 EGT_Max'], name="EGT Máx Voo A", line=dict(color=corA, width=2)), row=4, col=1)
                        if 'E1 EGT_Max' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 EGT_Max'], name="EGT Máx Voo B", line=dict(color=corB, width=2)), row=4, col=1)
                    else:
                        fig_trend = make_subplots(rows=4, cols=1, shared_xaxes=True, vertical_spacing=0.04, subplot_titles=("1. Perfil de Altitude MSL (ft)", "2. Torque do Motor 1 (lb.ft)", "3. Temperatura T5 / ITT Motor 1 (ºC)", "4. Rotação Ng Motor 1 (%)"))
                        if 'AltMSL' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['AltMSL'], name="Alt Voo A", line=dict(color=corA, width=2, dash='dot')), row=1, col=1)
                        if 'AltMSL' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['AltMSL'], name="Alt Voo B", line=dict(color=corB, width=2)), row=1, col=1)
                        if 'E1 Torq ft lbs' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 Torq ft lbs'], name="Tq Voo A", line=dict(color=corA, width=2)), row=2, col=1)
                        if 'E1 Torq ft lbs' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 Torq ft lbs'], name="Tq Voo B", line=dict(color=corB, width=2)), row=2, col=1)
                        if 'E1 ITT' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 ITT'], name="T5 Voo A", line=dict(color=corA, width=2)), row=3, col=1)
                        if 'E1 ITT' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 ITT'], name="T5 Voo B", line=dict(color=corB, width=2)), row=3, col=1)
                        if 'E1 NG' in dfA.columns: fig_trend.add_trace(go.Scattergl(x=dfA['Minutos'], y=dfA['E1 NG'], name="Ng Voo A", line=dict(color=corA, width=2)), row=4, col=1)
                        if 'E1 NG' in dfB.columns: fig_trend.add_trace(go.Scattergl(x=dfB['Minutos'], y=dfB['E1 NG'], name="Ng Voo B", line=dict(color=corB, width=2)), row=4, col=1)

                    fig_trend.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'], height=900, hovermode="x unified", xaxis4_title="Tempo de Voo Sincronizado (Minutos)", margin=dict(l=15, r=15, t=35, b=15))
                    st.plotly_chart(fig_trend, use_container_width=True)

                    st.divider()
                    st.markdown("**Parecer Técnico - Comportamento Dinâmico**")
                    obs_graficos_tmp = st.text_area("Escreva aqui:", key='k_comp_graficos')
                    if st.button("SALVAR COMENTÁRIO", key="b_comp_graf"):
                        st.session_state.obs_graficos = obs_graficos_tmp
                        st.session_state["_sync_trend_ia"] = True
                        st.rerun()

                with aba_rel_comp:
                    st.markdown("#### Estudo Detalhado de Performance e Degradação de Motor (Trend Monitoring)")

                    if st.button("GERAR ANÁLISE PROFUNDA DE PERFORMANCE E DEGRADAÇÃO COM IA", key="btn_ia_trend", use_container_width=True):
                        lim_ias_tr = 45 if e_pistao else 50
                        dfA_v = dfA[dfA['IAS'] > lim_ias_tr] if 'IAS' in dfA.columns and not dfA[dfA['IAS'] > lim_ias_tr].empty else dfA
                        dfB_v = dfB[dfB['IAS'] > lim_ias_tr] if 'IAS' in dfB.columns and not dfB[dfB['IAS'] > lim_ias_tr].empty else dfB
                        if e_pistao:
                            dfA_m = dfA[dfA['E1 RPM'] > 500] if ('E1 RPM' in dfA.columns and (dfA['E1 RPM'] > 500).any()) else dfA_v
                            dfB_m = dfB[dfB['E1 RPM'] > 500] if ('E1 RPM' in dfB.columns and (dfB['E1 RPM'] > 500).any()) else dfB_v
                        else:
                            dfA_m = dfA[dfA['E1 NG'] > 50] if 'E1 NG' in dfA.columns and not dfA[dfA['E1 NG'] > 50].empty else dfA_v
                            dfB_m = dfB[dfB['E1 NG'] > 50] if 'E1 NG' in dfB.columns and not dfB[dfB['E1 NG'] > 50].empty else dfB_v

                        def _m(df_x, col, fn="mean"):
                            if col not in df_x.columns:
                                return np.nan
                            s = df_x[col].dropna()
                            if s.empty:
                                return np.nan
                            if fn == "mean": return float(s.mean())
                            if fn == "max": return float(s.max())
                            if fn == "min": return float(s.min())
                            if fn == "p95": return float(s.quantile(0.95))
                            if fn == "std": return float(s.std())
                            return float(s.mean())

                        def _cmp(label, col, fn="mean", fmt="{:.1f}", unit="", df1_ref=dfA_v, df2_ref=dfB_v):
                            vA = _m(df1_ref, col, fn)
                            vB = _m(df2_ref, col, fn)
                            if np.isnan(vA) or np.isnan(vB):
                                return f"- {label}: N/D"
                            d = vB - vA
                            sinal = "+" if d > 0 else ""
                            pct = f" ({sinal}{(d / vA) * 100:.2f}%)" if vA != 0 else ""
                            return f"- {label}: Voo A = {fmt.format(vA)}{unit} | Voo B = {fmt.format(vB)}{unit} | Delta (B-A) = {sinal}{fmt.format(d)}{unit}{pct}"

                        bloco_isotorque = "- Dados de Torque insuficientes para comparação em banda de Iso-Torque."
                        classif_tendencia_iso = "AVALIAR CONFORME EQUILÍBRIO TÉRMICO E EXCEDÊNCIAS"
                        motivo_tendencia_iso = "Sem banda de Iso-Torque suficiente para diagnóstico termodinâmico normalizado."
                        if not e_pistao and 'E1 Torq ft lbs' in dfA_v.columns and 'E1 Torq ft lbs' in dfB_v.columns:
                            tq_a_s = dfA_v['E1 Torq ft lbs'].dropna()
                            tq_b_s = dfB_v['E1 Torq ft lbs'].dropna()
                            if not tq_a_s.empty and not tq_b_s.empty:
                                low_tq = float(tq_a_s.quantile(0.60))
                                high_tq = float(tq_a_s.quantile(0.92))
                                isoA = dfA_v[(dfA_v['E1 Torq ft lbs'] >= low_tq) & (dfA_v['E1 Torq ft lbs'] <= high_tq)]
                                isoB = dfB_v[(dfB_v['E1 Torq ft lbs'] >= low_tq) & (dfB_v['E1 Torq ft lbs'] <= high_tq)]

                                if len(isoA) >= 10 and len(isoB) >= 10:
                                    tqA_iso, tqB_iso = _m(isoA, 'E1 Torq ft lbs', 'mean'), _m(isoB, 'E1 Torq ft lbs', 'mean')
                                    ittA_iso, ittB_iso = _m(isoA, 'E1 ITT', 'mean'), _m(isoB, 'E1 ITT', 'mean')
                                    ngA_iso, ngB_iso = _m(isoA, 'E1 NG', 'mean'), _m(isoB, 'E1 NG', 'mean')
                                    altA_iso, altB_iso = _m(isoA, 'AltMSL', 'mean'), _m(isoB, 'AltMSL', 'mean')

                                    raz_itt_A = (ittA_iso / tqA_iso) * 1000 if (not np.isnan(ittA_iso) and not np.isnan(tqA_iso) and tqA_iso > 0) else np.nan
                                    raz_itt_B = (ittB_iso / tqB_iso) * 1000 if (not np.isnan(ittB_iso) and not np.isnan(tqB_iso) and tqB_iso > 0) else np.nan
                                    raz_ng_A = (ngA_iso / tqA_iso) * 1000 if (not np.isnan(ngA_iso) and not np.isnan(tqA_iso) and tqA_iso > 0) else np.nan
                                    raz_ng_B = (ngB_iso / tqB_iso) * 1000 if (not np.isnan(ngB_iso) and not np.isnan(tqB_iso) and tqB_iso > 0) else np.nan

                                    if not (np.isnan(altA_iso) or np.isnan(altB_iso)):
                                        d_alt_iso = altB_iso - altA_iso
                                        if d_alt_iso < -500:
                                            nota_fisica_iso = f"- FATO FÍSICO PRÉ-VALIDADO (NÃO CONTRADIZER): Na banda de Iso-Torque, o Voo B operou {abs(d_alt_iso):.0f} ft MAIS BAIXO que o Voo A -> AR MAIS DENSO (maior densidade do ar) no Voo B, o que favorece entregar o mesmo torque com MENOR T5/ITT e MENOR Ng."
                                        elif d_alt_iso > 500:
                                            nota_fisica_iso = f"- FATO FÍSICO PRÉ-VALIDADO (NÃO CONTRADIZER): Na banda de Iso-Torque, o Voo B operou {abs(d_alt_iso):.0f} ft MAIS ALTO que o Voo A -> AR MAIS RAREFEITO (menor densidade do ar) no Voo B, o que normalmente exige MAIOR T5/ITT e MAIOR Ng para o mesmo torque."
                                        else:
                                            nota_fisica_iso = f"- FATO FÍSICO PRÉ-VALIDADO (NÃO CONTRADIZER): Altitudes médias na banda de Iso-Torque equivalentes (diferença de {d_alt_iso:+.0f} ft) -> comparação termodinâmica direta com densidade de ar praticamente igual."
                                    else:
                                        nota_fisica_iso = ""

                                    linha_raz_itt = (
                                        f"- Índice Térmico Específico (ºC de ITT por 1000 lb.ft): Voo A = {raz_itt_A:.1f} | Voo B = {raz_itt_B:.1f} | Delta = {(raz_itt_B - raz_itt_A):+.1f}"
                                        if not (np.isnan(raz_itt_A) or np.isnan(raz_itt_B)) else "- Índice Térmico Específico: N/D"
                                    )
                                    linha_raz_ng = (
                                        f"- Índice de Demanda do Compressor (% de Ng por 1000 lb.ft): Voo A = {raz_ng_A:.2f} | Voo B = {raz_ng_B:.2f} | Delta = {(raz_ng_B - raz_ng_A):+.2f}"
                                        if not (np.isnan(raz_ng_A) or np.isnan(raz_ng_B)) else "- Índice de Demanda do Compressor: N/D"
                                    )

                                    d_itt_iso = (ittB_iso - ittA_iso) if not (np.isnan(ittA_iso) or np.isnan(ittB_iso)) else 0.0
                                    d_ng_iso = (ngB_iso - ngA_iso) if not (np.isnan(ngA_iso) or np.isnan(ngB_iso)) else 0.0
                                    d_raz_itt = (raz_itt_B - raz_itt_A) if not (np.isnan(raz_itt_A) or np.isnan(raz_itt_B)) else 0.0
                                    d_raz_ng = (raz_ng_B - raz_ng_A) if not (np.isnan(raz_ng_A) or np.isnan(raz_ng_B)) else 0.0

                                    # Classificação objetiva baseada em saúde intrínseca (Iso-Torque), NUNCA em demanda de missão
                                    if d_itt_iso >= 25.0 or d_raz_itt >= 20.0:
                                        classif_tendencia_iso = "DEGRADAÇÃO ACENTUADA"
                                        motivo_tendencia_iso = f"Na banda de Iso-Torque (mesma carga mecânica), T5/ITT subiu {d_itt_iso:+.1f} ºC e o Índice Térmico variou {d_raz_itt:+.1f} ºC/1000 lb.ft."
                                    elif d_itt_iso >= 10.0 or d_raz_itt >= 8.0 or d_ng_iso >= 1.5:
                                        classif_tendencia_iso = "DESVIO LEVE"
                                        motivo_tendencia_iso = f"Na banda de Iso-Torque, houve elevação moderada de T5/ITT ({d_itt_iso:+.1f} ºC) ou Ng ({d_ng_iso:+.2f}%) para a mesma carga."
                                    else:
                                        classif_tendencia_iso = "ESTÁVEL (SEM DEGRADAÇÃO TERMODINÂMICA DO MOTOR)"
                                        motivo_tendencia_iso = (
                                            f"Na banda de Iso-Torque (mesma carga mecânica), T5/ITT variou apenas {d_itt_iso:+.1f} ºC, Ng variou {d_ng_iso:+.2f}%, "
                                            f"Índice Térmico variou {d_raz_itt:+.1f} ºC/1000 lb.ft e Índice Compressor variou {d_raz_ng:+.2f} %/1000 lb.ft — comprovando ausência de degradação termodinâmica. "
                                            f"Qualquer aumento nos valores médios do voo inteiro (Seção 3) decorre exclusivamente de perfil de missão mais exigente (maior IAS / menor altitude / manobras), e NÃO de degradação do motor."
                                        )

                                    bloco_isotorque = f"""- Banda de Referência de Iso-Torque (Regime de Alta Potência): {low_tq:.0f} a {high_tq:.0f} lb.ft (Amostras: Voo A = {len(isoA)} | Voo B = {len(isoB)})
{_cmp('Torque Médio dentro da Banda', 'E1 Torq ft lbs', 'mean', '{:.0f}', ' lb.ft', isoA, isoB)}
{_cmp('T5 / ITT Média para o Mesmo Torque', 'E1 ITT', 'mean', '{:.1f}', ' ºC', isoA, isoB)}
{_cmp('Ng Média para o Mesmo Torque', 'E1 NG', 'mean', '{:.2f}', '%', isoA, isoB)}
{_cmp('Altitude Média durante a Banda de Iso-Torque', 'AltMSL', 'mean', '{:.0f}', ' ft', isoA, isoB)}
{_cmp('Velocidade Média (IAS) durante a Banda', 'IAS', 'mean', '{:.1f}', ' kt', isoA, isoB)}
{linha_raz_itt}
{linha_raz_ng}
{nota_fisica_iso}"""

                        itt_max_A, itt_max_B = _m(dfA, 'E1 ITT', 'max'), _m(dfB, 'E1 ITT', 'max')
                        ng_max_A, ng_max_B = _m(dfA, 'E1 NG', 'max'), _m(dfB, 'E1 NG', 'max')

                        lim_tq = l_tq_red if l_tq_red is not None else 1795.0
                        lim_itt = l_itt_red if l_itt_red is not None else 790.0
                        lim_ng = l_ng_red if l_ng_red is not None else 101.5
                        lim_oilt = l_oilt_red if l_oilt_red is not None else 99.0
                        tq_max_A_m, tq_max_B_m = _m(dfA, 'E1 Torq ft lbs', 'max'), _m(dfB, 'E1 Torq ft lbs', 'max')
                        oilt_max_A_m, oilt_max_B_m = _m(dfA_m, 'E1 OilT_Celsius', 'max'), _m(dfB_m, 'E1 OilT_Celsius', 'max')
                        margem_tq_A = f"{lim_tq - tq_max_A_m:.0f} lb.ft" if not np.isnan(tq_max_A_m) else "N/D"
                        margem_tq_B = f"{lim_tq - tq_max_B_m:.0f} lb.ft" if not np.isnan(tq_max_B_m) else "N/D"
                        margem_itt_A = f"{lim_itt - itt_max_A:.0f} ºC" if not np.isnan(itt_max_A) else "N/D"
                        margem_itt_B = f"{lim_itt - itt_max_B:.0f} ºC" if not np.isnan(itt_max_B) else "N/D"
                        margem_ng_A = f"{lim_ng - ng_max_A:.1f}%" if not np.isnan(ng_max_A) else "N/D"
                        margem_ng_B = f"{lim_ng - ng_max_B:.1f}%" if not np.isnan(ng_max_B) else "N/D"
                        margem_oilt_A = f"{lim_oilt - oilt_max_A_m:.1f} ºC" if not np.isnan(oilt_max_A_m) else "N/D"
                        margem_oilt_B = f"{lim_oilt - oilt_max_B_m:.1f} ºC" if not np.isnan(oilt_max_B_m) else "N/D"

                        durA = formatar_duracao(dfA_v['Datetime'].iloc[-1] - dfA_v['Datetime'].iloc[0]) if len(dfA_v) > 1 else "N/D"
                        durB = formatar_duracao(dfB_v['Datetime'].iloc[-1] - dfB_v['Datetime'].iloc[0]) if len(dfB_v) > 1 else "N/D"

                        with st.spinner("Executando análise termodinâmica e de tendência de degradação (Voo A vs Voo B)..."):
                            try:
                                aud_trend = (
                                    auditar_limites_motor(dfA, "", "Voo A") +
                                    auditar_limites_motor(dfB, "", "Voo B")
                                )
                                txt_aud_trend = "\n".join(aud_trend) if aud_trend else "- Nenhuma excedência de Arco Amarelo ou Linha Vermelha detectada em Voo A ou Voo B."

                                def _fv(v, fmt="{:.1f}", suf=""):
                                    return f"{fmt.format(v)}{suf}" if pd.notna(v) else "N/D"

                                def _dv(vA, vB, fmt="{:+.1f}", suf=""):
                                    if pd.isna(vA) or pd.isna(vB): return "N/D"
                                    d = vB - vA
                                    pct = f" ({(d / vA) * 100:+.2f}%)" if vA != 0 else ""
                                    return f"{fmt.format(d)}{suf}{pct}"

                                def _st_tr(vA, vB, red_v, yel_v=None, min_v=None):
                                    st_l = []
                                    for nm, v in [("Voo A", vA), ("Voo B", vB)]:
                                        if pd.isna(v): continue
                                        if red_v is not None and v > red_v: st_l.append(f"{nm}: Excedido")
                                        elif min_v is not None and v < min_v: st_l.append(f"{nm}: Abaixo Mín.")
                                        elif yel_v is not None and v > yel_v: st_l.append(f"{nm}: Arco Amarelo")
                                    return " / ".join(st_l) if st_l else "Dentro do limite"

                                tab_tr1 = f"""| Parâmetro | Voo A | Voo B | Delta (B - A) |
| :--- | :--- | :--- | :--- |
| Altitude MSL Média (ft) | {_fv(_m(dfA_v, 'AltMSL', 'mean'), '{:.0f}')} | {_fv(_m(dfB_v, 'AltMSL', 'mean'), '{:.0f}')} | {_dv(_m(dfA_v, 'AltMSL', 'mean'), _m(dfB_v, 'AltMSL', 'mean'), '{:+.0f}', ' ft')} |
| Altitude MSL Máxima (ft) | {_fv(_m(dfA_v, 'AltMSL', 'max'), '{:.0f}')} | {_fv(_m(dfB_v, 'AltMSL', 'max'), '{:.0f}')} | {_dv(_m(dfA_v, 'AltMSL', 'max'), _m(dfB_v, 'AltMSL', 'max'), '{:+.0f}', ' ft')} |
| Velocidade IAS Média (kt) | {_fv(_m(dfA_v, 'IAS', 'mean'), '{:.1f}')} | {_fv(_m(dfB_v, 'IAS', 'mean'), '{:.1f}')} | {_dv(_m(dfA_v, 'IAS', 'mean'), _m(dfB_v, 'IAS', 'mean'), '{:+.1f}', ' kt')} |
| Velocidade IAS Máxima (kt) | {_fv(_m(dfA_v, 'IAS', 'max'), '{:.1f}')} | {_fv(_m(dfB_v, 'IAS', 'max'), '{:.1f}')} | {_dv(_m(dfA_v, 'IAS', 'max'), _m(dfB_v, 'IAS', 'max'), '{:+.1f}', ' kt')} |
| Força G Mínima / Máxima (G) | {_fv(_m(dfA_v, 'NormAc', 'min'), '{:.2f}')} / {_fv(_m(dfA_v, 'NormAc', 'max'), '{:.2f}')} | {_fv(_m(dfB_v, 'NormAc', 'min'), '{:.2f}')} / {_fv(_m(dfB_v, 'NormAc', 'max'), '{:.2f}')} | {_dv(_m(dfA_v, 'NormAc', 'max'), _m(dfB_v, 'NormAc', 'max'), '{:+.2f}', ' G (Máx)')} |"""

                                if e_pistao:
                                    spA_mx, spB_mx = _m(dfA_v, 'E1 EGT_Spread', 'max'), _m(dfB_v, 'E1 EGT_Spread', 'max')
                                    chtA_m, chtB_m = _m(dfA_v, 'E1 CHT_Max', 'mean'), _m(dfB_v, 'E1 CHT_Max', 'mean')
                                    if (pd.notna(spB_mx) and spB_mx > 300) or (pd.notna(chtA_m) and pd.notna(chtB_m) and (chtB_m - chtA_m) >= 35):
                                        classif_p_tr = "DESVIO CRÍTICO / ANOMALIA TÉRMICA"
                                    elif pd.notna(chtA_m) and pd.notna(chtB_m) and (chtB_m - chtA_m) >= 15:
                                        classif_p_tr = "DESVIO LEVE"
                                    else:
                                        classif_p_tr = "ESTÁVEL (SEM DEGRADAÇÃO TÉRMICA DOS 6 CILINDROS)"

                                    tab_tr2_p = f"""| Parâmetro | Voo | Média | P95 | Máximo | Oscilação (Std) |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Rotação do Motor - RPM | Voo A | {_fv(_m(dfA_v, 'E1 RPM', 'mean'), '{:.0f}')} | {_fv(_m(dfA_v, 'E1 RPM', 'p95'), '{:.0f}')} | {_fv(_m(dfA, 'E1 RPM', 'max'), '{:.0f}')} | {_fv(_m(dfA_v, 'E1 RPM', 'std'), '{:.0f}')} |
| Rotação do Motor - RPM | Voo B | {_fv(_m(dfB_v, 'E1 RPM', 'mean'), '{:.0f}')} | {_fv(_m(dfB_v, 'E1 RPM', 'p95'), '{:.0f}')} | {_fv(_m(dfB, 'E1 RPM', 'max'), '{:.0f}')} | {_fv(_m(dfB_v, 'E1 RPM', 'std'), '{:.0f}')} |
| Admissão - MAP (inHg) | Voo A | {_fv(_m(dfA_v, 'E1 MAP', 'mean'), '{:.1f}')} | {_fv(_m(dfA_v, 'E1 MAP', 'p95'), '{:.1f}')} | {_fv(_m(dfA, 'E1 MAP', 'max'), '{:.1f}')} | {_fv(_m(dfA_v, 'E1 MAP', 'std'), '{:.1f}')} |
| Admissão - MAP (inHg) | Voo B | {_fv(_m(dfB_v, 'E1 MAP', 'mean'), '{:.1f}')} | {_fv(_m(dfB_v, 'E1 MAP', 'p95'), '{:.1f}')} | {_fv(_m(dfB, 'E1 MAP', 'max'), '{:.1f}')} | {_fv(_m(dfB_v, 'E1 MAP', 'std'), '{:.1f}')} |
| CHT Máximo 6 Cilindros (ºF) | Voo A | {_fv(chtA_m, '{:.0f}')} | {_fv(_m(dfA_v, 'E1 CHT_Max', 'p95'), '{:.0f}')} | {_fv(_m(dfA_m, 'E1 CHT_Max', 'max'), '{:.0f}')} | {_fv(_m(dfA_v, 'E1 CHT_Max', 'std'), '{:.1f}')} |
| CHT Máximo 6 Cilindros (ºF) | Voo B | {_fv(chtB_m, '{:.0f}')} | {_fv(_m(dfB_v, 'E1 CHT_Max', 'p95'), '{:.0f}')} | {_fv(_m(dfB_m, 'E1 CHT_Max', 'max'), '{:.0f}')} | {_fv(_m(dfB_v, 'E1 CHT_Max', 'std'), '{:.1f}')} |
| EGT Máximo / Spread Máx (ºF) | Voo A | {_fv(_m(dfA_v, 'E1 EGT_Max', 'mean'), '{:.0f}')} | - | {_fv(_m(dfA_m, 'E1 EGT_Max', 'max'), '{:.0f}')} / {_fv(spA_mx, '{:.0f}')} | - |
| EGT Máximo / Spread Máx (ºF) | Voo B | {_fv(_m(dfB_v, 'E1 EGT_Max', 'mean'), '{:.0f}')} | - | {_fv(_m(dfB_m, 'E1 EGT_Max', 'max'), '{:.0f}')} / {_fv(spB_mx, '{:.0f}')} | - |"""

                                    linhas_c_p = [
                                        "| Cilindro (Banco) | EGT Méd A / B (ºF) | Delta EGT | CHT Méd A / B (ºF) | Delta CHT |",
                                        "| :--- | :--- | :--- | :--- | :--- |"
                                    ]
                                    for c_tr in range(1, 7):
                                        ea, eb = _m(dfA_v, f"E1 EGT{c_tr}", "mean"), _m(dfB_v, f"E1 EGT{c_tr}", "mean")
                                        ca, cb = _m(dfA_v, f"E1 CHT{c_tr}", "mean"), _m(dfB_v, f"E1 CHT{c_tr}", "mean")
                                        b_lbl = "Esq." if c_tr % 2 == 0 else "Dir."
                                        linhas_c_p.append(f"| Cilindro {c_tr} ({b_lbl}) | {_fv(ea, '{:.0f}')} / {_fv(eb, '{:.0f}')} | {_dv(ea, eb, '{:+.0f}')} | {_fv(ca, '{:.0f}')} / {_fv(cb, '{:.0f}')} | {_dv(ca, cb, '{:+.0f}')} |")
                                    tab_tr2_cils = "\n".join(linhas_c_p)

                                    tab_tr3_p = f"""| Parâmetro | Voo | Mínimo | Média | Máximo |
| :--- | :--- | :--- | :--- | :--- |
| Temperatura do Óleo - OilT (ºF) | Voo A | - | {_fv(_m(dfA_m, 'E1 OilT', 'mean'), '{:.1f}')} | {_fv(_m(dfA_m, 'E1 OilT', 'max'), '{:.0f}')} |
| Temperatura do Óleo - OilT (ºF) | Voo B | - | {_fv(_m(dfB_m, 'E1 OilT', 'mean'), '{:.1f}')} | {_fv(_m(dfB_m, 'E1 OilT', 'max'), '{:.0f}')} |
| Pressão do Óleo - OilP (PSI) | Voo A | {_fv(_m(dfA_m, 'E1 OilP', 'min'), '{:.0f}')} | {_fv(_m(dfA_m, 'E1 OilP', 'mean'), '{:.1f}')} | {_fv(_m(dfA_m, 'E1 OilP', 'max'), '{:.0f}')} |
| Pressão do Óleo - OilP (PSI) | Voo B | {_fv(_m(dfB_m, 'E1 OilP', 'min'), '{:.0f}')} | {_fv(_m(dfB_m, 'E1 OilP', 'mean'), '{:.1f}')} | {_fv(_m(dfB_m, 'E1 OilP', 'max'), '{:.0f}')} |"""

                                    prompt_trend = f"""
As tabelas técnicas do Trend Monitoring da aeronave a pistão {projeto_atual} (Voo A: {arq_A} vs. Voo B: {arq_B}) já estão montadas abaixo e serão inseridas automaticamente pelo sistema.
Escreva EXCLUSIVAMENTE a interpretação técnica de engenharia dentro das 5 tags abaixo. NÃO gere tabelas Markdown (`|...|`) e NÃO crie títulos `#`.

CLASSIFICAÇÃO PRÉ-AUDITADA (OBRIGATÓRIA): {classif_p_tr}
EXCEDÊNCIAS PRÉ-AUDITADAS:
{txt_aud_trend}

[TABELA 1 — PERFIL]
{tab_tr1}
[TABELA 2 — MOTOR E 6 CILINDROS]
{tab_tr2_p}
{tab_tr2_cils}
[TABELA 3 — LUBRIFICAÇÃO]
{tab_tr3_p}

- NUNCA mencione nomes de tags (`[[SEC1]]`, etc.) dentro do texto.
- Retorne EXCLUSIVAMENTE estas 5 tags preenchidas, respeitando o assunto exato de cada seção (1 parágrafo em `[[SINTESE]]` e 2 a 3 tópicos `* **Rótulo Real:** ...` em cada seção):

[[SINTESE]]
(Veredito executivo global alinhado à classificação pré-auditada e às excedências.)

[[SEC1]]
(Comente EXCLUSIVAMENTE a Tabela 1: equivalência de missão — Altitude, IAS e Força G entre Voo A e Voo B.)

[[SEC2]]
(Comente EXCLUSIVAMENTE as Tabelas da Seção 2: RPM, MAP, CHT, EGT, Spread e evolução individual dos 6 cilindros por banco.)

[[SEC3]]
(Comente EXCLUSIVAMENTE a Tabela 3: evolução de OilT e OilP em regime.)

[[SEC4]]
(Comente EXCLUSIVAMENTE a conformidade de limites e a conclusão final de tendência.)
"""
                                    resp_tr_raw = gerar_texto_ia(prompt_trend)
                                    sec_tr = extrair_secoes_ia(resp_tr_raw, ["SINTESE", "SEC1", "SEC2", "SEC3", "SEC4"])
                                    texto_ia_trend = f"""# ESTUDO DETALHADO DE PERFORMANCE E DEGRADAÇÃO — T-25M (TREND MONITORING)
## SÍNTESE EXECUTIVA DA TENDÊNCIA
**Classificação Pré-Auditada:** {classif_p_tr}.

{sec_tr['SINTESE']}

## 1. EQUIVALÊNCIA DE MISSÃO E PERFIL DE VOO
{tab_tr1}

{sec_tr['SEC1']}

## 2. PERFORMANCE COMPARADA DO MOTOR E EQUILÍBRIO DOS 6 CILINDROS
{tab_tr2_p}

{tab_tr2_cils}

{sec_tr['SEC2']}

## 3. LUBRIFICAÇÃO E SISTEMA ELÉTRICO (EM REGIME)
{tab_tr3_p}

{sec_tr['SEC3']}

## 4. CONFORMIDADE DE LIMITES E CLASSIFICAÇÃO FINAL DA TENDÊNCIA
{sec_tr['SEC4']}"""
                                else:
                                    # Tabela 2: Iso-Torque determinística
                                    if 'E1 Torq ft lbs' in dfA_v.columns and 'E1 Torq ft lbs' in dfB_v.columns and "Banda de Referência" in bloco_isotorque:
                                        tab_tr2 = f"""| Indicador (Iso-Torque: {low_tq:.0f}–{high_tq:.0f} lb.ft) | Voo A | Voo B | Delta (B - A) |
| :--- | :--- | :--- | :--- |
| Torque Médio na Banda (lb.ft) | {_fv(tqA_iso, '{:.0f}')} | {_fv(tqB_iso, '{:.0f}')} | {_dv(tqA_iso, tqB_iso, '{:+.0f}', ' lb.ft')} |
| T5 / ITT Média para o Mesmo Torque (ºC) | {_fv(ittA_iso, '{:.1f}')} | {_fv(ittB_iso, '{:.1f}')} | {_dv(ittA_iso, ittB_iso, '{:+.1f}', ' ºC')} |
| Ng Média para o Mesmo Torque (%) | {_fv(ngA_iso, '{:.2f}')} | {_fv(ngB_iso, '{:.2f}')} | {_dv(ngA_iso, ngB_iso, '{:+.2f}', '%')} |
| Altitude Média na Banda (ft) | {_fv(altA_iso, '{:.0f}')} | {_fv(altB_iso, '{:.0f}')} | {_dv(altA_iso, altB_iso, '{:+.0f}', ' ft')} |
| Velocidade IAS Média na Banda (kt) | {_fv(_m(isoA, 'IAS', 'mean'), '{:.1f}')} | {_fv(_m(isoB, 'IAS', 'mean'), '{:.1f}')} | {_dv(_m(isoA, 'IAS', 'mean'), _m(isoB, 'IAS', 'mean'), '{:+.1f}', ' kt')} |
| Índice Térmico (ºC por 1000 lb.ft) | {_fv(raz_itt_A, '{:.1f}')} | {_fv(raz_itt_B, '{:.1f}')} | {_dv(raz_itt_A, raz_itt_B, '{:+.1f}')} |
| Índice de Compressor (% Ng por 1000 lb.ft) | {_fv(raz_ng_A, '{:.2f}')} | {_fv(raz_ng_B, '{:.2f}')} | {_dv(raz_ng_A, raz_ng_B, '{:+.2f}')} |"""
                                    else:
                                        tab_tr2 = "| Indicador (Iso-Torque) | Status |\n| :--- | :--- |\n| Banda de Iso-Torque | Dados insuficientes para comparação normalizada na mesma faixa de carga. |"

                                    # Tabela 3: SEMPRE 6 colunas exatas
                                    tab_tr3 = f"""| Parâmetro | Voo | Média | P95 | Máximo | Oscilação (Std) |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Torque (lb.ft) | Voo A | {_fv(_m(dfA_v, 'E1 Torq ft lbs', 'mean'), '{:.0f}')} | {_fv(_m(dfA_v, 'E1 Torq ft lbs', 'p95'), '{:.0f}')} | {_fv(_m(dfA, 'E1 Torq ft lbs', 'max'), '{:.0f}')} | {_fv(_m(dfA_v, 'E1 Torq ft lbs', 'std'), '{:.0f}')} |
| Torque (lb.ft) | Voo B | {_fv(_m(dfB_v, 'E1 Torq ft lbs', 'mean'), '{:.0f}')} | {_fv(_m(dfB_v, 'E1 Torq ft lbs', 'p95'), '{:.0f}')} | {_fv(_m(dfB, 'E1 Torq ft lbs', 'max'), '{:.0f}')} | {_fv(_m(dfB_v, 'E1 Torq ft lbs', 'std'), '{:.0f}')} |
| Temperatura T5 / ITT (ºC) | Voo A | {_fv(_m(dfA_v, 'E1 ITT', 'mean'), '{:.1f}')} | {_fv(_m(dfA_v, 'E1 ITT', 'p95'), '{:.1f}')} | {_fv(itt_max_A, '{:.0f}')} | {_fv(_m(dfA_v, 'E1 ITT', 'std'), '{:.1f}')} |
| Temperatura T5 / ITT (ºC) | Voo B | {_fv(_m(dfB_v, 'E1 ITT', 'mean'), '{:.1f}')} | {_fv(_m(dfB_v, 'E1 ITT', 'p95'), '{:.1f}')} | {_fv(itt_max_B, '{:.0f}')} | {_fv(_m(dfB_v, 'E1 ITT', 'std'), '{:.1f}')} |
| Gerador de Gás Ng (%) | Voo A | {_fv(_m(dfA_v, 'E1 NG', 'mean'), '{:.2f}')} | {_fv(_m(dfA_v, 'E1 NG', 'p95'), '{:.2f}')} | {_fv(ng_max_A, '{:.1f}')} | {_fv(_m(dfA_v, 'E1 NG', 'std'), '{:.2f}')} |
| Gerador de Gás Ng (%) | Voo B | {_fv(_m(dfB_v, 'E1 NG', 'mean'), '{:.2f}')} | {_fv(_m(dfB_v, 'E1 NG', 'p95'), '{:.2f}')} | {_fv(ng_max_B, '{:.1f}')} | {_fv(_m(dfB_v, 'E1 NG', 'std'), '{:.2f}')} |
| Rotação da Hélice Nh (%) | Voo A | {_fv(_m(dfA_v, 'E1 NP %', 'mean'), '{:.2f}')} | - | {_fv(_m(dfA, 'E1 NP %', 'max'), '{:.1f}')} | {_fv(_m(dfA_v, 'E1 NP %', 'std'), '{:.2f}')} |
| Rotação da Hélice Nh (%) | Voo B | {_fv(_m(dfB_v, 'E1 NP %', 'mean'), '{:.2f}')} | - | {_fv(_m(dfB, 'E1 NP %', 'max'), '{:.1f}')} | {_fv(_m(dfB_v, 'E1 NP %', 'std'), '{:.2f}')} |"""

                                    tab_tr4 = f"""| Parâmetro | Voo | Mínimo | Média | Máximo |
| :--- | :--- | :--- | :--- | :--- |
| Temperatura do Óleo - OilT (ºC) | Voo A | - | {_fv(_m(dfA_m, 'E1 OilT_Celsius', 'mean'), '{:.1f}')} | {_fv(_m(dfA_m, 'E1 OilT_Celsius', 'max'), '{:.1f}')} |
| Temperatura do Óleo - OilT (ºC) | Voo B | - | {_fv(_m(dfB_m, 'E1 OilT_Celsius', 'mean'), '{:.1f}')} | {_fv(_m(dfB_m, 'E1 OilT_Celsius', 'max'), '{:.1f}')} |
| Pressão do Óleo - OilP (PSI) | Voo A | {_fv(_m(dfA_m, 'E1 OilP', 'min'), '{:.0f}')} | {_fv(_m(dfA_m, 'E1 OilP', 'mean'), '{:.1f}')} | {_fv(_m(dfA_m, 'E1 OilP', 'max'), '{:.0f}')} |
| Pressão do Óleo - OilP (PSI) | Voo B | {_fv(_m(dfB_m, 'E1 OilP', 'min'), '{:.0f}')} | {_fv(_m(dfB_m, 'E1 OilP', 'mean'), '{:.1f}')} | {_fv(_m(dfB_m, 'E1 OilP', 'max'), '{:.0f}')} |"""

                                    tq_mx_a, tq_mx_b = _m(dfA, 'E1 Torq ft lbs', 'max'), _m(dfB, 'E1 Torq ft lbs', 'max')
                                    nh_mx_a, nh_mx_b = _m(dfA, 'E1 NP %', 'max'), _m(dfB, 'E1 NP %', 'max')
                                    ot_mx_a, ot_mx_b = _m(dfA_m, 'E1 OilT_Celsius', 'max'), _m(dfB_m, 'E1 OilT_Celsius', 'max')
                                    op_mn_a, op_mn_b = _m(dfA_m, 'E1 OilP', 'min'), _m(dfB_m, 'E1 OilP', 'min')
                                    op_mx_a, op_mx_b = _m(dfA_m, 'E1 OilP', 'max'), _m(dfB_m, 'E1 OilP', 'max')

                                    tab_tr5 = f"""| Limite Operacional | Referência ({projeto_atual}) | Voo A | Voo B | Status |
| :--- | :--- | :--- | :--- | :--- |
| Torque Red Line | {l_tq_red} lb.ft | {_fv(tq_mx_a, '{:.0f}')} lb.ft | {_fv(tq_mx_b, '{:.0f}')} lb.ft | {_st_tr(tq_mx_a, tq_mx_b, l_tq_red, l_tq_yel)} |
| T5 / ITT Amarelo / Red | {l_itt_yel} / {l_itt_red} ºC | {_fv(itt_max_A, '{:.0f}')} ºC | {_fv(itt_max_B, '{:.0f}')} ºC | {_st_tr(itt_max_A, itt_max_B, l_itt_red, l_itt_yel)} |
| Ng Amarelo / Red | {l_ng_yel} / {l_ng_red}% | {_fv(ng_max_A, '{:.1f}')}% | {_fv(ng_max_B, '{:.1f}')}% | {_st_tr(ng_max_A, ng_max_B, l_ng_red, l_ng_yel)} |
| Nh Red Line | {l_nh_red}% | {_fv(nh_mx_a, '{:.1f}')}% | {_fv(nh_mx_b, '{:.1f}')}% | {_st_tr(nh_mx_a, nh_mx_b, l_nh_red, l_nh_yel)} |
| OilT Red Line (Regime) | {l_oilt_red} ºC | {_fv(ot_mx_a, '{:.1f}')} ºC | {_fv(ot_mx_b, '{:.1f}')} ºC | {_st_tr(ot_mx_a, ot_mx_b, l_oilt_red)} |
| OilP (Faixa Regime) | {l_oilp_min} a {l_oilp_red} PSI | {_fv(op_mn_a, '{:.0f}')}–{_fv(op_mx_a, '{:.0f}')} PSI | {_fv(op_mn_b, '{:.0f}')}–{_fv(op_mx_b, '{:.0f}')} PSI | {_st_tr(op_mx_a, op_mx_b, l_oilp_red, None, l_oilp_min)} |"""

                                    veredito_lim_tr = "Nenhuma violação de limite operacional." if not aud_trend else f"{len(aud_trend)} excedência(s) operacional(is) pré-auditada(s) listada(s) abaixo."

                                    prompt_trend = f"""
As 5 tabelas técnicas do Trend Monitoring ({projeto_atual}: Voo A = {arq_A} vs. Voo B = {arq_B}) já foram montadas em Python com 100% de precisão e serão inseridas automaticamente pelo sistema.
Sua função é escrever EXCLUSIVAMENTE a interpretação técnica de engenharia dentro das 6 tags exatas abaixo. NÃO gere tabelas Markdown (`|...|`) e NÃO crie títulos `#`.

=== VEREDITO PRÉ-AUDITADO (INVIOLÁVEL — JAMAIS CONTRADIZER) ===
- SAÚDE TERMODINÂMICA DO MOTOR (ISO-TORQUE): {classif_tendencia_iso}
- JUSTIFICATIVA FÍSICA: {motivo_tendencia_iso}
- EXCEDÊNCIAS OPERACIONAIS:
{txt_aud_trend}

[TABELA 1 — PERFIL]
{tab_tr1}
[TABELA 2 — ISO-TORQUE]
{tab_tr2}
[TABELA 3 — MOTOR COMPLETO]
{tab_tr3}
Margens pré-calculadas (COPIE EXATAMENTE sem recalcular):
- Torque até {lim_tq:.0f} lb.ft -> Voo A: {margem_tq_A} | Voo B: {margem_tq_B}
- T5/ITT até {lim_itt:.0f} ºC -> Voo A: {margem_itt_A} | Voo B: {margem_itt_B}
- Ng até {lim_ng:.1f}% -> Voo A: {margem_ng_A} | Voo B: {margem_ng_B}
- OilT até {lim_oilt:.0f} ºC -> Voo A: {margem_oilt_A} | Voo B: {margem_oilt_B}
[TABELA 4 — LUBRIFICAÇÃO]
{tab_tr4}
[TABELA 5 — LIMITES]
{tab_tr5}

=== REGRAS RÍGIDAS ===
- Se o veredito acima for ESTÁVEL (SEM DEGRADAÇÃO TERMODINÂMICA DO MOTOR), é ESTRITAMENTE PROIBIDO escrever "degradação acentuada", "desgaste progressivo" ou "deterioração termodinâmica". Separe sempre: (1) saúde intrínseca do motor (Iso-Torque estável) e (2) perfil de missão diferente + eventuais excedências operacionais (como Nh > 100%).
- ATENÇÃO ÀS DUAS ALTITUDES: NUNCA misture a altitude média do voo inteiro (Tabela 1) com a altitude média na banda de Iso-Torque (Tabela 2) na mesma frase — cite claramente a qual delas se refere.
- SINAIS DE EXCEDÊNCIA: Valores acima da Red Line são SEMPRE positivos (ex.: `103.4%` é `+3.4% acima da Red Line`, NUNCA `-3.4% acima`).
- FÍSICA INVIOLÁVEL: Ar mais denso (altitude menor) REDUZ o Ng e T5 para um mesmo torque; variação de Ng/T5 no voo completo acompanhando variação de Torque e IAS decorre da DEMANDA DE POTÊNCIA DA MISSÃO.
- NUNCA mencione nomes de tags (`[[SEC1]]`, `[[SEC3]]`, etc.) no texto, NÃO escreva "Título Técnico" e NÃO prescreva manutenção ou vigilância.
- Retorne EXCLUSIVAMENTE estas 6 tags preenchidas, respeitando RIGOROSAMENTE o assunto de cada tag (1 parágrafo objetivo em `[[SINTESE]]` e 2 a 3 tópicos `* **Rótulo Real:** ...` em cada seção):

[[SINTESE]]
(Parágrafo executivo global: saúde termodinâmica na banda de Iso-Torque, diferença de perfil de missão entre Voo A e Voo B e excedências operacionais de limites.)

[[SEC1]]
(Comente EXCLUSIVAMENTE a Tabela 1 — Equivalência de Missão: diferenças de Altitude MSL do voo inteiro, IAS média/máxima e carga G entre Voo A e Voo B.)

[[SEC2]]
(Comente EXCLUSIVAMENTE a Tabela 2 — Banda de Iso-Torque: variação de T5/ITT, Ng, Altitude na banda, Índice Térmico e Índice de Compressor para a mesma carga mecânica.)

[[SEC3]]
(Comente EXCLUSIVAMENTE a Tabela 3 — Performance Comparada do Motor Completo: Torque, T5/ITT, Ng, oscilações Std e picos de Nh com sinal correto `+` acima de 100%.)

[[SEC4]]
(Comente EXCLUSIVAMENTE a Tabela 4 — Sistema de Lubrificação: OilT e OilP em regime e margem até 99 ºC.)

[[SEC5]]
(Comente EXCLUSIVAMENTE a Tabela 5 — Conformidade de Limites e Conclusão Final: margens residuais de Torque/T5/Ng, violação de Nh e veredito consolidado sem citar nomes de tags.)
"""
                                    resp_tr_raw = gerar_texto_ia(prompt_trend)
                                    sec_tr = extrair_secoes_ia(resp_tr_raw, ["SINTESE", "SEC1", "SEC2", "SEC3", "SEC4", "SEC5"], fallbacks={
                                        "SINTESE": motivo_tendencia_iso,
                                        "SEC5": f"* **Veredito Técnico:** {motivo_tendencia_iso}"
                                    })
                                    texto_ia_trend = f"""# ESTUDO DETALHADO DE PERFORMANCE E DEGRADAÇÃO DE MOTOR (TREND MONITORING)
## SÍNTESE EXECUTIVA DA TENDÊNCIA
**Classificação de Saúde do Motor (Iso-Torque):** {classif_tendencia_iso}. **Auditoria de Limites:** {veredito_lim_tr}

{sec_tr['SINTESE']}

## 1. EQUIVALÊNCIA DE MISSÃO E PERFIL DE VOO
{tab_tr1}

{sec_tr['SEC1']}

## 2. EFICIÊNCIA EM BANDA DE ISO-TORQUE (MESMA CARGA MECÂNICA)
{tab_tr2}

{sec_tr['SEC2']}

## 3. PERFORMANCE COMPARADA DO MOTOR (TORQUE, T5/ITT, NG E NH)
{tab_tr3}

{sec_tr['SEC3']}

## 4. SISTEMA DE LUBRIFICAÇÃO (OILT E OILP EM REGIME)
{tab_tr4}

{sec_tr['SEC4']}

## 5. CONFORMIDADE DE LIMITES E CLASSIFICAÇÃO FINAL DA TENDÊNCIA
{tab_tr5}

{sec_tr['SEC5']}"""
                                st.session_state.obs_graficos = texto_ia_trend
                                st.session_state["_sync_trend_ia"] = True
                                mod_usado = st.session_state.get("ultimo_modelo_ia", "IA")
                                st.session_state.status_ia_trend = ("ok", f"Estudo de degradação gerado com sucesso (modelo: {mod_usado}).")
                                st.rerun()
                            except Exception as e:
                                st.session_state.obs_graficos = (
                                    f"# ESTUDO DETALHADO DE PERFORMANCE E DEGRADAÇÃO (RESUMO LOCAL)\n"
                                    f"## 1. COMPARATIVO GERAL\n"
                                    f"* **Voo A (Baseline):** {arq_A} ({durA})\n"
                                    f"* **Voo B (Avaliado):** {arq_B} ({durB})\n"
                                    f"## 2. INDICADORES EM BANDA DE ISO-TORQUE\n"
                                    f"{bloco_isotorque}"
                                )
                                st.session_state["_sync_trend_ia"] = True
                                st.session_state.status_ia_trend = ("warn", f"API de IA indisponível ({e}). Foi gerado o resumo automático local.")
                                st.rerun()

                    if st.session_state.status_ia_trend:
                        _tp, _tx = st.session_state.status_ia_trend
                        if _tp == "ok":
                            st.success(_tx)
                        else:
                            st.warning(_tx)

                    obs_trend_edit = st.text_area(
                        "Estudo de Performance e Degradação (Editável para o Relatório Word):",
                        key="k_trend_rel_ia",
                        height=300
                    )
                    st.session_state.obs_graficos = obs_trend_edit
                    if st.button("CONFIRMAR ESTUDO PARA EXPORTAÇÃO", key="b_trend_conf"):
                        st.session_state.obs_graficos = obs_trend_edit
                        st.session_state["_sync_trend_ia"] = True
                        st.success("Estudo salvo para exportação.")

                    obs_comp_atual = {
                        "Resumo de Degradação e Picos (Deltas)": st.session_state.obs_resumo,
                        "Estudo Detalhado de Performance e Degradação": st.session_state.obs_graficos
                    }

                    graficos_trend = {
                        "Comparativo de Performance (Voo A vs Voo B)": fig_trend
                    }

                    st.divider()
                    docx_bytes_comp = gerar_docx_comparativo_editado(arq_A, arq_B, df_metricas, obs_comp_atual, graficos_trend)
                    st.download_button(
                        label="EXPORTAR LAUDO DE TREND MONITORING (.DOCX)",
                        data=docx_bytes_comp,
                        file_name="Comparativo_Degradacao.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )


        # --- FLUXO VOO SOLO (TURBINA T-27M E PISTÃO T-25M) ---
        else:
            df = processar_dados(arquivos_up[0].getvalue(), e_pistao=e_pistao)

            # Aviso preventivo se o CSV carregado não corresponder à arquitetura do perfil selecionado
            tem_egt_valido = ('E1 EGT1' in df.columns and df['E1 EGT1'].dropna().gt(50).any())
            tem_ng_valido = ('E1 NG' in df.columns and df['E1 NG'].dropna().gt(5).any())
            if (not e_pistao) and tem_egt_valido and (not tem_ng_valido):
                st.warning("Detectada telemetria de motor a pistão (6 EGTs/CHTs — padrão T-25M TXi), mas o perfil ativo na barra lateral é de Turbina. Selecione **T-25M (Oficial)** em *Perfil de Envelope* para a análise completa.")
            elif e_pistao and tem_ng_valido and (not tem_egt_valido):
                st.warning("Detectada telemetria de motor a turbina (Ng/ITT/Torque — padrão T-27M), mas o perfil ativo na barra lateral é de Pistão. Selecione **T-27M (Oficial)** em *Perfil de Envelope*.")

            max_g = df['NormAc'].max() if 'NormAc' in df.columns else 0
            min_g = df['NormAc'].min() if 'NormAc' in df.columns else 0
            alertas = []

            def add_alerta_contexto(coluna, valor, mensagem, df_ref=None):
                try:
                    base = df if df_ref is None else df_ref
                    row = base[base[coluna] == valor].iloc[0]
                    tempo = row['Datetime'].strftime('%H:%M:%S') if pd.notna(row['Datetime']) else 'N/A'
                    alt_val = row.get('AltMSL', np.nan)
                    vel_val = row.get('IAS', np.nan)
                    alt = f"{alt_val:.0f} ft" if pd.notna(alt_val) else 'N/A'
                    vel = f"{vel_val:.0f} kt" if pd.notna(vel_val) else 'N/A'
                    alertas.append(f"{mensagem} -> Ocorrência às {tempo} | Alt: {alt} | Vel: {vel}")
                except:
                    alertas.append(mensagem)

            if l_g_max is not None and max_g > l_g_max:
                add_alerta_contexto('NormAc', max_g, f"[CRÍTICO] LINHA VERMELHA: Força G Positiva ({max_g:.2f}G | Limite: +{l_g_max:.1f}G)")
            if l_g_min is not None and min_g < l_g_min:
                add_alerta_contexto('NormAc', min_g, f"[CRÍTICO] LINHA VERMELHA: Força G Negativa ({min_g:.2f}G | Limite: {l_g_min:.1f}G)")

            if e_pistao:
                df_mot_on_p = df[df['E1 RPM'] > 500] if ('E1 RPM' in df.columns and (df['E1 RPM'] > 500).any()) else df
                df_voo_p = df[df['IAS'] > 45] if ('IAS' in df.columns and (df['IAS'] > 45).any()) else df_mot_on_p
                # Para pressão mínima de óleo em pistão, desconsidera os 15s iniciais de partida/escorva no solo (RPM subindo)
                if not df_mot_on_p.empty and 'Datetime' in df_mot_on_p.columns:
                    t_part_p = df_mot_on_p['Datetime'].iloc[0]
                    df_mot_estab_p = df_mot_on_p[df_mot_on_p['Datetime'] >= (t_part_p + pd.Timedelta(seconds=15))]
                    if df_mot_estab_p.empty:
                        df_mot_estab_p = df_mot_on_p
                else:
                    df_mot_estab_p = df_mot_on_p

                max_rpm = df['E1 RPM'].max() if ('E1 RPM' in df.columns and not df['E1 RPM'].dropna().empty) else 0
                max_map = df['E1 MAP'].max() if ('E1 MAP' in df.columns and not df['E1 MAP'].dropna().empty) else 0
                max_cht = df['E1 CHT_Max'].max() if ('E1 CHT_Max' in df.columns and not df['E1 CHT_Max'].dropna().empty) else 0
                max_oilt_f = df_mot_on_p['E1 OilT'].max() if ('E1 OilT' in df_mot_on_p.columns and not df_mot_on_p['E1 OilT'].dropna().empty) else 0
                max_oilp_p = df_mot_on_p['E1 OilP'].max() if ('E1 OilP' in df_mot_on_p.columns and not df_mot_on_p['E1 OilP'].dropna().empty) else 0
                min_oilp_p = df_mot_estab_p['E1 OilP'].min() if ('E1 OilP' in df_mot_estab_p.columns and not df_mot_estab_p['E1 OilP'].dropna().empty) else 0
                min_bus_v = df_mot_estab_p['bus1volts'].min() if ('bus1volts' in df_mot_estab_p.columns and not df_mot_estab_p['bus1volts'].dropna().empty) else None

                if l_rpm_red is not None and max_rpm > l_rpm_red:
                    add_alerta_contexto('E1 RPM', max_rpm, f"[CRÍTICO] LINHA VERMELHA RPM (>{l_rpm_red:.0f} RPM): {max_rpm:.0f} RPM")
                if l_map_red is not None and max_map > l_map_red:
                    add_alerta_contexto('E1 MAP', max_map, f"[CRÍTICO] LINHA VERMELHA MAP (>{l_map_red:.1f} inHg): {max_map:.1f} inHg")
                if l_cht_red is not None and max_cht > l_cht_red:
                    add_alerta_contexto('E1 CHT_Max', max_cht, f"[CRÍTICO] LINHA VERMELHA CHT (>{l_cht_red:.0f} ºF): {max_cht:.0f} ºF")
                elif l_cht_yel is not None and max_cht > l_cht_yel:
                    add_alerta_contexto('E1 CHT_Max', max_cht, f"[ALERTA] ARCO AMARELO CHT (>{l_cht_yel:.0f} ºF): {max_cht:.0f} ºF")

                if l_oilt_red is not None and max_oilt_f > l_oilt_red:
                    add_alerta_contexto('E1 OilT', max_oilt_f, f"[CRÍTICO] LINHA VERMELHA Temp. Óleo (>{l_oilt_red:.0f} ºF): {max_oilt_f:.0f} ºF", df_mot_on_p)
                if l_oilp_red is not None and max_oilp_p > l_oilp_red:
                    add_alerta_contexto('E1 OilP', max_oilp_p, f"[CRÍTICO] LINHA VERMELHA Pressão Óleo Máx (>{l_oilp_red:.0f} PSI): {max_oilp_p:.0f} PSI", df_mot_on_p)
                if l_oilp_min is not None and min_oilp_p < l_oilp_min:
                    add_alerta_contexto('E1 OilP', min_oilp_p, f"[CRÍTICO] LINHA VERMELHA Pressão Óleo Mín (<{l_oilp_min:.0f} PSI): {min_oilp_p:.0f} PSI", df_mot_estab_p)
                if l_volt_min is not None and min_bus_v is not None and min_bus_v < l_volt_min:
                    add_alerta_contexto('bus1volts', min_bus_v, f"[CRÍTICO] TENSÃO BAIXA BARRAMENTO (<{l_volt_min:.1f} V): {min_bus_v:.1f} V", df_mot_on_p)

                # Detecção Automática de Falha de Cilindro / Perda de Combustão em Voo
                if 'E1 EGT_Spread' in df_voo_p.columns and 'E1 EGT_Max' in df_voo_p.columns:
                    falha_cil = df_voo_p[(df_voo_p['E1 EGT_Spread'] > 300) & (df_voo_p['E1 EGT_Max'] > 1000) & (df_voo_p['E1 RPM'] > 1500)]
                    if len(falha_cil) >= 5:
                        r_ini = falha_cil.iloc[0]
                        egt_vals = {c: r_ini.get(f'E1 EGT{c}', np.nan) for c in range(1, 7)}
                        cil_frio = min(egt_vals, key=lambda k: egt_vals[k] if pd.notna(egt_vals[k]) else 9999)
                        min_cil_val = falha_cil[f'E1 EGT{cil_frio}'].min()
                        max_spread_val = falha_cil['E1 EGT_Spread'].max()
                        t_ev = r_ini['Datetime'].strftime('%H:%M:%S')
                        alt_ev = f"{r_ini['AltMSL']:.0f} ft" if pd.notna(r_ini.get('AltMSL')) else "N/D"
                        vel_ev = f"{r_ini['IAS']:.0f} kt" if pd.notna(r_ini.get('IAS')) else "N/D"
                        alertas.append(
                            f"[CRÍTICO] PERDA DE COMBUSTÃO / QUEDA DE EGT NO CILINDRO {cil_frio}: "
                            f"EGT{cil_frio} caiu para {min_cil_val:.0f} ºF (Spread máx: {max_spread_val:.0f} ºF) "
                            f"-> Início às {t_ev} | Alt: {alt_ev} | Vel: {vel_ev}"
                        )

                # Detecção Automática de Apagamento Total / Queda Simultânea dos 6 EGTs em Voo
                if 'E1 EGT_Mean' in df_voo_p.columns and 'E1 RPM' in df_voo_p.columns:
                    apag_tot = df_voo_p[(df_voo_p['E1 EGT_Mean'] < 650) & (df_voo_p['IAS'] > 45)]
                    if len(apag_tot) >= 3:
                        r_ap = apag_tot.iloc[0]
                        t_ap = r_ap['Datetime'].strftime('%H:%M:%S')
                        alt_ap = f"{r_ap['AltMSL']:.0f} ft" if pd.notna(r_ap.get('AltMSL')) else "N/D"
                        vel_ap = f"{r_ap['IAS']:.0f} kt" if pd.notna(r_ap.get('IAS')) else "N/D"
                        alertas.append(
                            f"[CRÍTICO] APAGAMENTO TOTAL / QUEDA SIMULTÂNEA DOS 6 EGTs (<650 ºF): "
                            f"Média {r_ap['E1 EGT_Mean']:.0f} ºF -> Ocorrência às {t_ap} | Alt: {alt_ap} | Vel: {vel_ap}"
                        )

            elif projeto_atual == "T-27M (Oficial)":
                max_torq = df['E1 Torq ft lbs'].max() if 'E1 Torq ft lbs' in df.columns else 0
                max_itt = df['E1 ITT'].max() if 'E1 ITT' in df.columns else 0
                max_ng = df['E1 NG'].max() if 'E1 NG' in df.columns else 0
                max_nh = df['E1 NP %'].max() if 'E1 NP %' in df.columns else 0

                if 'NormAc' in df.columns:
                    em_invertido = df['NormAc'] < -0.15
                    seg_invertido = int(em_invertido.groupby((~em_invertido).cumsum()).sum().max()) if not em_invertido.empty else 0
                    if seg_invertido > 15:
                        add_alerta_contexto('NormAc', min_g, f"[CRÍTICO] EXCEDÊNCIA VOO INVERTIDO (INSTRUÇÃO): {seg_invertido}s contínuos (Limite Manual: 15s)")

                if verificar_temporizador(df, 'E1 Torq ft lbs', 2100, 2):
                    add_alerta_contexto('E1 Torq ft lbs', max_torq, f"[CRÍTICO] OVER-TORQUE CRÍTICO: >2100 lb.ft por 2s ({max_torq:.0f} lb.ft)")
                elif verificar_temporizador(df, 'E1 Torq ft lbs', 1970, 1):
                    add_alerta_contexto('E1 Torq ft lbs', max_torq, f"[CRÍTICO] OVER-TORQUE: Passou de 1970 lb.ft ({max_torq:.0f} lb.ft)")
                elif l_tq_red is not None and max_torq > l_tq_red:
                    add_alerta_contexto('E1 Torq ft lbs', max_torq, f"[CRÍTICO] LINHA VERMELHA Torque Decolagem (>1795 lb.ft): {max_torq:.0f} lb.ft")

                if verificar_temporizador(df, 'E1 NG', 102.6, 6):
                    add_alerta_contexto('E1 NG', max_ng, f"[CRÍTICO] NG CRÍTICO: >102.6% por 6 seg ({max_ng:.1f}%)")
                elif l_ng_red is not None and max_ng > l_ng_red:
                    add_alerta_contexto('E1 NG', max_ng, f"[CRÍTICO] LINHA VERMELHA Ng (>101.5%): {max_ng:.1f}%")
                elif l_ng_yel is not None and max_ng > l_ng_yel:
                    add_alerta_contexto('E1 NG', max_ng, f"[ALERTA] ARCO AMARELO Ng (>100.0%): {max_ng:.1f}%")

                if verificar_temporizador(df, 'E1 ITT', 1090, 2):
                    add_alerta_contexto('E1 ITT', max_itt, f"[CRÍTICO] T5 CRÍTICA NA PARTIDA: >1090ºC por 2 seg ({max_itt:.0f}ºC)")
                elif verificar_temporizador(df, 'E1 ITT', 850, 2):
                    add_alerta_contexto('E1 ITT', max_itt, f"[CRÍTICO] T5 MÁX EM ACELERAÇÃO EXCEDIDA: >850ºC por 2 seg ({max_itt:.0f}ºC)")
                elif verificar_temporizador(df, 'E1 ITT', 790, 1):
                    add_alerta_contexto('E1 ITT', max_itt, f"[CRÍTICO] LINHA VERMELHA T5 DECOLAGEM (>790ºC): {max_itt:.0f}ºC")
                elif verificar_temporizador(df, 'E1 ITT', 765, 5):
                    add_alerta_contexto('E1 ITT', max_itt, f"[ALERTA] T5 MÁX SUBIDA (>765ºC): {max_itt:.0f}ºC")
                elif l_itt_yel is not None and max_itt > l_itt_yel:
                    add_alerta_contexto('E1 ITT', max_itt, f"[ALERTA] ARCO AMARELO T5 CRUZEIRO (>740ºC): {max_itt:.0f}ºC")

                if verificar_temporizador(df, 'E1 NP %', 110, 1):
                    add_alerta_contexto('E1 NP %', max_nh, f"[CRÍTICO] OVERSPEED HÉLICE CRÍTICO: >110% ({max_nh:.1f}%)")
                elif verificar_temporizador(df, 'E1 NP %', 106, 1):
                    add_alerta_contexto('E1 NP %', max_nh, f"[CRÍTICO] OVERSPEED HÉLICE: >106% ({max_nh:.1f}%)")
                elif l_nh_red is not None and max_nh > l_nh_red:
                    add_alerta_contexto('E1 NP %', max_nh, f"[CRÍTICO] LINHA VERMELHA Nh (>100.0%): {max_nh:.1f}%")

                if 'E1 OilP' in df.columns and 'E1 NG' in df.columns:
                    df_mot_ligado = df[df['E1 NG'] > 50]
                    if not df_mot_ligado.empty and (df_mot_ligado['E1 OilP'] < 40).any():
                        min_oilp_voo = df_mot_ligado['E1 OilP'].min()
                        add_alerta_contexto('E1 OilP', min_oilp_voo, f"[CRÍTICO] LUZ PRESS ÓLEO ATIVADA: Pressão caiu para {min_oilp_voo:.0f} PSI (Limite mín: 40 PSI)")
            else:
                for i_mot in range(1, qtd_motores_config + 1):
                    m_torq = df[f'E{i_mot} Torq ft lbs'].max() if f'E{i_mot} Torq ft lbs' in df.columns else 0
                    m_itt = df[f'E{i_mot} ITT'].max() if f'E{i_mot} ITT' in df.columns else 0
                    m_ng = df[f'E{i_mot} NG'].max() if f'E{i_mot} NG' in df.columns else 0
                    m_nh = df[f'E{i_mot} NP %'].max() if f'E{i_mot} NP %' in df.columns else 0

                    if l_tq_red is not None and m_torq >= l_tq_red: add_alerta_contexto(f'E{i_mot} Torq ft lbs', m_torq, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA Torque: {m_torq:.0f} lb.ft")
                    elif l_tq_yel is not None and m_torq >= l_tq_yel: add_alerta_contexto(f'E{i_mot} Torq ft lbs', m_torq, f"[ALERTA] Motor {i_mot} ARCO AMARELO Torque: {m_torq:.0f} lb.ft")
                    if l_ng_red is not None and m_ng >= l_ng_red: add_alerta_contexto(f'E{i_mot} NG', m_ng, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA Ng: {m_ng:.1f}%")
                    elif l_ng_yel is not None and m_ng >= l_ng_yel: add_alerta_contexto(f'E{i_mot} NG', m_ng, f"[ALERTA] Motor {i_mot} ARCO AMARELO Ng: {m_ng:.1f}%")
                    if l_itt_red is not None and m_itt >= l_itt_red: add_alerta_contexto(f'E{i_mot} ITT', m_itt, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA ITT: {m_itt:.0f} ºC")
                    elif l_itt_yel is not None and m_itt >= l_itt_yel: add_alerta_contexto(f'E{i_mot} ITT', m_itt, f"[ALERTA] Motor {i_mot} ARCO AMARELO ITT: {m_itt:.0f} ºC")
                    if l_nh_red is not None and m_nh >= l_nh_red: add_alerta_contexto(f'E{i_mot} NP %', m_nh, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA Nh: {m_nh:.1f}%")
                    elif l_nh_yel is not None and m_nh >= l_nh_yel: add_alerta_contexto(f'E{i_mot} NP %', m_nh, f"[ALERTA] Motor {i_mot} ARCO AMARELO Nh: {m_nh:.1f}%")

            if not e_pistao:
                for i_mot in range(1, qtd_motores_config + 1):
                    col_ng_m = f'E{i_mot} NG'
                    df_mot_i = df[df[col_ng_m] > 50] if col_ng_m in df.columns else df
                    if df_mot_i.empty:
                        df_mot_i = df

                    col_oilt_m = f'E{i_mot} OilT_Celsius'
                    col_oilp_m = f'E{i_mot} OilP'
                    m_oilt = df_mot_i[col_oilt_m].max() if (col_oilt_m in df_mot_i.columns and not df_mot_i[col_oilt_m].dropna().empty) else 0
                    m_oilp = df_mot_i[col_oilp_m].max() if (col_oilp_m in df_mot_i.columns and not df_mot_i[col_oilp_m].dropna().empty) else 0

                    if l_oilt_red is not None and m_oilt >= l_oilt_red:
                        add_alerta_contexto(col_oilt_m, m_oilt, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA Temp Óleo: {m_oilt:.0f} ºC", df_mot_i)
                    if l_oilp_red is not None and m_oilp >= l_oilp_red:
                        add_alerta_contexto(col_oilp_m, m_oilp, f"[CRÍTICO] Motor {i_mot} LINHA VERMELHA Pressão Óleo: {m_oilp:.0f} PSI", df_mot_i)

            tempos = {'acionamento': '-', 'decolagem': '-', 'pouso': '-', 'corte': '-', 't_voo': '-'}
            if e_pistao:
                if 'E1 RPM' in df.columns:
                    motor_on = df[(df['E1 RPM'] > 200) & (df['Datetime'].notna())]
                    if not motor_on.empty:
                        tempos['acionamento'] = motor_on.iloc[0]['Datetime'].strftime('%H:%M:%S')
                        tempos['corte'] = motor_on.iloc[-1]['Datetime'].strftime('%H:%M:%S')
                if 'IAS' in df.columns:
                    voo_ativo = df[(df['IAS'] > 45) & (df['Datetime'].notna())]
                    if not voo_ativo.empty:
                        tempos['decolagem'] = voo_ativo.iloc[0]['Datetime'].strftime('%H:%M:%S')
                        tempos['pouso'] = voo_ativo.iloc[-1]['Datetime'].strftime('%H:%M:%S')
                        tempos['t_voo'] = formatar_duracao(voo_ativo.iloc[-1]['Datetime'] - voo_ativo.iloc[0]['Datetime'])
                else:
                    voo_ativo = pd.DataFrame()
            elif tipo_projeto == "Asa Rotativa":
                motor_on = df[(df.get('E1 NG', pd.Series([0])) > 15) & (df['Datetime'].notna())]
                if not motor_on.empty:
                    tempos['acionamento'] = motor_on.iloc[0]['Datetime'].strftime('%H:%M:%S')
                    tempos['corte'] = motor_on.iloc[-1]['Datetime'].strftime('%H:%M:%S')
                    tempos['decolagem'] = tempos['acionamento']
                    tempos['pouso'] = tempos['corte']
                    tempos['t_voo'] = formatar_duracao(motor_on.iloc[-1]['Datetime'] - motor_on.iloc[0]['Datetime'])
                voo_ativo = motor_on
            else:
                if 'E1 NG' in df.columns:
                    motor_on = df[(df['E1 NG'] > 10) & (df['Datetime'].notna())]
                    if not motor_on.empty:
                        tempos['acionamento'] = motor_on.iloc[0]['Datetime'].strftime('%H:%M:%S')
                        tempos['corte'] = motor_on.iloc[-1]['Datetime'].strftime('%H:%M:%S')
                if 'IAS' in df.columns:
                    voo_ativo = df[(df['IAS'] > 50) & (df['Datetime'].notna())]
                    if not voo_ativo.empty:
                        tempos['decolagem'] = voo_ativo.iloc[0]['Datetime'].strftime('%H:%M:%S')
                        tempos['pouso'] = voo_ativo.iloc[-1]['Datetime'].strftime('%H:%M:%S')
                        tempos['t_voo'] = formatar_duracao(voo_ativo.iloc[-1]['Datetime'] - voo_ativo.iloc[0]['Datetime'])
                else:
                    voo_ativo = pd.DataFrame()

            cor_status_missao = "#ef4444" if any("[CRÍTICO]" in a for a in alertas) else ("#f59e0b" if len(alertas) > 0 else "#10b981")
            txt_status_missao = f"{len(alertas)} EXCEDÊNCIA(S) DETECTADA(S)" if len(alertas) > 0 else "OPERAÇÃO NORMAL (ARCO VERDE)"

            st.markdown(f"""
            <div style="background: {T['bg_card']}; border: 1px solid {T['border']}; border-left: 5px solid {cor_status_missao}; border-radius: 10px; padding: 14px 20px; margin-bottom: 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 15px; box-shadow: 0 2px 8px rgba(0,0,0,0.05);">
                <div style="display: flex; gap: 28px; flex-wrap: wrap;">
                    <div>
                        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase;">Acionamento (Start)</div>
                        <div style="font-size: 15px; font-weight: 700; color: {T['txt_main']}; font-family: 'JetBrains Mono', Consolas, monospace;">{tempos['acionamento']}</div>
                    </div>
                    <div>
                        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase;">Decolagem (T/O)</div>
                        <div style="font-size: 15px; font-weight: 700; color: {T['accent']}; font-family: 'JetBrains Mono', Consolas, monospace;">{tempos['decolagem']}</div>
                    </div>
                    <div>
                        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase;">Pouso (LDG)</div>
                        <div style="font-size: 15px; font-weight: 700; color: {T['accent']}; font-family: 'JetBrains Mono', Consolas, monospace;">{tempos['pouso']}</div>
                    </div>
                    <div>
                        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase;">Corte (Shutdown)</div>
                        <div style="font-size: 15px; font-weight: 700; color: {T['txt_main']}; font-family: 'JetBrains Mono', Consolas, monospace;">{tempos['corte']}</div>
                    </div>
                    <div>
                        <div style="font-size: 10px; color: {T['txt_sec']}; font-weight: 700; text-transform: uppercase;">Tempo de Voo</div>
                        <div style="font-size: 15px; font-weight: 700; color: #10b981; font-family: 'JetBrains Mono', Consolas, monospace;">{tempos['t_voo']}</div>
                    </div>
                </div>
                <div style="background: {cor_status_missao}22; border: 1px solid {cor_status_missao}66; color: {cor_status_missao}; padding: 6px 14px; border-radius: 20px; font-size: 11.5px; font-weight: 700; letter-spacing: 0.6px;">
                    ● {txt_status_missao}
                </div>
            </div>
            """, unsafe_allow_html=True)

            analise_6egt = analisar_6_egts_pistao(df, voo_ativo) if e_pistao else None
            fig_dash = None
            fig_egt_geral = None
            fig_egt_zoom = None

            if e_pistao:
                aba_didatica, aba_egts, aba_inspetoria, aba_manobras, aba_relatorio = st.tabs([
                    "1. PAINEL DE INSTRUMENTOS (EIS)",
                    "2. DIAGNÓSTICO DOS 6 EGTs / CHTs",
                    "3. INSPETORIA E TELEMETRIA",
                    "4. ENVELOPE DE MANOBRAS E POUSO",
                    "5. LAUDO TÉCNICO E IA"
                ])
            else:
                aba_egts = None
                aba_didatica, aba_inspetoria, aba_manobras, aba_relatorio = st.tabs([
                    "1. PAINEL DE INSTRUMENTOS (EIS)",
                    "2. INSPETORIA E TELEMETRIA",
                    "3. ENVELOPE DE MANOBRAS E POUSO",
                    "4. LAUDO TÉCNICO E IA"
                ])

            with aba_didatica:
                st.markdown("#### Leituras de Pico da Missão (Engine & Airframe Limits)")
                if e_pistao:
                    df_p_on = df[df['E1 RPM'] > 500] if ('E1 RPM' in df.columns and (df['E1 RPM'] > 500).any()) else df
                    c1, c2, c3, c4 = st.columns(4)
                    with c1:
                        exibir_card_arcos("Força G Máxima (+)", max_g, l_g_max, None, None, "G", ":.2f")
                        max_egt_p = df['E1 EGT_Max'].max() if 'E1 EGT_Max' in df.columns else 0
                        exibir_card_arcos("Pico EGT (6 Cilindros)", max_egt_p, l_egt_red, l_egt_yel, None, "ºF", ":.0f")
                    with c2:
                        exibir_card_arcos("Força G Mínima (-)", min_g, l_g_min, None, None, "G", ":.2f", e_minimo=True)
                        max_cht_p = df['E1 CHT_Max'].max() if 'E1 CHT_Max' in df.columns else 0
                        exibir_card_arcos("Pico CHT (6 Cilindros)", max_cht_p, l_cht_red, l_cht_yel, None, "ºF", ":.0f")
                    with c3:
                        max_rpm_p = df['E1 RPM'].max() if 'E1 RPM' in df.columns else 0
                        exibir_card_arcos("Rotação Motor (RPM)", max_rpm_p, l_rpm_red, l_rpm_yel, None, "RPM", ":.0f")
                        max_oilt_p = df_p_on['E1 OilT'].max() if ('E1 OilT' in df_p_on.columns and not df_p_on['E1 OilT'].dropna().empty) else 0
                        exibir_card_arcos("Temp. do Óleo (OilT)", max_oilt_p, l_oilt_red, None, l_oilt_min, "ºF", ":.0f")
                    with c4:
                        max_map_p = df['E1 MAP'].max() if 'E1 MAP' in df.columns else 0
                        exibir_card_arcos("Admissão (MAP)", max_map_p, l_map_red, l_map_yel, None, "inHg", ":.1f")
                        max_oilp_c = df_p_on['E1 OilP'].max() if ('E1 OilP' in df_p_on.columns and not df_p_on['E1 OilP'].dropna().empty) else 0
                        exibir_card_arcos("Pressão do Óleo (OilP)", max_oilp_c, l_oilp_red, None, l_oilp_min, "PSI", ":.0f")

                    with st.expander("Consultar Gabarito Oficial de Limites T-25M (Garmin GDU 1060 TXi / BT LS 05-375)"):
                        st.markdown("""
                        | Parâmetro Operacional | Limite Oficial T-25M | Parâmetro Operacional | Limite Oficial T-25M |
                        | :--- | :--- | :--- | :--- |
                        | **RPM Máxima (Linha Vermelha)** | `2700 RPM` | **Velocidade Estol / Arco Branco** | `53 kt` / `55 – 62 kt` |
                        | **MAP Arco Verde / Red Line** | `10,0 – 30,0 inHg` | **Vel. Arco Branco-Verde / Verde** | `62 – 105 kt` / `105 – 185 kt` |
                        | **CHT Arco Verde** | `150 – 435 ºF` | **Vel. Arco Amarelo / VNE (Red)** | `185 – 240 kt` / `240 kt` |
                        | **CHT Arco Amarelo (Baixa / Alta)** | `100 – 150 ºF` / `435 – 475 ºF` | **Pressão Combustível (RPM Máx)** | `7,5 – 9,75 PSI` (BT) |
                        | **CHT Linha Vermelha** | `475 ºF` | **Tanques Principais (Main L/R)** | `70 L` cada (`Red < 5 L`) |
                        | **Temp. Óleo Verde / Red Line** | `140 – 240 ºF` / `240 ºF` | **Tanques Auxiliares (Aux L/R)** | `50 L` cada (`Red < 5 L`) |
                        | **Pressão Óleo Verde / Amarelo** | `60 – 90 PSI` / `25–60 e 90–100` | **Tensão Mínima Bat / Bus** | `20,0 V` |
                        | **Pressão Óleo Red Line Mín / Máx** | `25 PSI` / `101 PSI` | **Corrente Alt Máx / Bat** | `55 A` / `-80 a +80 A` |
                        """)
                else:
                    df_m1_on = df[df['E1 NG'] > 50] if ('E1 NG' in df.columns and (df['E1 NG'] > 50).any()) else df
                    c1, c2, c3, c4 = st.columns(4)
                    with c1:
                        exibir_card_arcos("Força G Máxima (+)", max_g, l_g_max, None, None, "G", ":.2f")
                        max_ng = df['E1 NG'].max() if 'E1 NG' in df.columns else 0
                        exibir_card_arcos("Gerador de Gás (Ng)", max_ng, l_ng_red, l_ng_yel, None, "%", ":.1f")
                    with c2:
                        exibir_card_arcos("Força G Mínima (-)", min_g, l_g_min, None, None, "G", ":.2f", e_minimo=True)
                        max_nh = df['E1 NP %'].max() if 'E1 NP %' in df.columns else 0
                        exibir_card_arcos("Rotação Hélice (Nh)", max_nh, l_nh_red, l_nh_yel, None, "%", ":.1f")
                    with c3:
                        max_torq = df['E1 Torq ft lbs'].max() if 'E1 Torq ft lbs' in df.columns else 0
                        exibir_card_arcos("Torque Máximo", max_torq, l_tq_red, l_tq_yel, None, "lb.ft", ":.0f")
                        max_oilt = df_m1_on['E1 OilT_Celsius'].max() if ('E1 OilT_Celsius' in df_m1_on.columns and not df_m1_on['E1 OilT_Celsius'].dropna().empty) else 0
                        exibir_card_arcos("Temp. do Óleo (OilT)", max_oilt, l_oilt_red, None, l_oilt_min, "ºC", ":.0f")
                    with c4:
                        max_itt = df['E1 ITT'].max() if 'E1 ITT' in df.columns else 0
                        exibir_card_arcos("Temperatura T5 / ITT", max_itt, l_itt_red, l_itt_yel, None, "ºC", ":.0f")
                        max_oilp = df_m1_on['E1 OilP'].max() if ('E1 OilP' in df_m1_on.columns and not df_m1_on['E1 OilP'].dropna().empty) else 0
                        exibir_card_arcos("Pressão do Óleo (OilP)", max_oilp, l_oilp_red, None, l_oilp_min, "PSI", ":.0f")

                    if projeto_atual == "T-27M (Oficial)":
                        with st.expander("Consultar Gabarito Oficial de Limites Operacionais T-27M"):
                            st.markdown("""
                            | Parâmetro Operacional | Limite Oficial T-27M | Parâmetro Operacional | Limite Oficial T-27M |
                            | :--- | :--- | :--- | :--- |
                            | **Torque Máx para Decolagem** | `1795 lb.ft` | **Vel. Máx Flape Decolagem** | `176 kt` |
                            | **T5 Máx para Decolagem** | `790 °C` | **Vel. Máx Flape Pouso** | `148 kt` |
                            | **T5 Máx de Subida** | `765 °C` | **Vel. Máx Baixamento Trem (Normal / Emerg)** | `145 kt / 110 kt` |
                            | **T5 Máx em Aceleração (Atitude Normal)** | `850 °C em 2s` | **Vel. Máx Recolhimento do Trem** | `120 kt` |
                            | **T5 Máx de Cruzeiro** | `740 °C` | **Vel. Máx com Trem Baixado** | `146 kt` |
                            | **T5 Máx para a Partida** | `1090 °C em 2s` | **Luz Pressão do Óleo** | `Abaixo de 40 psi` |
                            | **Ng Máx (Decolagem / Subida / Cruzeiro)** | `101,5 %` | **Pressão de Oxigênio (Mín / Máx)** | `50 psi / 450 psi` |
                            | **Nh Máx (Decolagem / Subida / Cruzeiro)** | `100 %` | **Corrente DC Gerador (Contínua / 5 min)** | `200 A / 250 A` |
                            | **Voo Invertido (Na Instrução)** | `15 segundos` | **Limites G (Flapes Recolhidos / Baixados)** | `-3G a +6G` / `0 a +2G` |
                            """)

                st.divider()
                st.markdown("#### Navegação e Reconstituição de Rota (GPS / Google Earth)")
                df_mapa = df[(df['IAS'] > 30)].dropna(subset=['Latitude', 'Longitude'])
                if not df_mapa.empty:
                    fig_map_temp = go.Figure()
                    fig_map_temp.add_trace(go.Scattermap(lat=df_mapa['Latitude'], lon=df_mapa['Longitude'], mode='lines', line=dict(width=4, color='#0284c7'), name="Rota"))
                    fig_map_temp.add_trace(go.Scattermap(lat=[df_mapa['Latitude'].iloc[0]], lon=[df_mapa['Longitude'].iloc[0]], mode='markers', marker=dict(size=13, color='#10b981'), name="Decolagem"))
                    fig_map_temp.add_trace(go.Scattermap(lat=[df_mapa['Latitude'].iloc[-1]], lon=[df_mapa['Longitude'].iloc[-1]], mode='markers', marker=dict(size=13, color='#ef4444'), name="Corte"))
                    fig_map_temp.update_layout(map_style=T['map_style'], map_zoom=8, map_center={"lat": df_mapa['Latitude'].mean(), "lon": df_mapa['Longitude'].mean()}, margin={"r":0,"t":0,"l":0,"b":0}, height=420, showlegend=False)
                    st.plotly_chart(fig_map_temp, use_container_width=True)

                    kml = simplekml.Kml()
                    linestring = kml.newlinestring(name="Trajetoria de Voo 3D", coords=[(r['Longitude'], r['Latitude'], r['AltMSL'] * 0.3048) for i, r in df_mapa.iterrows()])
                    linestring.altitudemode = simplekml.AltitudeMode.absolute
                    linestring.style.linestyle.color = simplekml.Color.cyan
                    linestring.style.linestyle.width = 4
                    st.download_button("EXPORTAR TELEMETRIA 3D PARA GOOGLE EARTH (.KML)", data=kml.kml(), file_name="rota_voo.kml", mime="application/vnd.google-earth.kml+xml")

                st.divider()
                st.markdown("**Apontamentos Técnicos - Painel e Navegação**")
                obs_res_tmp = st.text_area("Escreva aqui:", value=st.session_state.obs_resumo, key='k_res')
                if st.button("SALVAR COMENTÁRIO", key="b_res"):
                    st.session_state.obs_resumo = obs_res_tmp
                    st.success("Salvo com sucesso.")

            if aba_egts is not None:
                with aba_egts:
                    st.markdown("#### Análise Térmica Detalhada dos 6 Cilindros (EGT 1–6, CHT 1–6 e Dispersão)")
                    if analise_6egt is None:
                        st.info("Este arquivo CSV não contém canais individuais de EGT (E1 EGT1 a E1 EGT6) para o diagnóstico dos 6 cilindros.")
                    else:
                        tem_p = analise_6egt["tem_pane"]
                        cor_diag = "#ef4444" if tem_p else "#10b981"
                        bg_diag = "rgba(239, 68, 68, 0.10)" if tem_p else "rgba(16, 185, 129, 0.10)"
                        t_pane_str = analise_6egt["t_pane"].strftime("%H:%M:%S") if analise_6egt["t_pane"] is not None else "Nenhuma"
                        cil_p = analise_6egt["cil_principal"]
                        cil_q = analise_6egt["cil_quente"]

                        st.markdown(f"""
                        <div style="background: {bg_diag}; border: 1px solid {cor_diag}66; border-left: 5px solid {cor_diag}; border-radius: 10px; padding: 14px 18px; margin-bottom: 16px;">
                            <div style="font-size: 11px; font-weight: 700; color: {cor_diag}; letter-spacing: 1px; text-transform: uppercase;">DIAGNÓSTICO AUTOMÁTICO DOS 6 EGTs</div>
                            <div style="font-size: 16px; font-weight: 700; color: {T['txt_main']}; margin-top: 3px;">{analise_6egt['tipo_pane']}</div>
                            <div style="font-size: 12.5px; color: {T['txt_sec']}; margin-top: 4px;">
                                Início do evento: <b>{t_pane_str}</b> &nbsp;|&nbsp; Spread Normal (Méd / Máx): <b>{analise_6egt['sp_n_med']:.1f} / {analise_6egt['sp_n_max']:.1f} ºF</b> &nbsp;|&nbsp; Spread Máximo no Voo: <b>{analise_6egt['sp_p_max']:.1f} ºF</b>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)

                        # KPIs rápidos dos 6 cilindros
                        kc1, kc2, kc3, kc4 = st.columns(4)
                        with kc1:
                            exibir_card_arcos("Spread Máximo EGT", analise_6egt["sp_p_max"], 300.0, 180.0, None, "ºF", ":.0f")
                        with kc2:
                            if tem_p and cil_p is not None:
                                inf_p = analise_6egt["cils_info"][cil_p]
                                exibir_card_arcos(f"Cilindro {cil_p} — EGT Mín", inf_p["egt_p_min"], 600.0, 900.0, None, "ºF", ":.0f", e_minimo=True)
                            else:
                                egt_min_v = float(analise_6egt["df_normal"]['E1 EGT_Min'].min()) if 'E1 EGT_Min' in analise_6egt["df_normal"].columns else 0.0
                                exibir_card_arcos("Menor EGT em Voo", egt_min_v, 600.0, 900.0, None, "ºF", ":.0f", e_minimo=True)
                        with kc3:
                            if tem_p and cil_q is not None:
                                inf_q = analise_6egt["cils_info"][cil_q]
                                exibir_card_arcos(f"Cilindro {cil_q} — Pico EGT", inf_q["egt_p_max"], l_egt_red if l_egt_red else 1650.0, l_egt_yel if l_egt_yel else 1550.0, None, "ºF", ":.0f")
                            else:
                                egt_max_v = float(analise_6egt["df_normal"]['E1 EGT_Max'].max()) if 'E1 EGT_Max' in analise_6egt["df_normal"].columns else 0.0
                                exibir_card_arcos("Maior EGT em Voo", egt_max_v, l_egt_red if l_egt_red else 1650.0, l_egt_yel if l_egt_yel else 1550.0, None, "ºF", ":.0f")
                        with kc4:
                            if tem_p and cil_p is not None:
                                inf_p = analise_6egt["cils_info"][cil_p]
                                exibir_card_arcos(f"Queda CHT — Cil. {cil_p}", inf_p["cht_drop"], 60.0, 35.0, None, "ºF", ":.0f")
                            else:
                                cht_max_v = float(analise_6egt["df_normal"]['E1 CHT_Max'].max()) if 'E1 CHT_Max' in analise_6egt["df_normal"].columns else 0.0
                                exibir_card_arcos("Maior CHT em Voo", cht_max_v, l_cht_red if l_cht_red else 475.0, l_cht_yel if l_cht_yel else 435.0, None, "ºF", ":.0f")

                        # Conclusões técnicas diretas
                        for txt_conc in analise_6egt["conclusoes"]:
                            st.markdown(f"- {txt_conc}")

                        st.divider()
                        st.markdown("#### 1. Tabela Comparativa dos 6 Cilindros" + (" (Voo Normal vs. Fase da Pane)" if tem_p else " (Equilíbrio Térmico do Voo)"))
                        render_html_table(analise_6egt["df_resumo_cils"], height=330)

                        # Gráfico 1: Visão Geral dos 6 EGTs + Spread EGT
                        st.divider()
                        st.markdown("#### 2. Visão Geral dos 6 EGTs e Dispersão Térmica (Voo Completo)")
                        cores_cil6 = ['#38bdf8', '#10b981', '#f59e0b', '#a855f7', '#fb7185', '#ef4444']
                        fig_egt_geral = make_subplots(
                            rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.06,
                            row_heights=[0.68, 0.32],
                            subplot_titles=("Temperatura dos Gases de Escape — EGT 1 a 6 (ºF)", "Dispersão Térmica entre Cilindros — Spread EGT (Máx - Mín, ºF)")
                        )
                        for c in range(1, 7):
                            ec = f'E1 EGT{c}'
                            if ec in df.columns:
                                lw_c = 2.4 if (tem_p and c in [cil_p, cil_q] or (c in analise_6egt["cils_info"] and analise_6egt["cils_info"][c]["status"] != "normal")) else 1.4
                                fig_egt_geral.add_trace(
                                    go.Scattergl(x=df['Datetime'], y=df[ec], name=f"EGT {c} (ºF)", line=dict(color=cores_cil6[c-1], width=lw_c)),
                                    row=1, col=1
                                )
                        if 'E1 EGT_Spread' in df.columns:
                            fig_egt_geral.add_trace(
                                go.Scattergl(x=df['Datetime'], y=df['E1 EGT_Spread'], name="Spread EGT (ºF)", fill='tozeroy', fillcolor='rgba(56, 189, 248, 0.16)', line=dict(color='#38bdf8', width=1.8)),
                                row=2, col=1
                            )
                            fig_egt_geral.add_hline(y=300, line_dash="dash", line_color="#f59e0b", annotation_text="Alerta 300 ºF", row=2, col=1)

                        if tem_p and analise_6egt["t_pane"] is not None:
                            fig_egt_geral.add_vline(x=analise_6egt["t_pane"], line_dash="dash", line_color="#ef4444", row=1, col=1)
                            fig_egt_geral.add_vline(x=analise_6egt["t_pane"], line_dash="dash", line_color="#ef4444", row=2, col=1)

                        fig_egt_geral.update_layout(
                            template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'],
                            height=620, hovermode="x unified", margin=dict(l=15, r=15, t=40, b=15),
                            legend=dict(orientation="h", yanchor="bottom", y=1.04, xanchor="left", x=0)
                        )
                        st.plotly_chart(fig_egt_geral, use_container_width=True)

                        # Gráfico 2: Zoom Técnico Sincronizado (6 EGTs + 6 CHTs + RPM/MAP/FPres)
                        st.divider()
                        st.markdown("#### 3. Zoom Técnico Sincronizado (6 EGTs, 6 CHTs, RPM, MAP e Pressão de Combustível)")

                        t_min_df = df['Datetime'].iloc[0]
                        t_max_df = df['Datetime'].iloc[-1]
                        if tem_p and analise_6egt["t_pane"] is not None:
                            z_ini_auto = max(t_min_df, analise_6egt["t_pane"] - pd.Timedelta(seconds=25))
                            z_fim_auto = min(t_max_df, analise_6egt["t_ldg"] + pd.Timedelta(seconds=90))
                            op_zoom_padrao = 0
                        else:
                            z_ini_auto = analise_6egt["t_to"]
                            z_fim_auto = analise_6egt["t_ldg"]
                            op_zoom_padrao = 1

                        modo_zoom_egt = st.radio(
                            "Janela de Visualização do Zoom:",
                            ["Janela Automática da Pane / Evento", "Últimos 10 Minutos do Voo", "Voo Completo (Decolagem ao Corte)"],
                            index=op_zoom_padrao,
                            horizontal=True,
                            key="radio_zoom_6egt"
                        )
                        if modo_zoom_egt == "Janela Automática da Pane / Evento":
                            df_z = df[(df['Datetime'] >= z_ini_auto) & (df['Datetime'] <= z_fim_auto)]
                        elif modo_zoom_egt == "Últimos 10 Minutos do Voo":
                            df_z = df[df['Datetime'] >= (t_max_df - pd.Timedelta(minutes=10))]
                        else:
                            df_z = df[df['Datetime'] >= analise_6egt["t_to"]]
                        if df_z.empty:
                            df_z = df

                        fig_egt_zoom = make_subplots(
                            rows=3, cols=1, shared_xaxes=True, vertical_spacing=0.05,
                            row_heights=[0.44, 0.28, 0.28],
                            specs=[[{"secondary_y": False}], [{"secondary_y": False}], [{"secondary_y": True}]],
                            subplot_titles=(
                                "1. EGT 1 a 6 — Detalhe Segundo a Segundo (ºF)",
                                "2. CHT 1 a 6 — Confirmação Térmica nos Cabeçotes (ºF)",
                                "3. Rotação (RPM), Admissão (MAP inHg) e Pressão de Combustível (FPres PSI)"
                            )
                        )
                        for c in range(1, 7):
                            ec, cc = f'E1 EGT{c}', f'E1 CHT{c}'
                            lw_c = 2.4 if (tem_p and (c == cil_p or c == cil_q or (c in analise_6egt["cils_info"] and analise_6egt["cils_info"][c]["status"] != "normal"))) else 1.4
                            if ec in df_z.columns:
                                fig_egt_zoom.add_trace(go.Scattergl(x=df_z['Datetime'], y=df_z[ec], name=f"EGT {c}", line=dict(color=cores_cil6[c-1], width=lw_c)), row=1, col=1)
                            if cc in df_z.columns:
                                fig_egt_zoom.add_trace(go.Scattergl(x=df_z['Datetime'], y=df_z[cc], name=f"CHT {c}", line=dict(color=cores_cil6[c-1], width=lw_c), showlegend=False), row=2, col=1)

                        if l_cht_red is not None:
                            fig_egt_zoom.add_hline(y=l_cht_red, line_dash="dash", line_color="#ef4444", row=2, col=1)
                        if 'E1 RPM' in df_z.columns:
                            fig_egt_zoom.add_trace(go.Scattergl(x=df_z['Datetime'], y=df_z['E1 RPM'], name="RPM", line=dict(color='#10b981', width=2)), row=3, col=1, secondary_y=False)
                        if l_rpm_red is not None:
                            fig_egt_zoom.add_hline(y=l_rpm_red, line_dash="dot", line_color="#ef4444", row=3, col=1, secondary_y=False)
                        if 'E1 MAP' in df_z.columns:
                            fig_egt_zoom.add_trace(go.Scattergl(x=df_z['Datetime'], y=df_z['E1 MAP'], name="MAP (inHg)", line=dict(color='#f59e0b', width=1.8)), row=3, col=1, secondary_y=True)
                        if 'E1 FPres' in df_z.columns:
                            fig_egt_zoom.add_trace(go.Scattergl(x=df_z['Datetime'], y=df_z['E1 FPres'], name="FPres (PSI)", line=dict(color='#38bdf8', width=1.8, dash='dash')), row=3, col=1, secondary_y=True)

                        if tem_p and analise_6egt["t_pane"] is not None:
                            for r_i in [1, 2, 3]:
                                fig_egt_zoom.add_vline(x=analise_6egt["t_pane"], line_dash="dash", line_color="#ef4444", row=r_i, col=1)
                                fig_egt_zoom.add_vline(x=analise_6egt["t_ldg"], line_dash="dot", line_color="#38bdf8", row=r_i, col=1)

                        fig_egt_zoom.update_layout(
                            template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'],
                            height=860, hovermode="x unified", margin=dict(l=15, r=15, t=40, b=15),
                            legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="left", x=0)
                        )
                        st.plotly_chart(fig_egt_zoom, use_container_width=True)

                        # Tabela de Instantes-Chave e Explorador Segundo a Segundo
                        if not analise_6egt["df_marcos"].empty:
                            st.divider()
                            st.markdown("#### 4. Linha do Tempo Sincronizada — Instantes-Chave do Evento")
                            render_html_table(analise_6egt["df_marcos"], height=360)

                            with st.expander("Inspecionar Registros Segundo a Segundo na Janela da Pane"):
                                cols_sec = ['Lcl Time', 'AltMSL', 'IAS', 'E1 RPM', 'E1 MAP', 'E1 FPres', 'E1 EGT1', 'E1 EGT2', 'E1 EGT3', 'E1 EGT4', 'E1 EGT5', 'E1 EGT6', 'E1 EGT_Spread', 'E1 CHT1', 'E1 CHT4', 'E1 CHT6']
                                cols_sec = [c for c in cols_sec if c in df_z.columns]
                                exibir_tabela_grande(df_z[cols_sec].head(180).copy())

                        st.divider()
                        st.markdown("**Apontamentos Técnicos — Diagnóstico dos 6 EGTs e CHTs (Incluído no Word)**")
                        obs_egt_tmp = st.text_area("Escreva observações complementares sobre os cilindros:", value=st.session_state.obs_egt, key='k_egt_obs')
                        if st.button("SALVAR APONTAMENTO DOS 6 EGTs", key="b_egt_obs"):
                            st.session_state.obs_egt = obs_egt_tmp
                            st.success("Apontamento salvo para o relatório Word.")

            with aba_inspetoria:
                st.markdown("#### Auditoria Automática de Excedências (Arcos Amarelo e Vermelho)")
                if len(alertas) > 0:
                    for a in alertas:
                        if "[CRÍTICO]" in a or "LINHA VERMELHA" in a:
                            st.error(a)
                        else:
                            st.warning(a)
                else:
                    st.success("Nenhuma violação de limite operacional registrada durante a missão.")

                st.divider()
                st.markdown("#### Filtro de Investigação de Eventos (Data Query)")
                c_busca1, c_busca2, c_busca3 = st.columns([2, 1, 1])
                if e_pistao:
                    opcoes_busca = {
                        'Spread EGT (ºF)': 'E1 EGT_Spread', 'RPM': 'E1 RPM', 'MAP (inHg)': 'E1 MAP',
                        'EGT 1 (ºF)': 'E1 EGT1', 'EGT 2 (ºF)': 'E1 EGT2', 'EGT 3 (ºF)': 'E1 EGT3',
                        'EGT 4 (ºF)': 'E1 EGT4', 'EGT 5 (ºF)': 'E1 EGT5', 'EGT 6 (ºF)': 'E1 EGT6',
                        'CHT Máx (ºF)': 'E1 CHT_Max', 'Pressão Combustível (PSI)': 'E1 FPres',
                        'Temp. Óleo (ºF)': 'E1 OilT', 'Pressão Óleo (PSI)': 'E1 OilP',
                        'Tensão Barramento (V)': 'bus1volts', 'Força G': 'NormAc',
                        'Velocidade (kt)': 'IAS', 'Altitude (ft)': 'AltMSL',
                        'Arfagem (Pitch)': 'Pitch', 'Rolagem (Roll)': 'Roll'
                    }
                else:
                    opcoes_busca = {'Força G': 'NormAc', 'Torque M1': 'E1 Torq ft lbs', 'T5 / ITT M1': 'E1 ITT', 'Ng M1 (%)': 'E1 NG', 'Nh M1 (%)': 'E1 NP %', 'Temp. Óleo M1': 'E1 OilT_Celsius', 'Pressão Óleo M1': 'E1 OilP', 'Velocidade': 'IAS', 'Altitude': 'AltMSL', 'Arfagem (Pitch)': 'Pitch', 'Rolagem (Roll)': 'Roll'}
                    if qtd_motores_config > 1: opcoes_busca.update({'Torque M2': 'E2 Torq ft lbs', 'T5 / ITT M2': 'E2 ITT', 'Ng M2 (%)': 'E2 NG', 'Nh M2 (%)': 'E2 NP %', 'Temp. Óleo M2': 'E2 OilT_Celsius', 'Pressão Óleo M2': 'E2 OilP'})

                with c_busca1: escolha = st.selectbox("Sensor / Parâmetro:", list(opcoes_busca.keys()))
                with c_busca2: operador = st.selectbox("Operador Lógico:", ["Maior que >", "Menor que <"])
                with c_busca3: valor = st.number_input("Limiar de Disparo:", value=300.0 if e_pistao else 3.0)

                coluna_filtro = opcoes_busca[escolha]
                if coluna_filtro in df.columns:
                    resultado_busca = df[df[coluna_filtro] > valor] if operador == "Maior que >" else df[df[coluna_filtro] < valor]
                    if not resultado_busca.empty:
                        if e_pistao:
                            colunas_ver = ['Lcl Time', 'AltMSL', 'IAS', 'NormAc', 'E1 RPM', 'E1 MAP', 'E1 FPres', 'E1 OilP', 'E1 EGT1', 'E1 EGT2', 'E1 EGT3', 'E1 EGT4', 'E1 EGT5', 'E1 EGT6', 'E1 CHT_Max']
                        else:
                            colunas_ver = ['Lcl Time', 'AltMSL', 'IAS', 'NormAc', 'Pitch', 'Roll']
                            for j in range(1, qtd_motores_config + 1): colunas_ver.extend([f'E{j} Torq ft lbs', f'E{j} ITT', f'E{j} NG', f'E{j} NP %', f'E{j} OilT_Celsius', f'E{j} OilP'])
                        colunas_ver = [c for c in colunas_ver if c in df.columns]
                        exibir_tabela_grande(resultado_busca[colunas_ver].head(20).copy())
                    else:
                        st.info("Nenhum registro encontrado para o filtro selecionado.")

                st.divider()
                st.markdown("#### Gráficos Sincronizados de Dinâmica e Propulsão")
                if e_pistao:
                    fig_dash = make_subplots(
                        rows=6, cols=1, shared_xaxes=True, vertical_spacing=0.03,
                        specs=[[{"secondary_y": True}], [{"secondary_y": False}], [{"secondary_y": True}], [{"secondary_y": False}], [{"secondary_y": False}], [{"secondary_y": True}]],
                        subplot_titles=(
                            "1. Altitude MSL (ft) e Velocidade IAS (kt)",
                            "2. Fator de Carga Normal (Força G)",
                            "3. Rotação (RPM) e Pressão de Admissão - MAP (inHg)",
                            "4. Temperatura dos Gases de Escape - EGT 1 a 6 (ºF)",
                            "5. Temperatura da Cabeça dos Cilindros - CHT 1 a 6 (ºF)",
                            "6. Pressão de Combustível (PSI) e Pressão de Óleo (PSI)"
                        )
                    )
                    if 'AltMSL' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['AltMSL'], name="Altitude (ft)", fill='tozeroy', fillcolor='rgba(37, 99, 235, 0.12)', line=dict(color='#2563eb', width=2)), row=1, col=1, secondary_y=False)
                    if 'IAS' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['IAS'], name="Velocidade (kt)", line=dict(color='#0891b2', width=2)), row=1, col=1, secondary_y=True)
                    if 'NormAc' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['NormAc'], name="Força G", fill='tozeroy', fillcolor='rgba(239, 68, 68, 0.12)', line=dict(color='#ef4444', width=2)), row=2, col=1)
                    if l_g_max is not None: fig_dash.add_hline(y=l_g_max, line_dash="dash", line_color="#ef4444", row=2, col=1)

                    if 'E1 RPM' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['E1 RPM'], name="RPM", line=dict(color='#10b981', width=2)), row=3, col=1, secondary_y=False)
                    if 'E1 MAP' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['E1 MAP'], name="MAP (inHg)", line=dict(color='#f59e0b', width=2)), row=3, col=1, secondary_y=True)
                    if l_rpm_red is not None: fig_dash.add_hline(y=l_rpm_red, line_dash="dash", line_color="#ef4444", row=3, col=1, secondary_y=False)

                    cores_cil = ['#38bdf8', '#10b981', '#f59e0b', '#a855f7', '#fb7185', '#ef4444']
                    for cil in range(1, 7):
                        if f'E1 EGT{cil}' in df.columns:
                            fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E1 EGT{cil}'], name=f"Cil. {cil} (EGT/CHT)", line=dict(color=cores_cil[cil-1], width=1.8)), row=4, col=1)
                        if f'E1 CHT{cil}' in df.columns:
                            fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E1 CHT{cil}'], name=f"CHT {cil} (ºF)", line=dict(color=cores_cil[cil-1], width=1.8), showlegend=False), row=5, col=1)
                    if l_cht_red is not None: fig_dash.add_hline(y=l_cht_red, line_dash="dash", line_color="#ef4444", row=5, col=1)

                    if 'E1 FPres' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['E1 FPres'], name="Press. Comb. (PSI)", line=dict(color='#06b6d4', width=2)), row=6, col=1, secondary_y=False)
                    if 'E1 OilP' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['E1 OilP'], name="Press. Óleo (PSI)", line=dict(color='#eab308', width=2)), row=6, col=1, secondary_y=True)
                else:
                    fig_dash = make_subplots(rows=6, cols=1, shared_xaxes=True, vertical_spacing=0.03, specs=[[{"secondary_y": True}], [{"secondary_y": False}], [{"secondary_y": False}], [{"secondary_y": False}], [{"secondary_y": False}], [{"secondary_y": False}]], subplot_titles=("1. Altitude MSL (ft) e Velocidade IAS (kt)", "2. Fator de Carga Normal (Força G)", "3. Torque do Motor (lb.ft)", "4. Temperatura Inter-Turbinas - T5 / ITT (ºC)", "5. Rotação do Gerador de Gás - Ng (%)", "6. Rotação da Hélice - Nh (%)"))
                    cores_motores = ['#10b981', '#f59e0b', '#f97316', '#8b5cf6']
                    cores_itt = ['#d97706', '#ef4444', '#ea580c', '#dc2626']
                    cores_ng = ['#9333ea', '#0284c7', '#0d9488', '#ea580c']
                    cores_nh = ['#ca8a04', '#16a34a', '#475569', '#64748b']

                    if 'AltMSL' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['AltMSL'], name="Altitude (ft)", fill='tozeroy', fillcolor='rgba(37, 99, 235, 0.12)', line=dict(color='#2563eb', width=2)), row=1, col=1, secondary_y=False)
                    if 'IAS' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['IAS'], name="Velocidade (kt)", line=dict(color='#0891b2', width=2)), row=1, col=1, secondary_y=True)
                    if 'NormAc' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df['NormAc'], name="Força G", fill='tozeroy', fillcolor='rgba(239, 68, 68, 0.12)', line=dict(color='#ef4444', width=2)), row=2, col=1)
                    if l_g_max is not None: fig_dash.add_hline(y=l_g_max, line_dash="dash", line_color="#ef4444", row=2, col=1)

                    for i_m in range(1, qtd_motores_config + 1):
                        idx_c = (i_m - 1) % 4
                        if f'E{i_m} Torq ft lbs' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E{i_m} Torq ft lbs'], name=f"Tq M{i_m}", line=dict(color=cores_motores[idx_c], width=2)), row=3, col=1)
                        if f'E{i_m} ITT' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E{i_m} ITT'], name=f"T5 M{i_m}", line=dict(color=cores_itt[idx_c], width=2)), row=4, col=1)
                        if f'E{i_m} NG' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E{i_m} NG'], name=f"Ng M{i_m} (%)", line=dict(color=cores_ng[idx_c], width=2)), row=5, col=1)
                        if f'E{i_m} NP %' in df.columns: fig_dash.add_trace(go.Scattergl(x=df['Datetime'], y=df[f'E{i_m} NP %'], name=f"Nh M{i_m} (%)", line=dict(color=cores_nh[idx_c], width=2)), row=6, col=1)

                    if l_tq_red is not None: fig_dash.add_hline(y=l_tq_red, line_dash="dash", line_color="#ef4444", row=3, col=1)
                    if l_itt_red is not None: fig_dash.add_hline(y=l_itt_red, line_dash="dash", line_color="#ef4444", row=4, col=1)
                    if l_ng_red is not None: fig_dash.add_hline(y=l_ng_red, line_dash="dash", line_color="#ef4444", row=5, col=1)
                    if l_nh_red is not None: fig_dash.add_hline(y=l_nh_red, line_dash="dash", line_color="#ef4444", row=6, col=1)

                fig_dash.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], plot_bgcolor=T['plotly_bg'], height=1200, hovermode="x unified", margin=dict(l=15, r=15, t=35, b=15), legend=dict(title="Sensores", orientation="v", yanchor="top", y=1, xanchor="left", x=1.02))
                st.plotly_chart(fig_dash, use_container_width=True)

                st.divider()
                st.markdown("**Observações Manuais de Inspetoria**")
                obs_graf_tmp_manual = st.text_area("Escreva o seu parecer manual aqui:", key='k_graf_manual')
                if st.button("SALVAR COMENTÁRIO MANUAL", key="b_graf_manual"):
                    st.session_state.obs_graficos = obs_graf_tmp_manual
                    st.session_state["_sync_solo_ia"] = True
                    st.rerun()

            with aba_manobras:
                c_m1, c_m2 = st.columns(2)
                with c_m1:
                    st.markdown("#### Diagnóstico de Aproximação e Toque (Landing)")
                    if 'IAS' in df.columns and 'AltMSL' in df.columns and not voo_ativo.empty:
                        fase_final = voo_ativo.tail(60)
                        pico_g_pouso = fase_final['NormAc'].max()
                        vel_aprox = fase_final['IAS'].mean()
                        if e_pistao:
                            st.info(f"**Velocidade Média na Final:** `{vel_aprox:.1f} kt` (Arco Branco T-25M: `55 – 62 kt` | Flape: `105 kt`)")
                            if 'Latitude' in fase_final.columns and 'Longitude' in fase_final.columns:
                                r_toque = fase_final.iloc[-1]
                                if pd.notna(r_toque.get('Latitude')) and pd.notna(r_toque.get('Longitude')):
                                    st.caption(f"Coordenadas do Toque: `{r_toque['Latitude']:.5f}, {r_toque['Longitude']:.5f}` | Elevação GPS: `{r_toque.get('AltMSL', 0):.0f} ft`")
                        else:
                            st.info(f"**Velocidade Média na Final:** `{vel_aprox:.1f} kt` (Limite Flape Pouso T-27M: `148 kt`)")
                        if pico_g_pouso > 2.0: st.error(f"**Pouso Brusco / Excedência Flape Baixado (>2.0G):** Pico de `{pico_g_pouso:.2f} G` registrado.")
                        elif pico_g_pouso > 1.5: st.warning(f"**Pouso Firme:** Pico de `{pico_g_pouso:.2f} G` na pista.")
                        else: st.success(f"**Pouso Suave:** Toque estabilizado em `{pico_g_pouso:.2f} G`.")
                with c_m2:
                    st.markdown("#### Detector de Manobras Acrobáticas / Atitudes Extremas")
                    if 'Pitch' in df.columns and 'Roll' in df.columns:
                        df_acro = df[(df['Pitch'] > 45) | (df['Pitch'] < -45) | (df['Roll'] > 60) | (df['Roll'] < -60)]
                        if not df_acro.empty:
                            st.markdown(f"**Registros de elevada atitude (Pitch > 45º ou Roll > 60º):** `{len(df_acro)}` amostras.")
                            colunas_acro = ['Lcl Time', 'AltMSL', 'IAS', 'Pitch', 'Roll', 'NormAc']
                            if e_pistao:
                                colunas_acro.extend(['E1 RPM', 'E1 MAP', 'E1 EGT_Max', 'E1 CHT_Max'])
                            else:
                                for j in range(1, qtd_motores_config + 1): colunas_acro.extend([f'E{j} Torq ft lbs', f'E{j} ITT', f'E{j} NG', f'E{j} NP %'])
                            colunas_acro = [c for c in colunas_acro if c in df.columns]
                            exibir_tabela_grande(df_acro.sort_values(by='NormAc', ascending=False).head(20)[colunas_acro].copy())
                        else:
                            st.info("Voo nivelado / sem manobras de grande inclinação detectadas.")

                st.divider()
                st.markdown("#### Perfil Espacial 3D Colorido por Velocidade (IAS)")
                if not voo_ativo.empty and 'Latitude' in voo_ativo.columns and 'Longitude' in voo_ativo.columns:
                    df_3d = voo_ativo.dropna(subset=['Latitude', 'Longitude', 'AltMSL'])
                    fig_3d_temp = go.Figure(data=[go.Scatter3d(x=df_3d['Longitude'], y=df_3d['Latitude'], z=df_3d['AltMSL'], mode='lines', line=dict(color=df_3d['IAS'], colorscale='Turbo', width=4, colorbar=dict(title="IAS (kt)", len=0.5, x=1.05)))])
                    fig_3d_temp.update_layout(template=T['plotly_template'], paper_bgcolor=T['plotly_bg'], height=600, margin=dict(l=0, r=0, b=0, t=20), scene=dict(aspectmode='auto'))
                    st.plotly_chart(fig_3d_temp, use_container_width=True)

                st.divider()
                st.markdown("**Observações - Envelope de Manobras e Pouso**")
                obs_manob_tmp = st.text_area("Escreva aqui:", value=st.session_state.obs_manobras, key='k_manob')
                if st.button("SALVAR COMENTÁRIO", key="b_manob"):
                    st.session_state.obs_manobras = obs_manob_tmp
                    st.success("Salvo com sucesso.")

            with aba_relatorio:
                st.markdown("#### Consolidação do Relatório Técnico de Telemetria (RTT)")

                col_t1, col_t2, col_t3, col_t4, col_t5 = st.columns(5)
                with col_t1: temp_ac = st.text_input("Acionamento:", tempos.get('acionamento', '-'))
                with col_t2: temp_dec = st.text_input("Decolagem:", tempos.get('decolagem', '-'))
                with col_t3: temp_pou = st.text_input("Pouso:", tempos.get('pouso', '-'))
                with col_t4: temp_cor = st.text_input("Corte:", tempos.get('corte', '-'))
                with col_t5: temp_voo = st.text_input("Tempo de Voo:", tempos.get('t_voo', '-'))
                tempos_editados = {'acionamento': temp_ac, 'decolagem': temp_dec, 'pouso': temp_pou, 'corte': temp_cor, 't_voo': temp_voo}

                alertas_txt = st.text_area("Registro de Alertas e Excedências (Injetado na Tabela 1 do Word):", value="\n".join(alertas), height=110)

                st.divider()
                st.markdown(f"""
                <div style="background: {T['bg_card_grad']}; border: 1px solid {T['accent']}; border-left: 5px solid {T['accent']}; border-radius: 10px; padding: 16px 20px; margin-bottom: 12px;">
                    <div style="font-size: 14px; font-weight: 700; color: {T['accent']};">Inteligência Artificial de Análise de Voo e Performance ({projeto_atual})</div>
                    <div style="font-size: 12.5px; color: {T['txt_sec']}; margin-top: 4px;">Gera automaticamente a análise técnica detalhada do perfil de voo, comportamento aerodinâmico/estrutural da aeronave e performance termodinâmica e mecânica do motor.</div>
                </div>
                """, unsafe_allow_html=True)

                if st.button("GERAR ANÁLISE TÉCNICA COMPLETA DO VOO COM IA", key="btn_ia_solo_rel", use_container_width=True):
                    def _safe(df_ref, col, fn="max", fmt="{:.1f}"):
                        if col not in df_ref.columns:
                            return "N/D"
                        s = df_ref[col].dropna()
                        if s.empty:
                            return "N/D"
                        if fn == "max": val = s.max()
                        elif fn == "min": val = s.min()
                        elif fn == "mean": val = s.mean()
                        elif fn == "p95": val = s.quantile(0.95)
                        elif fn == "std": val = s.std()
                        else: val = s.max()
                        return fmt.format(val)

                    df_voo = voo_ativo if not voo_ativo.empty else df
                    if e_pistao:
                        df_mot = df[df['E1 RPM'] > 500] if ('E1 RPM' in df.columns and (df['E1 RPM'] > 500).any()) else df_voo
                    else:
                        df_mot = df[df['E1 NG'] > 50] if 'E1 NG' in df.columns else df_voo

                    seg_g3 = int((df_voo['NormAc'] >= 3.0).sum()) if 'NormAc' in df_voo.columns else 0
                    seg_g4 = int((df_voo['NormAc'] >= 4.0).sum()) if 'NormAc' in df_voo.columns else 0
                    if 'NormAc' in df_voo.columns and not df_voo.empty:
                        inv = df_voo['NormAc'] < -0.15
                        seg_inv_max = int(inv.groupby((~inv).cumsum()).sum().max())
                    else:
                        seg_inv_max = 0

                    amostras_acro = 0
                    if 'Pitch' in df_voo.columns and 'Roll' in df_voo.columns:
                        amostras_acro = int(((df_voo['Pitch'].abs() > 45) | (df_voo['Roll'].abs() > 60)).sum())

                    fase_final = df_voo.tail(60) if not df_voo.empty else df
                    ias_final = _safe(fase_final, 'IAS', 'mean', '{:.1f}')
                    g_pouso = _safe(fase_final, 'NormAc', 'max', '{:.2f}')

                    def _snap_pico(df_ref, col, cols_extra):
                        if col not in df_ref.columns or df_ref[col].dropna().empty:
                            return "N/D"
                        r = df_ref.loc[df_ref[col].idxmax()]
                        t_s = r['Datetime'].strftime('%H:%M:%S') if pd.notna(r.get('Datetime')) else "N/D"
                        partes_s = [f"{r[col]:.1f} às {t_s}"]
                        for lbl_e, c_e, f_e in cols_extra:
                            if c_e in df_ref.columns and pd.notna(r.get(c_e)):
                                partes_s.append(f"{lbl_e}={f_e.format(r[c_e])}")
                        return " | ".join(partes_s)

                    def _margem_s(val_num, lim_val, unid):
                        if lim_val is None or pd.isna(val_num):
                            return "N/D"
                        dif = lim_val - val_num
                        if dif >= 0:
                            return f"margem residual de {dif:.1f} {unid} abaixo de {lim_val}"
                        return f"EXCEDÊNCIA de +{abs(dif):.1f} {unid} acima de {lim_val}"

                    pico_tq = df['E1 Torq ft lbs'].max() if 'E1 Torq ft lbs' in df.columns else 0
                    pico_itt = df['E1 ITT'].max() if 'E1 ITT' in df.columns else 0
                    pico_ng = df['E1 NG'].max() if 'E1 NG' in df.columns else 0
                    pico_nh = df['E1 NP %'].max() if 'E1 NP %' in df.columns else 0

                    snap_tq_max = _snap_pico(df_voo, 'E1 Torq ft lbs', [('T5', 'E1 ITT', '{:.0f} ºC'), ('Ng', 'E1 NG', '{:.1f}%'), ('Alt', 'AltMSL', '{:.0f} ft'), ('IAS', 'IAS', '{:.0f} kt')])
                    snap_itt_max = _snap_pico(df_voo, 'E1 ITT', [('Torque', 'E1 Torq ft lbs', '{:.0f} lb.ft'), ('Ng', 'E1 NG', '{:.1f}%'), ('Alt', 'AltMSL', '{:.0f} ft'), ('IAS', 'IAS', '{:.0f} kt')])
                    snap_g_max = _snap_pico(df_voo, 'NormAc', [('Alt', 'AltMSL', '{:.0f} ft'), ('IAS', 'IAS', '{:.0f} kt'), ('Pitch', 'Pitch', '{:+.1f}º'), ('Roll', 'Roll', '{:+.1f}º')])

                    pico_rpm_c = df['E1 RPM'].max() if 'E1 RPM' in df.columns else 0
                    pico_map_c = df['E1 MAP'].max() if 'E1 MAP' in df.columns else 0
                    pico_cht_c = df['E1 CHT_Max'].max() if 'E1 CHT_Max' in df.columns else 0
                    pico_egt_c = df['E1 EGT_Max'].max() if 'E1 EGT_Max' in df.columns else 0
                    spread_egt_c = df_voo['E1 EGT_Spread'].max() if ('E1 EGT_Spread' in df_voo.columns and not df_voo['E1 EGT_Spread'].dropna().empty) else 0

                    ias_toque_inst = _safe(df_voo.tail(1), 'IAS', 'min', '{:.0f}') if not df_voo.empty else "N/D"
                    # Veredito explícito de Linha Vermelha para blindar a IA contra autocontradição
                    alertas_red = [a for a in alertas if ("LINHA VERMELHA" in a or "[CRÍTICO]" in a)]
                    alertas_yel = [a for a in alertas if "[ALERTA]" in a and a not in alertas_red]
                    if alertas_red:
                        veredito_red_ia = f"HOUVE {len(alertas_red)} VIOLAÇÃO(ÕES) CRÍTICA(S) / DE LINHA VERMELHA (É PROIBIDO escrever 'nenhum parâmetro ultrapassou a red line' ou 'dentro dos limites')."
                    elif alertas_yel:
                        veredito_red_ia = f"NÃO houve violação de Linha Vermelha, porém houve {len(alertas_yel)} incursão(ões) em Arco Amarelo."
                    else:
                        veredito_red_ia = "NENHUMA violação de Arco Amarelo ou Linha Vermelha detectada em todo o voo."

                    with st.spinner("Processando análise de excelência do perfil de voo, célula e motor..."):
                        try:
                            texto_alertas = "\n".join([f"- {a}" for a in alertas]) if alertas else "- Nenhuma excedência de arco amarelo ou vermelho registrada."

                            if e_pistao:
                                tem_pane_p = bool(analise_6egt and analise_6egt.get("tem_pane"))
                                r_last_v = df_voo.iloc[-1] if not df_voo.empty else df.iloc[-1]
                                coord_pouso = f"{r_last_v['Latitude']:.5f}, {r_last_v['Longitude']:.5f} ({r_last_v.get('AltMSL', 0):.0f} ft)" if pd.notna(r_last_v.get('Latitude')) else "N/D"

                                # Eventos distintos de Overspeed RPM (> l_rpm_red)
                                bloco_overspeed = "- Nenhum evento de overspeed de RPM acima da Linha Vermelha."
                                if l_rpm_red is not None and 'E1 RPM' in df.columns:
                                    df_os = df[df['E1 RPM'] > l_rpm_red].copy()
                                    if not df_os.empty:
                                        gaps_os = df_os['Datetime'].diff().dt.total_seconds().fillna(0) > 20
                                        df_os['_grp'] = gaps_os.cumsum()
                                        picos_os = [g_os.loc[g_os['E1 RPM'].idxmax()] for _, g_os in df_os.groupby('_grp')]
                                        top_os = sorted(picos_os, key=lambda r: float(r['E1 RPM']), reverse=True)[:5]
                                        top_os.sort(key=lambda r: r['Datetime'])
                                        evs_os = [f"  * Total de eventos distintos acima de {l_rpm_red:.0f} RPM: {len(picos_os)} (principais picos):"]
                                        for rmx in top_os:
                                            evs_os.append(
                                                f"  * {rmx['Datetime'].strftime('%H:%M:%S')}: {rmx['E1 RPM']:.1f} RPM (+{rmx['E1 RPM'] - l_rpm_red:.1f}) | Alt {rmx.get('AltMSL', 0):.0f} ft | IAS {rmx.get('IAS', 0):.0f} kt | MAP {rmx.get('E1 MAP', 0):.1f} inHg"
                                            )
                                        bloco_overspeed = "\n".join(evs_os)

                                info_vspd_pane = "N/D"
                                if tem_pane_p and not analise_6egt["df_pane"].empty and 'VSpd' in analise_6egt["df_pane"].columns:
                                    vp_s = analise_6egt["df_pane"]['VSpd'].dropna()
                                    if not vp_s.empty:
                                        info_vspd_pane = f"{vp_s.max():+.0f} / {vp_s.min():+.0f} / {vp_s.mean():+.0f} fpm"

                                info_pos_pouso = "- Sem registros de marcha lenta pós-pouso."
                                if analise_6egt and not analise_6egt["df_pos_pouso"].empty:
                                    dpp = analise_6egt["df_pos_pouso"]
                                    egts_pp = " | ".join([f"EGT{c}={dpp[f'E1 EGT{c}'].mean():.0f}ºF" for c in range(1, 7) if f'E1 EGT{c}' in dpp.columns])
                                    chts_pp = " | ".join([f"CHT{c}={dpp[f'E1 CHT{c}'].mean():.0f}ºF" for c in range(1, 7) if f'E1 CHT{c}' in dpp.columns])
                                    info_pos_pouso = f"- Marcha Lenta Pós-Pouso (RPM médio {dpp['E1 RPM'].mean():.0f}): EGTs [{egts_pp}] | CHTs [{chts_pp}]"

                                # === TABELAS 100% DETERMINÍSTICAS DO T-25M ===
                                tab_p1 = f"""| Parâmetro | Valor Registrado |
| :--- | :--- |
| Acionamento / Decolagem / Pouso / Corte | {tempos.get('acionamento', 'N/D')} / {tempos.get('decolagem', 'N/D')} / {tempos.get('pouso', 'N/D')} / {tempos.get('corte', 'N/D')} |
| Tempo Efetivo de Voo | {tempos.get('t_voo', 'N/D')} |
| Altitude MSL Média / Máxima (ft) | {_safe(df_voo, 'AltMSL', 'mean', '{:.0f}')} / {_safe(df_voo, 'AltMSL', 'max', '{:.0f}')} |
| Velocidade IAS Média / P95 / Máxima (kt) | {_safe(df_voo, 'IAS', 'mean', '{:.1f}')} / {_safe(df_voo, 'IAS', 'p95', '{:.1f}')} / {_safe(df_voo, 'IAS', 'max', '{:.1f}')} |
| Coordenadas e Elevação do Pouso | {coord_pouso} |"""
                                if tem_pane_p and info_vspd_pane != "N/D":
                                    tab_p1 += f"\n| VSpd na Fase da Pane (Subida / Descida / Média) | {info_vspd_pane} |"

                                tab_p2 = f"""| Parâmetro | Mínimo | Média | Máximo | Referência |
| :--- | :--- | :--- | :--- | :--- |
| Força G (NormAc) | {min_g:.2f} G | {_safe(df_voo, 'NormAc', 'mean', '{:.2f}')} G | {max_g:.2f} G | {l_g_min}G a +{l_g_max}G |
| Arfagem - Pitch (º) | {_safe(df_voo, 'Pitch', 'min', '{:.1f}')} | - | {_safe(df_voo, 'Pitch', 'max', '{:.1f}')} | Atitudes elevadas: {amostras_acro} amostras |
| Rolagem - Roll (º) | {_safe(df_voo, 'Roll', 'min', '{:.1f}')} | - | {_safe(df_voo, 'Roll', 'max', '{:.1f}')} | Voo invertido (<-0.15G): {seg_inv_max}s |
| Pouso (IAS Toque / IAS Final 60s / Pico G) | {ias_toque_inst} kt | {ias_final} kt | {g_pouso} G | Arco Branco: 55–62 kt |"""

                                tab_p3_glob = f"""| Parâmetro | Média | P95 | Máximo | Oscilação (Std) | Red Line |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Rotação do Motor - RPM | {_safe(df_voo, 'E1 RPM', 'mean', '{:.0f}')} | {_safe(df_voo, 'E1 RPM', 'p95', '{:.0f}')} | {pico_rpm_c:.1f} | {_safe(df_voo, 'E1 RPM', 'std', '{:.0f}')} | {l_rpm_red} |
| Pressão de Admissão - MAP (inHg) | {_safe(df_voo, 'E1 MAP', 'mean', '{:.1f}')} | {_safe(df_voo, 'E1 MAP', 'p95', '{:.1f}')} | {pico_map_c:.1f} | {_safe(df_voo, 'E1 MAP', 'std', '{:.1f}')} | {l_map_red} |
| CHT Máximo dos 6 Cilindros (ºF) | {_safe(df_voo, 'E1 CHT_Max', 'mean', '{:.0f}')} | {_safe(df_voo, 'E1 CHT_Max', 'p95', '{:.0f}')} | {pico_cht_c:.1f} | {_safe(df_voo, 'E1 CHT_Max', 'std', '{:.1f}')} | {l_cht_red} |
| EGT Máximo dos 6 Cilindros (ºF) | {_safe(df_voo, 'E1 EGT_Max', 'mean', '{:.0f}')} | {_safe(df_voo, 'E1 EGT_Max', 'p95', '{:.0f}')} | {pico_egt_c:.1f} | - | {l_egt_red} |"""

                                if tem_pane_p and analise_6egt is not None:
                                    linhas_md_6c = [
                                        "| Cilindro (Banco) | EGT Normal Méd/Máx (ºF) | EGT Pane Mín/Méd/Máx (ºF) | CHT Normal Méd/Máx (ºF) | CHT Pane Mín/Máx (ºF) | Diagnóstico na Fase da Pane |",
                                        "| :--- | :--- | :--- | :--- | :--- | :--- |"
                                    ]
                                    for _, r_c6 in analise_6egt["df_resumo_cils"].iterrows():
                                        nome_c6 = str(r_c6["Cilindro"])
                                        if nome_c6.startswith("Cilindro "):
                                            n_num = int(nome_c6.split()[-1])
                                            nome_c6 = f"Cilindro {n_num} ({'Esq.' if n_num % 2 == 0 else 'Dir.'})"
                                        linhas_md_6c.append(
                                            f"| {nome_c6} | {r_c6['EGT Normal Méd/Máx (ºF)']} | {r_c6['EGT Pane Mín/Méd/Máx (ºF)']} | {r_c6['CHT Normal Méd/Máx (ºF)']} | {r_c6['CHT Pane Mín/Máx (ºF)']} | {r_c6['Diagnóstico Automático']} |"
                                        )
                                    tab_p3_cils = "\n".join(linhas_md_6c)
                                else:
                                    linhas_md_6c = [
                                        "| Cilindro (Banco) | EGT Mín Voo (ºF) | EGT Média (ºF) | EGT Máxima (ºF) | CHT Média (ºF) | CHT Máxima (ºF) |",
                                        "| :--- | :--- | :--- | :--- | :--- | :--- |"
                                    ]
                                    for cil in range(1, 7):
                                        b_lbl = "Esq." if cil % 2 == 0 else "Dir."
                                        linhas_md_6c.append(
                                            f"| Cilindro {cil} ({b_lbl}) | {_safe(df_voo, f'E1 EGT{cil}', 'min', '{:.1f}')} | {_safe(df_voo, f'E1 EGT{cil}', 'mean', '{:.1f}')} | {_safe(df_voo, f'E1 EGT{cil}', 'max', '{:.1f}')} | {_safe(df_voo, f'E1 CHT{cil}', 'mean', '{:.1f}')} | {_safe(df_voo, f'E1 CHT{cil}', 'max', '{:.1f}')} |"
                                        )
                                    linhas_md_6c.append(
                                        f"| Spread EGT (Máx-Mín) | {_safe(df_voo, 'E1 EGT_Spread', 'min', '{:.1f}')} | {_safe(df_voo, 'E1 EGT_Spread', 'mean', '{:.1f}')} | {spread_egt_c:.1f} | - | - |"
                                    )
                                    tab_p3_cils = "\n".join(linhas_md_6c)

                                tab_p4 = f"""| Parâmetro | Mínimo | Média | Máximo | Faixa / Limite |
| :--- | :--- | :--- | :--- | :--- |
| Temperatura do Óleo - OilT (ºF) | - | {_safe(df_mot, 'E1 OilT', 'mean', '{:.0f}')} | {_safe(df_mot, 'E1 OilT', 'max', '{:.1f}')} | {l_oilt_min} a {l_oilt_red} ºF |
| Pressão do Óleo - OilP (PSI) | {_safe(df_mot_estab_p, 'E1 OilP', 'min', '{:.0f}')} | {_safe(df_mot_estab_p, 'E1 OilP', 'mean', '{:.0f}')} | {_safe(df_mot_estab_p, 'E1 OilP', 'max', '{:.0f}')} | {l_oilp_min} a {l_oilp_red} PSI |
| Pressão de Combustível - FPres (PSI) | {_safe(df_voo, 'E1 FPres', 'min', '{:.1f}')} | {_safe(df_voo, 'E1 FPres', 'mean', '{:.1f}')} | {_safe(df_mot, 'E1 FPres', 'max', '{:.1f}')} | 7.5 a 9.75 PSI (RPM Máx) |
| Tensão do Barramento (Volts) | {_safe(df_mot_estab_p, 'bus1volts', 'min', '{:.1f}')} | {_safe(df_mot_estab_p, 'bus1volts', 'mean', '{:.1f}')} | {_safe(df_mot_estab_p, 'bus1volts', 'max', '{:.1f}')} | Mín {l_volt_min} V |"""

                                if tem_pane_p and analise_6egt is not None and not analise_6egt["df_marcos"].empty:
                                    linhas_md_m = [
                                        "| Hora | Marco / Evento | Alt (ft) | IAS (kt) | RPM | MAP | FPres | EGT4 / EGT5 / EGT6 (ºF) | Spread |",
                                        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |"
                                    ]
                                    for _, rm5 in analise_6egt["df_marcos"].iterrows():
                                        eg_dest = f"{rm5.get('EGT4','-')} / {rm5.get('EGT5','-')} / {rm5.get('EGT6','-')}"
                                        linhas_md_m.append(
                                            f"| {rm5['Hora']} | {rm5['Marco / Evento']} | {rm5['Alt (ft)']} | {rm5['IAS (kt)']} | {rm5['RPM']} | {rm5['MAP']} | {rm5['FPres']} | {eg_dest} | {rm5['Spread']} |"
                                        )
                                    tab_p5 = "\n".join(linhas_md_m)
                                    tit_p5 = "## 5. CRONOLOGIA DA ANOMALIA, EXCEDÊNCIAS E CONCLUSÕES TÉCNICAS"
                                else:
                                    tab_p5 = ""
                                    tit_p5 = "## 5. AUDITORIA DE EXCEDÊNCIAS, MARGENS OPERACIONAIS E CONCLUSÕES TÉCNICAS"

                                prompt = f"""
Todas as tabelas numéricas do voo do {projeto_atual} (Motor Boxer Lycoming IO-540-K1D5 — 6 Cilindros: Banco Esquerdo = pares 2, 4, 6; Banco Direito = ímpares 1, 3, 5) já foram geradas em Python com 100% de precisão e serão inseridas automaticamente pelo sistema.
Sua função é escrever EXCLUSIVAMENTE a análise técnica de engenharia dentro das 6 tags abaixo. NÃO gere tabelas Markdown (`|...|`) e NÃO crie títulos `#`.

=== VEREDITO E EXCEDÊNCIAS PRÉ-AUDITADAS ===
- VEREDITO: {veredito_red_ia}
{texto_alertas}
- Ocorrências de Overspeed RPM (> {l_rpm_red} RPM):
{bloco_overspeed}
{info_pos_pouso}

[TABELA 1 — PERFIL E POUSO]
{tab_p1}
[TABELA 2 — ATITUDES E FORÇA G]
{tab_p2}
Pico G acoplado: {snap_g_max}
[TABELA 3.1 — MOTOR GLOBAL]
{tab_p3_glob}
Margens: RPM {_margem_s(pico_rpm_c, l_rpm_red, 'RPM')} | MAP {_margem_s(pico_map_c, l_map_red, 'inHg')} | CHT {_margem_s(pico_cht_c, l_cht_red, 'ºF')}
[TABELA 3.2 — 6 CILINDROS]
{tab_p3_cils}
[TABELA 4 — LUBRIFICAÇÃO, COMBUSTÍVEL E ELÉTRICA]
{tab_p4}
[TABELA 5 — CRONOLOGIA DA ANOMALIA]
{tab_p5 if tab_p5 else "Sem anomalia de assimetria de EGT."}

=== REGRAS RÍGIDAS ===
- Em motor a pistão aspirado (IO-540), maior altitude REDUZ a pressão máxima de admissão (MAP) disponível; overspeed de RPM decorre de transientes de manobra/picada/governador.
- Se Voo invertido = 0s e G mínimo > 0G, NÃO fale em "voo invertido".
- NUNCA mencione nomes de tags (`[[SEC1]]`, etc.), NÃO use separador de milhar com espaço (escreva `5000 ft`, não `5 000 ft`) e NÃO mencione manutenção (nem mesmo para dizer "sem necessidade de manutenção").
- Retorne EXCLUSIVAMENTE estas 6 tags preenchidas, respeitando RIGOROSAMENTE o assunto de cada tabela correspondente (1 parágrafo denso em `[[SINTESE]]`, 2 a 3 tópicos `* **Rótulo Real:** ...` em `[[SEC1]]`..`[[SEC4]]` e 3 a 4 tópicos conclusivos em `[[SEC5]]`):

[[SINTESE]]
(Parágrafo executivo global: veredito técnico das duas violações críticas, confirmação de perda real de combustão vs. sonda, persistência no solo e integridade de lubrificação/elétrica.)

[[SEC1]]
(Comente EXCLUSIVAMENTE a Tabela 1 — Cronologia, Perfil de Voo e Pouso: duração da missão, perfil de Altitude MSL e IAS, VSpd na fase da pane e coordenadas/elevação do toque.)

[[SEC2]]
(Comente EXCLUSIVAMENTE a Tabela 2 — Atitudes, Envelope G e Toque: carga G máxima acoplada, amplitude de Pitch/Roll sem voo invertido sustentado, IAS média na final vs. IAS no toque e pico G no toque.)

[[SEC3]]
(Comente EXCLUSIVAMENTE as Tabelas 3.1 e 3.2 — Motor IO-540 e 6 Cilindros: overspeed de RPM e margem de MAP/CHT, cruzamento EGT × CHT no cilindro afetado descartando erro de sonda, distribuição por banco Esquerdo 2-4-6 vs. Direito 1-3-5 e sobrecarga térmica relativa no cilindro mais quente.)

[[SEC4]]
(Comente EXCLUSIVAMENTE a Tabela 4 — Lubrificação, Combustível e Elétrica: OilT, OilP estabilizada, comportamento de FPres em voo/baixa potência e estabilidade do barramento elétrico.)

[[SEC5]]
(Comente EXCLUSIVAMENTE a Tabela 5 — Cronologia da Anomalia e Conclusões: sequência causal de início da pane até o toque, persistência na marcha lenta pós-pouso, auditoria de todas as excedências e conclusão técnica final.)
"""
                                resp_s_raw = gerar_texto_ia(prompt)
                                fb_sec5 = "\n".join([f"* {c}" for c in analise_6egt["conclusoes"]]) if analise_6egt else "* **Auditoria:** Parâmetros consolidados conforme tabelas acima."
                                sec_s = extrair_secoes_ia(resp_s_raw, ["SINTESE", "SEC1", "SEC2", "SEC3", "SEC4", "SEC5"], fallbacks={
                                    "SINTESE": f"Voo do {projeto_atual} com duração efetiva de {tempos.get('t_voo', 'N/D')}. {veredito_red_ia}",
                                    "SEC5": fb_sec5
                                })
                                bloco_t5_out = f"{tab_p5}\n\n" if tab_p5 else ""
                                texto_ia_solo = f"""# ANÁLISE TÉCNICA DETALHADA DE VOO E PERFORMANCE - T-25M (PISTÃO)
## SÍNTESE EXECUTIVA E DIAGNÓSTICO PRINCIPAL
{sec_s['SINTESE']}

## 1. CRONOLOGIA, PERFIL DE VOO E LOCAL DO POUSO
{tab_p1}

{sec_s['SEC1']}

## 2. ATITUDES, ENVELOPE ESTRUTURAL (FORÇA G) E TOQUE
{tab_p2}

{sec_s['SEC2']}

## 3. PERFORMANCE DO MOTOR LYCOMING IO-540 E DOS 6 CILINDROS
{tab_p3_glob}

{tab_p3_cils}

{sec_s['SEC3']}

## 4. LUBRIFICAÇÃO, COMBUSTÍVEL E SISTEMA ELÉTRICO (EM REGIME)
{tab_p4}

{sec_s['SEC4']}

{tit_p5}
{bloco_t5_out}{sec_s['SEC5']}"""
                            else:
                                # === TABELAS 100% DETERMINÍSTICAS DO T-27M (TURBINA) ===
                                tab_t1 = f"""| Parâmetro | Valor Registrado |
| :--- | :--- |
| Acionamento / Decolagem / Pouso / Corte | {tempos.get('acionamento', 'N/D')} / {tempos.get('decolagem', 'N/D')} / {tempos.get('pouso', 'N/D')} / {tempos.get('corte', 'N/D')} |
| Tempo Efetivo de Voo | {tempos.get('t_voo', 'N/D')} |
| Altitude MSL Média / Máxima (ft) | {_safe(df_voo, 'AltMSL', 'mean', '{:.0f}')} / {_safe(df_voo, 'AltMSL', 'max', '{:.0f}')} |
| Velocidade IAS Média / P95 / Máxima (kt) | {_safe(df_voo, 'IAS', 'mean', '{:.1f}')} / {_safe(df_voo, 'IAS', 'p95', '{:.1f}')} / {_safe(df_voo, 'IAS', 'max', '{:.1f}')} |"""

                                tab_t2 = f"""| Parâmetro | Mínimo | Média | Máximo | Referência |
| :--- | :--- | :--- | :--- | :--- |
| Força G (NormAc) | {min_g:.2f} G | {_safe(df_voo, 'NormAc', 'mean', '{:.2f}')} G | {max_g:.2f} G | {l_g_min}G a +{l_g_max}G |
| Arfagem - Pitch (º) | {_safe(df_voo, 'Pitch', 'min', '{:.1f}')} | - | {_safe(df_voo, 'Pitch', 'max', '{:.1f}')} | Atitudes elevadas: {amostras_acro} amostras |
| Rolagem - Roll (º) | {_safe(df_voo, 'Roll', 'min', '{:.1f}')} | - | {_safe(df_voo, 'Roll', 'max', '{:.1f}')} | Voo invertido (<-0.15G): {seg_inv_max}s |
| Pouso (IAS Final 60s / Pico G Toque) | {ias_toque_inst} kt | {ias_final} kt | {g_pouso} G | Limite Flape: 148 kt |"""

                                tab_t3 = f"""| Parâmetro | Média | P95 | Máximo | Oscilação (Std) | Red Line |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Torque (lb.ft) | {_safe(df_voo, 'E1 Torq ft lbs', 'mean', '{:.0f}')} | {_safe(df_voo, 'E1 Torq ft lbs', 'p95', '{:.0f}')} | {pico_tq:.0f} | {_safe(df_voo, 'E1 Torq ft lbs', 'std', '{:.0f}')} | {l_tq_red} |
| Temperatura T5 / ITT (ºC) | {_safe(df_voo, 'E1 ITT', 'mean', '{:.0f}')} | {_safe(df_voo, 'E1 ITT', 'p95', '{:.0f}')} | {pico_itt:.0f} | {_safe(df_voo, 'E1 ITT', 'std', '{:.1f}')} | {l_itt_red} |
| Gerador de Gás Ng (%) | {_safe(df_voo, 'E1 NG', 'mean', '{:.1f}')} | {_safe(df_voo, 'E1 NG', 'p95', '{:.1f}')} | {pico_ng:.1f} | {_safe(df_voo, 'E1 NG', 'std', '{:.2f}')} | {l_ng_red} |
| Rotação da Hélice Nh (%) | {_safe(df_voo, 'E1 NP %', 'mean', '{:.1f}')} | {_safe(df_voo, 'E1 NP %', 'p95', '{:.1f}')} | {pico_nh:.1f} | {_safe(df_voo, 'E1 NP %', 'std', '{:.2f}')} | {l_nh_red} |"""

                                tab_t4 = f"""| Parâmetro | Mínimo | Média | Máximo | Faixa / Limite |
| :--- | :--- | :--- | :--- | :--- |
| Temperatura do Óleo - OilT (ºC) | - | {_safe(df_mot, 'E1 OilT_Celsius', 'mean', '{:.0f}')} | {_safe(df_mot, 'E1 OilT_Celsius', 'max', '{:.0f}')} | Máx {l_oilt_red} ºC |
| Pressão do Óleo - OilP (PSI) | {_safe(df_mot, 'E1 OilP', 'min', '{:.0f}')} | {_safe(df_mot, 'E1 OilP', 'mean', '{:.0f}')} | {_safe(df_mot, 'E1 OilP', 'max', '{:.0f}')} | {l_oilp_min} a {l_oilp_red} PSI |"""

                                # Tabela 5: Excedências determinísticas parseadas de alertas
                                if alertas:
                                    linhas_t5 = [
                                        "| Evento / Excedência | Severidade | Horário | Altitude | Velocidade | Condição |",
                                        "| :--- | :--- | :--- | :--- | :--- | :--- |"
                                    ]
                                    for al_s in alertas:
                                        sev_s = "Linha Vermelha" if ("[CRÍTICO]" in al_s or "LINHA VERMELHA" in al_s) else "Arco Amarelo"
                                        m_ev = re.match(r'^\[[^\]]+\]\s*(.*?)(?:\s*->\s*Ocorrência às\s*(\S+)\s*\|\s*Alt:\s*([^|]+)\|\s*Vel:\s*(.+))?$', al_s.strip())
                                        if m_ev:
                                            ev_nome = m_ev.group(1).strip()
                                            hr_s = (m_ev.group(2) or "-").strip()
                                            alt_s = (m_ev.group(3) or "-").strip()
                                            vel_s = (m_ev.group(4) or "-").strip()
                                            cond_s = "Solo" if vel_s.startswith("0 ") else ("Em Voo" if vel_s != "-" else "-")
                                        else:
                                            ev_nome, hr_s, alt_s, vel_s, cond_s = al_s, "-", "-", "-", "-"
                                        linhas_t5.append(f"| {ev_nome} | {sev_s} | {hr_s} | {alt_s} | {vel_s} | {cond_s} |")
                                    tab_t5 = "\n".join(linhas_t5)
                                else:
                                    tab_t5 = "| Evento / Excedência | Severidade | Condição |\n| :--- | :--- | :--- |\n| Nenhuma excedência registrada | Nominal (Arco Verde) | Todo o voo dentro dos limites |"

                                prompt = f"""
Todas as 5 tabelas técnicas do voo solo ({projeto_atual}) já foram geradas em Python com 100% de precisão e serão inseridas automaticamente pelo sistema.
Sua função é escrever EXCLUSIVAMENTE a interpretação técnica de engenharia dentro das 6 tags exatas abaixo. NÃO gere tabelas Markdown (`|...|`) e NÃO crie títulos `#`.

=== VEREDITO DE AUDITORIA (INVIOLÁVEL — ZERO CONTRADIÇÃO) ===
- VEREDITO: {veredito_red_ia}
{texto_alertas}

[TABELA 1 — PERFIL]
{tab_t1}
[TABELA 2 — CÉLULA E POUSO]
{tab_t2}
Pico G acoplado: {snap_g_max} | Exposição G: {seg_g3} amostras >= +3.0G | {seg_g4} amostras >= +4.0G
[TABELA 3 — MOTOR 1]
{tab_t3}
Margens: Torque {_margem_s(pico_tq, l_tq_red, 'lb.ft')} | T5 {_margem_s(pico_itt, l_itt_red, 'ºC')} | Ng {_margem_s(pico_ng, l_ng_red, '%')} | Nh {_margem_s(pico_nh, l_nh_red, '%')}
Acoplamento Pico Torque: {snap_tq_max} | Acoplamento Pico T5: {snap_itt_max}
[TABELA 4 — LUBRIFICAÇÃO]
{tab_t4}
[TABELA 5 — EXCEDÊNCIAS]
{tab_t5}

=== REGRAS RÍGIDAS ===
- Se o VEREDITO acima indicar violação de Linha Vermelha (ex.: Nh > 100%), JAMAIS escreva "nenhum parâmetro ultrapassou a red line" ou "não resultaram em violação da red line".
- PROIBIDO sugerir monitoramento de vibração, inspeções ou manutenção, e NUNCA mencione nomes de tags (`[[SEC1]]`, etc.) no texto.
- Retorne EXCLUSIVAMENTE estas 6 tags preenchidas, respeitando RIGOROSAMENTE o assunto de cada tabela correspondente (1 parágrafo denso em `[[SINTESE]]` e 2 a 3 tópicos `* **Rótulo Real:** ...` em cada seção):

[[SINTESE]]
(Parágrafo executivo global: perfil operacional, estabilidade termodinâmica/estrutural, margens residuais do motor e todas as excedências separando solo vs. voo.)

[[SEC1]]
(Comente EXCLUSIVAMENTE a Tabela 1 — Cronologia e Perfil de Voo: duração, Altitude MSL média/máxima e regime de velocidade IAS média/P95/máxima.)

[[SEC2]]
(Comente EXCLUSIVAMENTE a Tabela 2 — Atitudes, Força G e Pouso: pico G acoplado, exposição >=3G/>=4G, atitudes Pitch/Roll e estabilidade do pouso.)

[[SEC3]]
(Comente EXCLUSIVAMENTE a Tabela 3 — Performance do Motor 1: acoplamento Torque × T5 × Ng, oscilações Std, margens residuais e eventual excedência de Nh.)

[[SEC4]]
(Comente EXCLUSIVAMENTE a Tabela 4 — Sistema de Lubrificação: OilT e OilP em regime Ng > 50% e margem até 99 ºC.)

[[SEC5]]
(Comente EXCLUSIVAMENTE a Tabela 5 — Auditoria de Excedências e Parecer Final: impacto técnico de cada evento Solo/Em Voo e veredito final coerente com o cabeçalho.)
"""
                                resp_s_raw = gerar_texto_ia(prompt)
                                sec_s = extrair_secoes_ia(resp_s_raw, ["SINTESE", "SEC1", "SEC2", "SEC3", "SEC4", "SEC5"], fallbacks={
                                    "SINTESE": f"Voo solo do {projeto_atual} com duração efetiva de {tempos.get('t_voo', 'N/D')}. {veredito_red_ia}",
                                    "SEC5": f"* **Auditoria Consolidada:** {veredito_red_ia}"
                                })
                                texto_ia_solo = f"""# ANÁLISE TÉCNICA DETALHADA DE VOO E PERFORMANCE (SOLO)
## SÍNTESE EXECUTIVA DA MISSÃO
**Auditoria de Limites:** {veredito_red_ia.split('(')[0].strip()}.

{sec_s['SINTESE']}

## 1. CRONOLOGIA E PERFIL DE VOO (ALTITUDE E VELOCIDADE)
{tab_t1}

{sec_s['SEC1']}

## 2. ATITUDES, ENVELOPE ESTRUTURAL (FORÇA G) E POUSO
{tab_t2}

{sec_s['SEC2']}

## 3. PERFORMANCE DO MOTOR 1 (TORQUE, T5/ITT, NG E NH)
{tab_t3}

{sec_s['SEC3']}

## 4. SISTEMA DE LUBRIFICAÇÃO (OILT E OILP EM REGIME)
{tab_t4}

{sec_s['SEC4']}

## 5. AUDITORIA DE EXCEDÊNCIAS, MARGENS RESIDUAIS E PARECER FINAL
{tab_t5}

{sec_s['SEC5']}"""
                            st.session_state.obs_graficos = texto_ia_solo
                            st.session_state["_sync_solo_ia"] = True
                            mod_usado = st.session_state.get("ultimo_modelo_ia", "IA")
                            st.session_state.status_ia_solo = ("ok", f"Análise técnica gerada com sucesso (modelo: {mod_usado}).")
                            st.rerun()
                        except Exception as e:
                            if e_pistao:
                                st.session_state.obs_graficos = gerar_parecer_contingencia_pistao(
                                    max_g, min_g, pico_rpm_c, pico_map_c, pico_cht_c, pico_egt_c, spread_egt_c, alertas
                                )
                            else:
                                st.session_state.obs_graficos = gerar_parecer_contingencia(
                                    max_g, min_g, pico_tq, pico_itt, pico_ng, pico_nh, alertas
                                )
                            st.session_state["_sync_solo_ia"] = True
                            st.session_state.status_ia_solo = ("warn", f"API de IA indisponível ({e}). Foi gerado o resumo automático local.")
                            st.rerun()

                if st.session_state.status_ia_solo:
                    _tp, _tx = st.session_state.status_ia_solo
                    if _tp == "ok":
                        st.success(_tx)
                    else:
                        st.warning(_tx)

                obs_graf_tmp_rel = st.text_area(
                    "Análise Técnica do Voo (Editável para o Documento Oficial):",
                    key="k_graf_rel",
                    height=280
                )
                st.session_state.obs_graficos = obs_graf_tmp_rel
                if st.button("CONFIRMAR ALTERAÇÕES NO PARECER", key="b_graf_rel"):
                    st.session_state.obs_graficos = obs_graf_tmp_rel
                    st.session_state["_sync_solo_ia"] = True
                    st.success("Parecer atualizado e pronto para exportação.")

                obs_solo_atual = {
                    "Resumo de Painel e Rota": st.session_state.obs_resumo,
                    "Diagnóstico dos 6 EGTs e CHTs": st.session_state.obs_egt,
                    "Inspetoria e Graficos": st.session_state.obs_graficos,
                    "Avaliador de Manobras e Pouso": st.session_state.obs_manobras
                }

                graficos_solo = {
                    "Dashboard de Inspeção de Motores e Dinâmica": fig_dash
                }
                if e_pistao:
                    if fig_egt_geral is not None:
                        graficos_solo["Visão Geral dos 6 EGTs e Dispersão Térmica (Spread)"] = fig_egt_geral
                    if fig_egt_zoom is not None:
                        graficos_solo["Zoom Técnico da Pane — 6 EGTs, 6 CHTs, RPM, MAP e FPres"] = fig_egt_zoom

                st.divider()
                data_voo_solo = df['Datetime'].iloc[0].strftime('%d/%m/%Y') if (not df.empty and pd.notna(df['Datetime'].iloc[0])) else None
                docx_bytes_solo_editado = gerar_docx_solo_editado(tempos_editados, alertas_txt, obs_solo_atual, graficos_solo, data_voo_str=data_voo_solo)
                st.download_button(
                    label="BAIXAR RELATÓRIO TÉCNICO OFICIAL (.DOCX)",
                    data=docx_bytes_solo_editado,
                    file_name=f"RTT_{projeto_atual.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
