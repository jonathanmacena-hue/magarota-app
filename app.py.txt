import streamlit as st
import pandas as pd
from google.oauth2 import service_account
from googleapiclient.discovery import build
import gspread

# --- CONFIGURAÇÃO DA PÁGINA ---
st.set_page_config(page_title="Magarota | Logística", page_icon="🚚", layout="wide")

# --- AUTENTICAÇÃO COM A CHAVE JSON ---
@st.cache_resource
def autenticar_robo():
    # O Streamlit vai ler o seu JSON que guardaremos no cofre seguro dele
    chave_dict = dict(st.secrets["gcp_service_account"])
    
    # Escopos de permissão (Drive e Sheets)
    scopes = [
        "https://www.googleapis.com/auth/drive",
        "https://www.googleapis.com/auth/spreadsheets"
    ]
    
    creds = service_account.Credentials.from_service_account_info(chave_dict, scopes=scopes)
    drive_service = build('drive', 'v3', credentials=creds)
    gc = gspread.authorize(creds)
    
    return drive_service, gc

st.title("🚚 Painel Magarota - Inteligência Logística")
st.write("Verificando a conexão do Robô com o Google Drive da Magalu...")

try:
    drive_service, gc = autenticar_robo()
    st.success("✅ Robô Autenticado com Sucesso! A conexão com a nuvem está ativa.")
    
    # Teste rápido: Pedir pro robô listar as 5 primeiras pastas que ele está vendo
    resultados = drive_service.files().list(
        q="mimeType='application/vnd.google-apps.folder' and trashed=false",
        pageSize=5, fields="files(id, name)"
    ).execute()
    
    pastas = resultados.get('files', [])
    if pastas:
        st.write("📁 **Pastas que o robô conseguiu enxergar no seu Drive:**")
        for p in pastas:
            st.write(f"- {p['name']}")
    else:
        st.warning("O robô logou, mas não enxergou nenhuma pasta. (Certeza que compartilhou com o e-mail dele?)")
        
except Exception as e:
    st.error(f"❌ Erro na conexão: {e}")
