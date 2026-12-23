import streamlit as st
import pandas as pd
import numpy as np
import openpyxl
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaFileUpload
import gspread
import io
import os
import re
import unicodedata
from datetime import datetime
import warnings
import time
import gc

warnings.filterwarnings('ignore')

# ==========================================
# 1. CONFIGURAÇÕES VISUAIS DO SITE 
# ==========================================
st.set_page_config(page_title="Magarota | Inteligência Logística", page_icon="📦", layout="wide", initial_sidebar_state="expanded")

estilo_animado = """
<style>
    .stApp {
        background: linear-gradient(-45deg, #0080FF, #87CEFA, #F0F2F6, #FFFFFF);
        background-size: 400% 400%;
        animation: gradientBG 15s ease infinite;
    }
    @keyframes gradientBG {
        0% { background-position: 0% 50%; }
        50% { background-position: 100% 50%; }
        100% { background-position: 0% 50%; }
    }
    .widget-label { color: #333333 !important; font-weight: bold; font-size: 14px; }
    div[data-testid="stVerticalBlock"] > div {
        background-color: rgba(255, 255, 255, 0.90);
        padding: 15px;
        border-radius: 10px;
    }
    section[data-testid="stSidebar"] {
        background-color: #F8F9FA !important;
    }
    div[data-testid="stTabs"] button {
        font-size: 18px !important;
        font-weight: bold !important;
    }
</style>
"""
st.markdown(estilo_animado, unsafe_allow_html=True)

def animacao_caminhao(percentual, texto):
    return f"""
    <div style="width: 100%; background-color: #e0e0e0; border-radius: 10px; margin-bottom: 10px; overflow: hidden; box-shadow: inset 0 1px 3px rgba(0,0,0,0.2);">
      <div style="width: {percentual}%; background-color: #0080FF; height: 35px; border-radius: 10px; text-align: right; transition: width 0.5s ease-in-out; display: flex; align-items: center; justify-content: flex-end; padding-right: 10px;">
         <span style="font-size: 24px; filter: drop-shadow(2px 2px 2px rgba(0,0,0,0.3));">🚚</span>
      </div>
    </div>
    <p style="text-align: center; color: #333; font-weight: bold; margin-top: -5px;">{texto} ({int(percentual)}%)</p>
    """

COORD_ESTADOS = {
    'SP': [-23.55, -46.63], 'RJ': [-22.91, -43.20], 'MG': [-19.92, -43.94],
    'ES': [-20.32, -40.34], 'PR': [-25.43, -49.27], 'SC': [-27.60, -48.55],
    'RS': [-30.03, -51.23], 'MS': [-20.46, -54.62], 'MT': [-15.60, -56.10],
    'GO': [-16.68, -49.25], 'DF': [-15.78, -47.93], 'BA': [-12.97, -38.51],
    'PE': [-8.04, -34.88], 'CE': [-3.72, -38.53], 'RN': [-5.79, -35.20],
    'PB': [-7.11, -34.86], 'AL': [-9.66, -35.73], 'SE': [-10.94, -37.07],
    'MA': [-2.53, -44.30], 'PI': [-5.09, -42.80], 'PA': [-1.45, -48.50],
    'AM': [-3.11, -60.02], 'AP': [0.03, -51.06], 'RR': [2.82, -60.67],
    'RO': [-8.76, -63.90], 'AC': [-9.97, -67.82], 'TO': [-10.18, -48.33]
}
TODAS_UFS = sorted(list(COORD_ESTADOS.keys()))

# ==========================================
# 2. IDs DO GOOGLE DRIVE 
# ==========================================
ID_MALHA_LM = '1Sk0yL49mz6aLBIMsUs7WvsdwwNpVBVU8h0BtdpcTsHM'
ID_MALHA_1P = '1X461OfoSeo6jNL1ycA7qxBRv1iXXkVz-'
ID_MALHA_3P = '1UsSEmgORkGXEl_SXLTMeseYh4koIH3Jy'
ID_LISTA_FILIAIS = '1pnFQPsfy1sJVFm04SmNmBtdXM-62Fcfgy8auj2q_Bg8'
ID_TEMPLATE_COM = '19mtJ7SD0urLs8Bw-UOCvloTDpBCfBUig'
ID_TEMPLATE_SINCLOG = '1HMobofD5nGk5NYB_bHH560PSbDPNRPAn'
ID_PASTA_COMERCIAL_SAIDA = '1zkWgwXiGi2TMk4WzAl_lm84kwkmskuZ4' 
ID_PASTA_SINCLOG_SAIDA = '1SYoBmqKIm7KlqBC6E1lnoGOe2qo0Y4du'
ID_PASTA_MIKA_ANALISE = '1H7bW0xe2y9FFrEYlU6jNNBGj76iK7LpG'
ID_PASTA_CONSOLIDADO_SAIDA = '15T9SvU7p0fBE5QRkdVVHl1x0zsT4n-OI' 
PALAVRAS_IGNORAR = ['INTELIPOST', 'BRUDAM', 'ALLPOSTAL', 'SHIPPIFY', 'VTEX', 'SAMSUNG']
COLUNAS_LIXO = ['PRAZO TOTAL HBHZ', 'PRAZO TOTAL JDF', 'PRAZO TOTAL VSA', 'CEPINI', 'UF', 'UNIDADE ENTREGADORA', 'INTERIORIZACAO', 'CLASSIFICACAO DO RISCO', 'DESCRICAO', 'REGIAO TARIFARIA', 'PRAZO ENTREGA', 'PRAZO COLETA', 'PRAZO DEVOLUCAO', 'PRAZO ENTREGA ULT. MILHA', 'AREA DE RISCO?', 'RISCO EXCEPCIONAL?', 'UNIDADE FATURAMENTO', 'UNIDADE DEVOLUCAO']

# ==========================================
# 3. AUTENTICAÇÃO E FUNÇÕES BLINDADAS DO DRIVE
# ==========================================
@st.cache_resource
def autenticar_robo():
    chave_dict = dict(st.secrets["gcp_service_account"])
    scopes = ["https://www.googleapis.com/auth/drive", "https://www.googleapis.com/auth/spreadsheets"]
    creds = service_account.Credentials.from_service_account_info(chave_dict, scopes=scopes)
    drive_service = build('drive', 'v3', credentials=creds)
    gc_client = gspread.authorize(creds)
    return drive_service, gc_client

def download_bulletproof(drive_service, file_id):
    file_info = drive_service.files().get(fileId=file_id, fields="mimeType", supportsAllDrives=True).execute()
    mime_type = file_info.get('mimeType', '')
    
    fh = io.BytesIO()
    if 'google-apps' in mime_type:
        export_mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        req = drive_service.files().export_media(fileId=file_id, mimeType=export_mime)
    else:
        req = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
        
    downloader = MediaIoBaseDownload(fh, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    fh.seek(0)
    return fh

def listar_arquivos_drive(drive_service, id_pasta_mae, nome_pasta_atual="RAIZ"):
    arquivos_encontrados = []
    query_arq = f"'{id_pasta_mae}' in parents and mimeType!='application/vnd.google-apps.folder' and trashed=false"
    try:
        arqs_raiz = drive_service.files().list(q=query_arq, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
        for a in arqs_raiz: arquivos_encontrados.append({'pasta': 'Raiz', 'id': a['id'], 'nome': a['name']})
    except: pass
    
    query_pastas = f"'{id_pasta_mae}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false"
    try:
        pastas = drive_service.files().list(q=query_pastas, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
        for p in pastas:
            if 'HISTORICO' in p['name'].upper() or 'EXCLUSAO' in p['name'].upper(): continue
            arquivos_encontrados.extend(listar_arquivos_drive(drive_service, p['id'], p['name']))
    except: pass
    return arquivos_encontrados

@st.cache_data(ttl=86400, show_spinner=False) 
def carregar_bases_referencia():
    drive_service, gc_client = autenticar_robo()
    fh_3p = download_bulletproof(drive_service, ID_MALHA_3P)
    xls_3p = pd.ExcelFile(fh_3p)
    
    aba_alvo = next((aba for aba in xls_3p.sheet_names if 'TABELA GRUPO 3P' in aba.upper() or '3P' in aba.upper() or 'ABRANG' in aba.upper()), xls_3p.sheet_names[0])
    
    fh_3p.seek(0)
    df_3p = pd.read_excel(fh_3p, sheet_name=aba_alvo)
    df_3p.columns = [str(c).strip().upper() for c in df_3p.columns]
    
    df_coleta = pd.DataFrame()
    try:
        aba_col = next((a for a in xls_3p.sheet_names if 'CEPS COLETA' in a.upper()), None)
        if aba_col:
            fh_3p.seek(0)
            df_coleta = pd.read_excel(fh_3p, sheet_name=aba_col)
            df_coleta.columns = [str(c).strip().upper() for c in df_coleta.columns]
    except Exception: pass
        
    planilha = gc_client.open_by_key(ID_LISTA_FILIAIS)
    try:
        aba_depara = next((w for w in planilha.worksheets() if 'PARA' in w.title.upper()), planilha.sheet1)
        linhas = aba_depara.get_all_values()
        df_depara = pd.DataFrame(linhas[1:], columns=linhas[0])
        df_depara = df_depara.loc[:, df_depara.columns != '']
        df_depara.columns = [str(c).strip().upper() for c in df_depara.columns]
    except: df_depara = pd.DataFrame()
        
    return df_3p, df_coleta, df_depara

# ==========================================
# 4. FUNÇÕES DE NEGÓCIO E NORMALIZAÇÃO
# ==========================================
def formatar_cep(cep_bruto):
    if pd.isna(cep_bruto): return ""
    cep_str = str(cep_bruto).replace('.0', '').strip()
    return ''.join(filter(str.isdigit, cep_str)).zfill(8)[:5] + "-" + ''.join(filter(str.isdigit, cep_str)).zfill(8)[5:]

def limpar_cep_matematico(valor):
    if pd.isna(valor): return 0
    v = str(valor).replace('.0', '').strip()
    v = re.sub(r'\D', '', v)
    if v == '': return 0
    try: return int(v)
    except: return 0

def normalizar_colunas_depara(nome_coluna):
    if pd.isna(nome_coluna): return "UNNAMED"
    t = str(nome_coluna).upper().strip()
    t = unicodedata.normalize('NFKD', t).encode('ASCII', 'ignore').decode('utf-8')
    t = " ".join(t.split()) 
    
    str_limpa = re.sub(r'[^A-Z]', '', t)
    if 'CEPIN' in str_limpa: return 'CEPINC'
    if 'CEPFIM' in str_limpa or 'CEPFINAL' in str_limpa: return 'CEPFIM'
    
    if t in ['BASE', 'BASE ENTREGA', 'ABRANGENCIA 1P E FULL']: return 'BASE'
    if t in ['CLASSIFICACAO DE RISCO SINCLOG', 'RISCO SINCLOG']: return 'RISCO SINCLOG'
    if t in ['CLASSIFICACAO DE RISCO ATUAL', 'RISCO', 'RISCO FINANCEIRO', 'CLASSIFICACAO DE RISCO']: return 'RISCO'
    if t == 'PRAZO': return 'PRAZO TOTAL'
    if 'PRAZO 3P PURO' in t: return 'Prazo 3P Puro'
    if 'PRAZO 3P + 1' in t: return 'Prazo 3P + 1'
    if 'CD ORIGEM (3P)' in t or 'CD ORIGEM 3P' in t: return 'CD Origem (3P)'
    if 'BASE ORIGEM (3P)' in t or 'BASE ORIGEM 3P' in t: return 'Base Origem (3P)'
    return t

def localizar_cabecalho(df_temp):
    for i, row in df_temp.iterrows():
        valores = [str(x).upper() for x in row.values if pd.notna(x)]
        linha_str = "".join(re.sub(r'[^A-Z]', '', v) for v in valores)
        if 'CEPINC' in linha_str or 'CEPINICIAL' in linha_str or 'CEPFIM' in linha_str or 'CEPFINAL' in linha_str:
            return i
    return 0 

@st.cache_data(ttl=600, show_spinner=False)
def carregar_malhas_vivas():
    drive_service, gc_client = autenticar_robo()
    
    def achar_aba_alvo_nomes(nomes_abas):
        abas_limpas = [aba for aba in nomes_abas if not any(x in aba.upper() for x in ['EXCLU', 'INCLU', 'TROCA', 'RESPOSTAS'])]
        
        for aba in abas_limpas:
            t = aba.upper()
            if 'MAGALOG ATUALIZADA' in t or 'TABELA GRUPO 1P' in t or 'TABELA GRUPO 3P' in t:
                return aba
                
        for aba in abas_limpas:
            t = aba.upper()
            if 'ABRANG' in t or 'TABELA' in t or '3P' in t or '1P' in t:
                return aba
                
        return abas_limpas[0] if abas_limpas else nomes_abas[0]

    def ler_excel_robusto(file_id):
        df_bruto = None
        try:
            planilha = gc_client.open_by_key(file_id)
            nomes_abas = [ws.title for ws in planilha.worksheets()]
            nome_alvo = achar_aba_alvo_nomes(nomes_abas)
            aba_alvo = planilha.worksheet(nome_alvo)
            
            dados = aba_alvo.get_all_values()
            df_bruto = pd.DataFrame(dados)
            
        except Exception:
            fh = download_bulletproof(drive_service, file_id)
            xls = pd.ExcelFile(fh)
            
            nomes_abas = xls.sheet_names
            nome_alvo = achar_aba_alvo_nomes(nomes_abas)
            
            df_bruto = xls.parse(sheet_name=nome_alvo, header=None)
            del xls
            fh.close()
            gc.collect()

        idx = localizar_cabecalho(df_bruto)
        df = df_bruto.iloc[idx+1:].copy()
        
        colunas_originais = df_bruto.iloc[idx].values.tolist()
        df.columns = colunas_originais
        
        mapa_reverso = {normalizar_colunas_depara(c): c for c in colunas_originais}
        ordem_exata = list(dict.fromkeys(colunas_originais))
        
        del df_bruto
        gc.collect() 
        
        df.columns = [normalizar_colunas_depara(c) for c in df.columns]
        df = df.loc[:, ~df.columns.duplicated()].copy()
        
        if 'CEPINC' in df.columns:
            df = df.dropna(subset=['CEPINC'])
            df = df[df['CEPINC'].astype(str).str.strip() != '']
            df = df[df['CEPINC'].astype(str).str.upper() != 'NONE']
            
        for col in df.columns:
            if df[col].dtype == 'object' and df[col].nunique() < 1000:
                df[col] = df[col].astype('category')
                
        return df, ordem_exata, mapa_reverso
        
    df_1p, ordem_1p, mapa_1p = ler_excel_robusto(ID_MALHA_1P)
    df_3p, ordem_3p, mapa_3p = ler_excel_robusto(ID_MALHA_3P)
    df_lm, ordem_lm, mapa_lm = ler_excel_robusto(ID_MALHA_LM)
    
    return df_lm, df_1p, df_3p, ordem_1p, mapa_1p, ordem_3p, mapa_3p

# -------------------------------------------------------------------------
# NOVO MOTOR EXCLUSIVO 1P: PRESERVAÇÃO DE COBERTURA PRÓPRIA (2650, ÉPOCA, NETSHOES)
# -------------------------------------------------------------------------
def processar_origem_1p_chunk(df_lm_nova, df_1p_antiga, col_origem, cols_originais, mapa_reverso, nome_col_cepinc='CEPINC', nome_col_cepfim='CEPFIM'):
    """
    Processa a Malha 1P partindo do ESQUELETO DA PRÓPRIA ORIGEM (CD).
    Preserva a cobertura local estrita (ex: CD 2650), faixas exclusivas (ex: Época 1931 faixas, Netshoes 048/049),
    e aplica as quebras de CEP da LM apenas onde houver subfaixas.
    """
    df_lm_nova['CEP_MATH_INI'] = df_lm_nova[nome_col_cepinc].apply(limpar_cep_matematico)
    df_lm_nova['CEP_MATH_FIM'] = df_lm_nova[nome_col_cepfim].apply(limpar_cep_matematico)
    df_lm_sorted = df_lm_nova.sort_values('CEP_MATH_INI').reset_index(drop=True)
    
    lm_starts = df_lm_sorted['CEP_MATH_INI'].values
    lm_ends = df_lm_sorted['CEP_MATH_FIM'].values
    
    df_1p_antiga['CEP_MATH_INI'] = df_1p_antiga[nome_col_cepinc].apply(limpar_cep_matematico)
    df_1p_antiga['CEP_MATH_FIM'] = df_1p_antiga[nome_col_cepfim].apply(limpar_cep_matematico)
    
    col_origem_valida = col_origem if col_origem in df_1p_antiga.columns else next((c for c in df_1p_antiga.columns if 'ORIGEM' in c.upper() or 'CD' in c.upper()), df_1p_antiga.columns[0])
    col_base_valida = next((c for c in df_1p_antiga.columns if 'BASE' in c.upper()), None)
    
    padrao_redespacho = r'^(X[A-Z]{2}|TOTAL)$'
    nome_original_cepinc = mapa_reverso.get('CEPINC', 'CEPINC')
    
    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
        origens = sorted([o for o in df_1p_antiga[col_origem_valida].unique() if pd.notna(o) and str(o).strip() != ''], key=str)
        primeiro_chunk = True
        
        for origem in origens:
            df_orig = df_1p_antiga[df_1p_antiga[col_origem_valida] == origem].copy().sort_values('CEP_MATH_INI')
            linhas_processadas = []
            
            for _, row in df_orig.iterrows():
                p_ini = row['CEP_MATH_INI']
                p_fim = row['CEP_MATH_FIM']
                base_val = str(row.get(col_base_valida, '')).strip().upper() if col_base_valida else ''
                is_redespacho = bool(re.match(padrao_redespacho, base_val))
                
                if is_redespacho:
                    # Redespacho (Correios X+UF e TOTAL): preserva intacto,
                    # ajustando apenas caso haja sobreposição de entrega direta da LM
                    idx_l = np.searchsorted(lm_ends, p_ini, side='left')
                    idx_r = np.searchsorted(lm_starts, p_fim, side='right')
                    
                    r_ini = p_ini
                    r_fim = p_fim
                    suprimida = False
                    
                    for idx in range(idx_l, idx_r):
                        l_ini = lm_starts[idx]
                        l_fim = lm_ends[idx]
                        if l_ini <= r_fim and l_fim >= r_ini:
                            if l_ini <= r_ini and l_fim >= r_fim:
                                suprimida = True
                                break
                            elif l_ini <= r_ini <= l_fim < r_fim:
                                r_ini = l_fim + 1
                            elif r_ini < l_ini <= r_fim <= l_fim:
                                r_fim = l_ini - 1
                                
                    if not suprimida and r_ini <= r_fim:
                        nova_row = row.copy()
                        nova_row['CEPINC'] = formatar_cep(r_ini)
                        nova_row['CEPFIM'] = formatar_cep(r_fim)
                        linhas_processadas.append(nova_row)
                else:
                    # Malha Direta: busca se a LM possui quebras mais granulares dentro desta faixa
                    idx_l = np.searchsorted(lm_ends, p_ini, side='left')
                    idx_r = np.searchsorted(lm_starts, p_fim, side='right')
                    
                    quebras_encontradas = []
                    for idx in range(idx_l, idx_r):
                        l_ini = lm_starts[idx]
                        l_fim = lm_ends[idx]
                        sub_ini = max(p_ini, l_ini)
                        sub_fim = min(p_fim, l_fim)
                        if sub_ini <= sub_fim:
                            quebras_encontradas.append((sub_ini, sub_fim))
                            
                    if len(quebras_encontradas) > 1:
                        # LM quebrou a faixa em múltiplos pedaços
                        for sub_ini, sub_fim in quebras_encontradas:
                            nova_row = row.copy()
                            nova_row['CEPINC'] = formatar_cep(sub_ini)
                            nova_row['CEPFIM'] = formatar_cep(sub_fim)
                            linhas_processadas.append(nova_row)
                    elif len(quebras_encontradas) == 1:
                        sub_ini, sub_fim = quebras_encontradas[0]
                        nova_row = row.copy()
                        nova_row['CEPINC'] = formatar_cep(sub_ini)
                        nova_row['CEPFIM'] = formatar_cep(sub_fim)
                        linhas_processadas.append(nova_row)
                    else:
                        # Faixas exclusivas (Época, Netshoes, etc.) não cobertas pela LM: MANTÉM INTACTAS!
                        nova_row = row.copy()
                        nova_row['CEPINC'] = formatar_cep(p_ini)
                        nova_row['CEPFIM'] = formatar_cep(p_fim)
                        linhas_processadas.append(nova_row)
            
            if linhas_processadas:
                df_chunk = pd.DataFrame(linhas_processadas)
                df_chunk = df_chunk.drop(columns=['CEP_MATH_INI', 'CEP_MATH_FIM'], errors='ignore')
                df_chunk = df_chunk.rename(columns=mapa_reverso)
                
                if nome_original_cepinc in df_chunk.columns:
                    df_chunk = df_chunk.sort_values(by=nome_original_cepinc)
                    
                colunas_finais = [c for c in cols_originais if c in df_chunk.columns]
                df_chunk = df_chunk[colunas_finais]
                
                df_chunk.to_excel(
                    writer,
                    index=False,
                    sheet_name='MALHA_ATUALIZADA',
                    startrow=writer.sheets['MALHA_ATUALIZADA'].max_row if not primeiro_chunk else 0,
                    header=primeiro_chunk
                )
                primeiro_chunk = False
                
            del df_orig
            del linhas_processadas
            gc.collect()
            
    output_buffer.seek(0)
    return output_buffer

# -------------------------------------------------------------------------
# MOTOR DO 3P: MANTIDO 100% CONFORME HOMOLOGADO ANTERIORMENTE
# -------------------------------------------------------------------------
def processar_origem_chunk(df_lm_nova, df_base_antiga, col_origem, cols_originais, mapa_reverso, nome_col_cepinc='CEPINC'):
    df_lm_nova['CEP_MATH'] = df_lm_nova[nome_col_cepinc].apply(limpar_cep_matematico)
    df_base_antiga['CEP_MATH'] = df_base_antiga[nome_col_cepinc].apply(limpar_cep_matematico)
    
    df_lm_esqueleto = df_lm_nova[['CEP_MATH', 'CEPINC', 'CEPFIM']].copy().sort_values('CEP_MATH')
    df_base_antiga = df_base_antiga.sort_values('CEP_MATH')
    
    col_origem_valida = col_origem if col_origem in df_base_antiga.columns else next((c for c in df_base_antiga.columns if 'ORIGEM' in c.upper() or 'CD' in c.upper() or 'BASE' in c.upper()), df_base_antiga.columns[0])
    origens = sorted([o for o in df_base_antiga[col_origem_valida].unique() if pd.notna(o) and str(o).strip() != ''], key=str)
    
    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
        if len(origens) == 0:
            df_base_antiga.to_excel(writer, index=False, sheet_name='MALHA_ATUALIZADA')
        else:
            primeiro_chunk = True
            nome_original_cepinc = mapa_reverso.get('CEPINC', 'CEPINC')
            
            for origem in origens:
                df_origem_filtrada = df_base_antiga[df_base_antiga[col_origem_valida] == origem].copy()
                cols_to_drop = [c for c in ['CEPINC', 'CEPFIM'] if c in df_origem_filtrada.columns]
                df_origem_limpa = df_origem_filtrada.drop(columns=cols_to_drop, errors='ignore').drop_duplicates(subset=['CEP_MATH'], keep='last')
                
                df_chunk = pd.merge_asof(
                    df_lm_esqueleto, 
                    df_origem_limpa, 
                    on='CEP_MATH', 
                    direction='backward'
                )
                
                df_chunk[col_origem_valida] = origem
                if 'CEPINC' in df_chunk.columns: df_chunk['CEPINC'] = df_chunk['CEPINC'].apply(formatar_cep)
                if 'CEPFIM' in df_chunk.columns: df_chunk['CEPFIM'] = df_chunk['CEPFIM'].apply(formatar_cep)
                
                df_chunk = df_chunk.drop(columns=['CEP_MATH'], errors='ignore').rename(columns=mapa_reverso)
                
                if nome_original_cepinc in df_chunk.columns:
                    df_chunk = df_chunk.sort_values(by=nome_original_cepinc)
                    
                colunas_finais = [c for c in cols_originais if c in df_chunk.columns]
                df_chunk = df_chunk[colunas_finais]
                
                df_chunk.to_excel(
                    writer, 
                    index=False, 
                    sheet_name='MALHA_ATUALIZADA', 
                    startrow=writer.sheets['MALHA_ATUALIZADA'].max_row if not primeiro_chunk else 0,
                    header=primeiro_chunk
                )
                primeiro_chunk = False
                
                del df_origem_filtrada
                del df_origem_limpa
                del df_chunk
                gc.collect()

    output_buffer.seek(0)
    return output_buffer

def gerar_proposta(cliente, cd_origem, base_origem, uf_origem, cidade_origem, hora_coleta, regra_prazo, servico_sinclog):
    drive_service, gc_client = autenticar_robo()
    df_3p, _, df_depara = carregar_bases_referencia()
    
    col_cd = next((c for c in df_3p.columns if 'CD' in c and 'ORIG' in c), 'CD ORIGEM')
    col_base = next((c for c in df_3p.columns if 'ORIGEM' in c and 'CD' not in c), 'ORIGEM')
    
    df_3p['CD_CLEAN'] = df_3p[col_cd].astype(str).apply(lambda x: ''.join(filter(str.isdigit, x)))
    df_3p['BASE_CLEAN'] = df_3p[col_base].astype(str).str.strip().str.upper()
    cd_str = ''.join(filter(str.isdigit, str(cd_origem)))
    base_str = str(base_origem).strip().upper()
    
    df_filtrado = df_3p[(df_3p['CD_CLEAN'] == cd_str) & (df_3p['BASE_CLEAN'] == base_str)].copy()
    if df_filtrado.empty: return False, f"❌ CD '{cd_str}' e Base '{base_str}' não encontrados na Malha 3P."
    
    col_prazo = next((c for c in df_filtrado.columns if 'PRAZO' in c), 'PRAZO')
    col_cepinc = next((c for c in df_filtrado.columns if 'CEP' in c and 'INC' in c), 'CEPINC')
    col_cepfim = next((c for c in df_filtrado.columns if 'CEP' in c and 'FIM' in c), 'CEPFIM')
    col_estado = next((c for c in df_filtrado.columns if 'ESTADO' in c or 'UF' == c), 'ESTADO')
    col_cidade = next((c for c in df_filtrado.columns if 'CIDAD' in c), 'CIDADE')
    col_geocom_fin = next((c for c in df_filtrado.columns if 'GEOCOM' in c and 'FINAN' in c), 'GEOCOM FINANCEIRO')
    col_geocom_sin = next((c for c in df_filtrado.columns if 'GEOCOM' in c and 'SINC' in c), 'GEOCOM SINCLOG')
    col_ibge = next((c for c in df_filtrado.columns if 'IBGE' in c), 'IBGE')
    col_risco_sin = next((c for c in df_filtrado.columns if 'RISCO' in c and 'SINC' in c), 'CLASSIFICAÇÃO DE RISCO SINCLOG')
    col_risco_atu = next((c for c in df_filtrado.columns if 'RISCO' in c and 'ATUAL' in c), next((c for c in df_filtrado.columns if 'RISCO' in c and 'SINC' not in c), 'CLASSIFICAÇÃO DE RISCO ATUAL'))
    
    df_filtrado['PRAZO_CALC'] = pd.to_numeric(df_filtrado.get(col_prazo, 0), errors='coerce').fillna(0)
    if str(regra_prazo) == '1' or '1' in str(regra_prazo): df_filtrado['PRAZO_CALC'] += 1
    df_filtrado['PRAZO_COLETA_CALC'] = df_filtrado['PRAZO_CALC'] * 2
    
    uni_fat, uni_dev = "", ""
    if not df_depara.empty:
        col_uf = next((c for c in df_depara.columns if 'ESTADO' in c or 'UF' in c), None)
        col_fat = next((c for c in df_depara.columns if 'FATURA' in c), None)
        col_dev = next((c for c in df_depara.columns if 'DEVOLU' in c), None)
        if col_uf and col_fat:
            linha_depara = df_depara[df_depara[col_uf].astype(str).str.strip().str.upper() == str(uf_origem).strip().upper()]
            if not linha_depara.empty:
                uni_fat = str(linha_depara.iloc[0][col_fat]).strip()
                if col_dev: uni_dev = str(linha_depara.iloc[0][col_dev]).strip()
                
    nome_seguro = re.sub(r'[\\/\*?:"<>|]', "-", f"{cliente.strip()} - {base_str}")
    fh_com = download_bulletproof(drive_service, ID_TEMPLATE_COM)
    wb_com = openpyxl.load_workbook(fh_com)
    ws_req = wb_com['REQUISITOS_COLETA']
    ws_req['A2'], ws_req['B2'], ws_req['C2'], ws_req['D2'], ws_req['E2'] = "NOVA", cliente, cidade_origem, hora_coleta, base_origem
    ws_abr = wb_com['Abrangencia']
    
    for idx, row in enumerate(df_filtrado.to_dict('records'), start=2):
        ws_abr.cell(row=idx, column=1, value=cidade_origem)
        ws_abr.cell(row=idx, column=2, value=cliente)
        ws_abr.cell(row=idx, column=3, value=row.get('BASE_CLEAN', ''))
        ws_abr.cell(row=idx, column=4, value=row.get(col_cepinc, ''))
        ws_abr.cell(row=idx, column=5, value=row.get(col_cepfim, ''))
        ws_abr.cell(row=idx, column=6, value=row.get(col_estado, ''))
        ws_abr.cell(row=idx, column=7, value=row.get(col_cidade, ''))
        ws_abr.cell(row=idx, column=8, value=row.get('PRAZO_CALC', 0))
        ws_abr.cell(row=idx, column=9, value=row.get(col_geocom_fin, ''))
        ws_abr.cell(row=idx, column=10, value=row.get(col_geocom_sin, ''))
        ws_abr.cell(row=idx, column=11, value=row.get(col_ibge, ''))
        ws_abr.cell(row=idx, column=12, value=row.get(col_risco_sin, ''))
        ws_abr.cell(row=idx, column=13, value=row.get(col_risco_atu, ''))
    
    nome_arq_com = f"Fila de Proposta - {nome_seguro}.xlsx"
    wb_com.save(nome_arq_com)
    media_com = MediaFileUpload(nome_arq_com, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    drive_service.files().create(body={'name': nome_arq_com, 'parents': [ID_PASTA_COMERCIAL_SAIDA]}, media_body=media_com, supportsAllDrives=True).execute()
    os.remove(nome_arq_com)
    
    fh_sin = download_bulletproof(drive_service, ID_TEMPLATE_SINCLOG)
    wb_sin = openpyxl.load_workbook(fh_sin)
    ws_sin = wb_sin.active
    
    col_unifat_sin, col_unidev_sin, col_servico_sin = 11, 15, 16
    for c in range(1, ws_sin.max_column + 5):
        val = ws_sin.cell(row=1, column=c).value
        if val:
            v_up = str(val).upper()
            if 'FATURAMENTO' in v_up: col_unifat_sin = c
            elif 'DEVOLU' in v_up: col_unidev_sin = c
            elif 'SERVI' in v_up: col_servico_sin = c
            
    for idx, row in enumerate(df_filtrado.to_dict('records'), start=2):
        ws_sin.cell(row=idx, column=1, value=formatar_cep(row.get(col_cepinc)))
        ws_sin.cell(row=idx, column=2, value=formatar_cep(row.get(col_cepfim)))
        ws_sin.cell(row=idx, column=3, value=row.get(col_cidade, ''))
        ws_sin.cell(row=idx, column=4, value=row.get(col_geocom_sin, ''))
        ws_sin.cell(row=idx, column=5, value=row.get('PRAZO_CALC', 0))
        ws_sin.cell(row=idx, column=6, value=row.get('PRAZO_COLETA_CALC', 0))
        ws_sin.cell(row=idx, column=7, value=80)
        ws_sin.cell(row=idx, column=8, value=0)
        ws_sin.cell(row=idx, column=9, value=row.get(col_risco_sin, ''))
        ws_sin.cell(row=idx, column=10, value=row.get(col_risco_sin, ''))
        ws_sin.cell(row=idx, column=col_unifat_sin, value=uni_fat) 
        ws_sin.cell(row=idx, column=col_unidev_sin, value=uni_dev)
        ws_sin.cell(row=idx, column=col_servico_sin, value=servico_sinclog)
        
    nome_arq_sin = f"Fila de Proposta - {nome_seguro} (Sinclog).xlsx"
    wb_sin.save(nome_arq_sin)
    media_sin = MediaFileUpload(nome_arq_sin, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    drive_service.files().create(body={'name': nome_arq_sin, 'parents': [ID_PASTA_SINCLOG_SAIDA]}, media_body=media_sin, supportsAllDrives=True).execute()
    os.remove(nome_arq_sin)
    return True, f"✅ Tabelas Comercial e Sinclog do cliente **{cliente}** geradas!"

# ==========================================
# 5. AGENT MAGAROTA (CHATBOT NA SIDEBAR)
# ==========================================
with st.sidebar:
    st.markdown("<h3 style='text-align: center; color: #0080FF;'>🤖 Suporte Magarota</h3>", unsafe_allow_html=True)
    st.info("Utilize este espaço para tirar dúvidas com a Inteligência Artificial sobre a operação logística.")
    
    if "messages" not in st.session_state:
        st.session_state.messages = [{"role": "assistant", "content": "Olá, Jonathan! Sou o Agent Magarota. Como posso te ajudar hoje?"}]
        
    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])
            
    if prompt := st.chat_input("Digite sua dúvida aqui..."):
        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)
            
        with st.chat_message("assistant"):
            with st.spinner("Agent pensando..."):
                try:
                    import google.generativeai as genai
                    chave_gemini = st.secrets.get("GEMINI_API_KEY", "").strip()
                    if not chave_gemini:
                        st.warning("⚠️ Adicione a chave `GEMINI_API_KEY` nos Secrets do site.")
                    else:
                        genai.configure(api_key=chave_gemini)
                        history = [{"role": m["role"] if m["role"] == "user" else "model", "parts": [m["content"]]} for m in st.session_state.messages[:-1]]
                        
                        modelo_escolhido = None
                        try:
                            for m in genai.list_models():
                                if 'generateContent' in m.supported_generation_methods:
                                    nome = m.name.lower()
                                    if 'tts' not in nome and 'vision' not in nome and 'embedding' not in nome:
                                        if 'flash' in nome and 'preview' not in nome:
                                            modelo_escolhido = m.name
                                            break
                            if not modelo_escolhido:
                                for m in genai.list_models():
                                    if 'generateContent' in m.supported_generation_methods and 'tts' not in m.name.lower():
                                        modelo_escolhido = m.name
                                        break
                        except:
                            modelo_escolhido = 'gemini-1.5-flash'
                                
                        if not modelo_escolhido:
                            st.error("Sua chave não tem acesso a modelos de chat compatíveis.")
                        else:
                            model = genai.GenerativeModel(modelo_escolhido)
                            chat = model.start_chat(history=history)
                            prompt_injetado = f"Comporte-se como Agent Magarota, assistente de logística da Magazine Luiza. Responda essa dúvida de forma curta e amigável: \n\n{prompt}"
                            response = chat.send_message(prompt_injetado)
                            
                            st.markdown(response.text)
                            st.session_state.messages.append({"role": "assistant", "content": response.text})
                            
                except Exception as erro_ia:
                    st.error(f"Erro detalhado da IA: {erro_ia}")

# ==========================================
# 6. HEADER E MENU DE NAVEGAÇÃO NO TOPO
# ==========================================
st.markdown("""
<div style='display: flex; align-items: center;'>
    <img src='https://logodownload.org/wp-content/uploads/2014/07/magazine-luiza-logo-1.png' width='80' style='margin-right: 20px;' onerror="this.style.display='none'">
    <h2 style='margin: 0; color: #0080FF;'>Painel Central - Inteligência Logística</h2>
</div>
<br>
""", unsafe_allow_html=True)

tab_inicio, tab_gerador, tab_auditoria, tab_consolidado, tab_geocom, tab_quebra = st.tabs([
    "🏠 Tela Inicial", 
    "📦 1. Gerador de Propostas", 
    "🔍 2. Auditoria de Arquivos", 
    "📊 3. Super Consolidador",
    "🎯 4. Pareamento GEOCOM",
    "✂️ 5. Quebra de Malha (Live)"
])

# ----------------------------------------
# TELA INICIAL
# ----------------------------------------
with tab_inicio:
    st.markdown("""
    Bem-vindo ao seu novo **Portal de Automações Logísticas!**
    
    A inteligência dos notebooks foi movida integralmente para este portal em nuvem para garantir uma operação contínua, rápida e imune a erros locais.
    Utilize as abas acima para navegar entre as ferramentas.
    """)

# ----------------------------------------
# MÓDULO 1: GERADOR DE PROPOSTAS
# ----------------------------------------
with tab_gerador:
    st.write("Crie novas tabelas de abrangência (Comercial e Sinclog) do zero baseadas na Malha 3P.")
    
    df_3p, df_coleta, df_depara = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    try:
        with st.spinner("📥 Baixando Malha 3P e Filiais... (Pode levar 1 minuto no 1º acesso do dia)"):
            df_3p, df_coleta, df_depara = carregar_bases_referencia()
    except Exception as e:
        st.warning(f"Aviso: Ocorreu um problema no carregamento inicial. Clique em 'Clear Cache' nos 3 pontinhos. ({e})")
        
    lista_cds = ["300", "490", "590", "1100", "1500", "2500", "2900", "5350", "991", "996"]
    if not df_3p.empty:
        col_cd_busca = next((c for c in df_3p.columns if 'CD' in c and 'ORIG' in c), None)
        if col_cd_busca:
            cds_unicos = df_3p[col_cd_busca].astype(str).apply(lambda x: ''.join(filter(str.isdigit, x)))
            cds_unicos = cds_unicos[cds_unicos != ''].unique().tolist()
            if cds_unicos:
                lista_cds = sorted(cds_unicos, key=lambda x: int(x) if x.isdigit() else 999999)
    
    tab_ind, tab_lote = st.tabs(["👤 Geração Individual", "📂 Geração em Lote"])
    with tab_ind:
        colA, colB, colC = st.columns(3)
        
        with colA:
            cliente_ui = st.text_input("Cliente:", placeholder="Ex: AMARO")
            uf_origem_ui = st.selectbox("UF Origem:", TODAS_UFS, index=TODAS_UFS.index("SP"))
            cidade_origem_ui = st.text_input("Cidade Origem:", placeholder="Ex: SAO PAULO").upper()
            
        cd_sugerido_idx = 0
        base_sugerida = ""
        if cidade_origem_ui and not df_coleta.empty:
            col_desc = next((c for c in df_coleta.columns if 'DESCRI' in c), 'DESCRICAO')
            col_uf = next((c for c in df_coleta.columns if 'ESTADO' in c or 'UF' in c), 'ESTADO')
            col_uni = next((c for c in df_coleta.columns if 'UNIDADE COLETA' in c or 'UNID COLETA' in c), None)
            if not col_uni: col_uni = next((c for c in df_coleta.columns if 'UNIDADE' in c), 'UNIDADE COLETA')
            
            match = df_coleta[(df_coleta[col_desc].astype(str).str.upper().str.contains(cidade_origem_ui)) & (df_coleta[col_uf].astype(str).str.upper() == uf_origem_ui)]
            if not match.empty:
                val_cd = str(match[col_uni].iloc[0]).strip()
                base_sugerida = val_cd.upper()
                num_cd = ''.join(filter(str.isdigit, val_cd))
                if num_cd in lista_cds:
                    cd_sugerido_idx = lista_cds.index(num_cd)
                st.toast(f"💡 Auto-Fill: Base {base_sugerida} sugerida para {cidade_origem_ui}!")
            
        with colB:
            cd_origem_ui = st.selectbox("CD Origem (Números):", lista_cds, index=cd_sugerido_idx)
            base_origem_ui = st.text_input("Base Origem 3P:", value=base_sugerida, placeholder="Ex: HOSA")
            
        with colC:
            hora_coleta_ui = st.text_input("Hora de Coleta:", placeholder="Ex: 14:00")
            regra_prazo_ui = st.selectbox("Regra de Prazo:", ["0 (Igual ao 3P)", "1 (+1 Dia)"])
            servico_ui = st.selectbox("Serviço Sinclog:", ["ENT_CONV", "SAME_DAY"])
            
        if st.button("🚀 Gerar Tabelas (Salvar no Drive)", type="primary"):
            if not cliente_ui or not base_origem_ui: st.error("⚠️ Preencha Cliente e Base Origem!")
            else:
                progress_container = st.empty()
                progress_container.markdown(animacao_caminhao(50, "Acessando malha 3P e gerando arquivos..."), unsafe_allow_html=True)
                try:
                    sucesso, msg = gerar_proposta(cliente_ui, cd_origem_ui, base_origem_ui, uf_origem_ui, cidade_origem_ui, hora_coleta_ui, regra_prazo_ui, servico_ui)
                    progress_container.markdown(animacao_caminhao(100, "Concluído!"), unsafe_allow_html=True)
                    time.sleep(1)
                    progress_container.empty()
                    if sucesso: st.success(msg)
                    else: st.error(msg)
                except Exception as e: 
                    progress_container.empty()
                    st.error(f"❌ Erro Crítico: {e}")
                    
    with tab_lote:
        st.info("Preencha a planilha modelo e faça upload para processamento em lote.")
        df_modelo = pd.DataFrame(columns=['Cliente', 'CD Origem', 'Origem 3P', 'UF Origem', 'Cidade Origem', 'Hora Coleta', 'Regra', 'Servico Sinclog'])
        df_modelo.loc[0] = ['Exemplo LTDA', '300', 'HOSA', 'SP', 'SÃO PAULO', '14:00', '1', 'ENT_CONV']
        buffer_modelo = io.BytesIO()
        with pd.ExcelWriter(buffer_modelo, engine='openpyxl') as writer: df_modelo.to_excel(writer, index=False, sheet_name='Fila_Lote')
        buffer_modelo.seek(0)
        st.download_button(label="⬇️ Baixar Planilha Modelo", data=buffer_modelo, file_name="Modelo_Fila_Propostas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.markdown("---")
        
        arquivo_lote = st.file_uploader("Suba sua planilha preenchida (.xlsx):", type=["xlsx"])
        if arquivo_lote is not None:
            df_lote = pd.read_excel(arquivo_lote)
            st.dataframe(df_lote.head(5)) 
            if st.button("🚀 Processar Lote Completo"):
                progress_container = st.empty()
                sucessos = 0
                total_linhas = len(df_lote)
                for i, row in df_lote.iterrows():
                    cli = str(row.get('Cliente', ''))
                    if cli == 'nan' or not cli: continue
                    pct = ((i + 1) / total_linhas) * 100
                    progress_container.markdown(animacao_caminhao(pct, f"Gerando {cli}..."), unsafe_allow_html=True)
                    cd_val = str(row.get('CD Origem', '')).replace('.0', '')
                    try:
                        suc, msg = gerar_proposta(cli, cd_val, str(row.get('Origem 3P', '')), str(row.get('UF Origem', '')), str(row.get('Cidade Origem', '')), str(row.get('Hora Coleta', '')), str(row.get('Regra', '0')), str(row.get('Servico Sinclog', 'ENT_CONV')))
                        if suc: sucessos += 1
                        else: st.warning(f"Aviso em {cli}: {msg}")
                    except Exception as e: st.error(f"Erro ao processar {cli}: {e}")
                progress_container.empty() 
                st.success(f"🎉 Lote finalizado! {sucessos} clientes gerados com sucesso.")

# ----------------------------------------
# MÓDULO 8: AUDITORIA DO DRIVE
# ----------------------------------------
with tab_auditoria:
    st.write("Varre o Drive MIKA ANALISE para checar se algum cliente não foi atualizado.")
    meses_pt = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_alvo = st.selectbox("Mês Exigido no Título do Arquivo:", meses_pt, index=10)
    pasta_alvo_ui = st.text_input("ID da Pasta a ser varrida:", value='1H7bW0xe2y9FFrEYlU6jNNBGj76iK7LpG') 
    
    if st.button("🔍 Iniciar Auditoria", type="primary"):
        with st.spinner("Varrendo o Google Drive..."):
            drive_service, _ = autenticar_robo()
            try:
                arquivos = listar_arquivos_drive(drive_service, pasta_alvo_ui.strip())
                irregulares = []
                for arq in arquivos:
                    nome_arq = arq['nome'].upper()
                    if nome_arq.startswith('~$') or not nome_arq.endswith(('.XLSX', '.CSV', '.XLS')): continue
                    if any(p in nome_arq for p in PALAVRAS_IGNORAR): continue
                    if mes_alvo.upper() not in nome_arq:
                        irregulares.append({'Pasta / Cliente': arq['pasta'], 'Arquivo Irregular': arq['nome']})
                if irregulares:
                    st.warning(f"⚠️ {len(irregulares)} arquivos estão com o nome desatualizado.")
                    st.dataframe(pd.DataFrame(irregulares))
                else:
                    st.success(f"✅ SUCESSO ABSOLUTO! A auditoria passou em todos os arquivos encontrados!")
            except Exception as e:
                st.error(f"Erro ao acessar a pasta. Verifique o ID e as permissões. ({e})")

# ----------------------------------------
# MÓDULO 9: SUPER CONSOLIDADOR E DASHBOARD
# ----------------------------------------
with tab_consolidado:
    st.write("Varre qualquer pasta, lê abas 'Abrangência' (ou arquivos CSV diretos), alinha os De-Para de colunas e gera um Big Data CSV consolidado.")
    
    meses_filtro = ['(Todos)'] + ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_alvo_cons = st.selectbox("Filtrar por Arquivos do Mês:", meses_filtro, index=0)
    pasta_origem_ui = st.text_input("ID da Pasta de Origem (Onde estão os arquivos):", value='1ypdl4SXSMyiCLQCoiWxob0pzO-00_y40')
    pasta_saida_ui = st.text_input("ID da Pasta de Destino (Onde salvar Consolidado):", value='15T9SvU7p0fBE5QRkdVVHl1x0zsT4n-OI')
    
    if st.button("🚀 Gerar Super Arquivo (CSV)", type="primary"):
        progress_container = st.empty()
        progress_container.markdown(animacao_caminhao(5, "Buscando arquivos no Drive..."), unsafe_allow_html=True)
        drive_service, _ = autenticar_robo()
        
        try:
            arquivos = listar_arquivos_drive(drive_service, pasta_origem_ui.strip())
        except Exception as e:
            progress_container.empty()
            st.error(f"Erro ao acessar a pasta de origem. ({e})")
            st.stop()
            
        arquivos_para_processar = []
        for arq in arquivos:
            nome_arq = arq['nome'].upper()
            if nome_arq.startswith('~$') or not nome_arq.endswith(('.XLSX', '.XLS', '.CSV')): continue
            if any(p in nome_arq for p in PALAVRAS_IGNORAR): continue
            if mes_alvo_cons == '(TODOS)' or mes_alvo_cons.upper() in nome_arq:
                arquivos_para_processar.append(arq)
                
        if not arquivos_para_processar:
            progress_container.empty()
            st.warning(f"⚠️ Nenhum arquivo válido encontrado para este mês (Total lido na pasta: {len(arquivos)} arquivos).")
        else:
            progress_container.markdown(animacao_caminhao(10, f"{len(arquivos_para_processar)} arquivos encontrados. Baixando e empilhando..."), unsafe_allow_html=True)
            
            MAX_LINHAS_EXCEL = 950000
            lote_atual, linhas_acumuladas, total_linhas_geradas = 1, 0, 0
            dfs_lote, arquivos_salvos = [], []
            dash_clientes, dash_estado_stats = set(), []
            total_arqs = len(arquivos_para_processar)
            
            def salvar_fatia(lista_dfs_fatia, numero_lote):
                df_cons = pd.concat(lista_dfs_fatia, ignore_index=True)
                df_cons.replace('nan', '', inplace=True)
                colunas_limpas = []
                lixo_norm = [unicodedata.normalize('NFKD', c.upper()).encode('ASCII', 'ignore').decode('utf-8') for c in COLUNAS_LIXO]
                for c in df_cons.columns:
                    c_up = str(c).upper().strip()
                    c_up_norm = unicodedata.normalize('NFKD', c_up).encode('ASCII', 'ignore').decode('utf-8')
                    c_sem = c_up_norm.replace('?', '')
                    if 'UNNAMED' in c_up or c_up_norm in lixo_norm or c_sem in [l.replace('?', '') for l in lixo_norm]: continue
                    colunas_limpas.append(c)
                
                df_cons = df_cons[colunas_limpas]
                colunas_para_limpar = ['Prazo 3P Puro', 'Prazo 3P + 1', 'CD Origem (3P)', 'PRAZO TOTAL', 'CEPINC', 'CEPFIM', 'IBGE']
                for col in colunas_para_limpar:
                    if col in df_cons.columns:
                        df_cons[col] = df_cons[col].astype(str).str.replace(r'\.0$', '', regex=True).replace('nan', '')
                        
                data_atual = datetime.now().strftime('%Y%m%d_%H%M')
                nome_csv = f'Visao_Completa_Abrangencias_{mes_alvo_cons}_{data_atual}_PARTE{numero_lote}.csv'
                df_cons.to_csv(nome_csv, index=False, sep=';', encoding='utf-8-sig')
                media_csv = MediaFileUpload(nome_csv, mimetype='text/csv')
                drive_service.files().create(body={'name': nome_csv, 'parents': [pasta_saida_ui.strip()]}, media_body=media_csv, supportsAllDrives=True).execute()
                os.remove(nome_csv)
                return len(df_cons), nome_csv

            for i, arq in enumerate(arquivos_para_processar):
                pct = 10 + (((i + 1) / total_arqs) * 80)
                progress_container.markdown(animacao_caminhao(pct, f"Lendo: {arq['nome']}"), unsafe_allow_html=True)
                try:
                    fh = download_bulletproof(drive_service, arq['id'])
                    
                    if arq['nome'].upper().endswith('.CSV'):
                        try:
                            df_oficial = pd.read_csv(fh, sep=';', encoding='utf-8-sig', on_bad_lines='skip')
                            if len(df_oficial.columns) < 2:
                                fh.seek(0)
                                df_oficial = pd.read_csv(fh, sep=',', encoding='utf-8-sig', on_bad_lines='skip')
                        except:
                            fh.seek(0)
                            df_oficial = pd.read_csv(fh, sep=';', encoding='latin1', on_bad_lines='skip')
                    else:
                        df_bruto = pd.read_excel(fh, header=None, sheet_name=None)
                        nome_aba = next((aba for aba in df_bruto.keys() if 'abrang' in unicodedata.normalize('NFKD', aba.lower()).encode('ASCII', 'ignore').decode('utf-8')), None)
                        if not nome_aba: continue
                        df_aba = df_bruto[nome_aba]
                        idx_cabecalho = localizar_cabecalho(df_aba)
                        fh.seek(0)
                        df_oficial = pd.read_excel(fh, header=idx_cabecalho, sheet_name=nome_aba)
                    
                    df_oficial.dropna(axis=1, how='all', inplace=True)
                    col_cep_temp = next((c for c in df_oficial.columns if 'CEP' in str(c).upper()), None)
                    if col_cep_temp: df_oficial.dropna(subset=[col_cep_temp], inplace=True)
                    
                    df_oficial.columns = [normalizar_colunas_depara(c) for c in df_oficial.columns]
                    df_oficial.insert(0, 'NOME_DO_ARQUIVO', arq['nome'])
                    
                    dash_clientes.add(arq['nome'])
                    if 'ESTADO' in df_oficial.columns:
                        col_prz = next((c for c in df_oficial.columns if 'PRAZO TOTAL' in c or 'PRAZO' in c), None)
                        temp_dash = df_oficial[['ESTADO']].copy()
                        temp_dash['PRAZO'] = pd.to_numeric(df_oficial[col_prz], errors='coerce').fillna(0) if col_prz else 0
                        agg = temp_dash.groupby('ESTADO').agg(faixas=('ESTADO', 'count'), soma_prazo=('PRAZO', 'sum')).reset_index()
                        dash_estado_stats.append(agg)
                    
                    if linhas_acumuladas + len(df_oficial) > MAX_LINHAS_EXCEL and linhas_acumuladas > 0:
                        progress_container.markdown(animacao_caminhao(pct, f"Salvando Parte {lote_atual} no Drive..."), unsafe_allow_html=True)
                        ls, cam = salvar_fatia(dfs_lote, lote_atual)
                        total_linhas_geradas += ls
                        arquivos_salvos.append(cam)
                        lote_atual += 1
                        dfs_lote = []
                        linhas_acumuladas = 0
                        
                    dfs_lote.append(df_oficial)
                    linhas_acumuladas += len(df_oficial)
                except Exception as e:
                    st.error(f"Erro ao ler {arq['nome']}: {e}")
            
            if dfs_lote:
                progress_container.markdown(animacao_caminhao(95, f"Salvando última fatia no Drive..."), unsafe_allow_html=True)
                ls, cam = salvar_fatia(dfs_lote, lote_atual)
                total_linhas_geradas += ls
                arquivos_salvos.append(cam)
                    
            progress_container.empty()
            st.success(f"✅ CONSOLIDAÇÃO CONCLUÍDA! {total_linhas_geradas:,} faixas processadas e salvas em {len(arquivos_salvos)} arquivo(s) CSV no Drive.")
            
            if dash_estado_stats:
                st.markdown("---")
                st.subheader("📊 Raio-X da Malha (Dashboards de BI)")
                df_dash = pd.concat(dash_estado_stats).groupby('ESTADO').sum().reset_index()
                df_dash['ESTADO'] = df_dash['ESTADO'].astype(str).str.upper().str.strip().str[:2]
                df_dash = df_dash[df_dash['ESTADO'].isin(COORD_ESTADOS.keys())]
                
                total_faixas = df_dash['faixas'].sum()
                prazo_medio_nacional = (df_dash['soma_prazo'].sum() / total_faixas) if total_faixas > 0 else 0
                df_dash['Prazo Médio (Dias)'] = (df_dash['soma_prazo'] / df_dash['faixas']).round(1)
                
                c1, c2, c3 = st.columns(3)
                c1.metric("📌 Total de Arquivos", f"{len(dash_clientes)}")
                c2.metric("📦 Volume de Faixas (CEPs)", f"{total_faixas:,}".replace(',','.'))
                c3.metric("⏱️ Prazo Médio (SLA)", f"{prazo_medio_nacional:.1f} dias")
                
                st.markdown("<br>", unsafe_allow_html=True)
                col_mapa, col_tabela = st.columns(2)
                with col_mapa:
                    st.markdown("#### 🗺️ Densidade de Cobertura por Estado")
                    df_dash['latitude'] = df_dash['ESTADO'].map(lambda x: COORD_ESTADOS.get(x, [None, None])[0])
                    df_dash['longitude'] = df_dash['ESTADO'].map(lambda x: COORD_ESTADOS.get(x, [None, None]))
                    df_mapa = df_dash.dropna(subset=['latitude', 'longitude']).copy()
                    if not df_mapa.empty:
                        df_mapa['size'] = (df_mapa['faixas'] / df_mapa['faixas'].max()) * 15000
                        st.map(df_mapa, size='size', color='#0080FF', zoom=3)
                with col_tabela:
                    st.markdown("#### 🏆 Ranking de Volume")
                    df_ranking = df_dash[['ESTADO', 'faixas', 'Prazo Médio (Dias)']].sort_values('faixas', ascending=False)
                    df_ranking.rename(columns={'faixas': 'Qtd de Faixas'}, inplace=True)
                    st.dataframe(df_ranking, hide_index=True, use_container_width=True)

# ----------------------------------------
# MÓDULO 4: PAREAMENTO GEOCOM
# ----------------------------------------
with tab_geocom:
    st.write("Resolva buracos na malha fazendo o cruzamento de CEPs para descobrir a GEOCOM exata ou o vizinho mais próximo.")
    
    st.info("📦 **PASSO 1:** Faça o upload do arquivo ALVO e do arquivo de REFERÊNCIA.")
    
    col_alvo, col_ref = st.columns(2)
    with col_alvo:
        arq_alvo = st.file_uploader("Upload do Arquivo ALVO (.xlsx)", type=['xlsx'])
    with col_ref:
        arq_ref = st.file_uploader("Upload do Arquivo de REFERÊNCIA (.xlsx)", type=['xlsx'])
        
    if st.button("⚙️ Iniciar Pareamento Automático", type="primary"):
        if arq_alvo and arq_ref:
            with st.spinner("Lendo arquivos e calculando matriz de distâncias..."):
                try:
                    df_alvo = pd.read_excel(arq_alvo)
                    df_ref = pd.read_excel(arq_ref)
                    
                    df_alvo.columns = df_alvo.columns.str.strip().str.upper()
                    df_ref.columns = df_ref.columns.str.strip().str.upper()
                    
                    colunas_cep = ['CEP INICIAL', 'CEP FINAL']
                    falta_coluna = False
                    
                    for col in colunas_cep:
                        if col not in df_alvo.columns:
                            st.error(f"❌ Coluna '{col}' não encontrada no arquivo ALVO.")
                            falta_coluna = True
                        if col not in df_ref.columns:
                            st.error(f"❌ Coluna '{col}' não encontrada no arquivo de REFERÊNCIA.")
                            falta_coluna = True
                            
                    if not falta_coluna:
                        for col in colunas_cep:
                            df_alvo[col] = pd.to_numeric(df_alvo[col], errors='coerce')
                            df_ref[col] = pd.to_numeric(df_ref[col], errors='coerce')
                            
                        df_alvo = df_alvo.dropna(subset=['CEP INICIAL', 'CEP FINAL']).copy()
                        df_ref = df_ref.dropna(subset=['CEP INICIAL', 'CEP FINAL', 'GEOCOM']).copy()
                        
                        ref_limpa = df_ref[['CEP INICIAL', 'CEP FINAL', 'GEOCOM']].sort_values('CEP INICIAL').reset_index(drop=True)
                        alvo_ordenado = df_alvo.sort_values('CEP INICIAL').reset_index(drop=True)
                        
                        # ETAPA 1: MATCH DIRETO / CONTIDO
                        df_merge = pd.merge_asof(
                            alvo_ordenado,
                            ref_limpa,
                            on='CEP INICIAL',
                            suffixes=('', '_REF'),
                            direction='backward'
                        )
                        
                        cond_contido = (df_merge['CEP FINAL'] <= df_merge['CEP FINAL_REF'])
                        df_merge['GEOCOM_FINAL'] = np.where(cond_contido, df_merge['GEOCOM_REF'], None)
                        df_merge['METODO_MATCH'] = np.where(cond_contido, 'MATCH_DIRETO', None)
                        
                        # ETAPA 2: PROXIMIDADE POR PONTO DE PARTIDA
                        cond_inicial_dentro = df_merge['GEOCOM_FINAL'].isna() & (df_merge['CEP INICIAL'] <= df_merge['CEP FINAL_REF'])
                        df_merge.loc[cond_inicial_dentro, 'GEOCOM_FINAL'] = df_merge.loc[cond_inicial_dentro, 'GEOCOM_REF']
                        df_merge.loc[cond_inicial_dentro, 'METODO_MATCH'] = 'SOBREPOSICAO_FAIXA'
                        
                        # ETAPA 3: VIZINHO MAIS PRÓXIMO
                        linhas_vazias = df_merge['GEOCOM_FINAL'].isna()
                        total_vazios = linhas_vazias.sum()
                        
                        if total_vazios > 0:
                            ref_ceps_ini = ref_limpa['CEP INICIAL'].values
                            ref_geocoms = ref_limpa['GEOCOM'].values
                            
                            def achar_mais_proximo(cep_alvo):
                                idx_proximo = np.abs(ref_ceps_ini - cep_alvo).argmin()
                                return ref_geocoms[idx_proximo]
                                
                            df_merge.loc[linhas_vazias, 'GEOCOM_FINAL'] = df_merge.loc[linhas_vazias, 'CEP INICIAL'].apply(achar_mais_proximo)
                            df_merge.loc[linhas_vazias, 'METODO_MATCH'] = 'VIZINHO_MAIS_PROXIMO'
                            
                        # LIMPEZA FINAL
                        if 'GEOCOM' in df_merge.columns:
                            df_merge = df_merge.drop(columns=['GEOCOM'])
                            
                        df_merge = df_merge.rename(columns={'GEOCOM_FINAL': 'GEOCOM', 'METODO_MATCH': 'STATUS_GEOCOM'})
                        df_merge = df_merge.drop(columns=['CEP FINAL_REF', 'GEOCOM_REF'], errors='ignore')
                        
                        # Preparando o arquivo de saída
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            df_merge.to_excel(writer, index=False, sheet_name='GEOCOM_PROCESSADO')
                        output.seek(0)
                        
                        st.success(f"✅ Sucesso! {len(df_merge)} linhas processadas. Sem linhas vazias.")
                        
                        col_result, col_btn = st.columns(2)
                        with col_result:
                            st.write("📈 Resumo de Atribuição de GEOCOM:")
                            resumo = df_merge['STATUS_GEOCOM'].value_counts().reset_index()
                            resumo.columns = ['Status do Pareamento', 'Qtd de Linhas']
                            st.dataframe(resumo, hide_index=True)
                            
                        with col_btn:
                            st.write("📥 Baixe seu arquivo pronto:")
                            st.download_button(
                                label="⬇️ Baixar Relatório Processado", 
                                data=output, 
                                file_name="BASE_PROCESSADA_COM_GEOCOM.xlsx", 
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                type="primary"
                            )
                except Exception as e:
                    st.error(f"❌ Erro ao processar os arquivos: {e}")
        else:
            st.warning("⚠️ Você precisa anexar os DOIS arquivos (Alvo e Referência) para iniciar o cruzamento.")

# ----------------------------------------
# MÓDULO 5: QUEBRA DE MALHA (LIVE LM -> 1P/3P)
# ----------------------------------------
with tab_quebra:
    st.write("Sincronize as alterações (quebras) de faixa de CEP feitas na LM para as planilhas de 1P e 3P automaticamente.")
    
    if 'analisar_malhas_clicado' not in st.session_state:
        st.session_state.analisar_malhas_clicado = False
    if 'arquivos_gerados' not in st.session_state:
        st.session_state.arquivos_gerados = False
    if 'buffer_1p' not in st.session_state:
        st.session_state.buffer_1p = None
    if 'buffer_3p' not in st.session_state:
        st.session_state.buffer_3p = None
        
    if st.button("🔄 Conectar e Analisar Malhas (LM vs 1P/3P)", type="primary"):
        st.session_state.analisar_malhas_clicado = True
        st.session_state.arquivos_gerados = False 
        
    if st.session_state.analisar_malhas_clicado and not st.session_state.arquivos_gerados:
        progress_container = st.empty()
        progress_container.markdown(animacao_caminhao(20, "Conectando ao Google Sheets e baixando malhas..."), unsafe_allow_html=True)
        
        try:
            df_lm, df_1p, df_3p, ordem_1p, mapa_1p, ordem_3p, mapa_3p = carregar_malhas_vivas()
            progress_container.markdown(animacao_caminhao(60, "Calculando intersecção de CEPs (Diff)..."), unsafe_allow_html=True)
            
            linhas_lm = len(df_lm)
            col_origem_1p = next((c for c in df_1p.columns if 'ORIGEM CD' in c), 'ORIGEM CD')
            col_origem_3p = next((c for c in df_3p.columns if 'ORIGEM' in c), 'ORIGEM')
            
            amostra_1p = df_1p[df_1p[col_origem_1p] == df_1p[col_origem_1p].iloc[0]]
            linhas_amostra_1p = len(amostra_1p)
            
            progress_container.empty()
            
            if linhas_lm != linhas_amostra_1p:
                st.warning(f"⚠️ **Diferença Encontrada!** A planilha LM possui **{linhas_lm}** faixas base, enquanto a amostra do 1P/3P possui **{linhas_amostra_1p}**. Deseja sincronizar e aplicar a herança de SLAs?")
                
                if st.button("⚡ Executar Intersecção e Gerar Arquivos"):
                    with st.spinner("Processando com preservação de cobertura e redespacho..."):
                        
                        # 1P com o novo motor cirúrgico de preservação
                        out_1p = processar_origem_1p_chunk(df_lm, df_1p, col_origem=col_origem_1p, cols_originais=ordem_1p, mapa_reverso=mapa_1p)
                        
                        # 3P com o motor original já homologado
                        out_3p = processar_origem_chunk(df_lm, df_3p, col_origem=col_origem_3p, cols_originais=ordem_3p, mapa_reverso=mapa_3p)
                        
                        st.session_state.buffer_1p = out_1p
                        st.session_state.buffer_3p = out_3p
                        st.session_state.arquivos_gerados = True
                        
                        st.rerun() 
            else:
                st.info("✅ Tudo Sincronizado! A LM, 1P e 3P estão com a mesma quantidade de quebras de CEP no momento.")
                
        except Exception as e:
            progress_container.empty()
            st.error(f"❌ Ocorreu um erro ao processar as malhas: {e}")
            
    if st.session_state.get('arquivos_gerados'):
        st.success("✅ Malhas processadas com sucesso! Arquivos em memória gerados, suas planilhas originais NÃO foram tocadas.")
        c1, c2 = st.columns(2)
        c1.download_button("⬇️ Baixar 1P Sincronizado", data=st.session_state.buffer_1p, file_name="1P_ATUALIZADO.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        c2.download_button("⬇️ Baixar 3P Sincronizado", data=st.session_state.buffer_3p, file_name="3P_ATUALIZADO.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
