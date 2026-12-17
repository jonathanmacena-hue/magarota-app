import streamlit as st
import pandas as pd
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

warnings.filterwarnings('ignore')

# ==========================================
# 1. CONFIGURAÇÕES VISUAIS DO SITE (COM FUNDO ANIMADO)
# ==========================================
st.set_page_config(page_title="Magarota | Inteligência Logística", page_icon="📦", layout="wide")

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
        background-color: #FFFFFF !important;
    }
</style>
"""
st.markdown(estilo_animado, unsafe_allow_html=True)

# COORDENADAS PARA O MAPA LOGÍSTICO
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

# ==========================================
# 2. IDs DO GOOGLE DRIVE
# ==========================================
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
    gc = gspread.authorize(creds)
    return drive_service, gc

def download_bulletproof(drive_service, file_id):
    try:
        req = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, req)
        while not downloader.next_chunk(): pass
        fh.seek(0)
        return fh
    except Exception:
        req = drive_service.files().export_media(fileId=file_id, mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, req)
        while not downloader.next_chunk(): pass
        fh.seek(0)
        return fh

def listar_arquivos_drive(drive_service, id_pasta_mae, nome_pasta_atual="RAIZ"):
    """Navega pelo Drive via API de forma Recursiva (Procura em todas as subpastas e na raiz)"""
    arquivos_encontrados = []
    
    # 1. Pega os arquivos soltos nesta pasta
    query_arq = f"'{id_pasta_mae}' in parents and mimeType!='application/vnd.google-apps.folder' and trashed=false"
    try:
        arqs = drive_service.files().list(q=query_arq, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
        for a in arqs:
            arquivos_encontrados.append({'pasta': nome_pasta_atual, 'id': a['id'], 'nome': a['name']})
    except: pass
        
    # 2. Pega as subpastas e entra nelas (Efeito Raio-X)
    query_pastas = f"'{id_pasta_mae}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false"
    try:
        pastas = drive_service.files().list(q=query_pastas, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
        for p in pastas:
            if 'HISTORICO' in p['name'].upper() or 'EXCLUSAO' in p['name'].upper():
                continue
            # Chama a função de novo para mergulhar na subpasta
            arquivos_encontrados.extend(listar_arquivos_drive(drive_service, p['id'], p['name']))
    except: pass
        
    return arquivos_encontrados

# ==========================================
# 4. FUNÇÕES DE NEGÓCIO (SANEAMENTO E DE-PARA)
# ==========================================
def normalizar_colunas_depara(nome_coluna):
    if pd.isna(nome_coluna): return "UNNAMED"
    t = str(nome_coluna).upper().strip()
    t = unicodedata.normalize('NFKD', t).encode('ASCII', 'ignore').decode('utf-8')
    t = " ".join(t.split()) 
    if t in ['BASE', 'BASE ENTREGA', 'ABRANGENCIA 1P E FULL']: return 'BASE'
    if t in ['CEPINIC', 'CEPINC', 'CEP INICIAL', 'CEP INICIAL DE COLETA']: return 'CEPINC'
    if t in ['CEPFIM', 'CEP FINAL']: return 'CEPFIM'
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

# ==========================================
# 5. TELAS DO PAINEL DE INTELIGÊNCIA
# ==========================================
with st.sidebar:
    if os.path.exists("logo.png"): st.image("logo.png", use_container_width=True)
    else: st.markdown("<h2 style='text-align: center; color: #0080FF;'>📦 Magarota</h2>", unsafe_allow_html=True)
    st.title("Menu Principal")
    modulo_selecionado = st.radio("Selecione a Ferramenta:", ["🏠 Tela Inicial", "📦 1. Gerador de Propostas", "🔍 2. Auditoria do Drive", "📊 3. Super Consolidador"])
    st.markdown("---")
    st.caption("Inteligência Logística")

if modulo_selecionado == "🏠 Tela Inicial":
    st.title("🚚 Painel Central - Inteligência Logística")
    st.markdown("Bem-vindo ao seu novo **Portal de Automações Logísticas!** Utilize o menu para acessar as ferramentas de nuvem.")

elif modulo_selecionado == "📦 1. Gerador de Propostas":
    st.title("📦 Gerador de Propostas (Em Manutenção)")
    st.info("Para testar esta ferramenta, acesse o painel pelo menu principal.")

elif modulo_selecionado == "🔍 2. Auditoria do Drive":
    st.title("🔍 Auditoria de Nomes do Drive")
    st.write("Varre o Drive MIKA ANALISE para checar se algum cliente não foi atualizado.")
    meses_pt = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_alvo = st.selectbox("Mês Exigido no Título:", meses_pt, index=10)
    
    if st.button("🔍 Iniciar Auditoria", type="primary"):
        with st.spinner("Varrendo o Google Drive..."):
            drive_service, _ = autenticar_robo()
            arquivos = listar_arquivos_drive(drive_service, ID_PASTA_MIKA_ANALISE)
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
                st.success(f"✅ SUCESSO ABSOLUTO! A auditoria passou em todos os {len(arquivos)} arquivos oficiais.")

elif modulo_selecionado == "📊 3. Super Consolidador":
    st.title("📊 Super Consolidador & Dashboard")
    st.write("Gera o CSV unificado de Big Data e apresenta o Raio-X da Malha (Mapas e Gráficos).")
    
    meses_filtro = ['(Todos)'] + ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    # 🎯 DICA: Use "(Todos)" para forçar ele a ler a pasta inteira!
    mes_alvo = st.selectbox("Filtrar por Mês:", meses_filtro, index=0) 
    
    if st.button("🚀 Gerar Consolidado & Dashboard", type="primary"):
        msg_status = st.info("Buscando arquivos no Drive...")
        drive_service, _ = autenticar_robo()
        arquivos = listar_arquivos_drive(drive_service, ID_PASTA_MIKA_ANALISE)
        
        arquivos_para_processar = []
        for arq in arquivos:
            nome_arq = arq['nome'].upper()
            if nome_arq.startswith('~$') or not nome_arq.endswith(('.XLSX', '.XLS')): continue
            if any(p in nome_arq for p in PALAVRAS_IGNORAR): continue
            if mes_alvo == '(TODOS)' or mes_alvo.upper() in nome_arq:
                arquivos_para_processar.append(arq)
                
        if not arquivos_para_processar:
            msg_status.warning(f"⚠️ Nenhum arquivo encontrado no Drive (Total lido: {len(arquivos)} arquivos). Verifique se o Mês selecionado confere com o nome dos arquivos.")
        else:
            msg_status.info(f"📦 {len(arquivos_para_processar)} arquivos encontrados. Baixando e empilhando... (Isso vai levar alguns minutos)")
            
            # Variáveis do Arquivo e do Dashboard
            MAX_LINHAS_EXCEL = 950000
            lote_atual, linhas_acumuladas, total_linhas_geradas = 1, 0, 0
            dfs_lote, arquivos_salvos = [], []
            
            # Dados de Dashboard (Memória Leve)
            dash_clientes = set()
            dash_estado_stats = []
            
            my_bar = st.progress(0)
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
                
                # Tratamento Decimal (.0)
                colunas_para_limpar = ['Prazo 3P Puro', 'Prazo 3P + 1', 'CD Origem (3P)', 'PRAZO TOTAL', 'CEPINC', 'CEPFIM', 'IBGE']
                for col in colunas_para_limpar:
                    if col in df_cons.columns:
                        df_cons[col] = df_cons[col].astype(str).str.replace(r'\.0$', '', regex=True).replace('nan', '')
                        
                data_atual = datetime.now().strftime('%Y%m%d_%H%M')
                nome_csv = f'Visao_Completa_Abrangencias_{mes_alvo}_{data_atual}_PARTE{numero_lote}.csv'
                
                df_cons.to_csv(nome_csv, index=False, sep=';', encoding='utf-8-sig')
                media_csv = MediaFileUpload(nome_csv, mimetype='text/csv')
                drive_service.files().create(body={'name': nome_csv, 'parents': [ID_PASTA_CONSOLIDADO_SAIDA]}, media_body=media_csv, supportsAllDrives=True).execute()
                os.remove(nome_csv)
                return len(df_cons), nome_csv

            # Varredura dos arquivos (Download e Preparo)
            for i, arq in enumerate(arquivos_para_processar):
                my_bar.progress((i + 1) / total_arqs, text=f"Lendo: {arq['nome']}")
                try:
                    fh = download_bulletproof(drive_service, arq['id'])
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
                    
                    # --- EXTRAÇÃO DE DADOS PARA O DASHBOARD ---
                    dash_clientes.add(arq['nome'])
                    if 'ESTADO' in df_oficial.columns:
                        col_prz = next((c for c in df_oficial.columns if 'PRAZO TOTAL' in c or 'PRAZO' in c), None)
                        temp_dash = df_oficial[['ESTADO']].copy()
                        temp_dash['PRAZO'] = pd.to_numeric(df_oficial[col_prz], errors='coerce').fillna(0) if col_prz else 0
                        
                        agg = temp_dash.groupby('ESTADO').agg(faixas=('ESTADO', 'count'), soma_prazo=('PRAZO', 'sum')).reset_index()
                        dash_estado_stats.append(agg)
                    # ----------------------------------------
                    
                    if linhas_acumuladas + len(df_oficial) > MAX_LINHAS_EXCEL and linhas_acumuladas > 0:
                        msg_status.info(f"Salvando Parte {lote_atual} no Drive...")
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
            
            # Salva o restinho
            if dfs_lote:
                msg_status.info(f"Salvando última fatia (Parte {lote_atual}) no Drive...")
                ls, cam = salvar_fatia(dfs_lote, lote_atual)
                total_linhas_geradas += ls
                arquivos_salvos.append(cam)
                    
            msg_status.empty()
            my_bar.empty()
            st.success(f"✅ CONSOLIDAÇÃO CONCLUÍDA! {total_linhas_geradas:,} faixas processadas e salvas em {len(arquivos_salvos)} arquivo(s) CSV no Drive.")
            
            # ==========================================
            # RENDERIZAÇÃO DO DASHBOARD (MAPAS E GRÁFICOS)
            # ==========================================
            if dash_estado_stats:
                st.markdown("---")
                st.subheader("📊 Raio-X da Malha (Dashboards de BI)")
                
                # Une os pequenos relatórios em um só
                df_dash = pd.concat(dash_estado_stats).groupby('ESTADO').sum().reset_index()
                
                # Remove lixo de digitação na coluna Estado
                df_dash['ESTADO'] = df_dash['ESTADO'].astype(str).str.upper().str.strip().str[:2]
                df_dash = df_dash[df_dash['ESTADO'].isin(COORD_ESTADOS.keys())]
                
                total_faixas = df_dash['faixas'].sum()
                prazo_medio_nacional = (df_dash['soma_prazo'].sum() / total_faixas) if total_faixas > 0 else 0
                df_dash['Prazo Médio (Dias)'] = (df_dash['soma_prazo'] / df_dash['faixas']).round(1)
                
                # Três cartões de indicadores (KPIs)
                c1, c2, c3 = st.columns(3)
                c1.metric("📌 Total de Arquivos", f"{len(dash_clientes)}")
                c2.metric("📦 Volume de Faixas (CEPs)", f"{total_faixas:,}".replace(',','.'))
                c3.metric("⏱️ Prazo Médio (SLA)", f"{prazo_medio_nacional:.1f} dias")
                
                st.markdown("<br>", unsafe_allow_html=True)
                
                # MAPA VS TABELA
                col_mapa, col_tabela = st.columns()
                
                with col_mapa:
                    st.markdown("#### 🗺️ Densidade de Cobertura por Estado")
                    st.markdown("O tamanho das bolhas indica o volume de faixas atendidas em cada região.")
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
