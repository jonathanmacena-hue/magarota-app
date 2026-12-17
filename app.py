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

# 🎨 CSS PARA O FUNDO DINÂMICO E ESTILOS
estilo_animado = """
<style>
    /* Fundo Animado (Gradiente se movendo) */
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

    /* Garantir que os textos e botões fiquem legíveis */
    .widget-label { color: #333333 !important; font-weight: bold; font-size: 14px; }
    
    /* Fundo semi-transparente para as caixas de conteúdo não sumirem no fundo animado */
    div[data-testid="stVerticalBlock"] > div {
        background-color: rgba(255, 255, 255, 0.90);
        padding: 15px;
        border-radius: 10px;
    }
    
    /* O menu lateral não recebe o fundo animado, fica sólido para leitura */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
    }
</style>
"""
st.markdown(estilo_animado, unsafe_allow_html=True)

# ==========================================
# 2. IDs DO GOOGLE DRIVE (O Mapa do Robô)
# ==========================================
# Bases Oficiais (Leitura)
ID_MALHA_3P = '1UsSEmgORkGXEl_SXLTMeseYh4koIH3Jy'
ID_LISTA_FILIAIS = '1pnFQPsfy1sJVFm04SmNmBtdXM-62Fcfgy8auj2q_Bg8'
ID_TEMPLATE_COM = '19mtJ7SD0urLs8Bw-UOCvloTDpBCfBUig'
ID_TEMPLATE_SINCLOG = '1HMobofD5nGk5NYB_bHH560PSbDPNRPAn'

# Saídas (Drives Compartilhados - Escrita)
ID_PASTA_COMERCIAL_SAIDA = '1zkWgwXiGi2TMk4WzAl_lm84kwkmskuZ4' 
ID_PASTA_SINCLOG_SAIDA = '1SYoBmqKIm7KlqBC6E1lnoGOe2qo0Y4du'
ID_PASTA_MIKA_ANALISE = '1H7bW0xe2y9FFrEYlU6jNNBGj76iK7LpG'
ID_PASTA_CONSOLIDADO_SAIDA = '15T9SvU7p0fBE5QRkdVVHl1x0zsT4n-OI' # <--- ID ATUALIZADO AQUI!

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

def listar_arquivos_drive(drive_service, id_pasta_mae):
    """Navega pelo Drive via API (Substitui o os.walk para ler pastas de nuvem corporativas)"""
    query_pastas = f"'{id_pasta_mae}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false"
    pastas = drive_service.files().list(q=query_pastas, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
    
    todos_arquivos = []
    for p in pastas:
        if 'HISTORICO' in p['name'].upper() or 'EXCLUSAO' in p['name'].upper():
            continue
        query_arq = f"'{p['id']}' in parents and mimeType!='application/vnd.google-apps.folder' and trashed=false"
        arqs = drive_service.files().list(q=query_arq, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get('files', [])
        for a in arqs:
            todos_arquivos.append({'pasta': p['name'], 'id': a['id'], 'nome': a['name']})
    return todos_arquivos

@st.cache_data(ttl=3600) 
def carregar_bases_referencia():
    drive_service, gc = autenticar_robo()
    fh_3p = download_bulletproof(drive_service, ID_MALHA_3P)
    xls_3p = pd.ExcelFile(fh_3p)
    aba_alvo = next((aba for aba in xls_3p.sheet_names if 'TABELA' in aba.upper() or '3P' in aba.upper() or 'ABRANG' in aba.upper()), xls_3p.sheet_names[0])
    df_3p = pd.read_excel(xls_3p, sheet_name=aba_alvo)
    df_3p.columns = [str(c).strip().upper() for c in df_3p.columns]
    
    planilha = gc.open_by_key(ID_LISTA_FILIAIS)
    try:
        linhas = planilha.worksheet("DE-PARA").get_all_values()
        df_depara = pd.DataFrame(linhas[1:], columns=linhas[0])
        df_depara = df_depara.loc[:, df_depara.columns != '']
    except:
        df_depara = pd.DataFrame()
    return df_3p, df_depara

# ==========================================
# 4. FUNÇÕES DE NEGÓCIO (SANEAMENTO E DE-PARA)
# ==========================================
def formatar_cep(cep_bruto):
    if pd.isna(cep_bruto): return ""
    cep_str = str(cep_bruto).replace('.0', '').strip()
    return ''.join(filter(str.isdigit, cep_str)).zfill(8)[:5] + "-" + ''.join(filter(str.isdigit, cep_str)).zfill(8)[5:]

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

def gerar_proposta(cliente, cd_origem, base_origem, uf_origem, cidade_origem, hora_coleta, regra_prazo, servico_sinclog):
    drive_service, _ = autenticar_robo()
    df_3p, df_depara = carregar_bases_referencia()
    
    col_cd = next((c for c in df_3p.columns if 'CD' in c and 'ORIG' in c), 'CD ORIGEM')
    col_base = next((c for c in df_3p.columns if 'ORIGEM' in c and 'CD' not in c), 'ORIGEM')
    
    df_3p['CD_CLEAN'] = df_3p[col_cd].astype(str).apply(lambda x: ''.join(filter(str.isdigit, x)))
    df_3p['BASE_CLEAN'] = df_3p[col_base].astype(str).str.strip().str.upper()
    cd_str = ''.join(filter(str.isdigit, str(cd_origem)))
    base_str = str(base_origem).strip().upper()
    
    df_filtrado = df_3p[(df_3p['CD_CLEAN'] == cd_str) & (df_3p['BASE_CLEAN'] == base_str)].copy()
    if df_filtrado.empty:
        return False, f"❌ CD '{cd_str}' e Base '{base_str}' não encontrados na Malha 3P."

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
        col_uf = next((c for c in df_depara.columns if 'ESTADO' in c or 'UF' in c), 'ESTADO')
        col_fat = next((c for c in df_depara.columns if 'FATURA' in c), 'UNIDADE DE FATURAMENTO')
        col_dev = next((c for c in df_depara.columns if 'DEVOLU' in c), 'UNIDADE DE DEVOLUÇÃO')
        linha_depara = df_depara[df_depara[col_uf].str.strip().str.upper() == str(uf_origem).strip().upper()]
        if not linha_depara.empty:
            uni_fat = linha_depara.iloc[0].get(col_fat, '')
            uni_dev = linha_depara.iloc[0].get(col_dev, '')

    nome_seguro = re.sub(r'[\\/*?:"<>|]', "-", f"{cliente.strip()} - {base_str}")

    # COMERCIAL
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

    # SINCLOG
    fh_sin = download_bulletproof(drive_service, ID_TEMPLATE_SINCLOG)
    wb_sin = openpyxl.load_workbook(fh_sin)
    ws_sin = wb_sin.active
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
        ws_sin.cell(row=idx, column=11, value=uni_fat)
        ws_sin.cell(row=idx, column=15, value=uni_dev)
        ws_sin.cell(row=idx, column=16, value=servico_sinclog)
        
    nome_arq_sin = f"Fila de Proposta - {nome_seguro} (Sinclog).xlsx"
    wb_sin.save(nome_arq_sin)
    media_sin = MediaFileUpload(nome_arq_sin, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    drive_service.files().create(body={'name': nome_arq_sin, 'parents': [ID_PASTA_SINCLOG_SAIDA]}, media_body=media_sin, supportsAllDrives=True).execute()
    os.remove(nome_arq_sin)

    return True, f"✅ Tabelas do cliente **{cliente}** geradas com sucesso!"

# ==========================================
# 5. MENU LATERAL (SIDEBAR)
# ==========================================
with st.sidebar:
    if os.path.exists("logo.png"):
        st.image("logo.png", use_container_width=True)
    else:
        st.markdown("<h2 style='text-align: center; color: #0080FF;'>📦 Magarota Logística</h2>", unsafe_allow_html=True)
        
    st.title("Menu Principal")
    modulo_selecionado = st.radio(
        "Selecione a Ferramenta:",
        [
            "🏠 Tela Inicial", 
            "📦 1. Gerador de Propostas", 
            "🔍 2. Auditoria do Drive", 
            "📊 3. Super Consolidador"
        ]
    )
    st.markdown("---")
    st.caption("Desenvolvido para Inteligência Logística")

# ==========================================
# 6. ROTEAMENTO DE PÁGINAS (Puxando a ferramenta certa)
# ==========================================
if modulo_selecionado == "🏠 Tela Inicial":
    st.title("🚚 Painel Central - Inteligência Logística")
    st.markdown("""
    Bem-vindo ao seu novo **Portal de Automações Logísticas!**
    
    A inteligência dos notebooks foi movida integralmente para este portal em nuvem para garantir uma operação contínua, rápida e imune a erros locais. Navegue pelo menu lateral para acessar as ferramentas.
    """)
    st.info("👈 Use o menu à esquerda para começar!")

# ----------------------------------------
# MÓDULO 1: GERADOR DE PROPOSTAS
# ----------------------------------------
elif modulo_selecionado == "📦 1. Gerador de Propostas":
    st.title("📦 Gerador de Propostas")
    st.write("Crie novas tabelas de abrangência (Comercial e Sinclog) do zero baseadas na Malha 3P.")
    
    tab_ind, tab_lote = st.tabs(["👤 Geração Individual", "📂 Geração em Lote"])

    with tab_ind:
        col1, col2, col3 = st.columns(3)
        with col1:
            cliente_ui = st.text_input("Cliente:", placeholder="Ex: AMARO")
            uf_origem_ui = st.selectbox("UF Origem:", ["SP", "RJ", "MG", "ES", "SC", "PR", "RS", "BA", "CE", "DF", "GO", "PE"])
            cd_origem_ui = st.selectbox("CD Origem (Números):", ["300", "490", "590", "1100", "1500", "2500", "2900", "5350", "991", "996"])
        with col2:
            cidade_origem_ui = st.text_input("Cidade Origem:", placeholder="Ex: SÃO PAULO")
            base_origem_ui = st.text_input("Base Origem 3P:", placeholder="Ex: HOSA")
        with col3:
            hora_coleta_ui = st.text_input("Hora de Coleta:", placeholder="Ex: 14:00")
            regra_prazo_ui = st.selectbox("Regra de Prazo:", ["0 (Igual ao 3P)", "1 (+1 Dia)"])
            servico_ui = st.selectbox("Serviço Sinclog:", ["ENT_CONV", "SAME_DAY"])
            
        if st.button("🚀 Gerar Tabelas", type="primary"):
            if not cliente_ui or not base_origem_ui: st.error("⚠️ Preencha Cliente e Base Origem!")
            else:
                with st.spinner('Acessando malha e gerando arquivos...'):
                    try:
                        sucesso, msg = gerar_proposta(cliente_ui, cd_origem_ui, base_origem_ui, uf_origem_ui, cidade_origem_ui, hora_coleta_ui, regra_prazo_ui, servico_ui)
                        if sucesso: st.success(msg)
                        else: st.error(msg)
                    except Exception as e: st.error(f"❌ Erro Crítico: {e}")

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
                msg_status = st.info("Iniciando processamento em lote. Aguarde...")
                sucessos = 0
                for i, row in df_lote.iterrows():
                    cli = str(row.get('Cliente', ''))
                    if cli == 'nan' or not cli: continue
                    msg_status.info(f"⏳ Gerando **{cli}**...")
                    cd_val = str(row.get('CD Origem', '')).replace('.0', '')
                    try:
                        suc, msg = gerar_proposta(cli, cd_val, str(row.get('Origem 3P', '')), str(row.get('UF Origem', '')), str(row.get('Cidade Origem', '')), str(row.get('Hora Coleta', '')), str(row.get('Regra', '0')), str(row.get('Servico Sinclog', 'ENT_CONV')))
                        if suc: sucessos += 1
                        else: st.warning(f"Aviso em {cli}: {msg}")
                    except Exception as e: st.error(f"Erro ao processar {cli}: {e}")
                msg_status.empty() 
                st.success(f"🎉 Lote finalizado! {sucessos} clientes gerados com sucesso.")

# ----------------------------------------
# MÓDULO 8: AUDITORIA DO DRIVE
# ----------------------------------------
elif modulo_selecionado == "🔍 2. Auditoria do Drive":
    st.title("🔍 Auditoria de Nomes do Drive")
    st.write("Varre a pasta MIKA ANALISE para checar se algum cliente não foi atualizado/renomeado.")
    
    meses_pt = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_alvo = st.selectbox("Mês Exigido no Título do Arquivo:", meses_pt, index=10)
    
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
                df_irr = pd.DataFrame(irregulares)
                st.warning(f"⚠️ {len(df_irr)} arquivos estão com o nome desatualizado.")
                st.dataframe(df_irr)
            else:
                st.success(f"✅ SUCESSO ABSOLUTO! A auditoria passou em todos os arquivos da pasta!")

# ----------------------------------------
# MÓDULO 9: SUPER CONSOLIDADOR
# ----------------------------------------
elif modulo_selecionado == "📊 3. Super Consolidador":
    st.title("📊 Super Consolidador de Malhas")
    st.write("Varre o MIKA ANALISE, alinha os De-Para de colunas e gera um Big Data CSV consolidado.")
    
    meses_filtro = ['(Todos)'] + ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_alvo = st.selectbox("Filtrar por Arquivos do Mês:", meses_filtro, index=11)
    
    if st.button("🚀 Gerar Super Arquivo (CSV)", type="primary"):
        if 'COLE_AQUI' in ID_PASTA_CONSOLIDADO_SAIDA:
            st.error("⚠️ Atenção: Cole o ID da pasta 'NOVO CONSOLIDADO' no código do GitHub (ID_PASTA_CONSOLIDADO_SAIDA)!")
        else:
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
                msg_status.warning("⚠️ Nenhum arquivo oficial encontrado para este mês.")
            else:
                msg_status.info(f"📦 {len(arquivos_para_processar)} arquivos encontrados. Baixando e empilhando... (Isso vai levar alguns minutos)")
                
                lista_dfs = []
                my_bar = st.progress(0)
                total_arqs = len(arquivos_para_processar)
                
                # Regras Anti-Memória do Excel
                MAX_LINHAS_EXCEL = 950000
                lote_atual = 1
                linhas_acumuladas = 0
                dfs_lote = []
                arquivos_salvos = []
                total_linhas_geradas = 0
                
                def salvar_fatia(lista_dfs_fatia, numero_lote):
                    df_cons = pd.concat(lista_dfs_fatia, ignore_index=True)
                    df_cons.replace('nan', '', inplace=True)
                    
                    # Limpeza das colunas Lixo
                    colunas_limpas = []
                    lixo_norm = [unicodedata.normalize('NFKD', c.upper()).encode('ASCII', 'ignore').decode('utf-8') for c in COLUNAS_LIXO]
                    for c in df_cons.columns:
                        c_up = str(c).upper().strip()
                        c_up_norm = unicodedata.normalize('NFKD', c_up).encode('ASCII', 'ignore').decode('utf-8')
                        c_sem = c_up_norm.replace('?', '')
                        if 'UNNAMED' in c_up: continue
                        if c_up_norm in lixo_norm or c_sem in [l.replace('?', '') for l in lixo_norm]: continue
                        colunas_limpas.append(c)
                    
                    df_cons = df_cons[colunas_limpas]
                    
                    # Cortar decimais das colunas chaves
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

                # Varredura de extração
                for i, arq in enumerate(arquivos_para_processar):
                    my_bar.progress((i + 1) / total_arqs, text=f"Lendo: {arq['nome']}")
                    try:
                        fh = download_bulletproof(drive_service, arq['id'])
                        df_bruto = pd.read_excel(fh, header=None, sheet_name=None)
                        
                        nome_aba = None
                        for aba in df_bruto.keys():
                            n_low = unicodedata.normalize('NFKD', aba.lower()).encode('ASCII', 'ignore').decode('utf-8')
                            if 'abrang' in n_low:
                                nome_aba = aba
                                break
                                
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
                
                # Salva a sobra
                if dfs_lote:
                    msg_status.info(f"Salvando última fatia (Parte {lote_atual}) no Drive...")
                    ls, cam = salvar_fatia(dfs_lote, lote_atual)
                    total_linhas_geradas += ls
                    arquivos_salvos.append(cam)
                        
                msg_status.empty()
                my_bar.empty()
                st.success(f"✅ SUCESSO ABSOLUTO! {total_linhas_geradas:,} linhas processadas e particionadas em {len(arquivos_salvos)} arquivo(s) CSV no Drive.")
