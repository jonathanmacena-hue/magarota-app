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

# ==========================================
# CONFIGURAÇÃO DA PÁGINA (Deve ser a 1ª linha)
# ==========================================
st.set_page_config(page_title="Magarota | Logística", page_icon="🚚", layout="wide")

# ==========================================
# VARIÁVEIS GLOBAIS E AUTENTICAÇÃO
# ==========================================
ID_MALHA_3P = '1UsSEmgORkGXEl_SXLTMeseYh4koIH3Jy'
ID_LISTA_FILIAIS = '1pnFQPsfy1sJVFm04SmNmBtdXM-62Fcfgy8auj2q_Bg8'
ID_TEMPLATE_COM = '19mtJ7SD0urLs8Bw-UOCvloTDpBCfBUig'
ID_TEMPLATE_SINCLOG = '1HMobofD5nGk5NYB_bHH560PSbDPNRPAn'
ID_PASTA_COMERCIAL_SAIDA = '1zkWgwXiGi2TMk4WzAl_lm84kwkmskuZ4' 
ID_PASTA_SINCLOG_SAIDA = '1SYoBmqKIm7KlqBC6E1lnoGOe2qo0Y4du'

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

@st.cache_data(ttl=3600) 
def carregar_bases_referencia():
    drive_service, gc = autenticar_robo()
    fh_3p = download_bulletproof(drive_service, ID_MALHA_3P)
    xls_3p = pd.ExcelFile(fh_3p)
    aba_alvo = xls_3p.sheet_names[0]
    for aba in xls_3p.sheet_names:
        if 'TABELA' in aba.upper() or '3P' in aba.upper() or 'ABRANG' in aba.upper():
            aba_alvo = aba
            break
    df_3p = pd.read_excel(xls_3p, sheet_name=aba_alvo)
    df_3p.columns = [str(c).strip().upper() for c in df_3p.columns]
    
    planilha = gc.open_by_key(ID_LISTA_FILIAIS)
    try:
        linhas = planilha.worksheet("DE-PARA").get_all_values()
        df_depara = pd.DataFrame(linhas[1:], columns=linhas[0])
        df_depara = df_depara.loc[:, df_depara.columns != '']
        df_depara.columns = [str(c).strip().upper() for c in df_depara.columns]
    except:
        df_depara = pd.DataFrame()
    return df_3p, df_depara

def formatar_cep(cep_bruto):
    if pd.isna(cep_bruto): return ""
    cep_str = str(cep_bruto).replace('.0', '').strip()
    cep_str = ''.join(filter(str.isdigit, cep_str)).zfill(8)
    return f"{cep_str[:5]}-{cep_str[5:]}"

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
        cds_disp = df_3p['CD_CLEAN'].dropna().unique()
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
    col_risco_atu = next((c for c in df_filtrado.columns if 'RISCO' in c and 'ATUAL' in c), None)
    if not col_risco_atu: col_risco_atu = next((c for c in df_filtrado.columns if 'RISCO' in c and 'SINC' not in c), 'CLASSIFICAÇÃO DE RISCO ATUAL')

    df_filtrado['PRAZO_CALC'] = pd.to_numeric(df_filtrado.get(col_prazo, 0), errors='coerce').fillna(0)
    if str(regra_prazo) == '1' or '1' in str(regra_prazo):
        df_filtrado['PRAZO_CALC'] += 1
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

    # Comercial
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

    # Sinclog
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

    return True, f"✅ Tabelas Comercial e Sinclog do cliente **{cliente}** geradas com sucesso!"


# ==========================================
# 4. CRIAÇÃO DO MENU LATERAL (SIDEBAR) E TELAS
# ==========================================

# Desenha o Menu na Lateral (Sidebar)
with st.sidebar:
    st.image("https://upload.wikimedia.org/wikipedia/commons/thumb/c/ca/Magazine_Luiza_logo_%282020%29.svg/800px-Magazine_Luiza_logo_%282020%29.svg.png", width=150)
    st.title("Menu Principal")
    
    modulo_selecionado = st.radio(
        "Selecione a Ferramenta:",
        [
            "🏠 Tela Inicial", 
            "📦 1. Gerador de Propostas", 
            "🔍 2. Auditoria do Drive (Em breve)", 
            "📊 3. Super Consolidador (Em breve)"
        ]
    )
    
    st.markdown("---")
    st.caption("Desenvolvido para Inteligência Logística")


# ==========================================
# 5. ROTEAMENTO DAS TELAS (O que aparece no meio)
# ==========================================

if modulo_selecionado == "🏠 Tela Inicial":
    st.title("🚚 Painel Central - Inteligência Logística")
    st.markdown("""
    Bem-vindo ao seu novo Portal de Automações Logísticas!
    
    Navegue pelo menu lateral para acessar as ferramentas. Todas as automações criadas no laboratório (Colab) estão sendo migradas para este portal para facilitar a sua operação diária.
    """)
    st.info("👈 Use o menu à esquerda para começar!")

elif modulo_selecionado == "📦 1. Gerador de Propostas":
    st.title("📦 Gerador de Propostas - Inteligência Logística")
    st.markdown("Crie novas tabelas de abrangência (Comercial e Sinclog) e salve diretamente em um Drive Compartilhado.")

    tab_individual, tab_lote = st.tabs(["👤 Geração Individual", "📂 Geração em Lote (Excel)"])

    with tab_individual:
        st.subheader("Dados da Operação")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            cliente_ui = st.text_input("Cliente:", placeholder="Ex: AMARO")
            uf_origem_ui = st.selectbox("UF Origem:", ["SP", "RJ", "MG", "ES", "SC", "PR", "RS", "BA", "CE", "DF", "GO", "PE"])
            cd_origem_ui = st.selectbox("CD Origem (Apenas Números):", ["300", "490", "590", "1100", "1500", "2500", "2900", "5350", "991", "996"])
            
        with col2:
            cidade_origem_ui = st.text_input("Cidade de Origem:", placeholder="Ex: SÃO PAULO")
            base_origem_ui = st.text_input("Base Origem 3P:", placeholder="Ex: HOSA")
            
        with col3:
            hora_coleta_ui = st.text_input("Hora de Coleta:", placeholder="Ex: 14:00")
            regra_prazo_ui = st.selectbox("Regra de Prazo:", ["0 (Igual ao 3P)", "1 (+1 Dia)"])
            servico_ui = st.selectbox("Serviço Sinclog:", ["ENT_CONV", "SAME_DAY"])
            
        st.markdown("---")
        if st.button("🚀 Gerar Tabelas (Salvar no Drive Compartilhado)", type="primary"):
            if not cliente_ui or not base_origem_ui:
                st.error("⚠️ Preencha os campos obrigatórios: Cliente e Base Origem!")
            else:
                with st.spinner('Acessando malha e gerando arquivos no Google Drive...'):
                    try:
                        sucesso, msg = gerar_proposta(cliente_ui, cd_origem_ui, base_origem_ui, uf_origem_ui, cidade_origem_ui, hora_coleta_ui, regra_prazo_ui, servico_ui)
                        if sucesso: st.success(msg)
                        else: st.error(msg)
                    except Exception as e:
                        st.error(f"❌ Erro Crítico: {e}")

    with tab_lote:
        st.subheader("Processamento em Massa via Excel")
        st.info("Utilize a planilha modelo para preencher vários clientes de uma vez e faça o upload abaixo.")
        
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
                    msg_status.info(f"⏳ Processando cliente {i+1} de {len(df_lote)}: Gerando **{cli}**...")
                    cd_val = str(row.get('CD Origem', '')).replace('.0', '')
                    base_val = str(row.get('Origem 3P', ''))
                    regra_val = str(row.get('Regra', '0'))
                    serv_val = str(row.get('Servico Sinclog', 'ENT_CONV'))
                    if serv_val.lower() == 'nan': serv_val = ""
                    try:
                        suc, msg = gerar_proposta(cli, cd_val, base_val, str(row.get('UF Origem', '')), str(row.get('Cidade Origem', '')), str(row.get('Hora Coleta', '')), regra_val, serv_val)
                        if suc: sucessos += 1
                        else: st.warning(f"Aviso em {cli}: {msg}")
                    except Exception as e:
                        st.error(f"Erro ao processar {cli}: {e}")
                msg_status.empty() 
                st.success(f"🎉 Lote finalizado! {sucessos} clientes gerados com sucesso no Drive Compartilhado.")

elif modulo_selecionado == "🔍 2. Auditoria do Drive (Em breve)":
    st.title("🔍 Auditoria de Nomes do Drive")
    st.warning("Este módulo será importado do Colab em breve. A tela ficará aqui!")

elif modulo_selecionado == "📊 3. Super Consolidador (Em breve)":
    st.title("📊 Super Consolidador de Big Data")
    st.warning("Este módulo será importado do Colab em breve. A tela ficará aqui!")
