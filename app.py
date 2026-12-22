# ----------------------------------------
# MÓDULO 5: QUEBRA DE MALHA (LIVE LM -> 1P/3P)
# ----------------------------------------
with tab_quebra:
    st.write("Sincronize as alterações (quebras) de faixa de CEP feitas na LM para as planilhas de 1P e 3P automaticamente.")
    
    # 1. Guarda na memória que o botão de analisar foi clicado
    if 'analise_malha_concluida' not in st.session_state:
        st.session_state.analise_malha_concluida = False

    # 2. Quando o usuário clica, ativamos a variável no state
    if st.button("🔄 Conectar e Analisar Malhas (LM vs 1P/3P)", type="primary"):
        st.session_state.analise_malha_concluida = True

    # 3. Executa o fluxo se o botão já foi clicado (isso impede a tela de sumir)
    if st.session_state.analise_malha_concluida:
        progress_container = st.empty()
        progress_container.markdown(animacao_caminhao(20, "Conectando ao Google Sheets e baixando malhas..."), unsafe_allow_html=True)
        
        try:
            # Puxando em cache
            df_lm, df_1p, df_3p = carregar_malhas_vivas()
            progress_container.markdown(animacao_caminhao(60, "Calculando intersecção de CEPs (Diff)..."), unsafe_allow_html=True)
            
            linhas_lm = len(df_lm)
            
            col_origem_1p = next((c for c in df_1p.columns if 'ORIGEM CD' in c), 'ORIGEM CD')
            col_origem_3p = next((c for c in df_3p.columns if 'ORIGEM' in c), 'ORIGEM')
            
            amostra_1p = df_1p[df_1p[col_origem_1p] == df_1p[col_origem_1p].iloc[0]]
            linhas_amostra_1p = len(amostra_1p)
            
            progress_container.empty()
            
            if linhas_lm != linhas_amostra_1p:
                st.warning(f"⚠️ **Diferença Encontrada!** A planilha LM possui **{linhas_lm}** faixas base, enquanto a amostra do 1P/3P possui **{linhas_amostra_1p}**. Deseja sincronizar e aplicar a herança de SLAs?")
                
                # Botão de ação (agora protegido pelo session_state)
                if st.button("⚡ Executar Intersecção e Gerar Arquivos"):
                    with st.spinner("Multiplicando origens e herdando prazos... Isso pode levar alguns segundos..."):
                        
                        df_1p_novo = sincronizar_malha_por_origem(df_lm, df_1p, col_origem=col_origem_1p)
                        df_3p_novo = sincronizar_malha_por_origem(df_lm, df_3p, col_origem=col_origem_3p)
                        
                        st.success("✅ Malhas processadas com sucesso! Arquivos em memória gerados, suas planilhas originais NÃO foram tocadas.")
                        
                        out_1p = io.BytesIO()
                        df_1p_novo.to_excel(out_1p, index=False, engine='openpyxl')
                        out_1p.seek(0)
                        
                        out_3p = io.BytesIO()
                        df_3p_novo.to_excel(out_3p, index=False, engine='openpyxl')
                        out_3p.seek(0)
                        
                        c1, c2 = st.columns(2)
                        c1.download_button("⬇️ Baixar 1P Sincronizado", data=out_1p, file_name="1P_ATUALIZADO.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
                        c2.download_button("⬇️ Baixar 3P Sincronizado", data=out_3p, file_name="3P_ATUALIZADO.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            else:
                st.info("✅ Tudo Sincronizado! A LM, 1P e 3P estão com a mesma quantidade de quebras de CEP no momento.")
                
        except Exception as e:
            progress_container.empty()
            st.error(f"❌ Ocorreu um erro ao processar as malhas: {e}")
