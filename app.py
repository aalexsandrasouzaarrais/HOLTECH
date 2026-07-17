import streamlit as st
import pandas as pd
import io
from validador import validar_planilhas
import unicodedata
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.comments import Comment

if 'erros_validacao' not in st.session_state:
    st.session_state['erros_validacao'] = None

# Configurações visuais e de página
st.set_page_config(
    page_title="Validador Webfopag | Pré-ETL Pentaho",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Custom CSS para padronizar cores e layout ocupando toda a tela
st.markdown('''
<style>
    .reportview-container .main .block-container { max-width: 1200px; }
    .kpi-card {
        background-color: #f8d7da;
        border-left: 5px solid #ff0000;
        padding: 15px;
        border-radius: 4px;
        color: #721c24;
        box-shadow: 0 2px 4px rgba(0,0,0,0.05);
        margin-bottom: 10px;
    }
    .kpi-title { font-size: 0.9rem; font-weight: bold; margin-bottom: 5px; }
    .kpi-value { font-size: 1.6rem; font-weight: bold; margin: 0; }
    .title-banner { background-color: #0b1c2d; padding: 20px; border-radius: 10px; color: white; margin-bottom: 25px; }
</style>
''', unsafe_allow_html=True)

st.markdown('<div class="title-banner"><h1>🔍 Data Quality Check — Implantação Webfopag</h1><p style="font-size: 1.1em;">Pré-validação de dados para evitar falhas e alertas de erro no processo de carga (ETL Pentaho).</p></div>', unsafe_allow_html=True)

st.info("📋 **Instruções:** 1. Arraste e solte os 3 arquivos necessários. | 2. Clique no botão 'Executar Validação'. | 3. Baixe o relatório em Excel para realizar as cores e correções.")

col1, col2, col3 = st.columns(3)

with col1:
    st.subheader("1. Holerites 📄")
    file_holerite = st.file_uploader("Arquivo HOLERITE_SEM_CV", type=["xlsx", "xls", "csv"], key="holerite")

with col2:
    st.subheader("2. De-Para 🔄")
    file_depara = st.file_uploader("Arquivo TAB_DEPARA", type=["xlsx", "xls", "csv"], key="depara")

with col3:
    st.subheader("3. Funcionários 👥")
    file_funcionarios = st.file_uploader("Relatório Funcionários (PRD)", type=["xlsx", "xls", "csv"], key="func")

st.markdown("---")

if st.button("🚀 Executar Validação de Qualidade", use_container_width=True, type="primary"):
    if not (file_holerite and file_depara and file_funcionarios):
        st.error("⚠️ Atenção: Para executar a validação, é obrigatório anexar os três arquivos.")
        st.session_state['erros_validacao'] = None
    else:
        with st.spinner("Engrenagens girando... Executando sanitização e validações de negócio..."):
            df_erros, msg_erro_critico = validar_planilhas(file_holerite, file_depara, file_funcionarios)
            
            if msg_erro_critico:
                st.error(msg_erro_critico)
                st.session_state['erros_validacao'] = None
            elif df_erros is None or df_erros.empty:
                st.session_state['erros_validacao'] = pd.DataFrame()
                st.balloons()
            else:
                st.session_state['erros_validacao'] = df_erros
                    
# ==============================================================================
# EXIBIÇÃO DOS RESULTADOS E FILTROS
# ==============================================================================
if st.session_state['erros_validacao'] is not None:
    df_erros = st.session_state['erros_validacao']
    
    if len(df_erros) == 0:
        st.success("🎉 Sensacional! A qualidade dos dados está perfeita. Nenhuma inconsistência real encontrada.")
    else:
        total_erros = len(df_erros)
        st.warning(f"⚠️ Atenção! Foram encontradas **{total_erros}** inconsistências legítimas que bloqueariam a carga no Pentaho.")
        
        st.subheader("📊 Resumo de Erros por Categoria")
        coluna_tipo = "Tipo de Erro" if "Tipo de Erro" in df_erros.columns else df_erros.columns[0]
        erros_por_tipo = df_erros[coluna_tipo].value_counts()
        
        cols = st.columns(min(len(erros_por_tipo), 4))
        for i, (tipo_erro, qtd) in enumerate(erros_por_tipo.items()):
            with cols[i % 4]:
                st.markdown(f'''
                <div class="kpi-card">
                    <p class="kpi-title">{tipo_erro}</p>
                    <p class="kpi-value">{qtd}</p>
                </div>
                ''', unsafe_allow_html=True)
        
        st.markdown("---")
        st.markdown("### 📋 Pré-Visualização Detalhada")
        
        categoria = st.selectbox(
            "Filtre pela categoria do erro:",
            ["Todos", "Holerites", "De-Para", "Funcionários"],
            key="filtro_categoria_erros_unico"
        )
        
        mapa_planilhas = {
            "Holerites": "HOLERITE_SEM_CV",
            "De-Para": "De-Para de Verbas",
            "Funcionários": "Funcionarios"
        }
        
        coluna_filtro = 'Planilha' if 'Planilha' in df_erros.columns else ('planilha' if 'planilha' in df_erros.columns else df_erros.columns[0])
        
        if categoria == "Todos":
            df_exibir = df_erros
        else:
            nome_planilha_no_df = mapa_planilhas.get(categoria, "")
            df_exibir = df_erros[df_erros[coluna_filtro].astype(str).str.upper().str.strip() == nome_planilha_no_df.upper().strip()]
            
        arquivo_original = None
        nome_arquivo_saida = ""

        if not df_exibir.empty:
            st.warning(f"Exibindo {len(df_exibir)} erros correspondentes à categoria: **{categoria}**")
            
            cols_desejadas = ["Linha Excel", "Tipo de Erro", "CPF", "Nome", "Matrícula", "Código de Verba", "Descrição"]
            cols_existentes = [c for c in cols_desejadas if c in df_exibir.columns]
            cols_resto = [c for c in df_exibir.columns if c not in cols_existentes]
            st.dataframe(df_exibir[cols_existentes + cols_resto], use_container_width=True, key=f"tabela_erros_{categoria}")
            
            st.markdown("---")
            st.markdown(f"### 📥 Exportar Planilha de {categoria} Corrigida")

            if categoria == "Holerites":
                arquivo_original = file_holerite
                nome_arquivo_saida = "HOLERITE_CORRIGIDO_ERROS.xlsx"
            elif categoria == "De-Para":
                arquivo_original = file_depara
                nome_arquivo_saida = "DE_PARA_CORRIGIDO_ERROS.xlsx"
            elif categoria == "Funcionários":
                arquivo_original = file_funcionarios
                nome_arquivo_saida = "FUNCIONARIOS_CORRIGIDO_ERROS.xlsx"

        if arquivo_original is not None and not df_exibir.empty:
            with st.spinner(f"Processando marcações pontuais para {categoria}..."):
                try:
                    arquivo_original.seek(0)
                    wb = openpyxl.load_workbook(arquivo_original)
                    ws = wb.active 
                    
                    # 1. FORÇA A LIMPEZA COMPLETA DE REGRAS INTERNAS DO EXCEL
                    try:
                        ws.conditional_formatting.clear()
                    except Exception:
                        ws.conditional_formatting._conditional_formatting = []
                    
                    # Definição padrão do Vermelho Escuro (#9C0006) e Fonte Branca
                    dark_red_fill = PatternFill(start_color="FF9C0006", end_color="FF9C0006", fill_type="solid")
                    white_font = Font(color="FFFFFF", bold=True)
                    
                    def normalizar_chave(t):
                        if t is None: return ""
                        return "".join(c for c in unicodedata.normalize('NFD', str(t)) if unicodedata.category(c) != 'Mn').upper().strip().replace(' ', '_').replace('.', '').replace('-', '').replace('/', '')
                        
                    # Mapeia numericamente todas as colunas reais do arquivo aberto
                    cabecalhos_excel = {normalizar_chave(ws.cell(row=1, column=col).value): col for col in range(1, ws.max_column + 1)}
                    coluna_linha = 'Linha Excel' if 'Linha Excel' in df_erros.columns else 'linha'
                    
                    celulas_pintadas = 0
                    
                    for _, erro in df_exibir.iterrows():
                        val_linha = erro[coluna_linha]
                        num_linha = None
                        try:
                            num_linha = int(val_linha)
                        except (ValueError, TypeError):
                            pass
                        
                        if num_linha and 2 <= num_linha <= ws.max_row:
                            tipo_do_erro = str(erro.get('Tipo de Erro', ''))
                            detalhe_erro = str(erro.get('Descrição', ''))
                            
                            colunas_indices = []
                            tipo_upper = tipo_do_erro.upper()
                            detalhe_upper = detalhe_erro.upper()
                            
                            # MAPEAR EXATAMENTE A COLUNA CERTIFICANDO VARIAÇÕES DE NOMENCLATURA
                            if "CPF" in tipo_upper or "CPF" in detalhe_upper:
                                idx = cabecalhos_excel.get("CPF") or cabecalhos_excel.get("NUMERO_CPF")
                                if idx: colunas_indices.append(idx)
                            
                            if "CNPJ" in tipo_upper or "CNPJ" in detalhe_upper:
                                idx = cabecalhos_excel.get("CNPJ") or cabecalhos_excel.get("CNPJ_REGISTRO") or cabecalhos_excel.get("CNPJ_PRINCIPAL")
                                if idx: colunas_indices.append(idx)
                                
                            if "VERBA" in tipo_upper or "CODIGO" in tipo_upper:
                                idx = cabecalhos_excel.get("CODIGO_VERBA") or cabecalhos_excel.get("COD_CLIENTE") or cabecalhos_excel.get("CLIE") or cabecalhos_excel.get("VERBA")
                                if idx: colunas_indices.append(idx)
                                
                            if "VALOR" in tipo_upper or "NUMERICO" in tipo_upper:
                                idx = cabecalhos_excel.get("VALOR_VERBA") or cabecalhos_excel.get("VALOR")
                                if idx: colunas_indices.append(idx)
                                
                            if "MATRICULA" in tipo_upper or "MATR" in detalhe_upper:
                                idx = cabecalhos_excel.get("MATRICULA") or cabecalhos_excel.get("NUMERO_MATRICULA") or cabecalhos_excel.get("MATR")
                                if idx: colunas_indices.append(idx)
                                
                            if "DATA" in tipo_upper or "ADMISSAO" in tipo_upper or "PAGAMENTO" in tipo_upper:
                                if "PAGAMENTO" in tipo_upper or "PAGAMENTO" in detalhe_upper:
                                    idx = cabecalhos_excel.get("DATA_PAGAMENTO") or cabecalhos_excel.get("PAGAMENTO")
                                    if idx: colunas_indices.append(idx)
                                else:
                                    idx = cabecalhos_excel.get("DATA_ADMISSAO") or cabecalhos_excel.get("ADMISSAO")
                                    if idx: colunas_indices.append(idx)
                                    
                            if "ANO" in tipo_upper or "ANO" in detalhe_upper:
                                idx = cabecalhos_excel.get("ANO") or cabecalhos_excel.get("ANO_REFERENCIA")
                                if idx: colunas_indices.append(idx)

                            if "NULL" in tipo_upper or "BRANCO" in tipo_upper:
                                for cab_norm, idx in cabecalhos_excel.items():
                                    if cab_norm in normalizar_chave(detalhe_erro):
                                        colunas_indices.append(idx)
                                        break
                                        
                            # Se não encontrou nenhuma coluna específica pelas chaves anteriores, 
                            # faz uma busca reversa direta nos cabeçalhos da planilha usando o texto da descrição do erro
                            if not colunas_indices:
                                for cab_norm, idx in cabecalhos_excel.items():
                                    if cab_norm and cab_norm in normalizar_chave(tipo_do_erro) or cab_norm in normalizar_chave(detalhe_erro):
                                        colunas_indices.append(idx)
                            
                            # Se persistir sem achar, aplica na primeira coluna da linha para registrar o comentário
                            if not colunas_indices:
                                colunas_indices = [1]
                                
                            # Aplica estritamente na célula em erro sem afetar outras colunas adjacentes
                            for idx_col in colunas_indices:
                                cell = ws.cell(row=num_linha, column=idx_col)
                                
                                # Força as propriedades de estilo de forma absoluta
                                cell.fill = dark_red_fill
                                cell.font = white_font
                                cell.comment = None
                                
                                novo_comentario = Comment(f"Erro: {tipo_do_erro}\nDetalhe: {detalhe_erro}", "Validador Webfopag")
                                novo_comentario.width = 400
                                novo_comentario.height = 100
                                
                                cell.comment = novo_comentario
                                celulas_painted = True
                                celulas_pintadas += 1

                    output = io.BytesIO()
                    wb.save(output)
                    excel_data = output.getvalue()
                    
                    st.download_button(
                        label=f"📊 Baixar {categoria} Corrigido ({celulas_pintadas} marcações apontadas)",
                        data=excel_data,
                        file_name=nome_arquivo_saida,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        type="primary",
                        key=f"btn_download_{categoria.lower().replace(' ', '_')}"
                    )
                except Exception as e:
                    st.error(f"Erro ao processar mapeamento do Excel: {e}")