import streamlit as st
import pandas as pd
import hashlib
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import io
from datetime import datetime

# Configuração da página
st.set_page_config(
    page_title="Gerenciador de Planilhas",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos CSS personalizados
st.markdown("""
    <style>
    .main {
        padding: 2rem;
    }
    .stTabs [data-baseweb="tab-list"] button {
        font-size: 16px;
        padding: 10px 20px;
    }
    .success-box {
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        color: #155724;
        padding: 12px;
        border-radius: 4px;
        margin: 10px 0;
    }
    .error-box {
        background-color: #f8d7da;
        border: 1px solid #f5c6cb;
        color: #721c24;
        padding: 12px;
        border-radius: 4px;
        margin: 10px 0;
    }
    </style>
""", unsafe_allow_html=True)

# Função para hash de senha
def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

# Credenciais padrão
USERS = {
    "admin": hash_password("root"),
    "usuario": hash_password("cris")
}

# Inicializar estado de sessão
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "username" not in st.session_state:
    st.session_state.username = None
if "excel_file" not in st.session_state:
    st.session_state.excel_file = Path("Minuta-ControledeComunicaçõesContratuais.xlsx")

# Função de login
def login():
    st.markdown("# 🔐 Login")
    
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        st.markdown("---")
        username = st.text_input("👤 Usuário", key="login_user")
        password = st.text_input("🔑 Senha", type="password", key="login_pass")
        
        if st.button("Entrar", use_container_width=True, type="primary"):
            if username in USERS and USERS[username] == hash_password(password):
                st.session_state.authenticated = True
                st.session_state.username = username
                st.success(f"Bem-vindo, {username}! 👋")
                st.rerun()
            else:
                st.error("❌ Usuário ou senha incorretos!")
        
        st.markdown("---")
        st.info("""
        **Credenciais de teste:**
        - Usuário: `admin` | Senha: `admin123`
        - Usuário: `usuario` | Senha: `senha123`
        - Usuário: `root` | Senha: `cris`
        """)

# Função para carregar dados
def load_excel_data():
    if not st.session_state.excel_file.exists():
        st.error("❌ Arquivo Excel não encontrado!")
        return None
    return pd.ExcelFile(st.session_state.excel_file)

# Função para salvar dados no Excel
def save_to_excel(sheet_name, dataframe):
    try:
        # Carregar workbook existente
        wb = load_workbook(st.session_state.excel_file)
        
        # Remover sheet se existir
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        
        # Adicionar nova sheet com dados
        ws = wb.create_sheet(sheet_name)
        for r_idx, row in enumerate(dataframe_to_rows(dataframe, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                ws.cell(row=r_idx, column=c_idx, value=value)
        
        # Salvar workbook
        wb.save(st.session_state.excel_file)
        return True
    except Exception as e:
        st.error(f"❌ Erro ao salvar: {str(e)}")
        return False

# Função para visualizar e editar dados
def view_and_edit_sheet(xls, sheet_name):
    try:
        df = pd.read_excel(xls, sheet_name=sheet_name)
        
        st.subheader(f"📋 {sheet_name}")
        
        # Informações da planilha
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Linhas", len(df))
        with col2:
            st.metric("Colunas", len(df.columns))
        with col3:
            st.metric("Células vazias", df.isna().sum().sum())
        with col4:
            st.metric("Última atualização", datetime.now().strftime("%d/%m/%Y %H:%M"))
        
        st.markdown("---")
        
        # Abas de operação
        tab1, tab2, tab3, tab4, tab5 = st.tabs(["📖 Visualizar", "✏️ Editar", "➕ Adicionar", "🗑️ Deletar", "🖨️ Imprimir"])
        
        # TAB 1: VISUALIZAR
        with tab1:
            st.write("**Modo de Visualização:**")
            view_option = st.radio(
                "Escolha o modo:",
                ["Tabela Completa", "Resumo Estatístico", "Filtrar por Coluna"],
                horizontal=True,
                key=f"view_{sheet_name}"
            )
            
            if view_option == "Tabela Completa":
                rows_per_page = st.slider(
                    "Linhas por página:",
                    min_value=5,
                    max_value=100,
                    value=20,
                    key=f"rows_{sheet_name}"
                )
                
                total_pages = max(1, (len(df) + rows_per_page - 1) // rows_per_page)
                page = st.number_input(
                    f"Página (1 a {total_pages}):",
                    min_value=1,
                    max_value=total_pages,
                    value=1,
                    key=f"page_{sheet_name}"
                )
                
                start_idx = (page - 1) * rows_per_page
                end_idx = start_idx + rows_per_page
                
                st.dataframe(
                    df.iloc[start_idx:end_idx],
                    use_container_width=True,
                    height=500
                )
                st.caption(f"Exibindo {start_idx + 1} a {min(end_idx, len(df))} de {len(df)} linhas")
            
            elif view_option == "Resumo Estatístico":
                numeric_df = df.select_dtypes(include=['number'])
                if not numeric_df.empty:
                    st.write(numeric_df.describe())
                else:
                    st.info("Nenhuma coluna numérica encontrada para resumo estatístico.")
            
            else:  # Filtrar por coluna
                filter_col = st.selectbox("Selecione a coluna para filtrar:", df.columns, key=f"filter_col_{sheet_name}")
                filter_value = st.text_input("Digite o valor para filtrar:", key=f"filter_val_{sheet_name}")
                
                if filter_value:
                    filtered_df = df[df[filter_col].astype(str).str.contains(filter_value, case=False, na=False)]
                    st.dataframe(filtered_df, use_container_width=True)
                    st.caption(f"Encontrados {len(filtered_df)} registros")
            
            # Download CSV
            csv = df.to_csv(index=False)
            st.download_button(
                label="📥 Baixar como CSV",
                data=csv,
                file_name=f"{sheet_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv",
                key=f"download_{sheet_name}"
            )
        
        # TAB 2: EDITAR
        with tab2:
            st.write("**Editar Registro Existente:**")
            
            if len(df) > 0:
                # Selecionar linha para editar
                row_index = st.number_input(
                    "Selecione o número da linha para editar (começando em 1):",
                    min_value=1,
                    max_value=len(df),
                    value=1,
                    key=f"edit_row_{sheet_name}"
                )
                
                row_idx = row_index - 1
                st.write(f"**Editando linha {row_index}:**")
                
                # Criar formulário de edição
                edited_data = {}
                cols = st.columns(2)
                
                for idx, col in enumerate(df.columns):
                    with cols[idx % 2]:
                        current_value = df.iloc[row_idx][col]
                        edited_data[col] = st.text_input(
                            f"{col}:",
                            value=str(current_value) if pd.notna(current_value) else "",
                            key=f"edit_{sheet_name}_{col}_{row_idx}"
                        )
                
                if st.button("💾 Salvar Alterações", key=f"save_edit_{sheet_name}"):
                    # Atualizar dataframe
                    for col in df.columns:
                        df.at[row_idx, col] = edited_data[col] if edited_data[col] else None
                    
                    # Salvar no Excel
                    if save_to_excel(sheet_name, df):
                        st.success(f"✅ Linha {row_index} atualizada com sucesso!")
                        st.rerun()
            else:
                st.info("Nenhum registro para editar nesta planilha.")
        
        # TAB 3: ADICIONAR
        with tab3:
            st.write("**Adicionar Novo Registro:**")
            
            new_data = {}
            cols = st.columns(2)
            
            for idx, col in enumerate(df.columns):
                with cols[idx % 2]:
                    new_data[col] = st.text_input(
                        f"{col}:",
                        key=f"new_{sheet_name}_{col}"
                    )
            
            if st.button("➕ Adicionar Registro", key=f"add_{sheet_name}"):
                # Criar nova linha
                new_row = pd.DataFrame([new_data])
                df = pd.concat([df, new_row], ignore_index=True)
                
                # Salvar no Excel
                if save_to_excel(sheet_name, df):
                    st.success("✅ Novo registro adicionado com sucesso!")
                    st.rerun()
        
        # TAB 4: DELETAR
        with tab4:
            st.write("**Deletar Registro:**")
            
            if len(df) > 0:
                row_index = st.number_input(
                    "Selecione o número da linha para deletar (começando em 1):",
                    min_value=1,
                    max_value=len(df),
                    value=1,
                    key=f"delete_row_{sheet_name}"
                )
                
                row_idx = row_index - 1
                st.write(f"**Registro a ser deletado (linha {row_index}):**")
                st.dataframe(df.iloc[[row_idx]], use_container_width=True)
                
                if st.button("🗑️ Confirmar Exclusão", key=f"confirm_delete_{sheet_name}", type="secondary"):
                    df = df.drop(row_idx).reset_index(drop=True)
                    
                    if save_to_excel(sheet_name, df):
                        st.success("✅ Registro deletado com sucesso!")
                        st.rerun()
            else:
                st.info("Nenhum registro para deletar nesta planilha.")
        
        # TAB 5: IMPRIMIR
        with tab5:
            st.write("**Gerar Relatório para Impressão:**")
            
            print_option = st.radio(
                "O que deseja imprimir?",
                ["Todos os registros", "Registros filtrados"],
                horizontal=True,
                key=f"print_opt_{sheet_name}"
            )
            
            if print_option == "Registros filtrados":
                filter_col = st.selectbox("Coluna para filtrar:", df.columns, key=f"print_filter_col_{sheet_name}")
                filter_value = st.text_input("Valor para filtrar:", key=f"print_filter_val_{sheet_name}")
                
                if filter_value:
                    print_df = df[df[filter_col].astype(str).str.contains(filter_value, case=False, na=False)]
                else:
                    print_df = df
            else:
                print_df = df
            
            st.write("**Prévia para Impressão:**")
            st.dataframe(print_df, use_container_width=True, height=400)
            
            # Gerar HTML para impressão
            html_content = f"""
            <html>
            <head>
                <meta charset="UTF-8">
                <title>Relatório - {sheet_name}</title>
                <style>
                    body {{ font-family: Arial, sans-serif; margin: 20px; }}
                    h1 {{ color: #333; }}
                    table {{ border-collapse: collapse; width: 100%; margin-top: 20px; }}
                    th, td {{ border: 1px solid #ddd; padding: 12px; text-align: left; }}
                    th {{ background-color: #4CAF50; color: white; }}
                    tr:nth-child(even) {{ background-color: #f2f2f2; }}
                    .footer {{ margin-top: 30px; font-size: 12px; color: #666; }}
                </style>
            </head>
            <body>
                <h1>Relatório - {sheet_name}</h1>
                <p><strong>Data de Geração:</strong> {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}</p>
                {print_df.to_html(index=False)}
                <div class="footer">
                    <p>Este relatório foi gerado automaticamente pelo Gerenciador de Planilhas.</p>
                </div>
            </body>
            </html>
            """
            
            # Botão de download HTML
            st.download_button(
                label="📄 Baixar como HTML (para imprimir)",
                data=html_content,
                file_name=f"relatorio_{sheet_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html",
                mime="text/html",
                key=f"print_{sheet_name}"
            )
            
            st.info("💡 Dica: Abra o arquivo HTML no navegador e use Ctrl+P para imprimir ou salvar como PDF.")
        
    except Exception as e:
        st.error(f"❌ Erro ao processar planilha: {str(e)}")

# Função principal
def main():
    if not st.session_state.authenticated:
        login()
    else:
        # Header
        col1, col2 = st.columns([5, 1])
        with col1:
            st.markdown("# 📊 Gerenciador de Planilhas Excel")
        with col2:
            if st.button("🚪 Sair", type="secondary"):
                st.session_state.authenticated = False
                st.session_state.username = None
                st.rerun()
        
        st.markdown(f"**Usuário logado:** {st.session_state.username}")
        st.markdown("---")
        
        # Carregar arquivo Excel
        xls = load_excel_data()
        
        if xls:
            sheet_names = xls.sheet_names
            st.markdown(f"**Total de planilhas:** {len(sheet_names)}")
            
            # Criar abas para cada planilha
            tabs = st.tabs(sheet_names)
            
            for tab, sheet_name in zip(tabs, sheet_names):
                with tab:
                    view_and_edit_sheet(xls, sheet_name)

if __name__ == "__main__":
    main()
