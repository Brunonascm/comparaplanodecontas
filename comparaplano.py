import streamlit as st
import pandas as pd
from datetime import datetime
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Configuração da página
st.set_page_config(page_title="Auditoria de Planos de Contas", layout="wide")

st.title("📊 Comparador de Planos de Contas")
st.markdown("Suba um Plano Base e compare com múltiplos arquivos simultaneamente. Inclui exportação (Registro 200) apenas das contas faltantes.")

# Área de Upload
col1, col2 = st.columns(2)
with col1:
    file_base = st.file_uploader("1. Upload do Plano Base (ex: 9995)", type=["csv", "txt", "xls", "xlsx"])
with col2:
    files_comp = st.file_uploader("2. Upload dos Planos a Comparar (Selecione um ou mais)", type=["csv", "txt", "xls", "xlsx"], accept_multiple_files=True)

def limpar_codigo_reduzido(codigo):
    if pd.isna(codigo):
        return ""
    str_cod = str(codigo).strip()
    if str_cod.endswith('.0'):
        return str_cod[:-2]
    return str_cod

def carregar_dados(ficheiro):
    nome = ficheiro.name.lower()
    try:
        if nome.endswith('.xlsx'):
            df = pd.read_excel(ficheiro, engine='openpyxl', dtype=str)
        elif nome.endswith('.xls'):
            df = pd.read_excel(ficheiro, engine='xlrd', dtype=str)
        else:
            df = pd.read_csv(ficheiro, dtype=str)
    except Exception:
        ficheiro.seek(0)
        try:
            df = pd.read_csv(ficheiro, sep=',', dtype=str)
        except:
            ficheiro.seek(0)
            df = pd.read_csv(ficheiro, sep=';', dtype=str)
            
    if 'codigo_conta' in df.columns:
        df['codigo_conta'] = df['codigo_conta'].apply(limpar_codigo_reduzido)
    return df

def identificar_duplicadas(df, nome_origem):
    contagem_class = df['classificacao_conta'].value_counts()
    contagem_cod = df[df['codigo_conta'] != ""]['codigo_conta'].value_counts()

    df_temp = df.copy()
    df_temp['qtd_class'] = df_temp['classificacao_conta'].map(contagem_class)
    df_temp['qtd_cod'] = df_temp['codigo_conta'].map(contagem_cod).fillna(0)

    duplicadas = df_temp[(df_temp['qtd_class'] > 1) | (df_temp['qtd_cod'] > 1)].copy()

    if not duplicadas.empty:
        duplicadas['Arquivo Origem'] = nome_origem
        
        def definir_tipo(row):
            motivos = []
            if row['qtd_class'] > 1:
                motivos.append("Mesma Classificação (Erro)")
            if row['qtd_cod'] > 1:
                motivos.append("Mesmo Reduzido")
            return " + ".join(motivos)

        duplicadas['Motivo da Duplicidade'] = duplicadas.apply(definir_tipo, axis=1)
        duplicadas.rename(columns={'codigo_conta': 'Reduzido', 'nome_conta': 'Nome da Conta'}, inplace=True)
        duplicadas = duplicadas[['Arquivo Origem', 'Motivo da Duplicidade', 'Reduzido', 'classificacao_conta', 'Nome da Conta']]
        duplicadas.sort_values(by=['Motivo da Duplicidade', 'classificacao_conta', 'Reduzido'], inplace=True)
    else:
        duplicadas = pd.DataFrame(columns=['Arquivo Origem', 'Motivo da Duplicidade', 'Reduzido', 'classificacao_conta', 'Nome da Conta'])
        
    return duplicadas

def exportar_diferencas_200(df, col_red, col_class, col_nome, col_tipo):
    """Gera o Registro 200 dinâmico para tabelas de diferenças"""
    lines = []
    for _, row in df.iterrows():
        classif = str(row[col_class]).strip() if pd.notna(row[col_class]) else ""
        if not classif or classif.lower() == 'nan':
            continue
            
        red = limpar_codigo_reduzido(row[col_red]) if col_red in df.columns and pd.notna(row[col_red]) else ""
        nome = str(row[col_nome]).strip() if col_nome in df.columns and pd.notna(row[col_nome]) else ""
        
        tipo = str(row[col_tipo]).strip().upper() if col_tipo in df.columns and pd.notna(row[col_tipo]) else "A"
        if tipo not in ["A", "S"]:
            tipo = "A"
            
        lines.append(f"200|{red}|{classif}|{nome}|{tipo}|")
        
    return "\r\n".join(lines)

def estilizar_excel(writer):
    workbook = writer.book
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=11)
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                         top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    
    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        sheet.views.sheetView[0].showGridLines = True
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.font = data_font
                cell.border = thin_border
                if cell.column <= 4 and sheet_name != 'Resumo':  
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.alignment = Alignment(horizontal="left")
        for col in sheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            sheet.column_dimensions[col_letter].width = max(max_len + 4, 12)

if file_base and files_comp:
    with st.spinner('A processar cruzamento e a estruturar dados para importação cirúrgica...'):
        try:
            cols = ['codigo_conta', 'classificacao_conta', 'nome_conta', 'tipo_conta']
            
            # 1. Processamento Base
            df_base_raw = carregar_dados(file_base)
            for c in cols:
                if c not in df_base_raw.columns: df_base_raw[c] = ""
                    
            df_base = df_base_raw[cols].dropna(subset=['classificacao_conta']).copy()
            df_base['codigo_conta'] = df_base['codigo_conta'].fillna('')
            
            duplicadas_base = identificar_duplicadas(df_base, f"{file_base.name} (BASE)")
            
            df_base_clean = df_base.drop_duplicates(subset=['classificacao_conta']).copy()
            df_base_clean.rename(columns={'codigo_conta': 'Reduzido (Base)', 'nome_conta': 'Nome (Base)', 'tipo_conta': 'Tipo (Base)'}, inplace=True)
            df_base_clean['Nome (Base)'] = df_base_clean['Nome (Base)'].astype(str).str.strip()

            all_faltam_no_comparado = []
            all_faltam_no_base = []
            all_divergentes = []
            all_duplicadas_comp = []
            resumo_dados = []

            # 2. Processamento Comparados
            for f in files_comp:
                df_c_raw = carregar_dados(f)
                for c in cols:
                    if c not in df_c_raw.columns: df_c_raw[c] = ""
                
                df_c = df_c_raw[cols].dropna(subset=['classificacao_conta']).copy()
                df_c['codigo_conta'] = df_c['codigo_conta'].fillna('')

                duplicadas_c = identificar_duplicadas(df_c, f.name)
                if not duplicadas_c.empty: all_duplicadas_comp.append(duplicadas_c)

                df_c_clean = df_c.drop_duplicates(subset=['classificacao_conta']).copy()
                df_c_clean.rename(columns={'codigo_conta': f'Reduzido ({f.name})', 'nome_conta': f'Nome ({f.name})', 'tipo_conta': f'Tipo ({f.name})'}, inplace=True)
                df_c_clean[f'Nome ({f.name})'] = df_c_clean[f'Nome ({f.name})'].astype(str).str.strip()

                df_merge = pd.merge(df_base_clean, df_c_clean, on='classificacao_conta', how='outer', indicator=True)

                # Mantendo o Tipo da conta para a exportação do Registro 200
                f_comp = df_merge[df_merge['_merge'] == 'left_only'][['Reduzido (Base)', 'classificacao_conta', 'Nome (Base)', 'Tipo (Base)']].copy()
                f_comp['Arquivo Origem'] = f.name
                all_faltam_no_comparado.append(f_comp)

                f_base = df_merge[df_merge['_merge'] == 'right_only'][[f'Reduzido ({f.name})', 'classificacao_conta', f'Nome ({f.name})', f'Tipo ({f.name})']].copy()
                f_base.columns = ['Reduzido Encontrado', 'classificacao_conta', 'Nome Encontrado', 'Tipo Encontrado']
                f_base['Arquivo Origem'] = f.name
                all_faltam_no_base.append(f_base)

                ambos = df_merge[df_merge['_merge'] == 'both'].copy()
                cond_nome_dif = ambos['Nome (Base)'] != ambos[f'Nome ({f.name})']
                cond_reduzido_dif = ambos['Reduzido (Base)'] != ambos[f'Reduzido ({f.name})']
                
                div = ambos[cond_nome_dif | cond_reduzido_dif][['Reduzido (Base)', f'Reduzido ({f.name})', 'classificacao_conta', 'Nome (Base)', f'Nome ({f.name})']].copy()
                div.columns = ['Reduzido (Base)', 'Reduzido (Comparado)', 'classificacao_conta', 'Nome (Base)', 'Nome (Comparado)']
                div['Arquivo Origem'] = f.name
                all_divergentes.append(div)

                resumo_dados.append({
                    'Arquivo Comparado': f.name,
                    'Faltam nele': len(f_comp),
                    'Extras nele': len(f_base),
                    'Divergências': len(div),
                    'Duplicadas Internas': len(duplicadas_c)
                })

            df_resumo = pd.DataFrame(resumo_dados)
            df_all_faltam_comp = pd.concat(all_faltam_no_comparado, ignore_index=True) if all_faltam_no_comparado else pd.DataFrame()
            df_all_faltam_base = pd.concat(all_faltam_no_base, ignore_index=True) if all_faltam_no_base else pd.DataFrame()
            df_all_divergentes = pd.concat(all_divergentes, ignore_index=True) if all_divergentes else pd.DataFrame()
            df_all_duplicadas_comp = pd.concat(all_duplicadas_comp, ignore_index=True) if all_duplicadas_comp else pd.DataFrame(columns=['Arquivo Origem', 'Motivo da Duplicidade', 'Reduzido', 'classificacao_conta', 'Nome da Conta'])

            st.success("Pronto")
            st.markdown("### 📋 Visão Geral do Processamento")
            st.dataframe(df_resumo, use_container_width=True, hide_index=True)

            if len(files_comp) > 1:
                st.markdown("### 🔍 Detalhes por Arquivo")
                arq_selecionado = st.selectbox("Selecione o arquivo comparado para inspecionar:", [f.name for f in files_comp])
                
                v_faltam_comp = df_all_faltam_comp[df_all_faltam_comp['Arquivo Origem'] == arq_selecionado].drop(columns=['Arquivo Origem'])
                v_faltam_base = df_all_faltam_base[df_all_faltam_base['Arquivo Origem'] == arq_selecionado].drop(columns=['Arquivo Origem'])
                v_div = df_all_divergentes[df_all_divergentes['Arquivo Origem'] == arq_selecionado].drop(columns=['Arquivo Origem'])
                v_dup_comp = df_all_duplicadas_comp[df_all_duplicadas_comp['Arquivo Origem'] == arq_selecionado].drop(columns=['Arquivo Origem'])
            else:
                arq_selecionado = files_comp[0].name
                v_faltam_comp = df_all_faltam_comp.drop(columns=['Arquivo Origem']) if not df_all_faltam_comp.empty else df_all_faltam_comp
                v_faltam_base = df_all_faltam_base.drop(columns=['Arquivo Origem']) if not df_all_faltam_base.empty else df_all_faltam_base
                v_div = df_all_divergentes.drop(columns=['Arquivo Origem']) if not df_all_divergentes.empty else df_all_divergentes
                v_dup_comp = df_all_duplicadas_comp.drop(columns=['Arquivo Origem']) if not df_all_duplicadas_comp.empty else df_all_duplicadas_comp

            # Abas
            tab1, tab2, tab3, tab4, tab5 = st.tabs([
                f"⚠️ Faltam no Comparado ({len(v_faltam_comp)})", 
                f"➕ Extras no Comparado ({len(v_faltam_base)})", 
                f"📝 Divergências ({len(v_div)})",
                f"🔄 Duplicadas no Comparado ({len(v_dup_comp)})",
                f"🛑 Duplicadas na Base ({len(duplicadas_base)})"
            ])
            with tab1: st.dataframe(v_faltam_comp, use_container_width=True, hide_index=True)
            with tab2: st.dataframe(v_faltam_base, use_container_width=True, hide_index=True)
            with tab3: st.dataframe(v_div, use_container_width=True, hide_index=True)
            with tab4: st.dataframe(v_dup_comp, use_container_width=True, hide_index=True)
            with tab5: st.dataframe(duplicadas_base.drop(columns=['Arquivo Origem']) if not duplicadas_base.empty else duplicadas_base, use_container_width=True, hide_index=True)

            # --- EXPORTAÇÃO EXCEL ---
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_resumo.to_excel(writer, sheet_name='Resumo', index=False)
                df_all_faltam_comp.to_excel(writer, sheet_name='Faltam no Comparado', index=False)
                df_all_faltam_base.to_excel(writer, sheet_name='Extras no Comparado', index=False)
                df_all_divergentes.to_excel(writer, sheet_name='Divergências', index=False)
                df_all_duplicadas_comp.to_excel(writer, sheet_name='Duplicadas Comparados', index=False)
                duplicadas_base.to_excel(writer, sheet_name='Duplicadas Base', index=False)
                estilizar_excel(writer)
                
            data_atual = datetime.now().strftime("%d-%m-%Y")
            
            st.markdown("---")
            st.markdown("### 📥 Central de Exportações")
            
            st.download_button(
                label="📊 Baixar Relatório Consolidado de Auditoria (Excel)",
                data=output.getvalue(),
                file_name=f"auditoria_planos_contas_{data_atual}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            # --- EXPORTAÇÃO TXT REGISTRO 200 (APENAS DIFERENÇAS) ---
            st.markdown(f"#### 🚀 Gerador de Importação Domínio (Registro 200) - Arquivo: `{arq_selecionado}`")
            st.markdown("Exporte apenas as contas faltantes para atualizar seus planos de forma cirúrgica, sem sobrepor contas existentes.")
            
            col_btn1, col_btn2 = st.columns(2)
            
            with col_btn1:
                if not v_faltam_comp.empty:
                    txt_faltam_comp = exportar_diferencas_200(v_faltam_comp, 'Reduzido (Base)', 'classificacao_conta', 'Nome (Base)', 'Tipo (Base)')
                    st.download_button(
                        label=f"📥 Baixar as {len(v_faltam_comp)} contas para importar no {arq_selecionado}",
                        data=txt_faltam_comp,
                        file_name=f"importar_para_{arq_selecionado.split('.')[0]}_{data_atual}.txt",
                        mime="text/plain"
                    )
                else:
                    st.info(f"O plano {arq_selecionado} já possui todas as contas da Base.")

            with col_btn2:
                if not v_faltam_base.empty:
                    txt_faltam_base = exportar_diferencas_200(v_faltam_base, 'Reduzido Encontrado', 'classificacao_conta', 'Nome Encontrado', 'Tipo Encontrado')
                    st.download_button(
                        label=f"📥 Baixar as {len(v_faltam_base)} contas extras para importar na BASE",
                        data=txt_faltam_base,
                        file_name=f"importar_extras_para_base_{data_atual}.txt",
                        mime="text/plain"
                    )
                else:
                    st.info(f"Não há contas extras no {arq_selecionado} para importar na Base.")

        except Exception as e:
            st.error(f"Erro no processamento. Detalhes: {e}")