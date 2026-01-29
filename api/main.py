import customtkinter as ctk
import pandas as pd
import os
import time
import threading
import numpy as np
from tkinter import filedialog, messagebox

class DataMasterPremiumBI(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Data Master BI - Premium Design")
        self.geometry("800x900")
        
        self.arquivos_selecionados = []
        self.create_widgets()

    def create_widgets(self):
        # Design da Interface Python
        ctk.CTkLabel(self, text="🚀 DATA MASTER PRO: INTERFACE PREMIUM", font=("Arial", 26, "bold")).pack(pady=20)
        
        self.frame_main = ctk.CTkFrame(self)
        self.frame_main.pack(pady=10, padx=20, fill="both", expand=True)

        self.btn_select = ctk.CTkButton(self.frame_main, text="📂 SELECIONAR PLANILHAS", 
                                        command=self.selecionar_arquivos, fg_color="#3498db", height=45)
        self.btn_select.pack(pady=20)

        self.lbl_status = ctk.CTkLabel(self.frame_main, text="Aguardando seleção...", text_color="gray")
        self.lbl_status.pack()

        # Configuração de Concatenação
        ctk.CTkLabel(self.frame_main, text="Unir colunas para análise (Ex: LOJA, VENDEDOR):").pack(pady=(20, 0))
        self.entry_concat = ctk.CTkEntry(self.frame_main, placeholder_text="Opcional: Nomes separados por vírgula", width=500)
        self.entry_concat.pack(pady=10)

        # Botão de Ação
        self.btn_run = ctk.CTkButton(self, text="GERAR DASHBOARD EXECUTIVO", 
                                     command=self.iniciar_thread,
                                     fg_color="#27ae60", hover_color="#219150",
                                     height=60, font=("Arial", 18, "bold"), state="disabled")
        self.btn_run.pack(pady=30, padx=50, fill="x")

        # NOVO BOTÃO: Gerar Relatório com Gráficos
        self.btn_graficos = ctk.CTkButton(self, text="📈 GERAR RELATÓRIO COM GRÁFICOS", 
                                          command=self.abrir_dialogo_relatorio_graficos,
                                          fg_color="#9b59b6", hover_color="#8e44ad",
                                          height=55, font=("Arial", 16, "bold"))
        self.btn_graficos.pack(pady=10, padx=50, fill="x")

        self.progress = ctk.CTkProgressBar(self, mode="indeterminate")
        self.progress.pack(pady=10, padx=50, fill="x")
        self.progress.set(0)

        self.txt_log = ctk.CTkTextbox(self, height=150, font=("Consolas", 12))
        self.txt_log.pack(pady=10, padx=20, fill="x")

    def selecionar_arquivos(self):
        self.arquivos_selecionados = filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx *.xls")])
        if self.arquivos_selecionados:
            self.lbl_status.configure(text=f"✅ {len(self.arquivos_selecionados)} arquivos prontos.", text_color="#2ecc71")
            self.btn_run.configure(state="normal")

    def iniciar_thread(self):
        threading.Thread(target=self.processar, daemon=True).start()

    def processar(self):
        self.btn_run.configure(state="disabled")
        self.progress.start()
        
        lista_dfs = []
        try:
            # 1. Consolidação e Limpeza
            for arquivo in self.arquivos_selecionados:
                try:
                    df = pd.read_excel(arquivo)
                except PermissionError:
                    messagebox.showerror("Erro", f"O arquivo {os.path.basename(arquivo)} está aberto!")
                    self.reset_ui()
                    return

                df.columns = [str(c).strip().upper() for c in df.columns]
                # Limpeza de texto e moeda
                for col in df.select_dtypes(include=['object']).columns:
                    df[col] = df[col].astype(str).str.strip().str.upper()
                if 'VALOR' in df.columns:
                    df['VALOR'] = pd.to_numeric(df['VALOR'].astype(str).str.replace('.', '', regex=False).str.replace(',', '.'), errors='coerce')
                
                lista_dfs.append(df)

            df_final = pd.concat(lista_dfs, ignore_index=True).drop_duplicates().replace([np.inf, -np.inf], np.nan).fillna(0)

            # Concatenação personalizada
            cols_input = [c.strip().upper() for c in self.entry_concat.get().split(",") if c.strip()]
            if cols_input:
                valid = [c for c in cols_input if c in df_final.columns]
                if valid:
                    df_final.insert(0, "ANALISE_COMBINADA", df_final[valid].astype(str).agg(" | ".join, axis=1))

            # 2. Geração do Excel com Dashboard Estilizado
            saida = os.path.join(os.path.dirname(self.arquivos_selecionados[0]), f"DASHBOARD_PREMIUM_{int(time.time())}.xlsx")
            
            with pd.ExcelWriter(saida, engine='xlsxwriter', engine_kwargs={'options': {'nan_inf_to_errors': True}}) as writer:
                # Aba de Dados
                df_final.to_excel(writer, sheet_name='BASE_DADOS', index=False)
                self.estilizar_base(writer, df_final)
                
                # Aba de Dashboard com Fundo Colorido
                if 'VALOR' in df_final.columns:
                    self.gerar_dashboard_premium(writer, df_final)

            os.startfile(saida)
            self.txt_log.insert("end", "> ✅ Relatório Premium Gerado com Sucesso!\n")

        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Falha: {str(e)}")
        
        self.reset_ui()

    def estilizar_base(self, writer, df):
        workbook = writer.book
        ws = writer.sheets['BASE_DADOS']
        header_fmt = workbook.add_format({'bold':True, 'font_color':'white', 'bg_color':'#2C3E50', 'border':1})
        for col_num, value in enumerate(df.columns.values):
            ws.write(0, col_num, value, header_fmt)
            ws.set_column(col_num, col_num, 20)

    def gerar_dashboard_premium(self, writer, df):
        workbook = writer.book
        ws = workbook.add_worksheet('DASHBOARD_EXECUTIVO')
        
        # --- CONFIGURAÇÃO DE FUNDO E TELA ---
        bg_color = '#F4F6F7' # Cinza azulado bem claro
        ws.set_column('A:Z', 20) # Largura padrão
        bg_format = workbook.add_format({'bg_color': bg_color})
        
        # Aplica a cor de fundo em um grande intervalo para simular tela cheia
        for row in range(100):
            ws.set_row(row, 20, bg_format)
        
        ws.hide_gridlines(2) # Remove linhas de grade

        # --- KPI CARDS (Resumos) ---
        title_fmt = workbook.add_format({'bold': True, 'font_size': 18, 'font_color': '#1F4E78', 'bg_color': bg_color})
        kpi_label_fmt = workbook.add_format({'bold': True, 'bg_color': '#FFFFFF', 'border': 1, 'align': 'center'})
        kpi_val_fmt = workbook.add_format({'num_format': 'R$ #,##0', 'bold': True, 'font_size': 14, 'bg_color': '#FFFFFF', 'border': 1, 'align': 'center', 'font_color': '#27ae60'})

        ws.write('B2', 'PAINEL EXECUTIVO DE RESULTADOS', title_fmt)
        
        ws.write('B4', 'VALOR TOTAL CONSOLIDADO', kpi_label_fmt)
        ws.write('B5', df['VALOR'].sum(), kpi_val_fmt)
        
        ws.write('C4', 'TOTAL DE REGISTROS', kpi_label_fmt)
        ws.write('C5', len(df), kpi_val_fmt)

        # --- DADOS PARA OS GRÁFICOS ---
        agrupador = "ANALISE_COMBINADA" if "ANALISE_COMBINADA" in df.columns else df.columns[0]
        resumo = df.groupby(agrupador)['VALOR'].sum().reset_index().sort_values('VALOR', ascending=False).head(10)
        resumo.to_excel(writer, sheet_name='DASHBOARD_EXECUTIVO', startrow=30, startcol=1, index=False)

        # --- GRÁFICOS ---
        # 1. Gráfico de Barras (Ranking)
        chart1 = workbook.add_chart({'type': 'bar'})
        chart1.add_series({
            'name': 'Valor por Categoria',
            'categories': ['DASHBOARD_EXECUTIVO', 31, 1, 31+len(resumo)-1, 1],
            'values':     ['DASHBOARD_EXECUTIVO', 31, 2, 31+len(resumo)-1, 2],
            'fill':       {'color': '#3498db'},
            'border':     {'color': '#2980b9'}
        })
        chart1.set_title({'name': f'Top 10: {agrupador}'})
        ws.insert_chart('B7', chart1, {'x_scale': 1.3, 'y_scale': 1.1})

        # 2. Gráfico de Rosca (Se houver muitos dados)
        if len(df) > 10:
            chart2 = workbook.add_chart({'type': 'doughnut'})
            chart2.add_series({
                'categories': ['DASHBOARD_EXECUTIVO', 31, 1, 31+4, 1],
                'values':     ['DASHBOARD_EXECUTIVO', 31, 2, 31+4, 2],
                'data_labels': {'percentage': True},
            })
            chart2.set_title({'name': 'Participação dos Top 5'})
            ws.insert_chart('F7', chart2, {'x_scale': 1.0, 'y_scale': 1.1})

    def reset_ui(self):
        self.progress.stop()
        self.btn_run.configure(state="normal")

    # ========================================================================================
    # NOVA FUNÇÃO: GERAR RELATÓRIO COM GRÁFICOS DE COLUNAS E LINHAS
    # ========================================================================================
    def gerar_relatorio_com_graficos(self):
        """
        Função que cria um relatório Excel com gráficos de Colunas e Linhas
        usando dados de vendas (Produto, Vendas, Mês)
        """
        try:
            # Criar DataFrame de exemplo (você pode substituir por seus dados reais)
            dados_exemplo = {
                'Produto': ['Notebook', 'Mouse', 'Teclado', 'Monitor', 'Webcam', 'Fone'],
                'Vendas': [15000, 3500, 4200, 8900, 2100, 1800],
                'Mês': ['Janeiro', 'Janeiro', 'Janeiro', 'Janeiro', 'Janeiro', 'Janeiro']
            }
            
            # Dados para gráfico de linhas (evolução temporal)
            dados_linha = {
                'Mês': ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho'],
                'Vendas_Total': [35500, 42000, 38900, 45200, 51300, 48700]
            }
            
            df_vendas = pd.DataFrame(dados_exemplo)
            df_evolucao = pd.DataFrame(dados_linha)
            
            # Abrir diálogo para salvar arquivo
            arquivo_saida = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                title="Salvar Relatório com Gráficos",
                initialfile=f"Relatorio_Graficos_{int(time.time())}.xlsx"
            )
            
            if not arquivo_saida:
                return  # Usuário cancelou
            
            # Criar arquivo Excel com XlsxWriter
            with pd.ExcelWriter(arquivo_saida, engine='xlsxwriter') as writer:
                workbook = writer.book
                
                # ==================== ABA 1: DADOS ====================
                df_vendas.to_excel(writer, sheet_name='Dados', index=False, startrow=1)
                df_evolucao.to_excel(writer, sheet_name='Dados', index=False, startrow=len(df_vendas) + 4)
                
                worksheet_dados = writer.sheets['Dados']
                
                # Formatação da aba de Dados
                header_format = workbook.add_format({
                    'bold': True,
                    'bg_color': '#4472C4',
                    'font_color': 'white',
                    'border': 1,
                    'align': 'center'
                })
                
                cell_format = workbook.add_format({
                    'border': 1,
                    'align': 'left'
                })
                
                # Aplicar formatação aos cabeçalhos
                for col_num, value in enumerate(df_vendas.columns.values):
                    worksheet_dados.write(1, col_num, value, header_format)
                    worksheet_dados.set_column(col_num, col_num, 15)
                
                # Título na aba de Dados
                title_format = workbook.add_format({
                    'bold': True,
                    'font_size': 14,
                    'font_color': '#1F4E78',
                    'align': 'center'
                })
                worksheet_dados.merge_range('A1:C1', 'DADOS DE VENDAS', title_format)
                
                # ==================== ABA 2: DASHBOARD ====================
                worksheet_dash = workbook.add_worksheet('Dashboard')
                worksheet_dash.hide_gridlines(2)
                
                # Configurar fundo moderno
                bg_format = workbook.add_format({'bg_color': '#F8F9FA'})
                for row in range(50):
                    worksheet_dash.set_row(row, 20, bg_format)
                
                # Título do Dashboard
                dashboard_title_format = workbook.add_format({
                    'bold': True,
                    'font_size': 20,
                    'font_color': '#1F4E78',
                    'bg_color': '#F8F9FA',
                    'align': 'center'
                })
                worksheet_dash.merge_range('B2:G2', '📊 DASHBOARD DE VENDAS', dashboard_title_format)
                
                # ========== GRÁFICO 1: GRÁFICO DE COLUNAS ==========
                chart_column = workbook.add_chart({'type': 'column'})
                
                chart_column.add_series({
                    'name':       'Vendas por Produto',
                    'categories': ['Dados', 2, 0, len(df_vendas) + 1, 0],  # Coluna 'Produto'
                    'values':     ['Dados', 2, 1, len(df_vendas) + 1, 1],  # Coluna 'Vendas'
                    'fill':       {'color': '#5B9BD5'},
                    'border':     {'color': '#2E5C8A', 'width': 1},
                    'data_labels': {
                        'value': True,
                        'num_format': 'R$ #,##0',
                        'font': {'size': 9, 'bold': True}
                    }
                })
                
                # Personalização do gráfico de colunas
                chart_column.set_title({
                    'name': 'Vendas por Produto',
                    'name_font': {'size': 14, 'bold': True, 'color': '#1F4E78'}
                })
                
                chart_column.set_x_axis({
                    'name': 'Produtos',
                    'name_font': {'size': 11, 'bold': True},
                    'label_position': 'low'
                })
                
                chart_column.set_y_axis({
                    'name': 'Valores (R$)',
                    'name_font': {'size': 11, 'bold': True},
                    'num_format': 'R$ #,##0',
                    'major_gridlines': {'visible': True, 'line': {'color': '#D9D9D9'}}
                })
                
                chart_column.set_legend({'position': 'top', 'font': {'size': 10}})
                chart_column.set_style(11)  # Estilo moderno
                chart_column.set_size({'width': 600, 'height': 350})
                
                # Inserir gráfico no Dashboard
                worksheet_dash.insert_chart('B4', chart_column)
                
                # ========== GRÁFICO 2: GRÁFICO DE LINHAS ==========
                chart_line = workbook.add_chart({'type': 'line'})
                
                linha_inicio_evolucao = len(df_vendas) + 5
                
                chart_line.add_series({
                    'name':       'Evolução de Vendas',
                    'categories': ['Dados', linha_inicio_evolucao, 0, linha_inicio_evolucao + len(df_evolucao) - 1, 0],  # Meses
                    'values':     ['Dados', linha_inicio_evolucao, 1, linha_inicio_evolucao + len(df_evolucao) - 1, 1],  # Vendas Total
                    'line':       {'color': '#70AD47', 'width': 3},
                    'marker':     {
                        'type': 'circle',
                        'size': 8,
                        'fill': {'color': '#70AD47'},
                        'border': {'color': '#4E7A2F', 'width': 2}
                    },
                    'data_labels': {
                        'value': True,
                        'num_format': 'R$ #,##0',
                        'font': {'size': 9, 'bold': True, 'color': '#4E7A2F'}
                    }
                })
                
                # Personalização do gráfico de linhas
                chart_line.set_title({
                    'name': 'Evolução Temporal das Vendas',
                    'name_font': {'size': 14, 'bold': True, 'color': '#1F4E78'}
                })
                
                chart_line.set_x_axis({
                    'name': 'Período (Meses)',
                    'name_font': {'size': 11, 'bold': True}
                })
                
                chart_line.set_y_axis({
                    'name': 'Vendas Totais (R$)',
                    'name_font': {'size': 11, 'bold': True},
                    'num_format': 'R$ #,##0',
                    'major_gridlines': {'visible': True, 'line': {'color': '#D9D9D9'}}
                })
                
                chart_line.set_legend({'position': 'top', 'font': {'size': 10}})
                chart_line.set_style(12)  # Estilo visual moderno
                chart_line.set_size({'width': 600, 'height': 350})
                
                # Inserir gráfico de linhas abaixo do gráfico de colunas
                worksheet_dash.insert_chart('B22', chart_line)
                
                # ========== CARD DE MÉTRICAS ==========
                kpi_format = workbook.add_format({
                    'bold': True,
                    'font_size': 12,
                    'bg_color': '#FFFFFF',
                    'border': 2,
                    'border_color': '#4472C4',
                    'align': 'center',
                    'valign': 'vcenter'
                })
                
                kpi_value_format = workbook.add_format({
                    'bold': True,
                    'font_size': 16,
                    'font_color': '#27AE60',
                    'bg_color': '#FFFFFF',
                    'border': 2,
                    'border_color': '#4472C4',
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': 'R$ #,##0'
                })
                
                worksheet_dash.merge_range('J4:K4', 'TOTAL VENDAS', kpi_format)
                worksheet_dash.merge_range('J5:K5', df_vendas['Vendas'].sum(), kpi_value_format)
                
                worksheet_dash.merge_range('J7:K7', 'PRODUTOS', kpi_format)
                worksheet_dash.merge_range('J8:K8', len(df_vendas), kpi_format)
            
            # Abrir arquivo automaticamente
            os.startfile(arquivo_saida)
            
            messagebox.showinfo("Sucesso", f"✅ Relatório gerado com sucesso!\n\n{arquivo_saida}")
            self.txt_log.insert("end", f"> ✅ Relatório com Gráficos criado: {os.path.basename(arquivo_saida)}\n")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar relatório: {str(e)}")
            self.txt_log.insert("end", f"> ❌ Erro: {str(e)}\n")

    def abrir_dialogo_relatorio_graficos(self):
        """Função auxiliar para executar em thread"""
        threading.Thread(target=self.gerar_relatorio_com_graficos, daemon=True).start()
    # ========================================================================================

if __name__ == "__main__":
    app = DataMasterPremiumBI()
    app.mainloop()