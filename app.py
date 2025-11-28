import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import threading
import os

class DataProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Classificação de Materiais - IA Senior")
        self.root.geometry("1000x700")
        
        # Variáveis de Controle
        self.file_path = tk.StringVar()
        self.filter_column = tk.StringVar(value="Texto breve material")
        self.filter_value = tk.StringVar(value="ITEM BLOQUEADO")
        self.status_var = tk.StringVar(value="Aguardando arquivo...")
        
        # Configuração do Estilo
        style = ttk.Style()
        style.theme_use('clam')
        
        # --- Layout da Tela ---
        
        # Frame de Seleção de Arquivo
        file_frame = ttk.LabelFrame(root, text="Seleção de Dados", padding=10)
        file_frame.pack(fill="x", padx=10, pady=5)
        
        ttk.Label(file_frame, text="Arquivo Excel/CSV:").pack(side="left")
        ttk.Entry(file_frame, textvariable=self.file_path, width=50).pack(side="left", padx=5)
        ttk.Button(file_frame, text="Buscar Arquivo", command=self.browse_file).pack(side="left")
        
        # Frame de Filtros e Configurações
        config_frame = ttk.LabelFrame(root, text="Filtros e Regras", padding=10)
        config_frame.pack(fill="x", padx=10, pady=5)
        
        # Grid para inputs
        ttk.Label(config_frame, text="Coluna para Filtro:").grid(row=0, column=0, sticky="w")
        ttk.Entry(config_frame, textvariable=self.filter_column, width=30).grid(row=0, column=1, padx=5, sticky="w")
        
        ttk.Label(config_frame, text="Valor a Eliminar (Ex: ITEM BLOQUEADO):").grid(row=0, column=2, sticky="w", padx=10)
        ttk.Entry(config_frame, textvariable=self.filter_value, width=30).grid(row=0, column=3, padx=5, sticky="w")
        
        # Botão de Processamento
        action_frame = ttk.Frame(root, padding=10)
        action_frame.pack(fill="x")
        
        self.btn_process = ttk.Button(action_frame, text="PROCESSAR DADOS", command=self.start_processing_thread)
        self.btn_process.pack(side="left", fill="x", expand=True, padx=50)
        
        # Barra de Progresso
        self.progress = ttk.Progressbar(root, orient="horizontal", length=100, mode='indeterminate')
        self.progress.pack(fill="x", padx=10, pady=5)
        
        # DataGridView (Treeview)
        result_frame = ttk.LabelFrame(root, text="Resultado do Agrupamento", padding=10)
        result_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Colunas da Treeview baseadas no PDF
        columns = ("Grupo", "Desc. Grupo", "Desc. SubGrupo", "SIM", "NÃO", "TOTAL")
        self.tree = ttk.Treeview(result_frame, columns=columns, show="headings")
        
        # Configurar cabeçalhos
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100) # Largura padrão
            
        # Ajuste fino de larguras
        self.tree.column("Desc. Grupo", width=200)
        self.tree.column("Desc. SubGrupo", width=200)
        self.tree.column("SIM", width=50, anchor="center")
        self.tree.column("NÃO", width=50, anchor="center")
        self.tree.column("TOTAL", width=50, anchor="center")
        
        # Scrollbars
        ysb = ttk.Scrollbar(result_frame, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(result_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=ysb, xscroll=xsb)
        
        ysb.pack(side="right", fill="y")
        xsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)
        
        # Barra de Status e Exportação
        footer_frame = ttk.Frame(root, padding=10)
        footer_frame.pack(fill="x")
        
        ttk.Label(footer_frame, textvariable=self.status_var, font=("Arial", 10, "italic")).pack(side="left")
        ttk.Button(footer_frame, text="Exportar para Excel", command=self.export_data).pack(side="right")
        
        self.processed_data = None

    def browse_file(self):
        filename = filedialog.askopenfilename(
            filetypes=[("Excel/CSV Files", "*.xlsx *.xls *.csv")]
        )
        if filename:
            self.file_path.set(filename)
            self.status_var.set(f"Arquivo carregado: {os.path.basename(filename)}")

    def start_processing_thread(self):
        # Inicia o processamento em uma thread separada para não travar a GUI
        if not self.file_path.get():
            messagebox.showwarning("Aviso", "Por favor, selecione um arquivo primeiro.")
            return
            
        self.btn_process.config(state="disabled")
        self.progress.start(10)
        self.status_var.set("Processando dados... Isso pode levar alguns segundos.")
        
        threading.Thread(target=self.process_data, daemon=True).start()

    def process_data(self):
        try:
            file = self.file_path.get()
            
            # 1. Carregar Dados
            if file.endswith('.csv'):
                df = pd.read_csv(file, encoding='utf-8', sep=',') # Ajustar separador se necessário
            else:
                df = pd.read_excel(file)
            
            # Normalizar nomes das colunas (strip para remover espaços extras)
            df.columns = df.columns.str.strip()
            
            # 2. Aplicar Filtro de Eliminação
            col_filter = self.filter_column.get()
            val_filter = self.filter_value.get()
            
            initial_count = len(df)
            
            if col_filter in df.columns and val_filter:
                # Remove linhas onde o valor do filtro aparece (case insensitive)
                df = df[~df[col_filter].astype(str).str.contains(val_filter, case=False, na=False)]
            
            # 3. Lógica de Negócio (SIM/NÃO baseada na Utilização de Material)
            # Regra: 1 -> SIM, 2 -> NÃO
            # Criamos colunas auxiliares para contagem
            df['is_SIM'] = df['Utilização de Material'].apply(lambda x: 1 if x == 1 else 0)
            df['is_NAO'] = df['Utilização de Material'].apply(lambda x: 1 if x == 2 else 0)
            
            # 4. Agrupamento (Pivot)
            # Agrupa por Código do Grupo, Descrição do Grupo e Descrição do Subgrupo
            group_cols = ['Grupo de mercadorias', 'Desc Grp Mercadoria', 'Desc. SubGrupo Mercadoria']
            
            # Verifica se as colunas existem antes de agrupar
            missing_cols = [c for c in group_cols if c not in df.columns]
            if missing_cols:
                raise ValueError(f"Colunas não encontradas no arquivo: {missing_cols}")

            grouped = df.groupby(group_cols)[['is_SIM', 'is_NAO']].sum().reset_index()
            
            # 5. Calcular Totais
            grouped['TOTAL'] = grouped['is_SIM'] + grouped['is_NAO']
            
            # Renomear para exibição
            grouped.columns = ['Grupo', 'Desc. Grupo', 'Desc. SubGrupo', 'SIM', 'NÃO', 'TOTAL']
            
            self.processed_data = grouped
            
            # Atualizar GUI na thread principal
            self.root.after(0, lambda: self.update_ui_success(grouped, initial_count, len(df)))
            
        except Exception as e:
            self.root.after(0, lambda: self.update_ui_error(str(e)))

    def update_ui_success(self, data, count_before, count_after):
        self.progress.stop()
        self.btn_process.config(state="normal")
        self.status_var.set(f"Concluído! Registros originais: {count_before} | Após filtro: {count_after}")
        
        # Limpar tabela atual
        for i in self.tree.get_children():
            self.tree.delete(i)
            
        # Preencher tabela
        for index, row in data.iterrows():
            self.tree.insert("", "end", values=list(row))
            
        messagebox.showinfo("Sucesso", "Processamento finalizado com sucesso!")

    def update_ui_error(self, error_msg):
        self.progress.stop()
        self.btn_process.config(state="normal")
        self.status_var.set("Erro no processamento.")
        messagebox.showerror("Erro", f"Ocorreu um erro:\n{error_msg}")

    def export_data(self):
        if self.processed_data is None:
            messagebox.showwarning("Aviso", "Não há dados processados para exportar.")
            return
            
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if save_path:
            try:
                self.processed_data.to_excel(save_path, index=False)
                messagebox.showinfo("Sucesso", f"Arquivo salvo em:\n{save_path}")
            except Exception as e:
                messagebox.showerror("Erro ao salvar", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = DataProcessorApp(root)
    root.mainloop()
