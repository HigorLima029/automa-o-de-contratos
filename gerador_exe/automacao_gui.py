"""
Automação de Contratos SCOPE BRASIL - Versão com Interface Gráfica
Para gerar o executável: pyinstaller --onefile --windowed --icon=icon.ico automacao_gui.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
from docx import Document
from docx2pdf import convert
import os
from datetime import datetime
import re
import threading

class ContractAutomationGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Automação de Contratos - SCOPE BRASIL LTDA")
        self.root.geometry("800x700")
        self.root.resizable(True, True)
        
        # Variáveis
        self.excel_path = tk.StringVar()
        self.template_path = tk.StringVar()
        self.output_folder = tk.StringVar(value="contratos_gerados")
        
        self.setup_ui()
    
    def setup_ui(self):
        # Header
        header = tk.Frame(self.root, bg="#4F46E5", height=80)
        header.pack(fill=tk.X)
        
        title = tk.Label(header, text="🗂️ Automação de Contratos", 
                        font=("Arial", 20, "bold"), bg="#4F46E5", fg="white")
        title.pack(pady=10)
        
        subtitle = tk.Label(header, text="SCOPE BRASIL LTDA", 
                           font=("Arial", 12), bg="#4F46E5", fg="white")
        subtitle.pack()
        
        # Main Frame
        main_frame = tk.Frame(self.root, padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Arquivo Excel
        excel_frame = tk.LabelFrame(main_frame, text="📊 Arquivo Excel com Dados dos Funcionários", 
                                    font=("Arial", 10, "bold"), padx=10, pady=10)
        excel_frame.pack(fill=tk.X, pady=10)
        
        tk.Entry(excel_frame, textvariable=self.excel_path, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(excel_frame, text="Selecionar", command=self.select_excel,
                 bg="#10B981", fg="white", font=("Arial", 9, "bold")).pack(side=tk.LEFT)
        
        # Template Word
        template_frame = tk.LabelFrame(main_frame, text="📝 Template do Contrato (Word)", 
                                       font=("Arial", 10, "bold"), padx=10, pady=10)
        template_frame.pack(fill=tk.X, pady=10)
        
        tk.Entry(template_frame, textvariable=self.template_path, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(template_frame, text="Selecionar", command=self.select_template,
                 bg="#10B981", fg="white", font=("Arial", 9, "bold")).pack(side=tk.LEFT)
        
        # Pasta de Saída
        output_frame = tk.LabelFrame(main_frame, text="📁 Pasta de Saída", 
                                     font=("Arial", 10, "bold"), padx=10, pady=10)
        output_frame.pack(fill=tk.X, pady=10)
        
        tk.Entry(output_frame, textvariable=self.output_folder, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(output_frame, text="Alterar", command=self.select_output,
                 bg="#10B981", fg="white", font=("Arial", 9, "bold")).pack(side=tk.LEFT)
        
        # Botão Gerar
        button_frame = tk.Frame(main_frame)
        button_frame.pack(pady=20)
        
        self.generate_btn = tk.Button(button_frame, text="🚀 GERAR CONTRATOS", 
                                      command=self.start_generation,
                                      bg="#4F46E5", fg="white", 
                                      font=("Arial", 14, "bold"),
                                      padx=30, pady=15,
                                      cursor="hand2")
        self.generate_btn.pack()
        
        # Barra de Progresso
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=10)
        
        # Log
        log_frame = tk.LabelFrame(main_frame, text="📋 Log de Processamento", 
                                 font=("Arial", 10, "bold"))
        log_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=15, 
                                                  font=("Consolas", 9),
                                                  bg="#1F2937", fg="#10B981")
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Footer
        footer = tk.Frame(self.root, bg="#F3F4F6", height=30)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        
        tk.Label(footer, text="© 2025 SCOPE BRASIL LTDA - Automação de Contratos v1.0", 
                font=("Arial", 8), bg="#F3F4F6", fg="#6B7280").pack(pady=5)
    
    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def select_excel(self):
        filename = filedialog.askopenfilename(
            title="Selecione o arquivo Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            self.excel_path.set(filename)
            self.log(f"✓ Excel selecionado: {os.path.basename(filename)}")
    
    def select_template(self):
        filename = filedialog.askopenfilename(
            title="Selecione o template Word",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")]
        )
        if filename:
            self.template_path.set(filename)
            self.log(f"✓ Template selecionado: {os.path.basename(filename)}")
    
    def select_output(self):
        folder = filedialog.askdirectory(title="Selecione a pasta de saída")
        if folder:
            self.output_folder.set(folder)
            self.log(f"✓ Pasta de saída: {folder}")
    
    def start_generation(self):
        if not self.excel_path.get():
            messagebox.showerror("Erro", "Selecione o arquivo Excel!")
            return
        
        if not self.template_path.get():
            messagebox.showerror("Erro", "Selecione o template Word!")
            return
        
        self.generate_btn.config(state=tk.DISABLED)
        self.progress.start()
        self.log_text.delete(1.0, tk.END)
        self.log("🚀 Iniciando geração de contratos...\n")
        
        # Executar em thread separada
        thread = threading.Thread(target=self.generate_contracts)
        thread.daemon = True
        thread.start()
    
    def generate_contracts(self):
        try:
            automation = ContractAutomation(
                self.excel_path.get(),
                self.template_path.get(),
                self.output_folder.get(),
                self.log
            )
            automation.process_all()
            
            self.root.after(0, lambda: messagebox.showinfo(
                "Sucesso!", 
                f"Contratos gerados com sucesso!\n\nPasta: {self.output_folder.get()}"
            ))
        except Exception as e:
            self.log(f"\n❌ ERRO: {str(e)}")
            self.root.after(0, lambda: messagebox.showerror("Erro", f"Erro ao gerar contratos:\n{str(e)}"))
        finally:
            self.root.after(0, self.progress.stop)
            self.root.after(0, lambda: self.generate_btn.config(state=tk.NORMAL))


class ContractAutomation:
    def __init__(self, excel_path, template_path, output_folder, log_callback=None):
        self.excel_path = excel_path
        self.template_path = template_path
        self.output_folder = output_folder
        self.log = log_callback if log_callback else print
        
        if not os.path.exists(output_folder):
            os.makedirs(output_folder)
    
    def load_employee_data(self):
        try:
            if self.excel_path.endswith('.xlsx') or self.excel_path.endswith('.xls'):
                df = pd.read_excel(self.excel_path, engine='openpyxl')
            elif self.excel_path.endswith('.csv'):
                df = pd.read_csv(self.excel_path)
            else:
                df = pd.read_excel(self.excel_path, engine='openpyxl')
            
            self.log(f"✓ {len(df)} funcionário(s) carregado(s)\n")
            return df
        except Exception as e:
            self.log(f"✗ Erro ao carregar arquivo: {e}")
            return None
    
    def format_currency(self, value):
        try:
            return f"R$ {float(value):,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
        except:
            return str(value)
    
    def number_to_words(self, number):
        try:
            from num2words import num2words
            return num2words(number, lang='pt_BR').upper()
        except:
            return str(number).upper()
    
    def replace_placeholders(self, doc, employee_data):
        replacements = {
            '__RAZAO_SOCIAL__': str(employee_data.get('Razão Social', '')),
            '__CNPJ__': str(employee_data.get('CNPJ', '')),
            '__ENDERECO__': str(employee_data.get('Endereço', '')),
            '__CEP__': str(employee_data.get('CEP', '')),
            '__NOME_COMPLETO__': str(employee_data.get('Nome Completo', '')),
            '__RG__': str(employee_data.get('RG', '')),
            '__CPF__': str(employee_data.get('CPF', '')),
            '__NACIONALIDADE__': str(employee_data.get('Nacionalidade', 'Brasileiro(a)')),
            '__ESTADO_CIVIL__': str(employee_data.get('Estado Civil', '')),
            '__BANCO__': str(employee_data.get('Banco', '')),
            '__AGENCIA__': str(employee_data.get('Agência', '')),
            '__CONTA__': str(employee_data.get('Conta', '')),
            '__PIX__': str(employee_data.get('PIX', '')),
            '__SERVICO__': str(employee_data.get('Serviço', '')),
            '__VALOR__': self.format_currency(employee_data.get('Valor Mensal', 0)),
            '__VALOR_EXTENSO__': self.number_to_words(employee_data.get('Valor Mensal', 0)),
            '__DIA_ENVIO_NF__': str(employee_data.get('Dia Envio NF', '5')),
            '__DIA_PAGAMENTO__': str(employee_data.get('Dia Pagamento', '10')),
            '__DATA_DIA__': datetime.now().strftime('%d'),
            '__DATA_MES__': datetime.now().strftime('%B'),
            '__DATA_ANO__': datetime.now().strftime('%Y'),
        }
        
        for paragraph in doc.paragraphs:
            for key, value in replacements.items():
                if key in paragraph.text:
                    paragraph.text = paragraph.text.replace(key, value)
        
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for key, value in replacements.items():
                        if key in cell.text:
                            cell.text = cell.text.replace(key, value)
        
        return doc
    
    def generate_contract(self, employee_data, index):
        try:
            doc = Document(self.template_path)
            doc = self.replace_placeholders(doc, employee_data)
            
            nome_arquivo = employee_data.get('Nome Completo', f'Funcionario_{index}')
            nome_arquivo = re.sub(r'[^\w\s-]', '', nome_arquivo).strip().replace(' ', '_')
            
            word_path = os.path.join(self.output_folder, f'{nome_arquivo}_Contrato.docx')
            doc.save(word_path)
            self.log(f"  ✓ Word: {nome_arquivo}_Contrato.docx")
            
            try:
                pdf_path = os.path.join(self.output_folder, f'{nome_arquivo}_Contrato.pdf')
                convert(word_path, pdf_path)
                self.log(f"  ✓ PDF: {nome_arquivo}_Contrato.pdf")
                return {'status': 'success'}
            except Exception as e:
                self.log(f"  ⚠ PDF não gerado (instale MS Word)")
                return {'status': 'partial'}
                
        except Exception as e:
            self.log(f"  ✗ Erro: {e}")
            return {'status': 'error'}
    
    def process_all(self):
        self.log("="*50)
        self.log("PROCESSANDO CONTRATOS")
        self.log("="*50 + "\n")
        
        df = self.load_employee_data()
        if df is None:
            return
        
        results = []
        for index, row in df.iterrows():
            nome = row.get('Nome Completo', f'Funcionário {index + 1}')
            self.log(f"\n[{index + 1}/{len(df)}] {nome}")
            result = self.generate_contract(row, index + 1)
            results.append(result)
        
        success = sum(1 for r in results if r['status'] in ['success', 'partial'])
        
        self.log("\n" + "="*50)
        self.log(f"✅ CONCLUÍDO: {success}/{len(results)} contratos gerados")
        self.log(f"📁 Pasta: {os.path.abspath(self.output_folder)}")
        self.log("="*50)


if __name__ == "__main__":
    root = tk.Tk()
    app = ContractAutomationGUI(root)
    root.mainloop()