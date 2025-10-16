"""
Automação de Preenchimento de Contratos - SCOPE BRASIL LTDA
"""

import pandas as pd
from docx import Document
from docx2pdf import convert
import os
from datetime import datetime
import re

class ContractAutomation:
    def __init__(self, excel_path, template_path, output_folder='contratos_gerados'):
        self.excel_path = excel_path
        self.template_path = template_path
        self.output_folder = output_folder
        
        if not os.path.exists(output_folder):
            os.makedirs(output_folder)
    
    def load_employee_data(self):
        try:
            # Tentar carregar como Excel primeiro
            if self.excel_path.endswith('.xlsx') or self.excel_path.endswith('.xls'):
                df = pd.read_excel(self.excel_path, engine='openpyxl')
            elif self.excel_path.endswith('.csv'):
                # Para CSV, tentar diferentes delimitadores
                try:
                    df = pd.read_csv(self.excel_path, sep=',', encoding='utf-8')
                except:
                    try:
                        df = pd.read_csv(self.excel_path, sep=';', encoding='utf-8')
                    except:
                        df = pd.read_csv(self.excel_path, sep=',', encoding='latin-1')
            else:
                # Tentar detectar automaticamente
                try:
                    df = pd.read_excel(self.excel_path, engine='openpyxl')
                except:
                    df = pd.read_csv(self.excel_path)
            
            # Verificar se as colunas estão corretas
            colunas_necessarias = ['Razão Social', 'CNPJ', 'Nome Completo']
            colunas_encontradas = df.columns.tolist()
            
            print(f"\n📊 Colunas encontradas no arquivo:")
            for col in colunas_encontradas:
                print(f"  - {col}")
            
            # Verificar se tem apenas uma coluna (problema comum)
            if len(colunas_encontradas) == 1:
                print("\n❌ ERRO: O arquivo tem apenas 1 coluna!")
                print("\n💡 SOLUÇÃO:")
                print("  1. Abra um NOVO arquivo Excel em branco")
                print("  2. Coloque cada informação em uma CÉLULA diferente")
                print("  3. Primeira linha: nomes das colunas")
                print("  4. Segunda linha em diante: dados dos funcionários")
                print("\n  Exemplo:")
                print("  ╔════════════════╦═══════════════╦═══════════════╗")
                print("  ║ Razão Social   ║ CNPJ          ║ Nome Completo ║")
                print("  ╠════════════════╬═══════════════╬═══════════════╣")
                print("  ║ EXEMPLO LTDA   ║ 12.345.678... ║ João Silva    ║")
                print("  ╚════════════════╩═══════════════╩═══════════════╝")
                return None
            
            # Verificar se tem as colunas básicas
            faltando = []
            for col in colunas_necessarias:
                if col not in colunas_encontradas:
                    faltando.append(col)
            
            if faltando:
                print(f"\n⚠️  AVISO: Colunas faltando: {', '.join(faltando)}")
            
            print(f"\n✓ {len(df)} funcionário(s) carregado(s)")
            return df
        except Exception as e:
            print(f"\n✗ Erro ao carregar arquivo: {e}")
            print("\nDica: Certifique-se que:")
            print("  - O arquivo existe na pasta")
            print("  - É um arquivo .xlsx ou .csv válido")
            print("  - O arquivo não está aberto no Excel")
            print("  - Cada informação está em uma célula/coluna separada")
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
        # Imprimir dados que serão usados para debug
        print("\n📋 Dados carregados do Excel:")
        for key, value in employee_data.items():
            print(f"  {key}: {value}")
        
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
        
        print("\n🔄 Placeholders que serão substituídos:")
        for key, value in replacements.items():
            if value and value != 'nan':
                print(f"  {key} → {value}")
        
        # Contar quantos placeholders foram encontrados
        placeholders_found = 0
        
        for paragraph in doc.paragraphs:
            original_text = paragraph.text
            for key, value in replacements.items():
                if key in paragraph.text:
                    placeholders_found += 1
                    paragraph.text = paragraph.text.replace(key, value)
            if original_text != paragraph.text:
                print(f"  ✓ Parágrafo atualizado")
        
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    original_text = cell.text
                    for key, value in replacements.items():
                        if key in cell.text:
                            placeholders_found += 1
                            cell.text = cell.text.replace(key, value)
                    if original_text != cell.text:
                        print(f"  ✓ Célula de tabela atualizada")
        
        if placeholders_found == 0:
            print("\n⚠️  AVISO: Nenhum placeholder foi encontrado no documento!")
            print("   Verifique se o template Word contém placeholders como:")
            print("   __NOME_COMPLETO__, __CNPJ__, etc.")
        else:
            print(f"\n✓ Total de {placeholders_found} placeholder(s) substituído(s)")
        
        return doc
    
    def generate_contract(self, employee_data, index):
        try:
            doc = Document(self.template_path)
            doc = self.replace_placeholders(doc, employee_data)
            
            nome_arquivo = employee_data.get('Nome Completo', f'Funcionario_{index}')
            nome_arquivo = re.sub(r'[^\w\s-]', '', nome_arquivo).strip().replace(' ', '_')
            
            word_path = os.path.join(self.output_folder, f'{nome_arquivo}_Contrato.docx')
            doc.save(word_path)
            print(f"✓ Word gerado: {word_path}")
            
            try:
                pdf_path = os.path.join(self.output_folder, f'{nome_arquivo}_Contrato.pdf')
                convert(word_path, pdf_path)
                print(f"✓ PDF gerado: {pdf_path}")
                return {'status': 'success', 'word': word_path, 'pdf': pdf_path}
            except Exception as e:
                print(f"⚠ PDF não gerado: {e}")
                return {'status': 'partial', 'word': word_path, 'pdf': None}
                
        except Exception as e:
            print(f"✗ Erro ao gerar contrato: {e}")
            return {'status': 'error', 'message': str(e)}
    
    def process_all(self):
        print("\n" + "="*60)
        print("AUTOMAÇÃO DE CONTRATOS - SCOPE BRASIL")
        print("="*60 + "\n")
        
        df = self.load_employee_data()
        if df is None:
            return
        
        results = []
        for index, row in df.iterrows():
            print(f"\nProcessando {index + 1}/{len(df)}: {row.get('Nome Completo', 'N/A')}")
            result = self.generate_contract(row, index + 1)
            results.append(result)
        
        print("\n" + "="*60)
        success = sum(1 for r in results if r['status'] in ['success', 'partial'])
        print(f"✓ Contratos gerados: {success}/{len(results)}")
        print(f"✓ Pasta: {os.path.abspath(self.output_folder)}")
        print("="*60 + "\n")


def main():
    EXCEL_PATH = 'funcionarios.xlsx'  # Ou 'funcionarios.csv'
    TEMPLATE_PATH = 'template_contrato.docx'
    OUTPUT_FOLDER = 'contratos_gerados'
    
    print("\n🔍 Verificando arquivos...")
    
    # Verificar arquivo Excel/CSV
    if not os.path.exists(EXCEL_PATH):
        # Tentar com .csv se .xlsx não existir
        EXCEL_PATH = 'funcionarios.csv'
        if not os.path.exists(EXCEL_PATH):
            print(f"✗ Arquivo não encontrado!")
            print("\nCrie um arquivo chamado:")
            print("  - funcionarios.xlsx (Excel) OU")
            print("  - funcionarios.csv (CSV)")
            print("\nCom as seguintes colunas:")
            print("  Razão Social, CNPJ, Endereço, CEP, Nome Completo,")
            print("  RG, CPF, Nacionalidade, Estado Civil, Banco,")
            print("  Agência, Conta, PIX, Serviço, Valor Mensal,")
            print("  Dia Envio NF, Dia Pagamento")
            return
    
    if not os.path.exists(TEMPLATE_PATH):
        print(f"✗ Template não encontrado: {TEMPLATE_PATH}")
        print("\nCrie um arquivo Word chamado 'template_contrato.docx'")
        print("com seu contrato usando os placeholders:")
        print("  __NOME_COMPLETO__, __CNPJ__, __ENDERECO__, etc.")
        return
    
    print(f"✓ Arquivo de dados encontrado: {EXCEL_PATH}")
    print(f"✓ Template encontrado: {TEMPLATE_PATH}")
    
    automation = ContractAutomation(EXCEL_PATH, TEMPLATE_PATH, OUTPUT_FOLDER)
    automation.process_all()
    
    print("\n✅ Processo finalizado!\n")


if __name__ == "__main__":
    main()