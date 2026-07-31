# 📄 Automação de Contratos

Sistema desenvolvido em Python para automatizar a geração de contratos utilizando uma planilha de funcionários e um modelo do Microsoft Word.

O projeto lê os dados de um arquivo Excel (`.xlsx`) ou CSV (`.csv`), substitui automaticamente os placeholders do documento modelo e gera um contrato personalizado para cada funcionário em formato Word (.docx) e PDF (.pdf). contentReference[oaicite1]{index=1}

---

## ✨ Funcionalidades

- 📊 Leitura de dados através de arquivos Excel ou CSV
- 📄 Preenchimento automático de contratos Word
- 🔄 Substituição de placeholders personalizados
- 💰 Formatação automática de valores monetários
- 🔤 Conversão de valores numéricos para texto (por extenso)
- 📁 Geração automática dos contratos em uma pasta de saída
- 📑 Conversão dos contratos para PDF
- ✅ Validação dos arquivos de entrada
- ⚠️ Mensagens detalhadas para facilitar a identificação de erros

---

## 🛠️ Tecnologias Utilizadas

- Python 3
- pandas
- python-docx
- docx2pdf
- openpyxl
- num2words

---

## 📂 Estrutura do Projeto

```
.
├── automacao_contratos.py
├── funcionarios.xlsx
├── funcionarios.csv
├── template_contrato.docx
└── contratos_gerados
```

---

## 📦 Instalação

Clone o repositório

```bash
git clone httpsgithub.comSEU-USUARIOSEU-REPOSITORIO.git
```

Entre na pasta do projeto

```bash
cd SEU-REPOSITORIO
```

Instale as dependências

```bash
pip install pandas python-docx docx2pdf openpyxl num2words
```

---

## ▶️ Como executar

Execute

```bash
python automacao_contratos.py
```

O sistema irá procurar automaticamente pelos arquivos

- `funcionarios.xlsx`
- ou `funcionarios.csv`
- `template_contrato.docx`

Caso algum arquivo não exista, será exibida uma mensagem informando o problema. contentReference[oaicite2]{index=2}

---

## 📊 Estrutura da planilha

A planilha deve conter colunas semelhantes a

 Coluna 
---------
 Razão Social 
 CNPJ 
 Endereço 
 CEP 
 Nome Completo 
 RG 
 CPF 
 Nacionalidade 
 Estado Civil 
 Banco 
 Agência 
 Conta 
 PIX 
 Serviço 
 Valor Mensal 
 Dia Envio NF 
 Dia Pagamento 

---

## 📝 Placeholders disponíveis

No documento Word (`template_contrato.docx`) utilize placeholders como

```
__RAZAO_SOCIAL__
__CNPJ__
__ENDERECO__
__CEP__
__NOME_COMPLETO__
__RG__
__CPF__
__NACIONALIDADE__
__ESTADO_CIVIL__
__BANCO__
__AGENCIA__
__CONTA__
__PIX__
__SERVICO__
__VALOR__
__VALOR_EXTENSO__
__DIA_ENVIO_NF__
__DIA_PAGAMENTO__
__DATA_DIA__
__DATA_MES__
__DATA_ANO__
```

Esses campos serão substituídos automaticamente pelos dados da planilha.

---

## 📁 Resultado

Após a execução, será criada automaticamente a pasta

```
contratos_gerados
```

Cada funcionário receberá

```
Nome_Funcionario_Contrato.docx
Nome_Funcionario_Contrato.pdf
```

---

## 💡 Exemplo de fluxo

```
ExcelCSV
      │
      ▼
Leitura dos dados
      │
      ▼
Substituição dos placeholders
      │
      ▼
Geração do contrato Word
      │
      ▼
Conversão para PDF
      │
      ▼
Pasta contratos_gerados
```

---

## 🚀 Melhorias futuras

- Interface gráfica (Tkinter ou PyQt)
- Seleção dos arquivos por janela
- Geração de ZIP com todos os contratos
- Envio automático por e-mail
- Assinatura eletrônica
- Barra de progresso
- Relatório de execução

---

## 👨‍💻 Autor

Desenvolvido por Higor Lima

LinkedIn https://www.linkedin.com/in/higor-lima-594b46175/

GitHub: https://github.com/HigorLima029