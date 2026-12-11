# 📄 Extrator de Cartão-Ponto | Python + OCR

Automação desenvolvida em Python para extração de informações de cartões-ponto em PDF, cruzamento de dados com planilhas Excel e identificação automática das páginas correspondentes a cada funcionário.

O projeto utiliza extração de texto convencional e OCR como mecanismo de contingência, aumentando a capacidade de identificação dos registros.

## 🚀 Funcionalidades

- **Extração de dados em PDF:** leitura de nome, matrícula e CPF dos funcionários.
- **OCR inteligente:** utilização do Tesseract OCR quando a extração convencional não consegue identificar nome ou matrícula.
- **Cruzamento de informações:** associação dos cartões-ponto com o Quadro de Lotação por matrícula.
- **Validação por CPF:** comparação dos CPFs encontrados no PDF e na planilha.
- **Compatibilidade com layouts:** identificação automática de planilhas nos formatos vertical e horizontal.
- **Preservação de dados:** mantém números de páginas que já estejam preenchidos na planilha.
- **Identificação de inconsistências:** detecta matrículas não encontradas, CPFs divergentes e páginas duplicadas.
- **Relatório detalhado:** geração de CSV com os resultados do processamento.

## 🛠️ Tecnologias utilizadas

- Python
- PyMuPDF
- OpenPyXL
- Pytesseract
- Tesseract OCR
- Pillow
- CSV

## 📁 Estrutura dos arquivos

```text
extrator-cartao-ponto-python/
│
├── extrator-cartao-ponto.py
├── README.md
├── requirements.txt
└── .gitignore
```

## ⚙️ Instalação

**1. Clone o repositório**

```bash
git clone https://github.com/SEU_USUARIO/extrator-cartao-ponto-python.git
```

**2. Entre na pasta**

```bash
cd extrator-cartao-ponto-python
```

**3. Instale as dependências**

```bash
pip install -r requirements.txt
```

**4. Instale o Tesseract OCR**

É necessário instalar o Tesseract OCR com suporte ao idioma português (`por`).

Download: https://github.com/UB-Mannheim/tesseract/wiki

## 📂 Arquivos de entrada

Coloque os seguintes arquivos na mesma pasta do script:

```text
CARTÃO PONTO_CRT 81.pdf
QUADRO DE LOTAÇÃO_CRT 81.xlsx
```

## ▶️ Execução

Execute pelo terminal:

```bash
python extrator-cartao-ponto.py
```

## 📊 Arquivos gerados

Após o processamento, serão gerados:

| Arquivo | Descrição |
|---|---|
| QUADRO DE LOTAÇÃO_CRT 81_PREENCHIDO.xlsx | Planilha com as páginas identificadas |
| RELATORIO_EXTRACAO_V5.csv | Relatório detalhado da extração e das inconsistências |

O Excel original não é sobrescrito.

## 🔎 Validações realizadas

O sistema verifica:

- Matrículas encontradas no PDF e no Excel.
- CPFs divergentes entre os documentos.
- Funcionários sem correspondência.
- Matrículas duplicadas no PDF.
- Páginas sem identificação.
- Páginas que precisaram de OCR.
- Registros que já possuíam número de página preenchido.

## 🔐 Privacidade e segurança

Este projeto foi desenvolvido para processamento local de documentos.

Os arquivos PDF e Excel utilizados na operação podem conter informações pessoais de funcionários. Não publique documentos reais, CPFs, cartões-ponto ou planilhas com dados pessoais no repositório.

## 👨‍💻 Desenvolvedor

**Matheus Pruchak**

Desenvolvimento de automações de processos utilizando Python, integração de dados, processamento de documentos e OCR.

---

*Projeto desenvolvido para otimização de processos administrativos e de Recursos Humanos.*
