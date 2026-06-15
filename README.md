# Processamento de Pedidos em PDF

Projeto Python para extrair dados de PDFs de pedidos e ordens de compra, consolidando o resultado em planilhas Excel.

O diretorio tem dois fluxos principais:

- `main_img.py`: processa PDFs da pasta `img/` e gera `saida_final_img.xlsx`
- `main_oc.py`: processa PDFs da pasta `oc/` e gera `saida_final_oc.xlsx`

## O que o projeto faz

- Le lotes de PDFs automaticamente
- Extrai tabelas com `tabula-py`
- Normaliza colunas e limpa linhas de resumo
- Consolida dados em `pandas`
- Exporta o resultado para Excel
- Aplica formatacao extra na saida de ordens de compra

## Requisitos

- Python 3.10+
- Java instalado e disponivel no `PATH`

`tabula-py` depende do Java para fazer a leitura das tabelas dos PDFs.

## Instalacao

1. Crie e ative um ambiente virtual:

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

2. Instale as dependencias:

```powershell
pip install -r requirements.txt
```

## Como usar

### Extrair PDFs da pasta `img`

```powershell
python main_img.py
```

Entrada esperada:

- PDFs dentro de `img/`

Saida gerada:

- `saida_final_img.xlsx`

### Extrair PDFs da pasta `oc`

```powershell
python main_oc.py
```

Entrada esperada:

- PDFs dentro de `oc/`

Saida gerada:

- `saida_final_oc.xlsx`

## Estrutura esperada

```text
.
|-- img/                  # PDFs do fluxo "img"
|-- oc/                   # PDFs do fluxo "oc"
|-- main_img.py
|-- main_oc.py
|-- requirements.txt
`-- README.md
```

## Resumo tecnico

### `main_img.py`

- Varre a pasta `img/`
- Tenta extrair multiplas tabelas por PDF
- Procura colunas esperadas como produto, quantidade, unitario, total e impostos
- Separa codigo e descricao do produto
- Gera uma planilha consolidada com a origem de cada PDF

### `main_oc.py`

- Varre a pasta `oc/`
- Extrai linhas de item a partir de tabelas dos PDFs
- Separa campos compostos como preco, master, frete e bonificacao
- Gera um Excel com cabecalho agrupado e formatacao via `openpyxl`

## Observacoes

- Os nomes das pastas de entrada estao fixados no codigo em `PASTA_PDFS`.
- Os nomes dos arquivos de saida tambem estao definidos diretamente nos scripts.
- Se quiser processar outro diretorio ou mudar os nomes dos arquivos gerados, basta ajustar essas constantes no inicio de cada script.
- PDFs com layout muito diferente podem exigir ajustes nas regras de extracao.
