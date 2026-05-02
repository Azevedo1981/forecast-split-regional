# forecast-split-regional

Automação Python para dividir a planilha de Forecast do Atacadão por Regional, gerando um arquivo Excel formatado para cada uma.

---

## O problema que resolve

A planilha de forecast comercial contém metas de todas as regionais em uma única aba. Distribuir manualmente para cada gerente regional é repetitivo e sujeito a erro. Este script automatiza todo o processo em segundos.

## O que o script faz

1. Faz upload do arquivo Excel no Google Colab
2. Localiza o cabeçalho dinamicamente (independente de linhas de título acima)
3. Divide os dados por Regional
4. Gera um arquivo `.xlsx` formatado para cada Regional
5. Faz o download automático de todos os arquivos

## Formatação dos arquivos gerados

- Header em azul escuro com fonte branca e negrito
- Linhas alternadas (azul claro / branco)
- Largura de colunas ajustada automaticamente
- Linha do header fixada (freeze pane)

## Como usar

### 1. Abrir no Google Colab

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/)

### 2. Instalar dependências (se necessário)

```python
pip install openpyxl
```

### 3. Configurar o script

No topo do arquivo `split_regional.py`, ajuste as constantes conforme o arquivo de entrada:

```python
SHEET_NAME   = "metas_carrefour_comercial"  # nome da aba no Excel
COL_REGIONAL = "REGIONAL"                   # nome da coluna de split
PREFIXO_SAIDA = "Relatorio"                 # prefixo dos arquivos gerados
```

### 4. Executar

Execute o script. Quando solicitado, faça upload do arquivo de Forecast. Os arquivos por Regional serão gerados e baixados automaticamente.

## Estrutura do projeto

```
forecast-split-regional/
│
├── split_regional.py   # script principal
└── README.md           # este arquivo
```

## Requisitos

- Python 3.8+
- pandas
- openpyxl
- Google Colab (para upload/download sem acesso ao Drive corporativo)

## Contexto

Desenvolvido para o fluxo de analytics comercial do Atacadão (Grupo Carrefour Brasil). O script é tolerante a variações no arquivo de entrada: localiza o cabeçalho dinamicamente, normaliza nomes de colunas e converte automaticamente colunas de data para o formato `dd/mm/aaaa`.

---

*Parte do roadmap Analytics Engineer — Fase 1: Python + Git*
