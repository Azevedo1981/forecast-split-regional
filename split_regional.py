"""
split_regional.py
─────────────────────────────────────────────────────────────────────────────
Lê a planilha de Forecast do Atacadão e gera um arquivo Excel formatado
por Regional — com header azul escuro e linhas alternadas.

Uso no Google Colab:
    1. Faça upload do arquivo Excel quando solicitado
    2. Execute todas as células em ordem
    3. Os arquivos serão baixados automaticamente

Autor  : Douglas Azevedo
Versão : 1.0.0
─────────────────────────────────────────────────────────────────────────────
"""

# ── DEPENDÊNCIAS ──────────────────────────────────────────────────────────────
from google.colab import files
import pandas as pd
import io
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────
SHEET_NAME      = "metas_carrefour_comercial"  # aba do Excel a processar
COL_REGIONAL    = "REGIONAL"                   # coluna usada para o split
PREFIXO_SAIDA   = "Relatorio"                  # prefixo dos arquivos gerados

# Identidade visual
COR_HEADER      = "1F3864"   # azul escuro Atacadão
COR_LINHA_PAR   = "DCE6F1"   # azul claro
COR_LINHA_IMPAR = "FFFFFF"   # branco
# ─────────────────────────────────────────────────────────────────────────────


def carregar_dados(conteudo_bytes: bytes, sheet: str, col_regional: str) -> pd.DataFrame:
    """
    Lê o Excel, localiza o cabeçalho dinamicamente e retorna DataFrame limpo.
    
    O cabeçalho é buscado linha a linha — necessário porque planilhas de forecast
    costumam ter linhas de título/logo acima dos dados reais.
    """
    raw = pd.read_excel(io.BytesIO(conteudo_bytes), sheet_name=sheet, header=None)

    # Localiza a linha que contém o nome da coluna regional
    mask = raw.apply(
        lambda row: row.astype(str).str.strip().str.upper().eq(col_regional).any(),
        axis=1
    )
    if not mask.any():
        raise ValueError(
            f"Coluna '{col_regional}' não encontrada na aba '{sheet}'.\n"
            f"Primeiras linhas do arquivo:\n{raw.head()}"
        )

    header_row = mask.idxmax()
    print(f"✔ Cabeçalho encontrado na linha {header_row}")

    # Promove essa linha para cabeçalho
    df = raw.iloc[header_row + 1:].copy()
    df.columns = (
        raw.iloc[header_row]
           .astype(str)
           .str.replace(r"[\n\r]", " ", regex=True)
           .str.strip()
           .str.upper()
    )

    # Remove colunas e linhas completamente vazias
    df = df.dropna(axis=1, how="all").dropna(how="all")

    # Formata colunas de data (converte datetime → dd/mm/aaaa)
    df.columns = [
        pd.to_datetime(c, errors="coerce", dayfirst=True).strftime("%d/%m/%Y")
        if pd.notna(pd.to_datetime(c, errors="coerce", dayfirst=True)) else c
        for c in df.columns
    ]

    print(f"✔ Colunas carregadas: {df.columns.tolist()}")
    return df


def aplicar_formatacao(ws):
    """
    Aplica formatação padrão Atacadão na worksheet:
    - Header: azul escuro, fonte branca, negrito, centralizado
    - Dados: linhas alternadas azul claro / branco
    - Largura automática por coluna (máx. 50)
    - Linha do header fixada (freeze pane)
    """
    fill_header = PatternFill("solid", fgColor=COR_HEADER)
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    # Formata header
    for cell in ws[1]:
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Formata linhas de dados
    for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        cor = COR_LINHA_PAR if idx % 2 == 0 else COR_LINHA_IMPAR
        fill = PatternFill("solid", fgColor=cor)
        for cell in row:
            cell.fill = fill
            cell.alignment = Alignment(vertical="center")

    # Ajusta largura das colunas
    for col in ws.columns:
        max_len = max(
            (len(str(cell.value)) if cell.value is not None else 0 for cell in col),
            default=0
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 50)

    ws.freeze_panes = "A2"
    return ws


def gerar_arquivos_por_regional(df: pd.DataFrame, col_regional: str, prefixo: str) -> list:
    """
    Divide o DataFrame por Regional e gera um Excel formatado para cada uma.
    Retorna lista com os nomes dos arquivos gerados.
    """
    regionais = df[col_regional].dropna().unique()
    print(f"\n✔ Regionais encontradas: {regionais.tolist()}\n")

    arquivos = []

    for regional in regionais:
        df_regional = df[df[col_regional] == regional].copy()

        # Nome de arquivo seguro (sem caracteres inválidos)
        nome_safe = str(regional).replace("/", "-").replace("\\", "-").strip()
        nome_arquivo = f"{prefixo}_{nome_safe}.xlsx"

        # Passo 1: pandas gera a estrutura
        buffer = io.BytesIO()
        df_regional.to_excel(buffer, index=False, sheet_name="Dados")
        buffer.seek(0)

        # Passo 2: openpyxl aplica formatação
        wb = load_workbook(buffer)
        ws = wb["Dados"]
        ws = aplicar_formatacao(ws)
        wb.save(nome_arquivo)

        arquivos.append(nome_arquivo)
        print(f"  → Gerado: {nome_arquivo}  ({len(df_regional)} linhas)")

    return arquivos


# ── EXECUÇÃO PRINCIPAL ────────────────────────────────────────────────────────
print("📂 Selecione o arquivo de Forecast...")
uploaded = files.upload()
nome_arquivo = list(uploaded.keys())[0]
print(f"\n✔ Arquivo recebido: {nome_arquivo}\n")

# Carrega e processa
df = carregar_dados(uploaded[nome_arquivo], SHEET_NAME, COL_REGIONAL)

# Valida coluna regional
if COL_REGIONAL not in df.columns:
    raise ValueError(
        f"Coluna '{COL_REGIONAL}' não encontrada após limpeza.\n"
        f"Colunas disponíveis: {df.columns.tolist()}"
    )

# Gera arquivos
arquivos_gerados = gerar_arquivos_por_regional(df, COL_REGIONAL, PREFIXO_SAIDA)

# Download automático
print("\n📥 Iniciando downloads...")
for arq in arquivos_gerados:
    files.download(arq)

print(f"\n✅ Concluído! {len(arquivos_gerados)} arquivo(s) gerado(s).")
