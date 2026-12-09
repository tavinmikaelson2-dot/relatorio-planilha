"""
Gera um relatório de vendas formatado em Excel a partir de uma planilha bruta.

Uso:
    python relatorio.py vendas.xlsx -o relatorio.xlsx
    python relatorio.py vendas.csv  -o relatorio.xlsx

Colunas esperadas na entrada: data, produto, categoria, quantidade, preco_unitario
(nomes com acento, maiúsculas ou espaços também funcionam).
"""
import argparse
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUNAS = ["data", "produto", "categoria", "quantidade", "preco_unitario"]
AZUL = PatternFill("solid", start_color="1F4E78")
BRANCO_NEGRITO = Font(bold=True, color="FFFFFF")
MOEDA = 'R$ #,##0.00'


def normalizar(nome: str) -> str:
    nome = unicodedata.normalize("NFKD", str(nome)).encode("ascii", "ignore").decode()
    return nome.strip().lower().replace(" ", "_")


def numero_br(valor) -> str:
    """Aceita 'R$ 1.234,50', '1234,5' ou '12.5' e devolve no formato '1234.50'."""
    texto = str(valor).replace("R$", "").strip()
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    return texto


def carregar(caminho: Path) -> pd.DataFrame:
    if caminho.suffix.lower() == ".csv":
        df = pd.read_csv(caminho, sep=None, engine="python")
    else:
        df = pd.read_excel(caminho)
    df.columns = [normalizar(c) for c in df.columns]
    faltando = [c for c in COLUNAS if c not in df.columns]
    if faltando:
        raise ValueError(f"Colunas faltando na planilha: {', '.join(faltando)}")

    df = df[COLUNAS].copy()
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce")
    for c in ("quantidade", "preco_unitario"):
        if not pd.api.types.is_numeric_dtype(df[c]):
            df[c] = df[c].map(numero_br)
        df[c] = pd.to_numeric(df[c], errors="coerce")
    invalidas = df[df.isna().any(axis=1)]
    if len(invalidas):
        print(f"! {len(invalidas)} linha(s) com dados inválidos foram ignoradas")
    df = df.dropna()
    if df.empty:
        raise ValueError("Nenhuma linha válida na planilha")
    df["total"] = df["quantidade"] * df["preco_unitario"]
    return df


def gerar(df: pd.DataFrame, saida: Path) -> None:
    por_categoria = (df.groupby("categoria", as_index=False)
                       .agg(quantidade=("quantidade", "sum"), total=("total", "sum"))
                       .sort_values("total", ascending=False))
    df["mes"] = df["data"].dt.to_period("M").astype(str)
    por_mes = df.groupby("mes", as_index=False)["total"].sum()
    top = (df.groupby("produto", as_index=False)["total"].sum()
             .sort_values("total", ascending=False).head(10))

    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        por_categoria.to_excel(w, sheet_name="Resumo", index=False, startrow=3)
        por_mes.to_excel(w, sheet_name="Por mês", index=False)
        top.to_excel(w, sheet_name="Top produtos", index=False)
        df.drop(columns="mes").to_excel(w, sheet_name="Dados", index=False)

    wb = load_workbook(saida)
    for ws in wb.worksheets:
        linha_cab = 4 if ws.title == "Resumo" else 1
        for cel in ws[linha_cab]:
            if cel.value is not None:
                cel.fill, cel.font = AZUL, BRANCO_NEGRITO
                cel.alignment = Alignment(horizontal="center")
        for i, col in enumerate(ws.iter_cols(min_row=linha_cab), start=1):
            cab = str(col[0].value or "")
            if cab in ("total", "preco_unitario"):
                for c in col[1:]:
                    c.number_format = MOEDA
            if cab == "data":
                for c in col[1:]:
                    c.number_format = "DD/MM/YYYY"
            largura = max(len(str(c.value or "")) for c in col) + 4
            ws.column_dimensions[get_column_letter(i)].width = min(largura, 40)
        ws.freeze_panes = ws.cell(row=linha_cab + 1, column=1)

    resumo = wb["Resumo"]
    resumo["A1"] = "Relatório de Vendas"
    resumo["A1"].font = Font(bold=True, size=16, color="1F4E78")
    resumo["A2"] = (f"Período: {df['data'].min():%d/%m/%Y} a {df['data'].max():%d/%m/%Y}"
                    f"  |  Faturamento: R$ {df['total'].sum():,.2f}"
                    .replace(",", "X").replace(".", ",").replace("X", "."))
    n = len(por_categoria)
    grafico = BarChart()
    grafico.title, grafico.y_axis.title = "Faturamento por categoria", "R$"
    grafico.add_data(Reference(resumo, min_col=3, min_row=4, max_row=4 + n), titles_from_data=True)
    grafico.set_categories(Reference(resumo, min_col=1, min_row=5, max_row=4 + n))
    grafico.height, grafico.width = 8, 16
    resumo.add_chart(grafico, "E4")
    wb.save(saida)


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Gera relatório de vendas em Excel.")
    p.add_argument("entrada", type=Path, help="planilha .xlsx ou .csv")
    p.add_argument("-o", "--saida", type=Path, default=Path("relatorio.xlsx"))
    args = p.parse_args(argv)
    try:
        df = carregar(args.entrada)
        gerar(df, args.saida)
    except (ValueError, FileNotFoundError) as e:
        print(f"Erro: {e}")
        return 1
    print(f"Relatório gerado: {args.saida} ({len(df)} vendas)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
