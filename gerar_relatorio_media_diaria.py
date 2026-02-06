import argparse
from pathlib import Path

import pandas as pd
from docx import Document
from docx.shared import Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


TITLE = "Relatorio de analises de passageiros"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Gera relatorios com totais, comparativos e medias."
    )
    parser.add_argument(
        "--input",
        default="totais_dias_uteis_limpo.xlsx",
        help="Arquivo XLSX de entrada (padrao: totais_dias_uteis_limpo.xlsx).",
    )
    parser.add_argument(
        "--docx",
        default="relatorio_passageiros.docx",
        help="Arquivo DOCX de saida (padrao: relatorio_passageiros.docx).",
    )
    parser.add_argument(
        "--pdf",
        default="relatorio_passageiros.pdf",
        help="Arquivo PDF de saida (padrao: relatorio_passageiros.pdf).",
    )
    return parser.parse_args()


def load_data(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, dtype=str)
    required = {"data", "linha", "empresa", "total"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Colunas ausentes: {', '.join(sorted(missing))}")

    df = df.copy()
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce")
    df["total"] = pd.to_numeric(df["total"], errors="coerce")
    df = df.dropna(subset=["data", "total", "linha", "empresa"])
    df["ano"] = df["data"].dt.year.astype(int)
    df["mes"] = df["data"].dt.strftime("%m/%Y")
    df["mes_ord"] = df["data"].dt.strftime("%Y-%m")
    df["semana"] = df["data"].dt.isocalendar().week.astype(int)
    return df


def total_por_linha_mes(df: pd.DataFrame) -> pd.DataFrame:
    result = (
        df.groupby(["mes_ord", "mes", "linha", "empresa"], as_index=False)
        .agg(total_mes=("total", "sum"), dias_uteis=("data", "nunique"))
        .sort_values(by=["mes_ord", "total_mes"], ascending=[True, False])
    )
    return result[["mes", "linha", "empresa", "dias_uteis", "total_mes"]]


def linhas_novas_sumiram(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    pivot = (
        df.groupby(["ano", "linha", "empresa"], as_index=False)
        .agg(total_ano=("total", "sum"))
        .pivot_table(
            index=["linha", "empresa"],
            columns="ano",
            values="total_ano",
            fill_value=0,
        )
        .reset_index()
    )

    pivot.columns = [str(col) if isinstance(col, int) else col for col in pivot.columns]
    if "2019" not in pivot.columns:
        pivot["2019"] = 0
    if "2025" not in pivot.columns:
        pivot["2025"] = 0

    linhas_novas = pivot[(pivot["2019"] == 0) & (pivot["2025"] > 0)]
    linhas_sumiram = pivot[(pivot["2019"] > 0) & (pivot["2025"] == 0)]
    return linhas_novas, linhas_sumiram


def top3_por_mes(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(["mes_ord", "mes", "linha", "empresa"], as_index=False)
        .agg(total_mes=("total", "sum"))
        .sort_values(by=["mes_ord", "total_mes"], ascending=[True, False])
    )
    top3 = grouped.groupby("mes_ord").head(3)
    return top3[["mes", "linha", "empresa", "total_mes"]]


def media_diaria_por_mes(df: pd.DataFrame) -> pd.DataFrame:
    media_diaria = (
        df.groupby(["mes_ord", "mes", "linha", "empresa"], as_index=False)
        .agg(media_diaria=("total", "mean"), dias_uteis=("data", "nunique"))
        .sort_values(by=["mes_ord", "media_diaria"], ascending=[True, False])
    )
    media_diaria["media_diaria"] = media_diaria["media_diaria"].round(2)
    return media_diaria[["mes", "linha", "empresa", "dias_uteis", "media_diaria"]]


def empresas_top_ano(df: pd.DataFrame) -> pd.DataFrame:
    por_ano = (
        df.groupby(["ano", "empresa"], as_index=False)
        .agg(total_ano=("total", "sum"))
        .sort_values(by=["ano", "total_ano"], ascending=[True, False])
    )
    top_ano = por_ano.groupby("ano").head(5)
    return top_ano[["ano", "empresa", "total_ano"]]


def add_docx_table(doc: Document, title: str, df: pd.DataFrame) -> None:
    doc.add_heading(title, level=2)
    if df.empty:
        doc.add_paragraph("Sem dados para este bloco.")
        return

    table = doc.add_table(rows=1, cols=len(df.columns))
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for idx, col in enumerate(df.columns):
        hdr[idx].text = str(col)

    for _, row in df.iterrows():
        cells = table.add_row().cells
        for idx, col in enumerate(df.columns):
            value = row[col]
            cells[idx].text = format_value(col, value)

    doc.add_paragraph("")


def write_docx(
    total_mes: pd.DataFrame,
    media_diaria: pd.DataFrame,
    top3: pd.DataFrame,
    linhas_novas: pd.DataFrame,
    linhas_sumiram: pd.DataFrame,
    empresas_ano: pd.DataFrame,
    output_path: Path,
) -> None:
    doc = Document()
    doc.add_heading(TITLE, level=1)
    doc.add_paragraph(
        "Relatorio direto e detalhado com totais, comparativos e medias. "
        "Os calculos consideram apenas dias uteis presentes no arquivo de base."
    )

    doc.add_heading("Totais e media diaria por linha (separado por mes)", level=2)
    merged = total_mes.merge(
        media_diaria[["mes", "linha", "empresa", "media_diaria"]],
        on=["mes", "linha", "empresa"],
        how="left",
    )
    for mes, chunk in merged.groupby("mes"):
        add_docx_table(
            doc,
            f"Mes: {mes}",
            chunk[["linha", "empresa", "dias_uteis", "total_mes", "media_diaria"]],
        )
    add_docx_table(doc, "Top 3 linhas por mes", top3)
    add_docx_table(doc, "Linhas novas (so 2025)", linhas_novas)
    add_docx_table(doc, "Linhas que sumiram (so 2019)", linhas_sumiram)
    add_docx_table(doc, "Top 5 empresas por ano", empresas_ano)

    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(9)

    doc.save(output_path)


def add_pdf_table(elements: list, title: str, df: pd.DataFrame) -> None:
    styles = getSampleStyleSheet()
    elements.append(Paragraph(title, styles["Heading2"]))
    if df.empty:
        elements.append(Paragraph("Sem dados para este bloco.", styles["BodyText"]))
        elements.append(Spacer(1, 10))
        return

    data = [list(df.columns)]
    for _, row in df.iterrows():
        row_data = []
        for col in df.columns:
            row_data.append(make_pdf_cell(col, row[col], styles["BodyText"]))
        data.append(row_data)

    col_widths = get_col_widths(list(df.columns))
    table = Table(data, colWidths=col_widths, repeatRows=1, splitByRow=1)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
            ]
        )
    )
    elements.append(table)
    elements.append(Spacer(1, 12))


def format_value(column: str, value: object) -> str:
    if pd.isna(value):
        return ""

    if column == "total_mes":
        try:
            num = int(round(float(value)))
            return f"{num:,}".replace(",", ".")
        except (TypeError, ValueError):
            return str(value)

    if column == "media_diaria":
        try:
            num = float(value)
            formatted = f"{num:,.2f}"
            return formatted.replace(",", "X").replace(".", ",").replace("X", ".")
        except (TypeError, ValueError):
            return str(value)

    if isinstance(value, float):
        return f"{value:.2f}"

    return str(value)


def make_pdf_cell(column: str, value: object, style) -> object:
    text = format_value(column, value)
    if column in {"linha", "empresa"}:
        return Paragraph(text, style)
    return text


def get_col_widths(columns: list[str]) -> list[int]:
    if columns == ["linha", "empresa", "dias_uteis", "total_mes", "media_diaria"]:
        return [130, 220, 60, 70, 70]
    if columns == ["mes", "linha", "empresa", "total_mes"]:
        return [60, 120, 220, 70]
    if columns == ["ano", "empresa", "total_ano"]:
        return [60, 260, 90]
    if columns == ["linha", "empresa"]:
        return [160, 320]
    return [max(60, int(500 / max(1, len(columns)))) for _ in columns]


def write_pdf(
    total_mes: pd.DataFrame,
    media_diaria: pd.DataFrame,
    top3: pd.DataFrame,
    linhas_novas: pd.DataFrame,
    linhas_sumiram: pd.DataFrame,
    empresas_ano: pd.DataFrame,
    output_path: Path,
) -> None:
    styles = getSampleStyleSheet()
    elements = [Paragraph(TITLE, styles["Title"]), Spacer(1, 12)]
    elements.append(
        Paragraph(
            "Relatorio direto e detalhado com totais, comparativos e medias. "
            "Os calculos consideram apenas dias uteis presentes no arquivo de base.",
            styles["BodyText"],
        )
    )
    elements.append(Spacer(1, 12))

    styles = getSampleStyleSheet()
    elements.append(
        Paragraph("Totais e media diaria por linha (separado por mes)", styles["Heading2"])
    )
    merged = total_mes.merge(
        media_diaria[["mes", "linha", "empresa", "media_diaria"]],
        on=["mes", "linha", "empresa"],
        how="left",
    )
    for mes, chunk in merged.groupby("mes"):
        add_pdf_table(
            elements,
            f"Mes: {mes}",
            chunk[["linha", "empresa", "dias_uteis", "total_mes", "media_diaria"]],
        )
    add_pdf_table(elements, "Top 3 linhas por mes", top3)
    add_pdf_table(elements, "Linhas novas (so 2025)", linhas_novas)
    add_pdf_table(elements, "Linhas que sumiram (so 2019)", linhas_sumiram)
    add_pdf_table(elements, "Top 5 empresas por ano", empresas_ano)

    doc = SimpleDocTemplate(str(output_path), pagesize=A4)
    doc.build(elements)


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    docx_path = Path(args.docx)
    pdf_path = Path(args.pdf)

    df = load_data(input_path)

    total_mes = total_por_linha_mes(df)
    linhas_novas, linhas_sumiram = linhas_novas_sumiram(df)
    top3 = top3_por_mes(df)
    media_diaria = media_diaria_por_mes(df)
    empresas_ano = empresas_top_ano(df)

    write_docx(
        total_mes,
        media_diaria,
        top3,
        linhas_novas,
        linhas_sumiram,
        empresas_ano,
        docx_path,
    )
    write_pdf(
        total_mes,
        media_diaria,
        top3,
        linhas_novas,
        linhas_sumiram,
        empresas_ano,
        pdf_path,
    )

    print(f"Arquivo gerado: {docx_path.resolve()}")
    print(f"Arquivo gerado: {pdf_path.resolve()}")


if __name__ == "__main__":
    main()
