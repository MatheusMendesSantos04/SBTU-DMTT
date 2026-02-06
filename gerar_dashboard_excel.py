import argparse
from pathlib import Path

import pandas as pd


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Gera um dashboard em XLSX com abas de resumo e rankings."
    )
    parser.add_argument(
        "--input",
        default="totais_dias_uteis_limpo.xlsx",
        help="Arquivo XLSX de entrada (padrao: totais_dias_uteis_limpo.xlsx).",
    )
    parser.add_argument(
        "--output",
        default="dashboard_passageiros.xlsx",
        help="Arquivo XLSX de saida (padrao: dashboard_passageiros.xlsx).",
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


def build_tables(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    total_mes = (
        df.groupby(["mes_ord", "mes"], as_index=False)
        .agg(total_mes=("total", "sum"), dias_uteis=("data", "nunique"))
        .sort_values(by=["mes_ord"], ascending=[True])
    )

    comparativo = (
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
    comparativo.columns = [str(col) if isinstance(col, int) else col for col in comparativo.columns]
    if "2019" not in comparativo.columns:
        comparativo["2019"] = 0
    if "2025" not in comparativo.columns:
        comparativo["2025"] = 0
    comparativo["diff_2025_2019"] = comparativo["2025"] - comparativo["2019"]

    linhas_novas = comparativo[(comparativo["2019"] == 0) & (comparativo["2025"] > 0)]
    linhas_sumiram = comparativo[(comparativo["2019"] > 0) & (comparativo["2025"] == 0)]

    top3_base = (
        df.groupby(["mes_ord", "mes", "linha", "empresa"], as_index=False)
        .agg(total_mes=("total", "sum"))
        .sort_values(by=["mes_ord", "total_mes"], ascending=[True, False])
    )
    top3 = top3_base.groupby("mes_ord").head(3).reset_index(drop=True)

    media_diaria = (
        df.groupby(["mes_ord", "mes", "linha", "empresa"], as_index=False)
        .agg(media_diaria=("total", "mean"), dias_uteis=("data", "nunique"))
        .sort_values(by=["mes_ord", "media_diaria"], ascending=[True, False])
    )
    media_diaria["media_diaria"] = media_diaria["media_diaria"].round(2)

    total_por_empresa_ano = (
        df.groupby(["ano", "empresa"], as_index=False)
        .agg(total_ano=("total", "sum"))
        .sort_values(by=["ano", "total_ano"], ascending=[True, False])
    )
    empresas_top_ano = total_por_empresa_ano.groupby("ano").head(5)

    return {
        "Total_por_mes": total_mes[["mes", "dias_uteis", "total_mes"]],
        "Linhas_novas": linhas_novas,
        "Linhas_sumiram": linhas_sumiram,
        "Top3_por_mes": top3[["mes", "linha", "empresa", "total_mes"]],
        "Media_diaria": media_diaria[["mes", "linha", "empresa", "dias_uteis", "media_diaria"]],
        "Empresas_top_ano": empresas_top_ano[["ano", "empresa", "total_ano"]],
    }


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    output_path = Path(args.output)

    df = load_data(input_path)
    tables = build_tables(df)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, table in tables.items():
            table.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Arquivo gerado: {output_path.resolve()}")


if __name__ == "__main__":
    main()
