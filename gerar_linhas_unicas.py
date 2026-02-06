import argparse
from pathlib import Path

import pandas as pd


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Gera listas unicas de linhas por ano (2019 e 2025)."
    )
    parser.add_argument(
        "--input",
        default="linhas_resumo_oso.xlsx",
        help="Arquivo XLSX de entrada (padrao: linhas_resumo_oso.xlsx).",
    )
    parser.add_argument(
        "--output-dir",
        default="linhas",
        help="Pasta de saida (padrao: linhas).",
    )
    return parser.parse_args()


def build_unique_lines(df: pd.DataFrame, year: int) -> pd.DataFrame:
    meses = {"09", "10", "11"}
    data_ref = df["data_referencia"].astype(str)
    mask = data_ref.str.endswith(str(year)) & data_ref.str[:2].isin(meses)
    filtered = df.loc[mask, ["linha", "data_referencia", "empresa"]].copy()
    filtered["linha"] = filtered["linha"].astype(str).str.zfill(4)

    filtered["ano"] = year
    unique = filtered.drop_duplicates(subset=["linha"], keep="first")
    return unique[["linha", "ano", "empresa"]].sort_values(by=["linha"]).reset_index(drop=True)


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(input_path)

    for year in (2019, 2025):
        result = build_unique_lines(df, year)
        output_path = output_dir / f"linhas_unicas_{year}.xlsx"
        result.to_excel(output_path, index=False)
        print(f"Arquivo gerado: {output_path.resolve()}")


if __name__ == "__main__":
    main()
