import argparse
import re
from pathlib import Path

import pandas as pd

COMPANY_CLEAN_RE = re.compile(r"\s*Data de impress[aã]o:.*$", re.IGNORECASE)
PREFIX_RE = re.compile(r"^EMPRESA:\s*", re.IGNORECASE)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Limpa a coluna empresa removendo data de impressao."
    )
    parser.add_argument(
        "--input",
        default="totais_dias_uteis.xlsx",
        help="Arquivo XLSX de entrada (padrao: totais_dias_uteis.xlsx).",
    )
    parser.add_argument(
        "--output",
        default="totais_dias_uteis_limpo.xlsx",
        help="Arquivo XLSX de saida (padrao: totais_dias_uteis_limpo.xlsx).",
    )
    return parser.parse_args()


def clean_company(value: str) -> str:
    text = PREFIX_RE.sub("", str(value)).strip()
    text = COMPANY_CLEAN_RE.sub("", text).strip()
    return text


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    output_path = Path(args.output)

    df = pd.read_excel(input_path, dtype=str)
    if "empresa" not in df.columns:
        raise ValueError("Coluna 'empresa' nao encontrada no arquivo.")

    df["empresa"] = df["empresa"].apply(clean_company)
    df.to_excel(output_path, index=False)
    print(f"Arquivo gerado: {output_path.resolve()}")


if __name__ == "__main__":
    main()
