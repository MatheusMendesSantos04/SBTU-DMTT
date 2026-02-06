import argparse
from datetime import date
from pathlib import Path

import holidays
import pandas as pd


def build_business_days(years: list[int], months: list[int]) -> list[date]:
    all_days: list[date] = []
    for year in years:
        for month in months:
            start = date(year, month, 1)
            end = (pd.Timestamp(start) + pd.offsets.MonthEnd(0)).date()
            days = pd.date_range(start=start, end=end, freq="B").date
            all_days.extend(days)
    return all_days


def filter_holidays(days: list[date], years: list[int]) -> list[date]:
    br_holidays = holidays.Brazil(years=years, subdiv="AL")
    return [day for day in days if day not in br_holidays]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Gera XLSX com dias uteis (sem finais de semana e feriados)."
    )
    parser.add_argument(
        "--years",
        default="2019,2025",
        help="Anos separados por virgula (padrao: 2019,2025).",
    )
    parser.add_argument(
        "--months",
        default="9,10,11",
        help="Meses separados por virgula (padrao: 9,10,11).",
    )
    parser.add_argument(
        "--output",
        default="dias_uteis.xlsx",
        help="Arquivo XLSX de saida (padrao: dias_uteis.xlsx).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    years = [int(item.strip()) for item in args.years.split(",") if item.strip()]
    months = [int(item.strip()) for item in args.months.split(",") if item.strip()]

    days = build_business_days(years, months)
    days = filter_holidays(days, years)

    df = pd.DataFrame({"data": [d.strftime("%d/%m/%Y") for d in days]})
    df.to_excel(args.output, index=False)
    print(f"Arquivo gerado: {Path(args.output).resolve()}")


if __name__ == "__main__":
    main()
