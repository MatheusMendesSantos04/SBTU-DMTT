import re
from pathlib import Path

import pandas as pd
import pdfplumber

REPORT_DIR = Path(r"I:\sbtu\SBTU-DMTT\reportcenter")
DAYS_FILE = Path(r"I:\sbtu\SBTU-DMTT\dias_uteis.xlsx")
OUTPUT_FILE = Path(r"I:\sbtu\SBTU-DMTT\totais_dias_uteis.xlsx")

DATE_LINE_RE = re.compile(r"^DATA:\s*(\d{2}/\d{2}/\d{4})")
DATE_RANGE_RE = re.compile(r"^DATA:\s*\d{2}/\d{2}/\d{4}\s*[-–]\s*\d{2}/\d{2}/\d{4}")
TOTAL_RE = re.compile(r"TOTAL\s+VIAGENS\s+DIA", re.IGNORECASE)
COMPANY_RE = re.compile(r"^EMPRESA:\s*(.+)$", re.IGNORECASE)
LINE_RE = re.compile(r"^LINHA:\s*(.+)$", re.IGNORECASE)


def load_business_days() -> set[str]:
    df = pd.read_excel(DAYS_FILE, dtype={"data": str})
    return set(df["data"].dropna().str.strip())


def extract_header_info(lines: list[str]) -> tuple[str | None, str | None]:
    company = None
    line_name = None
    for line in lines:
        if company is None:
            match = COMPANY_RE.match(line)
            if match:
                company = match.group(1).strip()
        if line_name is None:
            match = LINE_RE.match(line)
            if match:
                line_name = match.group(1).strip()
        if company and line_name:
            break
    return company, line_name


def parse_totals(line: str) -> tuple[str | None, str | None, str | None]:
    nums = re.findall(r"\d+", line)
    ida = nums[6] if len(nums) > 6 else None
    volta = nums[12] if len(nums) > 12 else None
    total = nums[13] if len(nums) > 13 else None
    return ida, volta, total


def extract_pdf(pdf_path: Path, business_days: set[str]) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []

    print(f"Processando PDF: {pdf_path.name}")

    with pdfplumber.open(pdf_path) as pdf:
        all_lines: list[str] = []
        for page in pdf.pages:
            text = page.extract_text() or ""
            all_lines.extend([ln.strip() for ln in text.splitlines() if ln.strip()])

    company, line_name = extract_header_info(all_lines)

    current_date: str | None = None
    for line in all_lines:
        if DATE_RANGE_RE.match(line):
            continue

        match = DATE_LINE_RE.match(line)
        if match:
            current_date = match.group(1)
            continue

        if current_date and TOTAL_RE.search(line):
            if current_date in business_days:
                ida, volta, total = parse_totals(line)
                if ida and volta and total:
                    records.append(
                        {
                            "data": current_date,
                            "linha": line_name or "",
                            "empresa": company or "",
                            "ida": ida,
                            "volta": volta,
                            "total": total,
                        }
                    )
            current_date = None

    if not records:
        print(f"Aviso: nenhum total encontrado em {pdf_path.name}.")

    return records


def main() -> None:
    print("Iniciando extracao de totais dos PDFs...")
    business_days = load_business_days()
    pdf_files = sorted(REPORT_DIR.glob("*.pdf"))

    if not pdf_files:
        print(f"Nenhum PDF encontrado em {REPORT_DIR}.")
        return

    all_records: list[dict[str, str]] = []
    for pdf_path in pdf_files:
        all_records.extend(extract_pdf(pdf_path, business_days))

    if not all_records:
        print("Nenhum dado extraido.")
        return

    df = pd.DataFrame(
        all_records, columns=["data", "linha", "empresa", "ida", "volta", "total"]
    )
    df.to_excel(OUTPUT_FILE, index=False)
    print(f"Arquivo gerado: {OUTPUT_FILE.resolve()}")


if __name__ == "__main__":
    main()
