import argparse
import re
from pathlib import Path

import pandas as pd
import pdfplumber


DATE_RE = re.compile(r"Data Refer[^:]*:\s*(\d{2})/(\d{2})/(\d{4})")
EMPRESA_RE = re.compile(r"^Empresa:\s*(.+)$")
LINHA_RE = re.compile(r"^(\d{4})-")


def extract_pdf(pdf_path: Path) -> list[dict[str, str]]:
	records: list[dict[str, str]] = []
	date_ref: str | None = None
	current_company: str | None = None

	with pdfplumber.open(pdf_path) as pdf:
		for page in pdf.pages:
			text = page.extract_text() or ""

			if not date_ref:
				date_match = DATE_RE.search(text)
				if date_match:
					date_ref = f"{date_match.group(2)}/{date_match.group(3)}"

			for raw_line in text.splitlines():
				line = raw_line.strip()
				if not line:
					continue

				company_match = EMPRESA_RE.match(line)
				if company_match:
					current_company = company_match.group(1).strip()
					continue

				line_match = LINHA_RE.match(line)
				if line_match and current_company:
					records.append(
						{
							"linha": line_match.group(1),
							"data_referencia": date_ref or "",
							"empresa": current_company,
						}
					)

	if not date_ref:
		print(f"Aviso: data de referencia nao encontrada em {pdf_path.name}.")
	if not records:
		print(f"Aviso: nenhuma linha encontrada em {pdf_path.name}.")

	return records


def parse_args() -> argparse.Namespace:
	parser = argparse.ArgumentParser(
		description="Extrai numero da linha, mes/ano de referencia e empresa dos PDFs."
	)
	parser.add_argument(
		"--input-dir",
		default="datas",
		help="Pasta com PDFs (padrao: datas).",
	)
	parser.add_argument(
		"--output",
		default="linhas_resumo_oso.xlsx",
		help="Arquivo XLSX de saida (padrao: linhas_resumo_oso.xlsx).",
	)
	return parser.parse_args()


def main() -> None:
	args = parse_args()
	input_dir = Path(args.input_dir)
	pdf_files = sorted(input_dir.glob("*.pdf"))

	if not pdf_files:
		print(f"Nenhum PDF encontrado em {input_dir.resolve()}.")
		return

	all_records: list[dict[str, str]] = []
	for pdf_path in pdf_files:
		all_records.extend(extract_pdf(pdf_path))

	if not all_records:
		print("Nenhum dado extraido.")
		return

	df = pd.DataFrame(all_records, columns=["linha", "data_referencia", "empresa"])
	df.to_excel(args.output, index=False)
	print(f"Arquivo gerado: {Path(args.output).resolve()}")


if __name__ == "__main__":
	main()