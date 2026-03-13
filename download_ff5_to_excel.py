#!/usr/bin/env python3
"""Descarga factores Fama-French 5 diarios para USA y Europa y exporta a Excel (.xlsx)."""

from __future__ import annotations

import argparse
import csv
import io
import sys
import urllib.error
import urllib.request
import zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

US_URL = "https://mba.tuck.dartmouth.edu/pages/faculty/ken.french/ftp/F-F_Research_Data_5_Factors_2x3_daily_CSV.zip"
EU_URL = "https://mba.tuck.dartmouth.edu/pages/faculty/ken.french/ftp/Europe_5_Factors_Daily_CSV.zip"
START_DATE = datetime(2000, 1, 1)
END_DATE = datetime(2021, 12, 31)
OUTPUT_FILE = Path("fama_french_5_factores_diarios_usa_europa_2000_2021.xlsx")


class DownloadError(RuntimeError):
    pass


def fetch_zip_text(url: str) -> str:
    try:
        with urllib.request.urlopen(url, timeout=30) as response:
            data = response.read()
    except (urllib.error.URLError, TimeoutError) as exc:
        raise DownloadError(f"No se pudo descargar {url}: {exc}") from exc

    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        file_name = zf.namelist()[0]
        return zf.read(file_name).decode("latin1")


def parse_ff_csv(text: str) -> list[list[str]]:
    rows: list[list[str]] = []
    start_data = False

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        # El bloque de datos diarios empieza cuando la primera columna es YYYYMMDD.
        if not start_data:
            if line.startswith(","):
                continue
            first_cell = line.split(",", 1)[0].strip()
            if first_cell.isdigit() and len(first_cell) == 8:
                start_data = True
            else:
                continue

        first_cell = line.split(",", 1)[0].strip()
        if not (first_cell.isdigit() and len(first_cell) == 8):
            break

        parsed = next(csv.reader([line]))
        if len(parsed) < 7:
            continue

        try:
            date_obj = datetime.strptime(parsed[0].strip(), "%Y%m%d")
        except ValueError:
            continue

        if START_DATE <= date_obj <= END_DATE:
            rows.append([
                date_obj.strftime("%Y-%m-%d"),
                parsed[1].strip(),  # Mkt-RF
                parsed[2].strip(),  # SMB
                parsed[3].strip(),  # HML
                parsed[4].strip(),  # RMW
                parsed[5].strip(),  # CMA
                parsed[6].strip(),  # RF
            ])

    return rows


def col_letter(idx: int) -> str:
    letters = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def sheet_xml(sheet_name: str, headers: list[str], rows: list[list[str]]) -> str:
    max_row = len(rows) + 1
    max_col = len(headers)
    last_cell = f"{col_letter(max_col)}{max_row}"

    def row_to_xml(r_idx: int, values: list[str]) -> str:
        cells = []
        for c_idx, val in enumerate(values, start=1):
            ref = f"{col_letter(c_idx)}{r_idx}"
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
        return f'<row r="{r_idx}">' + "".join(cells) + "</row>"

    rows_xml = [row_to_xml(1, headers)]
    for idx, row in enumerate(rows, start=2):
        rows_xml.append(row_to_xml(idx, row))

    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:{last_cell}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <sheetData>{"".join(rows_xml)}</sheetData>
</worksheet>
'''


def workbook_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="USA" sheetId="1" r:id="rId1"/>
    <sheet name="Europa" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>
'''


def write_xlsx(us_rows: list[list[str]], eu_rows: list[list[str]], output_path: Path) -> None:
    headers = ["Date", "Mkt-RF", "SMB", "HML", "RMW", "CMA", "RF"]

    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'''

    rels_root = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'''

    rels_workbook = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>
'''

    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_root)
        zf.writestr("xl/workbook.xml", workbook_xml())
        zf.writestr("xl/_rels/workbook.xml.rels", rels_workbook)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml("USA", headers, us_rows))
        zf.writestr("xl/worksheets/sheet2.xml", sheet_xml("Europa", headers, eu_rows))


def read_zip_text(zip_path: Path) -> str:
    with zipfile.ZipFile(zip_path) as zf:
        file_name = zf.namelist()[0]
        return zf.read(file_name).decode("latin1")


def main() -> int:
    parser = argparse.ArgumentParser(description="Descarga FF5 diario (USA/Europa) y exporta a Excel")
    parser.add_argument("--us-zip", type=Path, help="Ruta local al zip USA")
    parser.add_argument("--eu-zip", type=Path, help="Ruta local al zip Europa")
    args = parser.parse_args()

    print("Obteniendo datos USA...")
    us_text = read_zip_text(args.us_zip) if args.us_zip else fetch_zip_text(US_URL)
    print("Obteniendo datos Europa...")
    eu_text = read_zip_text(args.eu_zip) if args.eu_zip else fetch_zip_text(EU_URL)

    us_rows = parse_ff_csv(us_text)
    eu_rows = parse_ff_csv(eu_text)

    write_xlsx(us_rows, eu_rows, OUTPUT_FILE)

    print(f"Archivo creado: {OUTPUT_FILE}")
    print(f"Filas USA: {len(us_rows)} | Filas Europa: {len(eu_rows)}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except DownloadError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
