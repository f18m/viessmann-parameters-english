#!/usr/bin/env python3
"""Export every sheet of the translated Excel file to a tab-separated plain text file.

Each file is named after the sheet and written under "translated-plain-text/".
Requires: pip install openpyxl
"""

import re
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent.parent
XLSX_FILE = BASE_DIR / "Viessmann_Parameter_Adresses_EN_translated.xlsx"
OUTPUT_DIR = BASE_DIR / "translated-plain-text"


def cell_to_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    # keep the tab-separated, one-row-per-line layout intact
    return re.sub(r"[\t\r\n]+", " ", str(value))


def main() -> int:
    OUTPUT_DIR.mkdir(exist_ok=True)
    workbook = load_workbook(XLSX_FILE, read_only=True, data_only=True)

    for sheet in workbook.worksheets:
        # sheet names cannot contain "/" in Excel, but be safe on other characters
        filename = re.sub(r'[\\/:*?"<>|]', "_", sheet.title) + ".txt"
        rows = [[cell_to_text(c) for c in row] for row in sheet.iter_rows(values_only=True)]
        # drop trailing empty cells/rows that Excel often reports
        while rows and not any(rows[-1]):
            rows.pop()
        with open(OUTPUT_DIR / filename, "w", encoding="utf-8", newline="\n") as f:
            for row in rows:
                while row and row[-1] == "":
                    row.pop()
                f.write("\t".join(row) + "\n")
        print(f"{sheet.title}: {len(rows)} rows -> {OUTPUT_DIR / filename}")

    workbook.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
