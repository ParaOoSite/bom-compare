from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def cell_value(value):
    if value is None:
        return ""
    return str(value).strip()


def inspect(path: Path) -> dict:
    wb = load_workbook(path, read_only=False, data_only=True)
    sheets = []
    for ws in wb.worksheets:
        non_empty = []
        for row in ws.iter_rows():
            values = [cell_value(cell.value) for cell in row]
            if any(values):
                non_empty.append(
                    {
                        "row": row[0].row,
                        "values": values[:20],
                    }
                )
            if len(non_empty) >= 12:
                break
        sheets.append(
            {
                "title": ws.title,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
                "merged_ranges": [str(rng) for rng in list(ws.merged_cells.ranges)[:12]],
                "sample_rows": non_empty,
            }
        )
    return {"file": str(path), "sheets": sheets}


def main() -> None:
    reports = [inspect(Path(arg)) for arg in sys.argv[1:]]
    print(json.dumps(reports, ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
