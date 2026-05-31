from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def value(cell):
    if cell.value is None:
        return ""
    return str(cell.value).strip()


def numeric(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def summarize(path: Path) -> dict:
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    headers = [value(c) for c in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2):
        vals = [value(c) for c in row]
        if not any(vals):
            continue
        qty_values = [numeric(c.value) for c in row[4:]]
        rows.append(
            {
                "row": row[0].row,
                "c1": vals[0] if len(vals) > 0 else "",
                "c2": vals[1] if len(vals) > 1 else "",
                "c3": vals[2] if len(vals) > 2 else "",
                "c4": vals[3] if len(vals) > 3 else "",
                "c5": vals[4] if len(vals) > 4 else "",
                "c6": vals[5] if len(vals) > 5 else "",
                "c10": vals[9] if len(vals) > 9 else "",
                "qty_sum_after_col4": sum(qty_values),
                "qty_max_after_col4": max(qty_values) if qty_values else 0,
            }
        )
    return {"file": str(path), "sheet": ws.title, "headers": headers[:20], "rows": rows}


def main() -> None:
    print(json.dumps([summarize(Path(arg)) for arg in sys.argv[1:]], ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
