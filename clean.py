"""Clean a UTF-8 CSV or the first sheet of an Excel workbook."""
import csv
import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

def clean(source, target):
    if Path(target).exists():
        raise FileExistsError(target)
    if source.lower().endswith(".xlsx"):
        rows = list(load_workbook(source, read_only=True).active.values)
    else:
        with open(source, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
    headers = [str(x or "").strip() for x in rows[0]]
    if not all(headers) or len(set(headers)) != len(headers):
        raise ValueError("Use unique, nonempty column names")
    book = Workbook()
    good = book.active
    good.title = "Clean"
    review = book.create_sheet("Review")
    good.append(headers)
    review.append(["Source row", "Reason", *headers])
    seen = set()
    for i, row in enumerate(rows[1:], 2):
        values = tuple(x.strip() if isinstance(x, str) else x for x in row)
        reason = ("Width mismatch" if len(row) != len(headers) else
                  "Missing value" if any(x in ("", None) for x in values) else
                  "Duplicate" if values in seen else "")
        if reason:
            review.append([i, reason, *values])
        else:
            seen.add(values)
            good.append(values)
    for sheet in book:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for row in sheet:
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
                if cell.row == 1:
                    cell.fill = PatternFill("solid", fgColor="12465B")
                    cell.font = Font(color="FFFFFF", bold=True)
                    sheet.column_dimensions[cell.column_letter].width = 24
    book.save(target)
    print("Accepted", good.max_row-1, "Review", review.max_row-1)

if __name__ == "__main__":
    clean(*sys.argv[1:])
