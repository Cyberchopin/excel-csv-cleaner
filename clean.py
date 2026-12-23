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
        workbook = load_workbook(source, read_only=True)
        try:
            rows = list(workbook.active.values)
        finally:
            workbook.close()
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
    from collections import Counter
    issues = Counter(row[1] for row in review.iter_rows(min_row=2, values_only=True))
    summary = book.create_sheet("Audit")
    summary.append(["Outcome", "Rows"])
    summary.append(["Accepted", good.max_row - 1])
    for reason, count in issues.items():
        summary.append([reason, count])
    summary.append(["Total", len(rows)-1])
    summary.column_dimensions["A"].width = 26
    from openpyxl.chart import BarChart, Reference
    chart = BarChart()
    chart.title = "Row outcomes"
    chart.add_data(Reference(summary, min_col=2, min_row=1, max_row=summary.max_row-1), titles_from_data=True)
    chart.set_categories(Reference(summary, min_col=1, min_row=2, max_row=summary.max_row-1))
    chart.legend = None
    summary.add_chart(chart, "D2")
    book.save(target)
    print("Accepted", good.max_row-1, "Review", review.max_row-1)

if __name__ == "__main__":
    clean(*sys.argv[1:])
