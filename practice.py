"""Generate fictional workbooks for the two-day practice run and tests."""
from __future__ import annotations

from datetime import date

import openpyxl as excel
from openpyxl.styles import Font, PatternFill


def practice_source(folder, second_day):
    """A small fictional cumulative workbook. This never reads from the real source."""
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / ("Practice - Day 2.xlsx" if second_day else "Practice - Day 1.xlsx")
    book = excel.Workbook()
    headers = ("Order Type", "Location", "Address", "Arrival Time", "# Meals", "Date", "Status", "Actual Start", "Driver")
    a, b, c = "Sample, Avery", "Sample, Morgan", "Example, Riley"
    for tab, deliveries in [
        ("October", [(a, 5, date(2026, 10, 19), "Completed"), (b, 4, date(2026, 10, 19), "Completed")]),
        ("November", [(a, 3, date(2026, 11, 1), "Completed" if second_day else "On Route"),
                      (b, 2, date(2026, 11, 1), "Rejected")] +
                     ([(a, 4, date(2026, 11, 2), "Completed"), (c, 2, date(2026, 11, 2), "Completed")] if second_day else []))
    ]:
        ws = book.active if tab == "October" else book.create_sheet()
        ws.title = tab
        ws.append(headers)
        for name, meals, day, status in deliveries:
            ws.append(["Delivery", name, "101 Sample Road" if name != c else "12 Example Way",
                       "12:15 PM", meals, day, status, day, "Demo driver"])
        for cell in ws[1]:
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="155D61")
        for letter, width in zip("ABCDEFGHI", [17, 26, 26, 18, 15, 18, 19, 20, 21]):
            ws.column_dimensions[letter].width = width
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
    book.save(path)
    book.close()
    return path
