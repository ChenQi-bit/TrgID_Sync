"""Create the synthetic workbooks used by the smoke test and README.

The identifiers are deliberately artificial 17-digit text values.  They are
not observations or identifiers from a real project.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parent
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")


def _save(path: Path, sheet_name: str, rows: list[list[object]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    for row in rows:
        sheet.append(row)
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for cell in sheet["C"] if sheet_name == "SheetB" else sheet["A"]:
        if cell.row > 1:
            cell.number_format = "@"
    sheet.freeze_panes = "A2"
    for column in sheet.columns:
        width = max(len(str(cell.value or "")) for cell in column) + 2
        sheet.column_dimensions[column[0].column_letter].width = min(width, 24)
    workbook.save(path)


def main() -> None:
    _save(
        ROOT / "demo_a.xlsx",
        "SheetA",
        [
            ["TrgID", "Description", "Amplitude", "Duration_s", "Quality"],
            ["90000000000000003", "shared-three", 1.25, 0.5, "A"],
            ["90000000000000001", "shared-one", 2.10, 0.7, "A"],
            ["90000000000000005", "shared-five", 3.30, 1.1, "B"],
            ["90000000000000002", "shared-two", 1.80, 0.9, "A"],
            ["90000000000000006", "A-only", 4.40, 1.5, "C"],
            ["90000000000000007", "A-only-two", 0.95, 0.3, "B"],
        ],
    )
    _save(
        ROOT / "demo_b.xlsx",
        "SheetB",
        [
            ["Description", "Quality", "TrgID", "Duration_s", "Amplitude"],
            ["shared-five", "B", "90000000000000005", 1.1, 3.3],
            ["B-only-one", "A", "90000000000000004", 0.6, 2.75],
            ["shared-two", "A", "90000000000000002", 0.9, 1.8],
            ["shared-one", "A", "90000000000000001", 0.7, 2.1],
            ["B-only-two", "C", "90000000000000008", 1.8, 5.1],
            ["shared-three", "A", "90000000000000003", 0.5, 1.25],
        ],
    )


if __name__ == "__main__":
    main()
