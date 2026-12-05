"""Build the two sample workbooks shipped with the add-in.

The before/after pair is a small but realistic FY2026 plan: a revenue change,
a new cost line, a blank input that a total now reads, a renamed sheet, a new
scenario sheet, and a changed tax rate. The files are recalculated by
LibreOffice so Excel's saved values are present when the engine reads them.

Run:  python scripts/make_samples.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
SOFFICE = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"

NAVY = "10243E"
LIGHT = "D9E2F3"
INPUT_BLUE = "1F4E79"
THIN = Side(style="thin", color="C9D6E8")
BOTTOM = Border(bottom=THIN)
MONEY = '#,##0;(#,##0);"-"'
PERCENT = "0.0%"


def _title(ws, title: str, subtitle: str, last_col: int = 3) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    cell = ws.cell(row=2, column=1, value=subtitle)
    cell.font = Font(name="Calibri", size=10, color="33475F")
    cell.fill = PatternFill("solid", fgColor=LIGHT)
    ws.row_dimensions[2].height = 18


def _header(ws, row: int, values: list[str], widths: list[int] | None = None) -> None:
    for col, value in enumerate(values, start=1):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = Font(name="Calibri", size=10, bold=True, color="10243E")
        cell.fill = PatternFill("solid", fgColor=LIGHT)
        cell.border = Border(bottom=Side(style="medium", color="8FA9C9"))
        cell.alignment = Alignment(horizontal="left" if col == 1 else "right")
    if widths:
        for col, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = f"A{row + 1}"


def _money(ws, row: int, col: int, value, *, formula: bool = False, bold: bool = False) -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.number_format = MONEY
    cell.font = Font(name="Calibri", size=10, bold=bold, color="000000" if formula else INPUT_BLUE)
    cell.alignment = Alignment(horizontal="right")


def _percent(ws, row: int, col: int, value, *, formula: bool = False) -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.number_format = PERCENT
    cell.font = Font(name="Calibri", size=10, color="000000" if formula else INPUT_BLUE)
    cell.alignment = Alignment(horizontal="right")


def build(path: Path, after: bool) -> None:
    wb = Workbook()
    pl = wb.active
    pl.title = "P&L"

    _title(pl, "Northwind Analytics", f"FY2026 Plan — {'v4 (review draft)' if after else 'v3 (approved plan)'}")
    pl["A4"] = "USD '000"
    pl["A4"].font = Font(name="Calibri", size=9, italic=True, color="5D6F84")
    _header(pl, 6, ["Line item", "FY2025 Actual", "FY2026 Plan"], [34, 15, 15])

    keys = ["revenue", "cogs", "gross", "sm"]
    if after:
        keys += ["cs", "partner"]
    keys += ["rd", "ga", "opex", "opinc", "interest", "pretax", "tax", "net"]
    row = {key: 7 + index for index, key in enumerate(keys)}

    revenue_c = 46500 if after else 42000
    cogs_c = -18400 if after else -16800
    sm_c = 9100 if after else 8400

    lines = {
        "revenue": ("Revenue", 38000, revenue_c, False),
        "cogs": ("Cost of revenue", -15200, cogs_c, False),
        "gross": ("Gross profit", f"=B{row['revenue']}-B{row['cogs']}", f"=C{row['revenue']}-C{row['cogs']}", True),
        "sm": ("Sales & marketing", 7200, sm_c, False),
        "cs": ("Customer success", 450, 600, False),
        "partner": ("Partner commissions", 0, None, False),
        "rd": ("Research & development", 4100, 4500, False),
        "ga": ("General & administrative", 3300, 3500, False),
        "opex": (
            "Total operating expenses",
            f"=SUM(B{row['sm']}:B{row['ga']})",
            f"=SUM(C{row['sm']}:C{row['ga']})",
            True,
        ),
        "opinc": ("Operating income", f"=B{row['gross']}-B{row['opex']}", f"=C{row['gross']}-C{row['opex']}", True),
        "interest": ("Interest income", 120, 150, False),
        "pretax": ("Pre-tax income", f"=B{row['opinc']}+B{row['interest']}", f"=C{row['opinc']}+C{row['interest']}", True),
        "tax": (
            "Taxes",
            f"=-B{row['pretax']}*0.21",
            f"=-C{row['pretax']}*{'0.23' if after else '0.21'}",
            True,
        ),
        "net": ("Net income", f"=B{row['pretax']}+B{row['tax']}", f"=C{row['pretax']}+C{row['tax']}", True),
    }

    bold_rows = {row["gross"], row["opex"], row["opinc"], row["net"]}
    for key in keys:
        label, b_value, c_value, is_formula = lines[key]
        r = row[key]
        label_cell = pl.cell(row=r, column=1, value=label)
        label_cell.font = Font(name="Calibri", size=10, bold=r in bold_rows, color="10243E")
        if r in bold_rows:
            label_cell.border = BOTTOM
        _money(pl, r, 2, b_value, formula=is_formula, bold=r in bold_rows)
        if c_value is None:
            # A blank input on a newly inserted row: the total reads it, and the
            # engine's ref_to_blank check should surface it.
            cell = pl.cell(row=r, column=3, value=None)
            cell.number_format = MONEY
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
        else:
            _money(pl, r, 3, c_value, formula=is_formula, bold=r in bold_rows)
        if r in bold_rows:
            for col in (2, 3):
                pl.cell(row=r, column=col).border = BOTTOM

    note_row = row["net"] + 2
    pl.cell(row=note_row, column=1, value="Blue = input. Black = formula. Prepared by FP&A; approved plan is v3.").font = Font(
        name="Calibri", size=9, italic=True, color="5D6F84"
    )

    # Assumptions in v3, renamed to Drivers in v4.
    assumptions = wb.create_sheet("Assumptions" if not after else "Drivers")
    _title(assumptions, "Drivers", "The few inputs the plan depends on", last_col=2)
    _header(assumptions, 4, ["Driver", "Value"], [30, 14])
    assumptions["A5"] = "Revenue growth vs FY2025"
    _percent(assumptions, 5, 2, 0.12 if after else 0.105)
    assumptions["A6"] = "Gross margin"
    _percent(assumptions, 6, 2, f"='P&L'!C{row['gross']}/'P&L'!C{row['revenue']}", formula=True)
    assumptions["A7"] = "Tax rate"
    _percent(assumptions, 7, 2, 0.23 if after else 0.21)
    for r in range(5, 8):
        assumptions.cell(row=r, column=1).font = Font(name="Calibri", size=10, color="10243E")

    # Checks: the reviewer's dashboard.
    checks = wb.create_sheet("Checks")
    _title(checks, "Plan checks", "A green row is not a review. Investigate the amber ones.", last_col=3)
    _header(checks, 4, ["Check", "Result", "What it proves"], [30, 12, 44])
    check_rows = [
        ("Gross margin", f"='P&L'!C{row['gross']}/'P&L'!C{row['revenue']}", "Plan gross margin"),
        ("Operating margin", f"='P&L'!C{row['opinc']}/'P&L'!C{row['revenue']}", "Plan operating margin"),
        ("Revenue growth", f"='P&L'!C{row['revenue']}/'P&L'!B{row['revenue']}-1", "Plan vs FY2025 actual"),
        ("Operating expenses", f"='P&L'!C{row['opex']}", "Total opex in the plan"),
        (
            "Opex components tie",
            f"=IF(ABS('P&L'!C{row['opex']}-SUM('P&L'!C{row['sm']}:C{row['ga']}))<0.01,\"OK\",\"FAIL\")",
            "Every opex line is included in the total",
        ),
        ("Tax rate", 0.23 if after else 0.21, "Statutory rate used in the plan"),
        (
            "Tax expense ties",
            f"=IF(ABS('P&L'!C{row['tax']}+'P&L'!C{row['pretax']}*B10)<0.01,\"OK\",\"FAIL\")",
            "Tax expense equals pre-tax income times the rate",
        ),
    ]
    for offset, (label, value, note) in enumerate(check_rows):
        r = 5 + offset
        checks.cell(row=r, column=1, value=label).font = Font(name="Calibri", size=10, color="10243E")
        cell = checks.cell(row=r, column=2, value=value)
        cell.font = Font(name="Calibri", size=10, bold=True, color="10243E")
        cell.alignment = Alignment(horizontal="right")
        if isinstance(value, float):
            cell.number_format = PERCENT
        checks.cell(row=r, column=3, value=note).font = Font(name="Calibri", size=10, color="5D6F84")

    if after:
        scenarios = wb.create_sheet("Scenarios")
        _title(scenarios, "FY2026 scenarios", "A new sheet in v4: the plan now carries a range", last_col=3)
        _header(scenarios, 4, ["Scenario", "FY2026 Revenue", "vs Base"], [24, 18, 12])
        scenario_rows = [("Base", 46500), ("Upside", 52000), ("Downside", 41000)]
        for offset, (name, value) in enumerate(scenario_rows):
            r = 5 + offset
            scenarios.cell(row=r, column=1, value=name).font = Font(name="Calibri", size=10, color="10243E")
            _money(scenarios, r, 2, value)
            _percent(scenarios, r, 3, f"=B{r}/$B$5-1", formula=True)
        scenarios.cell(row=9, column=1, value="Scenarios are illustrative; the base case is the approved plan.").font = Font(
            name="Calibri", size=9, italic=True, color="5D6F84"
        )

    wb.save(path)


def recalc(source_dir: Path, out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    for name in ("before.xlsx", "after.xlsx"):
        result = subprocess.run(
            [SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(source_dir / name)],
            capture_output=True,
            text=True,
            check=False,
        )
        if result.returncode != 0:
            raise SystemExit(f"LibreOffice failed for {name}: {result.stderr or result.stdout}")


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="yoraito-samples-") as temp:
        build_dir = Path(temp)
        build(build_dir / "before.xlsx", after=False)
        build(build_dir / "after.xlsx", after=True)
        recalc(build_dir, SAMPLES)
    for name in ("before.xlsx", "after.xlsx"):
        print(f"{name}: {(SAMPLES / name).stat().st_size:,} bytes")


if __name__ == "__main__":
    main()
