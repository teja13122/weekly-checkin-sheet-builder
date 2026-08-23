"""Build a weekly check-in / check-out Excel workbook.

Columns per day: NAMES | IN | OUT | TOTAL HOURS

TOTAL HOURS is a live Excel formula over IN/OUT, so it recalculates as soon as
someone types the times in.

Usable two ways:
    * imported by app.py (the web UI)
    * from the command line, e.g.
        python excel_generator.py --week 2026-08-24 --names "Alice,Bob" --out week.xlsx
"""

from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

DAY_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
COLUMNS = ["NAMES", "IN", "OUT", "TOTAL HOURS"]
N_COLS = len(COLUMNS)

# --- palette -----------------------------------------------------------------
INK = "1F2937"
ACCENT = "4F46E5"
ACCENT_SOFT = "EEF2FF"
BAND = "F8FAFC"
LINE = "D9DEE7"

TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=INK)
SUB_FONT = Font(name="Calibri", size=10, italic=True, color="6B7280")
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
CELL_FONT = Font(name="Calibri", size=11, color=INK)

HEAD_FILL = PatternFill("solid", fgColor=ACCENT)
BAND_FILL = PatternFill("solid", fgColor=BAND)
NAME_FILL = PatternFill("solid", fgColor=ACCENT_SOFT)

THIN = Side(style="thin", color=LINE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center", indent=1)

TIME_FMT = "h:mm AM/PM"
HOURS_FMT = "0.00"
HOURS_FILL = PatternFill("solid", fgColor="F1F5F9")
HOURS_FONT = Font(name="Calibri", size=11, bold=True, color=ACCENT)


def _hours_formula(row: int, in_col: str = "B", out_col: str = "C") -> str:
    """Worked hours from the IN/OUT cells; blank until both are filled.

    MOD(out - in, 1) keeps overnight shifts (e.g. 10:00 PM -> 6:00 AM) positive.
    """
    a, b = "{0}{1}".format(in_col, row), "{0}{1}".format(out_col, row)
    return '=IF(OR({0}="",{1}=""),"",MOD({1}-{0},1)*24)'.format(a, b)


def monday_of(day: date) -> date:
    """Snap any date back to the Monday that starts its week."""
    return day - timedelta(days=day.weekday())


def week_dates(week_start: date, weekdays: list[int] | None = None) -> list[date]:
    """Dates for the selected weekday indexes (0=Mon .. 6=Sun)."""
    picked = sorted(set(weekdays)) if weekdays else list(range(7))
    return [week_start + timedelta(days=i) for i in picked if 0 <= i <= 6]


def _style_table(ws, header_row: int, n_rows: int, first_col: int = 1) -> None:
    """Header + body styling for a NAMES/IN/OUT/TOTAL HOURS block."""
    for offset, title in enumerate(COLUMNS):
        cell = ws.cell(row=header_row, column=first_col + offset, value=title)
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.alignment = CENTER
        cell.border = BOX
    ws.row_dimensions[header_row].height = 24

    in_col = get_column_letter(first_col + 1)
    out_col = get_column_letter(first_col + 2)

    for r in range(header_row + 1, header_row + 1 + n_rows):
        banded = (r - header_row) % 2 == 0
        for offset in range(N_COLS):
            cell = ws.cell(row=r, column=first_col + offset)
            cell.font = CELL_FONT
            cell.border = BOX
            if offset == 0:                      # NAMES
                cell.alignment = LEFT
                cell.fill = NAME_FILL
            elif offset < 3:                     # IN / OUT
                cell.alignment = CENTER
                cell.number_format = TIME_FMT
                if banded:
                    cell.fill = BAND_FILL
            else:                                # TOTAL HOURS (calculated)
                cell.value = _hours_formula(r, in_col, out_col)
                cell.alignment = CENTER
                cell.number_format = HOURS_FMT
                cell.font = HOURS_FONT
                cell.fill = HOURS_FILL
        ws.row_dimensions[r].height = 20


def _size_columns(ws, first_col: int = 1) -> None:
    for offset, width in enumerate([30, 14, 14, 16]):
        ws.column_dimensions[get_column_letter(first_col + offset)].width = width


def _time_validation(ws, ranges: list[str]) -> None:
    """Nudge users toward real times instead of free text."""
    dv = DataValidation(
        type="time",
        operator="between",
        formula1="0",
        formula2="0.9999999",
        allow_blank=True,
        showErrorMessage=True,
    )
    dv.errorTitle = "Invalid time"
    dv.error = "Enter a time such as 9:00 AM or 17:30."
    ws.add_data_validation(dv)
    for rng in ranges:
        dv.add(rng)


def build_workbook(
    names: list[str],
    week_start: date,
    weekdays: list[int] | None = None,
    layout: str = "per_day",
    blank_rows: int = 3,
    org: str = "",
) -> Workbook:
    """Return an in-memory workbook for one week of check-ins."""
    week_start = monday_of(week_start)
    names = [n.strip() for n in names if n and n.strip()]
    days = week_dates(week_start, weekdays)
    if not days:
        raise ValueError("Select at least one day of the week.")

    wb = Workbook()
    wb.remove(wb.active)

    week_label = "{0:%b %d} - {1:%b %d, %Y}".format(days[0], days[-1])
    heading = "Weekly Check-In / Check-Out - " + week_label
    if org:
        heading = "{0} | {1}".format(org, heading)

    if layout == "single_sheet":
        _build_single_sheet(wb, names, days, blank_rows, heading)
    else:
        _build_per_day(wb, names, days, blank_rows, heading)

    return wb


def _build_per_day(wb, names, days, blank_rows, heading) -> None:
    """One tab per day - the everyday attendance-sheet layout."""
    for day in days:
        ws = wb.create_sheet("{0} {1:%d-%m}".format(DAY_NAMES[day.weekday()][:3], day))
        ws.sheet_view.showGridLines = False

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N_COLS)
        title = ws.cell(row=1, column=1,
                        value="{0}, {1:%B %d, %Y}".format(DAY_NAMES[day.weekday()], day))
        title.font = TITLE_FONT
        title.alignment = LEFT
        ws.row_dimensions[1].height = 28

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=N_COLS)
        sub = ws.cell(row=2, column=1, value=heading)
        sub.font = SUB_FONT
        sub.alignment = LEFT

        n_rows = len(names) + blank_rows
        _style_table(ws, header_row=4, n_rows=n_rows)
        for i, name in enumerate(names):
            ws.cell(row=5 + i, column=1, value=name)

        _size_columns(ws)
        ws.freeze_panes = "A5"
        _time_validation(ws, ["B5:C{0}".format(4 + n_rows)])
        ws.print_title_rows = "4:4"


def _build_single_sheet(wb, names, days, blank_rows, heading) -> None:
    """Every day stacked on one tab, each with its own NAMES/IN/OUT/TOTAL HOURS block."""
    ws = wb.create_sheet("Week")
    ws.sheet_view.showGridLines = False

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N_COLS)
    title = ws.cell(row=1, column=1, value=heading)
    title.font = TITLE_FONT
    title.alignment = LEFT
    ws.row_dimensions[1].height = 28

    row = 3
    n_rows = len(names) + blank_rows
    time_ranges = []
    for day in days:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=N_COLS)
        day_cell = ws.cell(row=row, column=1,
                           value="{0}, {1:%B %d, %Y}".format(DAY_NAMES[day.weekday()], day))
        day_cell.font = Font(name="Calibri", size=12, bold=True, color=ACCENT)
        day_cell.alignment = LEFT
        ws.row_dimensions[row].height = 22

        header_row = row + 1
        _style_table(ws, header_row=header_row, n_rows=n_rows)
        for i, name in enumerate(names):
            ws.cell(row=header_row + 1 + i, column=1, value=name)
        time_ranges.append("B{0}:C{1}".format(header_row + 1, header_row + n_rows))

        row = header_row + n_rows + 2

    _size_columns(ws)
    _time_validation(ws, time_ranges)


def workbook_bytes(*args, **kwargs) -> bytes:
    """build_workbook(...) serialized to bytes, ready to stream to a browser."""
    buffer = BytesIO()
    build_workbook(*args, **kwargs).save(buffer)
    return buffer.getvalue()


def suggested_filename(week_start: date) -> str:
    week_start = monday_of(week_start)
    end = week_start + timedelta(days=6)
    return "CheckIn_{0:%Y-%m-%d}_to_{1:%Y-%m-%d}.xlsx".format(week_start, end)


def _cli() -> None:
    parser = argparse.ArgumentParser(description="Generate a weekly check-in/out Excel sheet.")
    parser.add_argument("--week", default=date.today().isoformat(),
                        help="Any date inside the target week (YYYY-MM-DD). Default: today.")
    parser.add_argument("--names", default="", help="Comma-separated names.")
    parser.add_argument("--names-file", help="Text file with one name per line.")
    parser.add_argument("--weekdays", default="0,1,2,3,4",
                        help="Weekday indexes to include, 0=Mon..6=Sun. Default: Mon-Fri.")
    parser.add_argument("--layout", choices=["per_day", "single_sheet"], default="per_day")
    parser.add_argument("--blank-rows", type=int, default=3, help="Empty rows for walk-ins.")
    parser.add_argument("--org", default="", help="Optional team or company name for the header.")
    parser.add_argument("--out", help="Output .xlsx path.")
    args = parser.parse_args()

    names = [n.strip() for n in args.names.split(",") if n.strip()]
    if args.names_file:
        with open(args.names_file, encoding="utf-8") as fh:
            names += [line.strip() for line in fh if line.strip()]

    week = monday_of(datetime.strptime(args.week, "%Y-%m-%d").date())
    weekdays = [int(x) for x in args.weekdays.split(",") if x.strip() != ""]
    out = args.out or suggested_filename(week)

    wb = build_workbook(names, week, weekdays, args.layout, args.blank_rows, args.org)
    wb.save(out)
    print("Wrote {0}  ({1} names, {2} days)".format(out, len(names), len(week_dates(week, weekdays))))


if __name__ == "__main__":
    _cli()
