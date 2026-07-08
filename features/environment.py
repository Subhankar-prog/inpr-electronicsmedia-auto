"""
Behave environment hooks — Electronics Media automation suite.

Test_Run_Log layout (rows 1-3 never touched):
  Row 1 : Title bar  "Date / Time"         (merged A1:G1)
  Row 2 : Sub-title  "📋 TEST RUN LOG …"
  Row 3 : Headers    Run_Date | Run_By | Role_Tested | Dept_Tested | Result | Errors_Seen | Notes
  Row 4+: Data

Data rows written per run:
  ┌─ DATE GROUP ROW (level 0 — always visible, click [+] to expand)
  │   Col A : "📅  Test Logs for 2026-06-29   |   3 Executed   ✔ 2 Pass   ✗ 1 Fail"
  │   Cols B-G: blank
  │   Style : navy background (#1E3A5F), white bold text, full border
  │
  └─ DETAIL ROWS (level 1 — collapsed by default, expand with [+])
      Col A : "2026-06-29 14:35"
      Col B : "Automation"
      Col C : Role (from popup)
      Col D : Dept (from popup)
      Col E : PASS (green) / FAIL (red)
      Col F : Errors
      Col G : Notes / screenshot path
      Style : white bg, thin borders, alternating very-light-grey stripe
"""

import os
import threading
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

_EXCEL_PATH = os.path.join("test_data", "inpr_electronics_test_data.xlsx")
_SHEET_NAME = "Test_Run_Log"

# ── Column positions (1-based) ────────────────────────────────────────────────
_COL_RUN_DATE = 1   # A
_COL_RUN_BY   = 2   # B
_COL_ROLE     = 3   # C
_COL_DEPT     = 4   # D
_COL_RESULT   = 5   # E
_COL_ERRORS   = 6   # F
_COL_NOTES    = 7   # G
_NUM_COLS     = 7

_DATA_START   = 4   # row 3 = headers; first data row = 4

# ── Colours ───────────────────────────────────────────────────────────────────
_C_NAVY       = "FF1E3A5F"   # group row bg  (matches existing row-2 sub-title)
_C_WHITE      = "FFFFFFFF"
_C_STRIPE     = "FFF5F7FA"   # very-light grey alternating stripe for detail rows
_C_PASS_BG    = "FFE8F5E9"   # light green bg for PASS rows
_C_FAIL_BG    = "FFFDECEA"   # light red   bg for FAIL rows
_C_PASS_FG    = "FF1B5E20"   # dark green text
_C_FAIL_FG    = "FFB71C1C"   # dark red   text
_C_DARK_TEXT  = "FF1E1E1E"
_C_WHITE_TEXT = "FFFFFFFF"
_C_BORDER     = "FFBDC3CB"   # soft grey border colour

_write_lock = threading.Lock()


# ─────────────────────────────────────────────────────────────────────────────
# Style helpers
# ─────────────────────────────────────────────────────────────────────────────

def _side(style="thin"):
    return Side(border_style=style, color=_C_BORDER)

def _thin_border():
    s = _side("thin")
    return Border(left=s, right=s, top=s, bottom=s)

def _group_border():
    """Slightly heavier bottom on the group header row."""
    s   = _side("thin")
    bot = _side("medium")
    return Border(left=s, right=s, top=s, bottom=bot)


def _style_group_row(ws, row, text):
    """Navy group header — matches the existing sub-title row colour."""
    ws.cell(row, _COL_RUN_DATE).value = text
    for col in range(2, _NUM_COLS + 1):
        ws.cell(row, col).value = None

    for col in range(1, _NUM_COLS + 1):
        cell           = ws.cell(row, col)
        cell.font      = Font(name="Arial", size=10, bold=True,  color=_C_WHITE_TEXT)
        cell.fill      = PatternFill("solid", fgColor=_C_NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center",
                                   indent=(1 if col == 1 else 0))
        cell.border    = _group_border()

    ws.row_dimensions[row].height = 20


_SUBHEADER_LABELS = [
    "Run_Date", "Run_By", "Role_Tested", "Dept_Tested",
    "Result", "Errors_Seen", "Notes",
]

_C_SUBHEADER_BG   = "FF2E5F8A"   # mid-blue — sits between navy group and white detail
_C_SUBHEADER_TEXT = "FFFFFFFF"   # white text


def _style_subheader_row(ws, row):
    """Light-blue sub-header row (level 1) shown when the group is expanded."""
    for col, label in enumerate(_SUBHEADER_LABELS, start=1):
        cell = ws.cell(row, col)
        cell.value     = label
        cell.font      = Font(name="Arial", size=9, bold=True, color=_C_SUBHEADER_TEXT)
        cell.fill      = PatternFill("solid", fgColor=_C_SUBHEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = _thin_border()
    ws.row_dimensions[row].height = 16


def _style_detail_row(ws, row, result, stripe=False):
    """Clean white (or very-light-grey) row with thin borders."""
    bg = _C_PASS_BG if result == "PASS" else (_C_FAIL_BG if result == "FAIL" else
         (_C_STRIPE if stripe else _C_WHITE))

    for col in range(1, _NUM_COLS + 1):
        cell           = ws.cell(row, col)
        cell.fill      = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(horizontal="left", vertical="center",
                                   indent=(1 if col == 1 else 0))
        cell.border    = _thin_border()

        if col == _COL_RESULT:
            fg    = _C_PASS_FG if result == "PASS" else _C_FAIL_FG
            cell.font = Font(name="Arial", size=10, bold=True, color=fg)
        else:
            cell.font = Font(name="Arial", size=10, bold=False, color=_C_DARK_TEXT)

    ws.row_dimensions[row].height = 17


def _set_column_widths(ws):
    """Ensure columns are wide enough to read without wrapping."""
    widths = {
        _COL_RUN_DATE: 22,
        _COL_RUN_BY:   14,
        _COL_ROLE:     22,
        _COL_DEPT:     28,
        _COL_RESULT:    9,
        _COL_ERRORS:   38,
        _COL_NOTES:    38,
    }
    for col, w in widths.items():
        letter = get_column_letter(col)
        if ws.column_dimensions[letter].width < w:
            ws.column_dimensions[letter].width = w


# ─────────────────────────────────────────────────────────────────────────────
# Row classification
# ─────────────────────────────────────────────────────────────────────────────

def _row_kind(ws, r):
    """
    'date_group' — col A starts with "📅" (our marker) and Result is blank
    'detail'     — Result col is PASS or FAIL
    'empty'      — all seven cells blank
    'other'      — header / title / legacy rows
    """
    run_date = str(ws.cell(r, _COL_RUN_DATE).value or "").strip()
    result   = str(ws.cell(r, _COL_RESULT  ).value or "").strip()

    if result in ("PASS", "FAIL"):
        return "detail"
    if run_date.startswith("📅") and not result:
        return "date_group"
    if run_date == "Run_Date":          # our injected sub-header
        return "subheader"
    if not any(ws.cell(r, c).value for c in range(1, _NUM_COLS + 1)):
        return "empty"
    return "other"


def _unmerge_data_rows(ws):
    """Remove merged ranges that overlap data rows (leftover from old code)."""
    to_unmerge = [
        str(mr)
        for mr in list(ws.merged_cells.ranges)
        if mr.max_row >= _DATA_START
    ]
    for rng in to_unmerge:
        ws.unmerge_cells(rng)


def _group_label(today, pass_c, fail_c):
    total     = pass_c + fail_c
    pass_part = f" ✔ Pass : {pass_c}" if pass_c else "✔ Pass : 0"
    fail_part = f" ✗ Fail : {fail_c}" if fail_c else ""
    return (
        f"📅  Test Logs for {today}"
        f"   |   Executions : {total}   {pass_part}, {fail_part}"
    )


# ─────────────────────────────────────────────────────────────────────────────
# Main log writer
# ─────────────────────────────────────────────────────────────────────────────

def write_run_log(context, scenario, screenshot_path=""):
    today    = datetime.now().strftime("%Y-%m-%d")
    run_time = datetime.now().strftime("%H:%M")

    role   = getattr(context, "login_popup_result",      "Login popup result not set")
    dept   = getattr(context, "department_popup_result", "Unknown")
    result = "PASS" if scenario.status == "passed" else "FAIL"
    errors = "; ".join(getattr(context, "last_error_messages", []) or [])
    notes  = screenshot_path or ""

    with _write_lock:
        try:
            wb = openpyxl.load_workbook(_EXCEL_PATH)
        except Exception as ex:
            print(f"   ⚠️ Could not open Excel for logging: {ex}")
            return

        ws = (
            wb[_SHEET_NAME]
            if _SHEET_NAME in wb.sheetnames
            else wb.create_sheet(_SHEET_NAME)
        )

        _unmerge_data_rows(ws)
        _set_column_widths(ws)

        # ── Scan: find today's group row and its last detail row ──────────
        today_group_row  = None
        today_last_row   = None
        in_today_section = False

        r = _DATA_START
        while r <= ws.max_row:
            kind     = _row_kind(ws, r)
            run_date = str(ws.cell(r, _COL_RUN_DATE).value or "").strip()

            if kind == "date_group":
                if today in run_date:
                    today_group_row  = r
                    today_last_row   = r
                    in_today_section = True
                else:
                    if in_today_section:
                        break
                    in_today_section = False

            elif kind in ("detail", "subheader"):
                if in_today_section:
                    today_last_row = r

            elif kind == "empty":
                pass

            else:
                if in_today_section:
                    break

            r += 1

        # ── Insert rows ───────────────────────────────────────────────────
        if today_group_row is None:
            # Find last non-empty row
            last_nonempty = _DATA_START - 1
            for rr in range(_DATA_START, ws.max_row + 1):
                if any(ws.cell(rr, c).value for c in range(1, _NUM_COLS + 1)):
                    last_nonempty = rr

            insert_at        = last_nonempty + 1
            ws.insert_rows(insert_at)
            today_group_row  = insert_at
            # sub-header row immediately after group row
            ws.insert_rows(insert_at + 1)
            subheader_row    = insert_at + 1
            _style_subheader_row(ws, subheader_row)
            # first detail row
            ws.insert_rows(insert_at + 2)
            detail_row       = insert_at + 2
        else:
            insert_at  = today_last_row + 1
            ws.insert_rows(insert_at)
            detail_row = insert_at

        # ── Write detail row ──────────────────────────────────────────────
        ws.cell(detail_row, _COL_RUN_DATE).value = f"{today} {run_time}"
        ws.cell(detail_row, _COL_RUN_BY  ).value = "Automation"
        ws.cell(detail_row, _COL_ROLE    ).value = role
        ws.cell(detail_row, _COL_DEPT    ).value = dept
        ws.cell(detail_row, _COL_RESULT  ).value = result
        ws.cell(detail_row, _COL_ERRORS  ).value = errors
        ws.cell(detail_row, _COL_NOTES   ).value = notes

        # Alternating stripe: count how many detail rows exist under today
        detail_idx = sum(
            1 for rr in range(today_group_row + 1, detail_row + 1)
            if _row_kind(ws, rr) == "detail"
        )
        _style_detail_row(ws, detail_row, result, stripe=(detail_idx % 2 == 0))

        # ── Recount pass/fail and rewrite group row label ─────────────────
        pass_c = fail_c = 0
        scan = today_group_row + 1
        while scan <= ws.max_row:
            k = _row_kind(ws, scan)
            if k == "detail":
                res_v = str(ws.cell(scan, _COL_RESULT).value or "").strip()
                if   res_v == "PASS": pass_c += 1
                elif res_v == "FAIL": fail_c += 1
                scan += 1
            elif k in ("empty", "subheader"):
                scan += 1
            else:
                break

        _style_group_row(ws, today_group_row, _group_label(today, pass_c, fail_c))

        # ── Outline grouping ──────────────────────────────────────────────
        for rr in range(_DATA_START, ws.max_row + 1):
            k = _row_kind(ws, rr)
            if k in ("detail", "subheader"):
                ws.row_dimensions[rr].outlineLevel = 1
                ws.row_dimensions[rr].hidden       = True
            else:
                ws.row_dimensions[rr].outlineLevel = 0
                ws.row_dimensions[rr].hidden       = False

        ws.sheet_properties.outlinePr.summaryBelow = False

        # ── Save ──────────────────────────────────────────────────────────
        try:
            wb.save(_EXCEL_PATH)
            icon = "✅" if result == "PASS" else "❌"
            print(
                f"\n   📋 Run logged → {icon} {result} | "
                f"{today} {run_time} | {role} | {dept}"
            )
        except PermissionError:
            print(
                "\n   ⚠️ Could not save — Excel file is open in another program.\n"
                "   Close it before running tests."
            )
        except Exception as ex:
            print(f"\n   ⚠️ Could not save run log: {ex}")


# ─────────────────────────────────────────────────────────────────────────────
# BEHAVE HOOKS
# ─────────────────────────────────────────────────────────────────────────────

def before_scenario(context, scenario):
    context.request_saved_successfully = False
    context.last_success_messages      = []
    context.last_error_messages        = []
    context.login_popup_result         = "Login popup result not set"
    context.department_popup_result    = "Unknown"
    context.payment_popup_result       = ""
    context.channel_popup_result       = ""
    context.adv_subject                = ""

    try:
        from steps.electronics_steps import clear_excel_cache
        clear_excel_cache()
    except Exception:
        pass


def _capture_real_failure_reason(context, scenario):
    """
    Most step failures only print to console (try/except blocks inside
    electronics_steps.py) without ever appending to
    context.last_error_messages — so the Excel log's Errors_Seen column
    stayed blank on FAIL rows even though the run clearly failed.

    Behave attaches the real exception/assertion text to whichever step
    actually failed (step.exception / step.error_message). If nothing
    was already captured (e.g. no toast-error was seen), pull the real
    reason from there so the Excel log always shows *something* useful.
    """
    if getattr(context, "last_error_messages", None):
        return  # already have something more specific (e.g. toast error)

    for step in scenario.steps:
        if step.status == "failed":
            reason = None
            if getattr(step, "error_message", None):
                # error_message can be a multi-line traceback — keep last line
                reason = str(step.error_message).strip().splitlines()[-1]
            elif getattr(step, "exception", None):
                reason = f"{type(step.exception).__name__}: {step.exception}"
            if reason:
                context.last_error_messages = [f"[{step.name}] {reason}"]
            return


def after_scenario(context, scenario):
    driver = getattr(context, "driver", None)

    if scenario.status == "failed":
        _capture_real_failure_reason(context, scenario)

    screenshot_path = ""
    if driver and scenario.status == "failed":
        try:
            screenshots_dir = os.path.join("test_data", "screenshots")
            os.makedirs(screenshots_dir, exist_ok=True)
            safe_name = "".join(
                c if c.isalnum() or c in ("-", "_") else "_"
                for c in scenario.name
            )[:80]
            timestamp       = datetime.now().strftime("%Y%m%d_%H%M%S")
            screenshot_path = os.path.join(
                screenshots_dir, f"{safe_name}_{timestamp}.png"
            )
            driver.save_screenshot(screenshot_path)
            print(f"\n   📸 Failure screenshot: {screenshot_path}")
        except Exception as e:
            print(f"\n   ⚠️ Screenshot failed: {e}")

    write_run_log(context, scenario, screenshot_path)

    if driver:
        try:
            driver.quit()
        except Exception as e:
            print(f"\n   ⚠️ Error closing browser: {e}")