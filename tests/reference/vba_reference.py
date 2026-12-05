"""VBA-faithful reference implementation of the three modules (InitializeEnvironment, MatchProductionToDemand,
QueueModule) over openpyxl workbooks. Written line-by-line from src/modules/*.bas (see git history for the .bas
originals) so it can act as an oracle for the Rust port; VBA itself cannot run in CI.

Semantics mirrored: End(xlUp) last row, Excel ascending sort (numbers < text < logicals < blanks, stable, rows A:D move
together), Variant->Double/Date/String assignment, `<> ""` on Variants, Worksheets(name) case-insensitive.
"""
from __future__ import annotations
import datetime as dt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.datetime import from_excel, to_excel

REPORT = "Reconciliation Report"
GREEN = PatternFill("solid", fgColor="FF90EE90")


class VbaError(Exception):
    pass


def assign(v):
    """Range.Value = <String> on a General cell: Excel turns numeric-looking text into a number / TRUE,FALSE into a bool."""
    if not isinstance(v, str):
        return v
    t = v.strip()
    if t.lower() in ("true", "false"):
        return t.lower() == "true"
    if t[:1] in "0123456789+-." and t:
        try:
            f = float(t)
            if f == f and abs(f) != float("inf"):
                return f
        except ValueError:
            pass
    return v


def find_ws(wb, name):
    for ws in wb.worksheets:
        if ws.title.lower() == name.lower():
            return ws
    return None


def last_row(ws, col):
    for r in range(ws.max_row, 0, -1):
        if ws.cell(r, col).value is not None:
            return r
    return 1


def to_double(v):
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return -1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (dt.datetime, dt.date)):
        return float(to_excel(v))
    try:
        return float(str(v).strip())
    except ValueError:
        raise VbaError("Type mismatch")


def to_date(v):
    if isinstance(v, str):
        t = v.strip().replace("T", " ")
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%m/%d/%Y"):
            try:
                return float(to_excel(dt.datetime.strptime(t, fmt)))
            except ValueError:
                pass
        raise VbaError("Type mismatch")
    if isinstance(v, bool):
        raise VbaError("Type mismatch")
    return to_double(v)


def to_str(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "True" if v else "False"
    if isinstance(v, (int, float)):
        f = float(v)
        return str(int(f)) if f == int(f) and abs(f) < 1e15 else repr(f)
    if isinstance(v, (dt.datetime, dt.date)):
        f = float(to_excel(v))
        return str(int(f)) if f == int(f) else repr(f)
    return str(v)


def get_or_create(wb, name):
    ws = find_ws(wb, name)
    if ws is None:
        ws = wb.create_sheet(name)
        titles = {"Demand": ["Demand ID", "Quantity", "Due Date"],
                  "Production": ["Production ID", "Quantity", "Completion Date"]}.get(name)
        if titles:
            for i, t in enumerate(titles, 1):
                ws.cell(1, i).value = t
                ws.cell(1, i).font = Font(bold=True)
    return ws


def prepare_report(wb):
    ws = find_ws(wb, REPORT)
    if ws is None:
        ws = wb.create_sheet(REPORT)
    else:
        idx = wb.worksheets.index(ws)
        wb.remove(ws)
        ws = wb.create_sheet(REPORT, idx)
    for i, t in enumerate(["Demand ID", "Demand Quantity", "Fulfillment Quantity", "Production ID", "Production Quantity"], 1):
        ws.cell(1, i).value = t
        ws.cell(1, i).font = Font(bold=True)
    return ws


def initialize_environment(wb):
    get_or_create(wb, "Demand")
    get_or_create(wb, "Production")
    prepare_report(wb)


def _sort_key(v):
    if isinstance(v, bool):
        return (2, float(v), "")
    if isinstance(v, (int, float)):
        return (0, float(v), "")
    if isinstance(v, (dt.datetime, dt.date)):
        return (0, float(to_excel(v)), "")
    if v is None or v == "":
        return (3, 0.0, "")
    return (1, 0.0, str(v).lower())


def _sort_rows(ws, last):
    block = [[ws.cell(r, c).value for c in range(1, 5)] for r in range(2, last + 1)]
    block.sort(key=lambda row: _sort_key(row[2]))  # Python sort is stable
    for i, row in enumerate(block):
        for c, v in enumerate(row, 1):
            ws.cell(i + 2, c).value = v


def match_production_to_demand(wb):
    wd, wp = find_ws(wb, "Demand"), find_ws(wb, "Production")
    if wd is None or wp is None:
        raise VbaError("The Demand and Production sheets are required.")
    ld, lp = last_row(wd, 1), last_row(wp, 1)
    if ld < 2 or lp < 2:
        raise VbaError("No demand or production rows to match.")
    wr = prepare_report(wb)
    nxt = 2
    _sort_rows(wd, ld)
    _sort_rows(wp, lp)
    rem, lots = {}, {}
    for d in range(2, ld + 1):
        cell = wd.cell(d, 4).value
        rem[d] = 0.0 if (cell is not None and cell != "") else to_double(wd.cell(d, 2).value)
        lots[d] = ""
    for p in range(2, lp + 1):
        pid = to_str(wp.cell(p, 1).value)
        pq = to_double(wp.cell(p, 2).value)
        pdate = to_date(wp.cell(p, 3).value)
        prem = pq
        for d in range(2, ld + 1):
            if prem <= 0:
                break
            ddate = to_date(wd.cell(d, 3).value)
            if rem[d] > 0 and pdate <= ddate:
                f = min(prem, rem[d])
                rem[d] -= f
                prem -= f
                lots[d] = pid if lots[d] == "" else lots[d] + ", " + pid
                wr.cell(nxt, 1).value = assign(wd.cell(d, 1).value)
                wr.cell(nxt, 2).value = assign(wd.cell(d, 2).value)
                wr.cell(nxt, 3).value = f
                wr.cell(nxt, 4).value = assign(pid)
                wr.cell(nxt, 5).value = pq
                nxt += 1
                if rem[d] <= 0:
                    wd.cell(d, 4).value = assign(lots[d])
                    for c in range(1, 5):
                        wd.cell(d, c).fill = GREEN
        wp.cell(p, 4).value = prem


def enqueue(wb, payload, now):
    ws = find_ws(wb, "Queue")
    if ws is None:
        raise VbaError("Subscript out of range")
    nr = last_row(ws, 1) + 1
    ws.cell(nr, 1).value = nr - 1
    ws.cell(nr, 2).value = assign(payload)
    ws.cell(nr, 3).value = "pending"
    ws.cell(nr, 4).value = now


def process_next(wb):
    ws = find_ws(wb, "Queue")
    if ws is None:
        raise VbaError("Subscript out of range")
    for r in range(2, last_row(ws, 1) + 1):
        if ws.cell(r, 3).value == "pending":
            ws.cell(r, 3).value = "done"
            return
