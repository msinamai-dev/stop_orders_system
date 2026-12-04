"""Writes updated copies of ALL THREE documents into the output folder, with the SAME file names
as in the data folder.  The files in the data folder are never touched.

STOP ORDERS DOC
  * every stop-order line that is captured is highlighted YELLOW (your own convention)
  * two columns are added at the end of each sheet:  CAPTURED (system)  and  LEFT (system)
    - when only part is captured (7 brought, 2 captured) the line is yellow and LEFT (5) is orange
FTF report / OLD COORD report
  * a stop-order day that has no sheet yet (or only an empty tab) gets a NEW daily sheet, same layout as the
    latest day, filled with that day's stop-order lines of the coordinators that belong to the channel
  * CAPTURED STOP ORDERS is completed for every line the system captured
      green = fully captured      orange = only part captured
  * a new column  LEFT TO CAPTURE  (formula: delivered - captured) is added to each daily sheet
  * every line that still has bales LEFT is highlighted
"""
import json
import re
from copy import copy
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter as L

from .loader import DATE_RE

GREEN = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
ORANGE = PatternFill("solid", start_color="FFC000", end_color="FFC000")
AMBER = PatternFill("solid", start_color="FFE699", end_color="FFE699")
YELLOW = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")


def _num(x):
    return int(x) if float(x).is_integer() else round(float(x), 2)


_EXTERNAL = re.compile(r"\[\d+\]")


def _freeze_external_links(wb, src):
    """A formula that points into ANOTHER workbook (e.g. =+'[2]RECOVERY TRACK'!$E$29) cannot keep its last
    result when saved by Python and would show an error.  Keep the last value Excel had stored instead."""
    cached = load_workbook(src, data_only=True)
    frozen = 0
    for ws in wb.worksheets:
        if ws.title not in cached.sheetnames:
            continue
        cws = cached[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("=") and _EXTERNAL.search(v):
                    try:
                        cell.value = cws[cell.coordinate].value
                        frozen += 1
                    except AttributeError:
                        pass
    cached.close()
    return frozen


def _make_daily_sheet(wb, title, lay, rows, insert_at):
    """New daily sheet for the FTF / OLD report: same layout as the latest existing day, filled with the
    day's stop-order lines (coordinator, grower, name, bales delivered).  CAPTURED is left for the system."""
    tmpl = wb[lay["template"]]
    hr = lay["header_row"]
    if title in wb.sheetnames:                          # an empty tab with this date: replace it
        del wb[title]
    new = wb.copy_worksheet(tmpl)
    new.title = title
    styles = {}
    for c in range(1, tmpl.max_column + 1):
        cell = tmpl.cell(hr + 1, c)
        styles[c] = (copy(cell.font), copy(cell.fill), copy(cell.border), copy(cell.alignment),
                     cell.number_format)
    for rng in list(new.merged_cells.ranges):
        if rng.min_row > hr:
            new.unmerge_cells(str(rng))
    if new.max_row > hr:
        new.delete_rows(hr + 1, new.max_row - hr)
    day = lay["date"].strftime("%d-%m-%Y")
    for r in range(1, hr + 1):                           # the date written above the table
        for c in range(1, new.max_column + 1):
            cell = new.cell(r, c)
            if isinstance(cell.value, datetime):
                cell.value = datetime.combine(lay["date"], datetime.min.time())
            elif isinstance(cell.value, str) and DATE_RE.search(cell.value):
                cell.value = DATE_RE.sub(day, cell.value, count=1)
    c_co, c_n, c_g, c_d, c_c = (lay["c_coord"], lay["c_name"], lay["c_grower"], lay["c_deliv"], lay["c_capt"])
    prev = None
    for r in rows:
        rr = r["row"]
        for c, (font, fill_, border, align, nf) in styles.items():
            cell = new.cell(rr, c)
            cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = font, fill_, border, align, nf
        if c_co and r["coordinator"] != prev:           # the coordinator is written once per block
            new.cell(rr, c_co, r["coordinator"])
            prev = r["coordinator"]
        new.cell(rr, c_g, int(r["grower"]) if r["grower"].isdigit() else r["grower"])
        if c_n:
            new.cell(rr, c_n, str(r["name"]).strip())
        new.cell(rr, c_d, _num(r["delivered"]))
    last = max(r["row"] for r in rows)
    tot = last + 1
    new.cell(tot, c_n or c_g, "TOTAL").font = Font(bold=True)
    for c in (c_d, c_c):
        cell = new.cell(tot, c, f"=SUM({L(c)}{hr + 1}:{L(c)}{last})")
        cell.font = Font(bold=True)
    wb.move_sheet(new, offset=insert_at - wb.sheetnames.index(title))
    return new


def export_updated(ledger):
    """Exports STOP ORDERS, FTF and OLD COORD.
    Returns [(label, output_path, lines_changed, lines_with_left)]."""
    last_entry = {}
    for e in ledger.entries:                       # the latest entry date that touched each line
        for a in json.loads(e["allocations"] or "[]"):
            last_entry[a["key"]] = e["entry_date"]

    results = [_export_stop(ledger)]
    for channel, key in (("FTF", "ftf"), ("OLD", "old")):
        src = ledger.paths[key]
        wb = load_workbook(src)                    # formulas kept
        _freeze_external_links(wb, src)            # links into other workbooks keep their last value
        changed = with_left = 0
        new_sheets = sorted((l["date"], t) for t, l in ledger.layout[channel].items() if l.get("generated"))
        if new_sheets:
            anchor = wb.sheetnames.index(ledger.layout[channel][new_sheets[0][1]]["template"]) + 1
            for _d, title in new_sheets:
                lay = ledger.layout[channel][title]
                rows = sorted((r for r in ledger.deliveries if r["channel"] == channel and r["sheet"] == title),
                              key=lambda r: r["row"])
                if rows:
                    _make_daily_sheet(wb, title, lay, rows, anchor)
                    anchor += 1
        by_sheet = {}
        for r in ledger.deliveries:
            if r["channel"] == channel:
                by_sheet.setdefault(r["sheet"], []).append(r)
        for sheet, rows in by_sheet.items():
            lay = ledger.layout[channel].get(sheet)
            if not lay or sheet not in wb.sheetnames:
                continue
            ws = wb[sheet]
            c_d, c_c, c_g, hr = lay["c_deliv"], lay["c_capt"], lay["c_grower"], lay["header_row"]
            c_left = ws.max_column + 1
            c_when = c_left + 1
            head_src = ws.cell(hr, c_c)
            for col, text, width in ((c_left, "LEFT TO CAPTURE", 16), (c_when, "LAST CAPTURED ON", 18)):
                h = ws.cell(hr, col, text)
                h.font, h.fill = copy(head_src.font), copy(head_src.fill)
                h.border, h.alignment = copy(head_src.border), copy(head_src.alignment)
                ws.column_dimensions[L(col)].width = width
            for r in rows:
                rr = r["row"]
                ws.cell(rr, c_left, f"=MAX(N({L(c_d)}{rr})-N({L(c_c)}{rr}),0)").number_format = "0"
                left = max(r["delivered"] - r["captured"], 0.0)
                if left > 0:
                    with_left += 1
                if r["captured"] != r["captured_orig"]:
                    cell = ws.cell(rr, c_c)
                    try:
                        was = cell.value
                        cell.value = _num(r["captured"])
                        fill = ORANGE if left > 0 else GREEN
                        cell.fill = fill
                        ws.cell(rr, c_left).fill = fill
                        when = ws.cell(rr, c_when, last_entry.get(r["key"], ""))
                        when.fill = fill
                        cell.comment = Comment(
                            f"Captured.\nNow: {_num(r['captured'])}"
                            f"\nLEFT: {_num(left)}", "Stop Orders system")
                        changed += 1
                    except AttributeError:         
                        pass
            first, last = hr + 1, max(r["row"] for r in rows)
            rng = f"{L(c_g)}{first}:{L(c_left)}{last}"
            ws.conditional_formatting.add(
                rng, FormulaRule(formula=[f"AND(ISNUMBER(${L(c_left)}{first}),${L(c_left)}{first}>0)"],
                                 fill=AMBER))
        wb.calculation.fullCalcOnLoad = True
        out = ledger.output_dir / src.name            # same name as in the data folder
        wb.save(out)
        results.append((channel, out, changed, with_left))
    return results


def _export_stop(ledger):
    src = ledger.paths["stop"]
    wb = load_workbook(src)
    _freeze_external_links(wb, src)
    status = ledger.stop_line_status()
    by_sheet = {}
    for s in ledger.stop_orders:
        by_sheet.setdefault(s["sheet"], []).append(s)
    yellow = partial = 0
    for sheet, rows in by_sheet.items():
        lay = ledger.stop_layout.get(sheet)
        if not lay or sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hr, c_b = lay["header_row"], lay["c_bales"]
        c_cap = ws.max_column + 1
        c_left = c_cap + 1
        last = c_b + 3                                   # hessians, paper, amount
        head_src = ws.cell(hr, c_b)
        for col, text in ((c_cap, "CAPTURED (system)"), (c_left, "LEFT (system)")):
            h = ws.cell(hr, col, text)
            h.font, h.fill = copy(head_src.font), copy(head_src.fill)
            h.border, h.alignment = copy(head_src.border), copy(head_src.alignment)
            ws.column_dimensions[L(col)].width = 18
        for s in rows:
            cap, left, in_reports = status[(sheet, s["row"])]
            if not in_reports:                           # not in FTF / OLD yet: nothing to say
                continue
            rr = s["row"]
            try:
                ws.cell(rr, c_cap, _num(cap))
                ws.cell(rr, c_left, _num(left))
                if cap > 0:
                    for c in range(1, last + 1):
                        ws.cell(rr, c).fill = YELLOW
                    ws.cell(rr, c_cap).fill = YELLOW
                    yellow += 1
                    if left > 0:
                        ws.cell(rr, c_left).fill = ORANGE
                        partial += 1
            except AttributeError:                       # merged cell - leave it alone
                pass
    wb.calculation.fullCalcOnLoad = True
    out = ledger.output_dir / src.name                   # same name as in the data folder
    wb.save(out)
    return ("STOP ORDERS", out, yellow, partial)
