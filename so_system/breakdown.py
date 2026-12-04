"""One Excel breakdown per creditor number (= per coordinator), written to output\\breakdowns."""
import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment

import config
from . import loader
from .dashboard import (BOX, DATE_FMT, GREEN, MONEY, NAVY, NUM, ORANGE, PCT, PURPLE, TEAL, f, fill,
                        header, style_body, total_row)


def _safe(text):
    return re.sub(r'[\\/:*?"<>|]+', " ", text).strip()


def make_breakdown(ledger, creditor):
    """Build the breakdown workbook for one creditor number.  Returns the file path."""
    cred = loader.norm_credit(creditor)
    coord = ledger.cred_map.get(cred) if cred else None
    if not coord:
        raise ValueError(f"Creditor {creditor!r} is not in the STOP ORDERS file.")
    lines = [r for r in ledger.deliveries if r["coordinator"] == coord]
    stops = [s for s in ledger.stop_orders if s["coordinator_canon"] == coord]
    status = ledger.stop_line_status()
    info = next((a for a in ledger.coordinator_rows() if a["coordinator"] == coord), {})
    rec = ledger.records.get(coord)

    wb = Workbook()
    ws_s = wb.active
    ws_s.title = "SUMMARY"
    ws_g = wb.create_sheet("BY GROWER")
    ws_d = wb.create_sheet("BY DAY")
    ws_l = wb.create_sheet("LINES")
    ws_o = wb.create_sheet("STOP ORDERS")
    nl, no = len(lines), len(stops)
    LR = lambda col: f"LINES!${col}$2:${col}${max(nl + 1, 2)}"                  # noqa: E731
    OR = lambda col: f"'STOP ORDERS'!${col}$2:${col}${max(no + 1, 2)}"          # noqa: E731

    # ---- LINES
    header(ws_l, 1, ["DATE", "CHANNEL", "SHEET", "GROWER NO.", "GROWER NAME", "DELIVERED", "CAPTURED",
                     "LEFT (HANGING)", "STATUS", "HESSIAN TYPE", "PRICE $/BALE (stop orders)", "PAPER $/BALE",
                     "HESSIAN $/BALE", "HESSIAN RECOVERY $", "PAPER RECOVERY $", "HESSIAN HANGING $",
                     "PAPER HANGING $"],
           [13, 9, 14, 13, 28, 11, 11, 14, 12, 11, 13, 11, 11, 13, 13, 13, 13])
    for i, r in enumerate(lines, 2):
        for c, v in enumerate([r["date"], r["channel"], r["sheet"], r["grower"], str(r["name"]).strip(),
                               r["delivered"], r["captured"], f"=MAX(F{i}-G{i},0)",
                               f'=IF(H{i}=0,"CAPTURED",IF(G{i}=0,"HANGING","PARTIAL"))',
                               r["price_class"], round(r["price_per_bale"], 4), r["paper_price"],
                               f"=MAX(K{i}-L{i},0)", f"=G{i}*M{i}", f"=G{i}*L{i}", f"=H{i}*M{i}",
                               f"=H{i}*L{i}"], 1):
            ws_l.cell(i, c, v)
        ws_l.cell(i, 4).number_format = "@"
    style_body(ws_l, 2, max(nl + 1, 2), 17, {1: DATE_FMT, 6: NUM, 7: NUM, 8: NUM, 11: "0.00", 12: "0.00",
                                             13: "0.00", 14: MONEY, 15: MONEY, 16: MONEY, 17: MONEY})
    for i in range(2, nl + 2):
        ws_l.cell(i, 4).number_format = "@"
    ws_l.auto_filter.ref = f"A1:Q{max(nl + 1, 2)}"
    for text, color in (("CAPTURED", "C6EFCE"), ("HANGING", "F8CBAD"), ("PARTIAL", "FFE699")):
        ws_l.conditional_formatting.add(f"I2:I{max(nl + 1, 2)}", CellIsRule(
            operator="equal", formula=[f'"{text}"'], fill=fill(color)))

    # ---- STOP ORDERS
    header(ws_o, 1, ["DATE", "SHEET", "CREDITOR #", "GROWER NO.", "NAME", "BALES", "CAPTURED (system)",
                     "LEFT (system)"], [13, 28, 11, 13, 28, 9, 17, 14])
    for i, s in enumerate(sorted(stops, key=lambda x: (x["date"] is None, x["date"] or datetime.min.date(),
                                                       x["sheet_order"], x["row"])), 2):
        cap, left, in_reports = status[(s["sheet"], s["row"])]
        for c, v in enumerate([s["date"], s["sheet"], s["creditor"] or "", s["grower"],
                               str(s["name"]).strip(), s["bales"],
                               cap if in_reports else None, left if in_reports else None], 1):
            ws_o.cell(i, c, v)
        ws_o.cell(i, 4).number_format = "@"
    style_body(ws_o, 2, max(no + 1, 2), 8, {1: DATE_FMT, 6: NUM, 7: NUM, 8: NUM})
    for i in range(2, no + 2):
        ws_o.cell(i, 4).number_format = "@"

    # ---- BY GROWER (a grower is listed once)
    growers = {}
    for r in lines:
        growers.setdefault(r["grower"], str(r["name"]).strip())
    for s in stops:
        growers.setdefault(s["grower"], str(s["name"]).strip())
    order = sorted(growers, key=lambda g: (-sum(max(r["delivered"] - r["captured"], 0)
                                                for r in lines if r["grower"] == g), g))
    ng = len(order)
    header(ws_g, 1, ["GROWER NO.", "NAME", "STOP ORDER BALES", "DELIVERED", "CAPTURED", "LEFT (HANGING)",
                     "STATUS", "HESSIAN HANGING $", "PAPER HANGING $"], [13, 28, 12, 11, 11, 14, 16, 14, 14])
    for i, g in enumerate(order, 2):
        for c, v in enumerate([g, growers[g],
                               f"=SUMIFS({OR('F')},{OR('D')},A{i})",
                               f"=SUMIFS({LR('F')},{LR('D')},A{i})",
                               f"=SUMIFS({LR('G')},{LR('D')},A{i})",
                               f"=SUMIFS({LR('H')},{LR('D')},A{i})",
                               f'=IF(D{i}=0,"AWAITING REPORT",IF(F{i}=0,"CAPTURED",IF(E{i}=0,"HANGING","PARTIAL")))',
                               f"=SUMIFS({LR('P')},{LR('D')},A{i})", f"=SUMIFS({LR('Q')},{LR('D')},A{i})"], 1):
            ws_g.cell(i, c, v)
        ws_g.cell(i, 1).number_format = "@"
    gt = ng + 2
    ws_g.cell(gt, 1, "TOTAL")
    for c in (3, 4, 5, 6, 8, 9):
        ws_g.cell(gt, c, f"=SUM({chr(64 + c)}2:{chr(64 + c)}{ng + 1})")
    style_body(ws_g, 2, gt, 9, {3: NUM, 4: NUM, 5: NUM, 6: NUM, 8: MONEY, 9: MONEY})
    total_row(ws_g, gt, 9)
    for text, color in (("CAPTURED", "C6EFCE"), ("HANGING", "F8CBAD"), ("PARTIAL", "FFE699"),
                        ("AWAITING REPORT", "D9D9D9")):
        ws_g.conditional_formatting.add(f"G2:G{ng + 1}", CellIsRule(
            operator="equal", formula=[f'"{text}"'], fill=fill(color)))

    # ---- BY DAY
    days = sorted({r["date"] for r in lines})
    header(ws_d, 1, ["DATE","BALES DELIVERED", "CAPTURED", "LEFT (HANGING)"],
           [13, 16, 12, 14])
    for i, d in enumerate(days, 2):
        for c, v in enumerate([d, f'=SUMIFS({LR("F")},{LR("A")},A{i})',
                           f"=SUMIFS({LR('G')},{LR('A')},A{i})", f"=SUMIFS({LR('H')},{LR('A')},A{i})"], 1):
            ws_d.cell(i, c, v)
    dt = len(days) + 2
    ws_d.cell(dt, 1, "TOTAL")
    for c in range(2, 7):
        ws_d.cell(dt, c, f"=SUM({chr(64 + c)}2:{chr(64 + c)}{dt - 1})")
    style_body(ws_d, 2, dt, 6, {1: DATE_FMT, **{c: NUM for c in range(2, 7)}})
    total_row(ws_d, dt, 6)

    # ---- SUMMARY
    ws = ws_s
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 34
    for c in "BCDE":
        ws.column_dimensions[c].width = 16
    ws["A1"] = f"BREAKDOWN - {coord}"
    ws["A1"].font = f(True, NAVY, 16)
    ws["A2"] = (f"Creditor # {cred}   |   Province: {info.get('province', 'UNASSIGNED')}   |   "
                f"Channel: {info.get('channel', '-')}   |   built {datetime.now():%d-%b-%Y %H:%M}")
    ws["A2"].font = f(italic=True, color="595959")
    ws["A4"] = ("Prices per bale are what the stop orders charged (amount / bales); the paper part comes from "
                "data\\prices.csv.  See the PRICES sheet of the dashboard.")
    ws["A4"].font = f(italic=True, color="595959", size=9)

    heads = ["", "BALES", "HESSIAN $", "PAPER $", "TOTAL $"]
    for c, t in enumerate(heads, 1):
        cell = ws.cell(8, c, t)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(NAVY), BOX
        cell.alignment = Alignment(horizontal="center")
    rows = [("Stop-order bales", f"=SUM({OR('F')})", None, None),
            ("Delivered", f"=SUM({LR('F')})", f"=SUMPRODUCT({LR('F')},{LR('M')})", f"=SUMPRODUCT({LR('F')},{LR('L')})"),
            ("Captured (recovery)", f"=SUM({LR('G')})", f"=SUM({LR('N')})", f"=SUM({LR('O')})"),
            ("Hanging (left)", f"=SUM({LR('H')})", f"=SUM({LR('P')})", f"=SUM({LR('Q')})")]
    for i, (label, bales, hess, paper) in enumerate(rows, 9):
        ws.cell(i, 1, label)
        ws.cell(i, 2, bales).number_format = NUM
        if hess:
            ws.cell(i, 3, hess).number_format = MONEY
            ws.cell(i, 4, paper).number_format = MONEY
            ws.cell(i, 5, f"=C{i}+D{i}").number_format = MONEY
    ws["A13"], ws["B13"] = "Recovery %", "=IFERROR(B11/B10,0)"
    ws["B13"].number_format = PCT
    ws["A14"], ws["B14"] = "Growers", f"=COUNTA('BY GROWER'!A2:A{ng + 1})"
    for r in range(9, 15):
        for c in range(1, 6):
            ws.cell(r, c).font, ws.cell(r, c).border = f(r in (11, 12)), BOX
    ws["A11"].font = ws["A11"].font.copy(color=GREEN)
    ws["A12"].font = ws["A12"].font.copy(color=ORANGE)

    if rec:
        ws["A16"] = "FROM THE COLLECTION RECORDS"
        ws["A16"].font = f(True, PURPLE, 11)
        for c, t in enumerate(["", "HESSIANS", "PAPER", "VALUE $"], 1):
            cell = ws.cell(17, c, t)
            cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(PURPLE), BOX
            cell.alignment = Alignment(horizontal="center")
        ws["A18"], ws["B18"], ws["C18"], ws["D18"] = "Collected", rec["hess_collected"], rec["paper_collected"], rec["collected"]
        ws["A19"], ws["B19"], ws["C19"], ws["D19"] = "Recovered", rec["hess_recovered"], rec["paper_recovered"], rec["recovered"]
        ws["A20"], ws["B20"], ws["C20"], ws["D20"] = "Balance", "=B18-B19", "=C18-C19", "=D18-D19"
        for r in range(18, 21):
            for c in range(1, 5):
                ws.cell(r, c).font, ws.cell(r, c).border = f(r == 20), BOX
                if c > 1:
                    ws.cell(r, c).number_format = MONEY if c == 4 else NUM
    for sheet, color in ((ws_s, NAVY), (ws_g, TEAL), (ws_d, TEAL), (ws_l, TEAL), (ws_o, TEAL)):
        sheet.sheet_properties.tabColor = color
    wb.calculation.fullCalcOnLoad = True

    out_dir = ledger.output_dir / "breakdowns"
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"BREAKDOWN {_safe(cred)} - {_safe(coord)}.xlsx"
    wb.save(path)
    return path


def make_all(ledger):
    """A breakdown for every creditor number in the STOP ORDERS file.  Returns [(creditor, path)]."""
    out = []
    for cred in sorted(ledger.cred_map, key=lambda c: (len(c), c)):
        out.append((cred, make_breakdown(ledger, cred)))
    return out
