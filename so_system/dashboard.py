"""Builds DASHBOARD.xlsx: captured, hanging and recovery - overall, hessians vs paper,
by province and week, by coordinator and by day.

All totals are Excel formulas over the DELIVERIES and STOP_DATA sheets, so the workbook
recalculates if you change a number in it.  Run "Build dashboard" again to refresh the data."""
from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import config
from .engine import week_start

FONT = "Arial"
NAVY, TEAL, GREEN, ORANGE, RED, GREY = "1F3864", "2F5597", "2E7D32", "E65100", "C62828", "F2F2F2"
PURPLE = "6A1B9A"
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
DATE_FMT, NUM, MONEY, PCT = "dd-mmm-yyyy", "#,##0;-#,##0;-", '"$"#,##0.00;-"$"#,##0.00;-', "0.0%"
WEEK_FMT = "dd-mmm"
MAX_WEEKS = 12


def f(bold=False, color="000000", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


def header(ws, row, titles, widths=None, color=NAVY):
    for i, t in enumerate(titles, 1):
        c = ws.cell(row, i, t)
        c.font, c.fill, c.border = f(True, "FFFFFF"), fill(color), BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = ws.cell(row + 1, 1)


def style_body(ws, r0, r1, c1, formats):
    for r in range(r0, r1 + 1):
        for c in range(1, c1 + 1):
            cell = ws.cell(r, c)
            cell.font, cell.border = f(), BOX
            if c in formats:
                cell.number_format = formats[c]


def total_row(ws, r, c1):
    for c in range(1, c1 + 1):
        ws.cell(r, c).font, ws.cell(r, c).fill = f(True), fill("D9E1F2")
        ws.cell(r, c).border = BOX


def build_dashboard(ledger, path=None):
    path = path or ledger.output_dir / "DASHBOARD.xlsx"
    wb = Workbook()
    ws_d = wb.active
    ws_d.title = "DASHBOARD"
    ws_p = wb.create_sheet("BY PROVINCE")
    ws_c = wb.create_sheet("BY COORDINATOR")
    ws_day = wb.create_sheet("BY DAY")
    ws_pr = wb.create_sheet("PRICES")
    ws_l = wb.create_sheet("LEDGER")
    ws_h = wb.create_sheet("HANGING")
    ws_del = wb.create_sheet("DELIVERIES")
    ws_so = wb.create_sheet("STOP_DATA")
    ws_x = wb.create_sheet("EXCEPTIONS")
    ws_n = wb.create_sheet("NOTES")

    deliv, stops = ledger.deliveries, ledger.stop_orders
    nd, ns = len(deliv), len(stops)
    provinces = ledger.provinces()
    weeks = ledger.weeks()[-MAX_WEEKS:]
    all_weeks = ledger.weeks()
    nw, npv = len(weeks), len(provinces)

    # ------------------------------------------------------------ DELIVERIES (data)
    header(ws_del, 1, ["DATE", "CHANNEL", "SHEET", "COORDINATOR", "GROWER NO.", "GROWER NAME",
                       "DELIVERED", "CAPTURED", "LEFT (HANGING)", "STATUS", "PROVINCE", "WEEK STARTING",
                       "HESSIAN TYPE", "PRICE $/BALE (stop orders)", "PAPER $/BALE", "HESSIAN $/BALE",
                       "HESSIAN RECOVERY $", "PAPER RECOVERY $", "HESSIAN HANGING $", "PAPER HANGING $", "SOURCE"],
           [13, 9, 14, 28, 13, 26, 11, 11, 13, 12, 14, 14, 11, 13, 11, 11, 13, 13, 13, 13, 22])
    for i, r in enumerate(deliv, 2):
        vals = [r["date"], r["channel"], r["sheet"], r["coordinator"], r["grower"],
                str(r["name"]).strip(), r["delivered"], r["captured"],
                f"=MAX(G{i}-H{i},0)",
                f'=IF(I{i}=0,"CAPTURED",IF(H{i}=0,"HANGING","PARTIAL"))',
                ledger.province_of(r["coordinator"]), week_start(r["date"]),
                r["price_class"], round(r["price_per_bale"], 4), r["paper_price"], f"=MAX(N{i}-O{i},0)",
                f"=H{i}*P{i}", f"=H{i}*O{i}", f"=I{i}*P{i}", f"=I{i}*O{i}",
                "made from stop orders" if r.get("generated") else "report"]
        for c, v in enumerate(vals, 1):
            ws_del.cell(i, c, v)
    style_body(ws_del, 2, nd + 1, 21, {1: DATE_FMT, 7: NUM, 8: NUM, 9: NUM, 12: DATE_FMT, 14: "0.00",
                                       15: "0.00", 16: "0.00", 17: MONEY, 18: MONEY, 19: MONEY, 20: MONEY})
    for i in range(2, nd + 2):
        ws_del.cell(i, 5).number_format = "@"
    ws_del.auto_filter.ref = f"A1:U{nd + 1}"
    DR = lambda col: f"DELIVERIES!${col}$2:${col}${nd + 1}"          # noqa: E731

    # ------------------------------------------------------------ STOP_DATA (data)
    header(ws_so, 1, ["DATE", "SHEET", "COORDINATOR", "CREDITOR #", "GROWER NO.", "NAME", "BALES", "PROVINCE",
                      "AMOUNT ON FORM", "HESSIAN TYPE", "PRICE $/BALE USED"], [13, 30, 28, 11, 13, 26, 9, 14, 14, 12, 14])
    for i, s in enumerate(stops, 2):
        for c, v in enumerate([s["date"], s["sheet"], s["coordinator_canon"], s["creditor"] or "",
                               s["grower"], str(s["name"]).strip(), s["bales"],
                               ledger.province_of(s["coordinator_canon"]), s.get("amount"),
                               s["price_class"], round(s["price_per_bale"], 2)], 1):
            ws_so.cell(i, c, v)
    style_body(ws_so, 2, ns + 1, 11, {1: DATE_FMT, 7: NUM, 9: MONEY, 11: "0.00"})
    for i in range(2, ns + 2):
        ws_so.cell(i, 5).number_format = "@"
    ws_so.auto_filter.ref = f"A1:K{ns + 1}"
    SR = lambda col: f"STOP_DATA!${col}$2:${col}${ns + 1}"           # noqa: E731

    # ------------------------------------------------------------ LEDGER (one line per grower)
    growers = ledger.ledger_rows()
    ng = len(growers)
    header(ws_l, 1, ["GROWER NO.", "NAME", "COORDINATOR(S)", "CHANNEL", "STOP ORDER BALES", "DELIVERED",
                     "CAPTURED", "LEFT (HANGING)", "STATUS", "HESSIAN RECOVERY $", "PAPER RECOVERY $",
                     "HESSIAN HANGING $", "PAPER HANGING $", "STOP ORDERS minus DELIVERED"],
           [13, 26, 34, 9, 12, 11, 11, 13, 15, 13, 13, 13, 13, 16])
    for i, a in enumerate(growers, 2):
        vals = [a["grower"], a["name"], " / ".join(a["coords"]), a["channel"],
                f"=SUMIFS({SR('G')},{SR('E')},A{i})",
                f"=SUMIFS({DR('G')},{DR('E')},A{i})",
                f"=SUMIFS({DR('H')},{DR('E')},A{i})",
                f"=SUMIFS({DR('I')},{DR('E')},A{i})",
                f'=IF(F{i}=0,"AWAITING REPORT",IF(H{i}=0,"CAPTURED",IF(G{i}=0,"HANGING","PARTIAL")))',
                f"=SUMIFS({DR('Q')},{DR('E')},A{i})", f"=SUMIFS({DR('R')},{DR('E')},A{i})",
                f"=SUMIFS({DR('S')},{DR('E')},A{i})", f"=SUMIFS({DR('T')},{DR('E')},A{i})", f"=E{i}-F{i}"]
        for c, v in enumerate(vals, 1):
            ws_l.cell(i, c, v)
    style_body(ws_l, 2, ng + 1, 14, {5: NUM, 6: NUM, 7: NUM, 8: NUM, 10: MONEY, 11: MONEY,
                                      12: MONEY, 13: MONEY, 14: NUM})
    for i in range(2, ng + 2):
        ws_l.cell(i, 1).number_format = "@"
    ws_l.auto_filter.ref = f"A1:N{ng + 1}"
    for text, color in (("CAPTURED", "C6EFCE"), ("HANGING", "F8CBAD"), ("PARTIAL", "FFE699"),
                        ("AWAITING REPORT", "D9D9D9")):
        ws_l.conditional_formatting.add(f"I2:I{ng + 1}", CellIsRule(
            operator="equal", formula=[f'"{text}"'], fill=fill(color)))
    ws_l.conditional_formatting.add(f"N2:N{ng + 1}", CellIsRule(
        operator="notEqual", formula=["0"], fill=fill("FFF2CC")))
    LG = lambda col: f"LEDGER!${col}$2:${col}${ng + 1}"              # noqa: E731

    # ------------------------------------------------------------ BY COORDINATOR
    coords = ledger.coordinator_rows()
    nc = len(coords)
    heads = ["COORDINATOR", "CREDITOR #", "PROVINCE", "CHANNEL", "STOP ORDER BALES", "DELIVERED", "CAPTURED",
             "HANGING", "RECOVERY %", "HESSIAN RECOVERY $", "PAPER RECOVERY $", "TOTAL RECOVERY $",
             "HESSIAN HANGING $", "PAPER HANGING $", "TOTAL HANGING $",
             "HESSIANS COLLECTED", "HESSIANS RECOVERED", "HESSIANS BALANCE",
             "PAPER COLLECTED", "PAPER RECOVERED", "PAPER BALANCE",
             "COLLECTED $ (records)", "RECORDS: RECOVERED $", "RECORDS: BALANCE $"]
    header(ws_c, 1, heads, [30, 11, 13, 9, 12, 11, 11, 11, 11, 13, 13, 13, 13, 13, 13,
                            12, 12, 12, 12, 12, 12, 15, 15, 15])
    for c in range(16, 25):                                   # records block in a different colour
        ws_c.cell(1, c).fill = fill(PURPLE)
    for i, a in enumerate(coords, 2):
        vals = [a["coordinator"], a["creditor"], a["province"], a["channel"],
                f"=SUMIFS({SR('G')},{SR('C')},A{i})",
                f"=SUMIFS({DR('G')},{DR('D')},A{i})",
                f"=SUMIFS({DR('H')},{DR('D')},A{i})",
                f"=SUMIFS({DR('I')},{DR('D')},A{i})",
                f"=IFERROR(G{i}/F{i},0)", f"=SUMIFS({DR('Q')},{DR('D')},A{i})",
                f"=SUMIFS({DR('R')},{DR('D')},A{i})", f"=J{i}+K{i}",
                f"=SUMIFS({DR('S')},{DR('D')},A{i})", f"=SUMIFS({DR('T')},{DR('D')},A{i})", f"=M{i}+N{i}",
                a.get("hess_collected"), a.get("hess_recovered"),
                f'=IF(P{i}="","",P{i}-Q{i})',
                a.get("paper_collected"), a.get("paper_recovered"),
                f'=IF(S{i}="","",S{i}-T{i})',
                a["collected"], a["rec_recovered"], a["rec_balance"]]
        for c, v in enumerate(vals, 1):
            ws_c.cell(i, c, v)
    tr = nc + 2
    ws_c.cell(tr, 1, "TOTAL")
    for c in (5, 6, 7, 8, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24):
        ws_c.cell(tr, c, f"=SUM({L(c)}2:{L(c)}{nc + 1})")
    ws_c.cell(tr, 9, f"=IFERROR(G{tr}/F{tr},0)")
    fm = {5: NUM, 6: NUM, 7: NUM, 8: NUM, 9: PCT}
    fm.update({c: MONEY for c in range(10, 16)})
    fm.update({c: NUM for c in range(16, 22)})
    fm.update({c: MONEY for c in (22, 23, 24)})
    style_body(ws_c, 2, tr, 24, fm)
    total_row(ws_c, tr, 24)
    ws_c.cell(tr + 2, 1, "Columns P-X come from the COLLECTIONS records file (RECOVERY TRACK sheet); "
                         "blank = coordinator not found there.").font = f(italic=True, color="595959")
    ws_c.auto_filter.ref = f"A1:X{nc + 1}"
    ws_c.conditional_formatting.add(f"I2:I{nc + 1}", FormulaRule(formula=["I2<0.5"], fill=fill("F8CBAD")))
    ws_c.conditional_formatting.add(f"I2:I{nc + 1}", FormulaRule(formula=["I2>=0.8"], fill=fill("C6EFCE")))

    # ------------------------------------------------------------ BY DAY
    days = ledger.daily_dates()
    ndays = len(days)
    header(ws_day, 1, ["DATE", "FTF DELIVERED", "FTF CAPTURED", "OLD DELIVERED", "OLD CAPTURED",
                       "TOTAL DELIVERED", "CAPTURED", "HANGING"], [13, 13, 13, 13, 13, 14, 12, 12])
    for i, d in enumerate(days, 2):
        vals = [d,
                f'=SUMIFS({DR("G")},{DR("A")},A{i},{DR("B")},"FTF")',
                f'=SUMIFS({DR("H")},{DR("A")},A{i},{DR("B")},"FTF")',
                f'=SUMIFS({DR("G")},{DR("A")},A{i},{DR("B")},"OLD")',
                f'=SUMIFS({DR("H")},{DR("A")},A{i},{DR("B")},"OLD")',
                f"=B{i}+D{i}", f"=C{i}+E{i}", f"=SUMIFS({DR('I')},{DR('A')},A{i})"]
        for c, v in enumerate(vals, 1):
            ws_day.cell(i, c, v)
    dt = ndays + 2
    ws_day.cell(dt, 1, "TOTAL")
    for c in range(2, 9):
        ws_day.cell(dt, c, f"=SUM({L(c)}2:{L(c)}{ndays + 1})")
    style_body(ws_day, 2, dt, 8, {1: DATE_FMT, **{c: NUM for c in range(2, 9)}})
    total_row(ws_day, dt, 8)

    # ------------------------------------------------------------ BY PROVINCE
    ws = ws_p
    ws.sheet_view.showGridLines = False
    ws["A1"] = "BY PROVINCE"
    ws["A1"].font = f(True, NAVY, 14)
    ws["A2"] = "Province comes from the collection records; fix or add missing ones in data\\coordinator_provinces.csv."
    ws["A2"].font = f(italic=True, color="595959", size=9)
    h0 = 4
    for c, t in enumerate(["PROVINCE", "COORDINATORS", "STOP ORDER BALES", "DELIVERED", "CAPTURED", "HANGING",
                           "RECOVERY %", "HESSIAN RECOVERY $", "PAPER RECOVERY $", "HESSIAN HANGING $",
                           "PAPER HANGING $"], 1):
        cell = ws.cell(h0, c, t)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(NAVY), BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[h0].height = 32
    ws.column_dimensions["A"].width = 16
    for c in range(2, 20):
        ws.column_dimensions[L(c)].width = 13
    for i, pv in enumerate(provinces, h0 + 1):
        vals = [pv, f"=COUNTIF('BY COORDINATOR'!$C$2:$C${nc + 1},A{i})",
                f"=SUMIFS({SR('G')},{SR('H')},A{i})",
                f"=SUMIFS({DR('G')},{DR('K')},A{i})", f"=SUMIFS({DR('H')},{DR('K')},A{i})",
                f"=SUMIFS({DR('I')},{DR('K')},A{i})", f"=IFERROR(E{i}/D{i},0)",
                f"=SUMIFS({DR('Q')},{DR('K')},A{i})", f"=SUMIFS({DR('R')},{DR('K')},A{i})",
                f"=SUMIFS({DR('S')},{DR('K')},A{i})", f"=SUMIFS({DR('T')},{DR('K')},A{i})"]
        for c, v in enumerate(vals, 1):
            ws.cell(i, c, v)
    p_last = h0 + npv
    p_tot = p_last + 1
    ws.cell(p_tot, 1, "OVERALL")
    for c in (2, 3, 4, 5, 6, 8, 9, 10, 11):
        ws.cell(p_tot, c, f"=SUM({L(c)}{h0 + 1}:{L(c)}{p_last})")
    ws.cell(p_tot, 7, f"=IFERROR(E{p_tot}/D{p_tot},0)")
    style_body(ws, h0 + 1, p_tot, 11, {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: PCT,
                                       8: MONEY, 9: MONEY, 10: MONEY, 11: MONEY})
    total_row(ws, p_tot, 11)

    def week_block(top, title, col_letter, color):
        """province x week matrix (all weeks) for one measure of DELIVERIES (G/H/I)."""
        ws.cell(top, 1, title).font = f(True, color, 11)
        hdr = top + 1
        ws.cell(hdr, 1, "PROVINCE")
        for j, w in enumerate(all_weeks, 2):
            ws.cell(hdr, j, w).number_format = WEEK_FMT
        ws.cell(hdr, len(all_weeks) + 2, "OVERALL")
        for c in range(1, len(all_weeks) + 3):
            cell = ws.cell(hdr, c)
            cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(color), BOX
            cell.alignment = Alignment(horizontal="center")
        for i, pv in enumerate(provinces, hdr + 1):
            ws.cell(i, 1, pv)
            for j in range(2, len(all_weeks) + 2):
                ws.cell(i, j, f"=SUMIFS({DR(col_letter)},{DR('K')},$A{i},{DR('L')},{L(j)}${hdr})")
            ws.cell(i, len(all_weeks) + 2, f"=SUM(B{i}:{L(len(all_weeks) + 1)}{i})")
        tot = hdr + npv + 1
        ws.cell(tot, 1, "TOTAL")
        for j in range(2, len(all_weeks) + 3):
            ws.cell(tot, j, f"=SUM({L(j)}{hdr + 1}:{L(j)}{tot - 1})")
        style_body(ws, hdr + 1, tot, len(all_weeks) + 2, {j: NUM for j in range(2, len(all_weeks) + 3)})
        total_row(ws, tot, len(all_weeks) + 2)
        return tot + 3

    nxt = p_tot + 3
    ws.cell(nxt - 1, 1, "Weeks start on Monday.").font = f(italic=True, color="595959", size=9)
    nxt = week_block(nxt, "DELIVERED BY WEEK (bales)", "G", TEAL)
    nxt = week_block(nxt, "CAPTURED BY WEEK (bales)", "H", GREEN)
    nxt = week_block(nxt, "HANGING BY WEEK (bales)", "I", ORANGE)

    # ------------------------------------------------------------ HANGING (growers with bales LEFT)
    hang = [a for a in growers if a["left"] > 0]
    header(ws_h, 1, ["GROWER NO.", "NAME", "COORDINATOR(S)", "CHANNEL", "OLDEST OPEN DAY", "LEFT (HANGING)",
                     "HESSIAN HANGING $", "PAPER HANGING $", "TOTAL HANGING $"],
           [13, 26, 34, 9, 16, 14, 14, 14, 14], color=ORANGE)
    oldest = {}
    for r in deliv:
        if r["delivered"] > r["captured"]:
            oldest.setdefault(r["grower"], r["date"])
    for i, a in enumerate(hang, 2):
        for c, v in enumerate([a["grower"], a["name"], " / ".join(a["coords"]), a["channel"],
                               oldest.get(a["grower"]),
                               f"=INDEX({LG('H')},MATCH(A{i},{LG('A')},0))",
                               f"=INDEX({LG('L')},MATCH(A{i},{LG('A')},0))",
                               f"=INDEX({LG('M')},MATCH(A{i},{LG('A')},0))", f"=G{i}+H{i}"], 1):
            ws_h.cell(i, c, v)
    style_body(ws_h, 2, len(hang) + 1, 9, {5: DATE_FMT, 6: NUM, 7: MONEY, 8: MONEY, 9: MONEY})
    for i in range(2, len(hang) + 2):
        ws_h.cell(i, 1).number_format = "@"
    ws_h.cell(len(hang) + 3, 1, "Largest first. The list is a snapshot - run 'Build dashboard' again to refresh it; "
                                "the LEFT numbers are live formulas.").font = f(italic=True, color="595959")

    # ------------------------------------------------------------ EXCEPTIONS
    header(ws_x, 1, ["FILE", "SHEET / COORDINATOR", "ROW", "GROWER NO.", "DELIVERED", "CAPTURED", "PROBLEM"],
           [10, 30, 7, 13, 11, 11, 70], color=RED)
    rows_x = [[x["channel"], x["sheet"], x["row"], x["grower"], x["delivered"], x["captured"], x["problem"]]
              for x in ledger.issues]
    delivered_by = {}
    for r in deliv:
        delivered_by[r["coordinator"]] = delivered_by.get(r["coordinator"], 0) + r["delivered"]
    for coord in ledger.coordinators_without_province():
        rows_x.append(["PROVINCE", coord, "", "", delivered_by.get(coord, 0), "",
                       "No province - add it to data\\coordinator_provinces.csv (shown as UNASSIGNED)"])
    for i, row in enumerate(rows_x, 2):
        for c, v in enumerate(row, 1):
            ws_x.cell(i, c, v)
    style_body(ws_x, 2, max(len(rows_x) + 1, 2), 7, {5: NUM, 6: NUM})
    if not rows_x:
        ws_x.cell(2, 1, "No problems found.")

    # ------------------------------------------------------------ PRICES
    ws = ws_pr
    ws.sheet_view.showGridLines = False
    ws["A1"] = "PRICES PER BALE"
    ws["A1"].font = f(True, NAVY, 14)
    ws["A2"] = ("The total charged per bale is read from the AMOUNT on your stop orders (amount / bales). "
                "The list below (data\\prices.csv - one line per price change) tells the system which lines are OLD or NEW "
                "hessian and how an amount splits into hessian and paper.")
    ws["A2"].font = f(italic=True, color="595959", size=9)
    for c, t in enumerate(["FROM DATE", "OLD HESSIAN", "NEW HESSIAN", "PAPER", "OLD TOTAL", "NEW TOTAL"], 1):
        cell = ws.cell(4, c, t)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(NAVY), BOX
        cell.alignment = Alignment(horizontal="center")
    for i, pr in enumerate(ledger.prices, 5):
        for c, v in enumerate([pr["from"] if pr["from"].year > 1 else "day one", pr["old_h"], pr["new_h"],
                               pr["paper"], f"=B{i}+D{i}", f"=C{i}+D{i}"], 1):
            ws.cell(i, c, v)
    p_last = 4 + len(ledger.prices)
    style_body(ws, 5, p_last, 6, {1: DATE_FMT, 2: "0.00", 3: "0.00", 4: "0.00", 5: "0.00", 6: "0.00"})
    t2 = p_last + 3
    ws.cell(t2 - 1, 1, "PRICES FOUND ON THE STOP ORDERS (per bale)").font = f(True, NAVY, 11)
    for c, t in enumerate(["PRICE $/BALE", "HESSIAN TYPE", "LINES", "BALES", "FIRST DAY", "LAST DAY"], 1):
        cell = ws.cell(t2, c, t)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(PURPLE), BOX
        cell.alignment = Alignment(horizontal="center")
    price_rows = ledger.stop_price_table()
    for i, a in enumerate(price_rows, t2 + 1):
        for c, v in enumerate([a["price"], a["type"], f"=COUNTIFS({SR('K')},A{i})", f"=SUMIFS({SR('G')},{SR('K')},A{i})",
                               a["first"], a["last"]], 1):
            ws.cell(i, c, v)
    t2_last = t2 + len(price_rows)
    style_body(ws, t2 + 1, t2_last, 6, {1: "0.00", 3: NUM, 4: NUM, 5: DATE_FMT, 6: DATE_FMT})
    ws.cell(t2_last + 1, 1, "TOTAL")
    ws.cell(t2_last + 1, 3, f"=SUM(C{t2 + 1}:C{t2_last})")
    ws.cell(t2_last + 1, 4, f"=SUM(D{t2 + 1}:D{t2_last})")
    style_body(ws, t2_last + 1, t2_last + 1, 6, {3: NUM, 4: NUM})
    total_row(ws, t2_last + 1, 6)
    for c in range(1, 7):
        ws.column_dimensions[L(c)].width = 16
    PRICE_LAST, PRICE_T2 = p_last, t2

    # ------------------------------------------------------------ DASHBOARD
    ws = ws_d
    ws.sheet_view.showGridLines = False
    for col in range(1, 18):
        ws.column_dimensions[L(col)].width = 11.5
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 14
    ws["B1"] = "STOP ORDERS - RECOVERY DASHBOARD"
    ws["B1"].font = f(True, NAVY, 18)
    ws["B2"] = (f"Deliveries {min(days):%d-%b-%Y} to {max(days):%d-%b-%Y}   |   built {datetime.now():%d-%b-%Y %H:%M}"
                if days else "")
    gen = [g for g in ledger.generated]
    if gen:
        ws["B2"].value = (ws["B2"].value or "") + "   |   includes " + ", ".join(
            f"{g['channel']} {g['date']:%d-%b} ({g['bales']:g} bales from stop orders)" for g in gen)
    ws["B2"].font = f(italic=True, color="595959")
    ws["B3"] = (f'="Prices now:  old hessian "&TEXT(PRICES!$B${PRICE_LAST},"0.00")&"   |   new hessian "'
                f'&TEXT(PRICES!$C${PRICE_LAST},"0.00")&"   |   paper "&TEXT(PRICES!$D${PRICE_LAST},"0.00")'
                f'&"   (totals per bale come from the AMOUNT on your stop orders; prices: data\\prices.csv)"')
    ws["B3"].font = f(True, NAVY, 10)

    # tiles sit in B, D, F, H, J, L, N (two merged columns each)
    tiles = [("STOP ORDER BALES", f"=SUM({SR('G')})", NUM, TEAL),
             ("DELIVERED", f"=SUM({DR('G')})", NUM, TEAL),
             ("CAPTURED", f"=SUM({DR('H')})", NUM, GREEN),
             ("HANGING (LEFT)", f"=SUM({DR('I')})", NUM, ORANGE),
             ("RECOVERY $", f"=SUM({DR('Q')})+SUM({DR('R')})", MONEY, GREEN),
             ("HANGING $", f"=SUM({DR('S')})+SUM({DR('T')})", MONEY, ORANGE),
             ("RECOVERY %", "=IFERROR(F6/D6,0)", PCT, NAVY)]
    for k, (label, formula, fmt, color) in enumerate(tiles):
        c0 = 2 + k * 2
        ws.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 1)
        ws.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + 1)
        a, b = ws.cell(5, c0, label), ws.cell(6, c0, formula)
        a.font, a.alignment = f(True, "FFFFFF", 9), Alignment(horizontal="center", vertical="center")
        b.font, b.alignment, b.number_format = f(True, color, 18), Alignment(horizontal="center", vertical="center"), fmt
        for col in (c0, c0 + 1):
            ws.cell(5, col).fill = fill(color)
            ws.cell(6, col).fill = fill(GREY)
            for rr in (5, 6):
                ws.cell(rr, col).border = BOX
    ws.row_dimensions[5].height, ws.row_dimensions[6].height = 20, 38

    def small_header(row, c0, titles, color=TEAL):
        for k, t in enumerate(titles):
            cell = ws.cell(row, c0 + k, t)
            cell.font, cell.fill, cell.border = f(True, "FFFFFF", 9), fill(color), BOX
            cell.alignment = Alignment(horizontal="center", wrap_text=True)

    ws["B8"] = "CAPTURED vs HANGING"
    ws["B8"].font = f(True, NAVY, 11)
    for i, (lab, val) in enumerate([("Captured", "=F6"), ("Hanging", "=H6")], 9):
        ws.cell(i, 2, lab)
        ws.cell(i, 3, val).number_format = NUM
    ws["B12"] = "BY CHANNEL"
    ws["B12"].font = f(True, NAVY, 11)
    small_header(13, 2, ["Channel", "Captured", "Hanging", "Delivered"])
    for i, ch in enumerate(["FTF", "OLD"], 14):
        ws.cell(i, 2, ch)
        ws.cell(i, 3, f'=SUMIFS({DR("H")},{DR("B")},B{i})')
        ws.cell(i, 4, f'=SUMIFS({DR("I")},{DR("B")},B{i})')
        ws.cell(i, 5, f'=SUMIFS({DR("G")},{DR("B")},B{i})')
    ws["B17"] = "HESSIANS vs PAPER"
    ws["B17"].font = f(True, NAVY, 11)
    small_header(18, 2, ["Item", "Avg $ / bale", "Recovery $", "Hanging $", "Bales captured"], PURPLE)
    ws.row_dimensions[18].height = 26
    for i, (lab, rc, hc) in enumerate([("Hessians", "Q", "S"), ("Paper", "R", "T")], 19):
        ws.cell(i, 2, lab)
        ws.cell(i, 4, f"=SUM({DR(rc)})").number_format = MONEY
        ws.cell(i, 5, f"=SUM({DR(hc)})").number_format = MONEY
        ws.cell(i, 6, "=$F$6").number_format = NUM
        ws.cell(i, 3, f"=IFERROR(D{i}/F{i},0)").number_format = "0.00"
    ws["B21"], ws["C21"] = "Total", "=IFERROR(D21/F21,0)"
    ws["C21"].number_format = "0.00"
    ws["D21"], ws["E21"], ws["F21"] = "=D19+D20", "=E19+E20", "=F19"
    ws["D21"].number_format = ws["E21"].number_format = MONEY
    ws["F21"].number_format = NUM
    for r in list(range(9, 11)) + [14, 15, 19, 20, 21]:
        for c in range(2, 7 if r >= 19 else 6):
            ws.cell(r, c).font = f(r == 21)
            ws.cell(r, c).border = BOX
            if c > 2 and ws.cell(r, c).number_format == "General":
                ws.cell(r, c).number_format = NUM

    ws["H8"] = "TOP 10 HANGING GROWERS"
    ws["H8"].font = f(True, ORANGE, 11)
    for c, t in [(8, "Grower no."), (9, "Name"), (11, "Coordinator"), (14, "Channel"), (15, "Left")]:
        ws.cell(9, c, t)
    for c in range(8, 16):
        ws.cell(9, c).fill = fill(ORANGE)
        ws.cell(9, c).font = f(True, "FFFFFF")
    for k in range(10):
        r, src = 10 + k, 2 + k
        if k < len(hang):
            ws.cell(r, 8, f"=HANGING!A{src}").number_format = "@"
            ws.cell(r, 9, f'=HANGING!B{src}&""')
            ws.cell(r, 11, f'=HANGING!C{src}&""')
            ws.cell(r, 14, f'=HANGING!D{src}&""')
            ws.cell(r, 15, f"=HANGING!F{src}").number_format = NUM
        for c in range(8, 16):
            ws.cell(r, c).font = f(size=9)
            ws.cell(r, c).border = BOX
    for rr in range(9, 20):
        ws.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=10)
        ws.merge_cells(start_row=rr, start_column=11, end_row=rr, end_column=13)

    # ---- OLD vs NEW hessian
    ws["H21"] = "OLD vs NEW HESSIAN"
    ws["H21"].font = f(True, NAVY, 11)
    for c, t in zip((8, 9, 10, 11, 12, 13, 14, 15), ["Type", "Hessian $", "Delivered", "Captured", "Hanging",
                                                       "Recovery $", "Hanging $", "Share of bales"]):
        cell = ws.cell(22, c, t)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF", 9), fill(PURPLE), BOX
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[22].height = 26
    for i, (typ, price) in enumerate([("OLD", f"=PRICES!$B${PRICE_LAST}"), ("NEW", f"=PRICES!$C${PRICE_LAST}")], 23):
        ws.cell(i, 8, typ)
        ws.cell(i, 9, price).number_format = "0.00"
        ws.cell(i, 10, f'=SUMIFS({DR("G")},{DR("M")},H{i})')
        ws.cell(i, 11, f'=SUMIFS({DR("H")},{DR("M")},H{i})')
        ws.cell(i, 12, f'=SUMIFS({DR("I")},{DR("M")},H{i})')
        ws.cell(i, 13, f'=SUMIFS({DR("Q")},{DR("M")},H{i})+SUMIFS({DR("R")},{DR("M")},H{i})').number_format = MONEY
        ws.cell(i, 14, f'=SUMIFS({DR("S")},{DR("M")},H{i})+SUMIFS({DR("T")},{DR("M")},H{i})').number_format = MONEY
        ws.cell(i, 15, f"=IFERROR(J{i}/J$25,0)").number_format = PCT
    ws["H25"] = "Total"
    for c in (10, 11, 12, 13, 14):
        ws.cell(25, c, f"=SUM({L(c)}23:{L(c)}24)")
    ws["M25"].number_format = ws["N25"].number_format = MONEY
    ws["O25"] = "=SUM(O23:O24)"
    ws["O25"].number_format = PCT
    for r in (23, 24, 25):
        for c in range(8, 16):
            ws.cell(r, c).font, ws.cell(r, c).border = f(r == 25, size=9), BOX
            if c in (10, 11, 12) and ws.cell(r, c).number_format == "General":
                ws.cell(r, c).number_format = NUM

    # ---- prices found on the stop orders (top 3)
    ws["B23"] = "PRICES ON THE STOP ORDERS ($ per bale)"
    ws["B23"].font = f(True, NAVY, 11)
    small_header(24, 2, ["Price", "Type", "Lines", "Bales"], PURPLE)
    for k in range(3):
        r = 25 + k
        if k < len(price_rows):
            src = PRICE_T2 + 1 + k
            ws.cell(r, 2, f"=PRICES!A{src}").number_format = "0.00"
            ws.cell(r, 3, f"=PRICES!B{src}")
            ws.cell(r, 4, f"=PRICES!C{src}").number_format = NUM
            ws.cell(r, 5, f"=PRICES!D{src}").number_format = NUM
        for c in range(2, 6):
            ws.cell(r, c).font, ws.cell(r, c).border = f(), BOX

    # ---- province x week (dropdown chooses the measure)
    pr0 = 30
    ws.cell(pr0, 2, "PROVINCE BY WEEK").font = f(True, NAVY, 11)
    ws.cell(pr0 + 1, 2, "Show:").font = f(True)
    ws.merge_cells(start_row=pr0 + 1, start_column=3, end_row=pr0 + 1, end_column=4)
    sel = ws.cell(pr0 + 1, 3, "DELIVERED")
    sel.font, sel.fill, sel.border = f(True, "0000FF"), fill("FFFF00"), BOX
    ws.cell(pr0 + 1, 4).border = BOX
    dv = DataValidation(type="list", formula1='"DELIVERED,CAPTURED,HANGING"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(sel)
    ws.cell(pr0 + 1, 5, "<- choose DELIVERED, CAPTURED or HANGING (bales); weeks start on Monday").font = f(
        italic=True, color="595959", size=9)
    hdr = pr0 + 2
    ws.cell(hdr, 2, "Province")
    for j, w in enumerate(weeks, 3):
        ws.cell(hdr, j, w).number_format = WEEK_FMT
    c_over = 3 + nw
    ws.cell(hdr, c_over, "OVERALL")
    for c in range(2, c_over + 1):
        cell = ws.cell(hdr, c)
        cell.font, cell.fill, cell.border = f(True, "FFFFFF"), fill(TEAL), BOX
        cell.alignment = Alignment(horizontal="center")
    S = f"$C${pr0 + 1}"

    def pick(extra):
        """SUMIFS of the measure chosen in the dropdown; `extra` = extra criteria text."""
        return (f'IF({S}="DELIVERED",SUMIFS({DR("G")},{DR("K")},$B{{r}}{extra}),'
                f'IF({S}="CAPTURED",SUMIFS({DR("H")},{DR("K")},$B{{r}}{extra}),'
                f'SUMIFS({DR("I")},{DR("K")},$B{{r}}{extra})))')
    for i, pv in enumerate(provinces, hdr + 1):
        ws.cell(i, 2, pv)
        for j in range(3, 3 + nw):
            ws.cell(i, j, "=" + pick(f",{DR('L')},{L(j)}${hdr}").format(r=i))
        ws.cell(i, c_over, "=" + pick("").format(r=i))
    ptot = hdr + npv + 1
    ws.cell(ptot, 2, "TOTAL")
    for j in range(3, c_over + 1):
        ws.cell(ptot, j, f"=SUM({L(j)}{hdr + 1}:{L(j)}{ptot - 1})")
    for r in range(hdr + 1, ptot + 1):
        for c in range(2, c_over + 1):
            ws.cell(r, c).font, ws.cell(r, c).border = f(r == ptot), BOX
            if c > 2:
                ws.cell(r, c).number_format = NUM
    for c in range(2, c_over + 1):
        if True:
            ws.cell(ptot, c).fill = fill("D9E1F2")
    if len(all_weeks) > nw:
        ws.cell(ptot + 1, 2, f"Only the last {nw} weeks are shown here; OVERALL covers all weeks. "
                             "See BY PROVINCE for every week.").font = f(italic=True, color="595959", size=9)

    def style(chart, title, w=16.5, h=8.5):
        chart.title = title
        chart.roundedCorners = False
        chart.width, chart.height = w, h
        if chart.legend:
            chart.legend.overlay = False
            chart.legend.position = "b"
        chart.title.overlay = False

    def colors(chart, cols):
        for s, c in zip(chart.series, cols):
            s.graphicalProperties.solidFill = c
            s.graphicalProperties.line.solidFill = c

    r0 = ptot + 4
    # chart 1: doughnut captured vs hanging
    ch1 = DoughnutChart()
    ch1.add_data(Reference(ws, min_col=3, min_row=9, max_row=10), titles_from_data=False)
    ch1.set_categories(Reference(ws, min_col=2, min_row=9, max_row=10))
    ch1.holeSize = 55
    ch1.dataLabels = DataLabelList()
    ch1.dataLabels.showPercent = True
    ch1.dataLabels.showVal = ch1.dataLabels.showCatName = ch1.dataLabels.showSerName = False
    ch1.dataLabels.showLeaderLines = False
    for idx, col in enumerate((GREEN, ORANGE)):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = col
        ch1.series[0].dPt.append(pt)
    style(ch1, "Captured vs Hanging (bales)", 8.5, 8.0)
    ws.add_chart(ch1, f"B{r0}")

    # chart 2: FTF vs OLD
    ch2 = BarChart()
    ch2.type, ch2.grouping = "col", "clustered"
    ch2.add_data(Reference(ws, min_col=3, max_col=4, min_row=13, max_row=15), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=2, min_row=14, max_row=15))
    colors(ch2, [GREEN, ORANGE])
    style(ch2, "FTF vs OLD COORD (bales)", 8.5, 8.0)
    ch2.x_axis.delete = ch2.y_axis.delete = False
    ws.add_chart(ch2, f"F{r0}")

    # chart 3: hessians vs paper ($)
    ch3 = BarChart()
    ch3.type, ch3.grouping = "col", "clustered"
    ch3.add_data(Reference(ws, min_col=4, max_col=5, min_row=18, max_row=20), titles_from_data=True)
    ch3.set_categories(Reference(ws, min_col=2, min_row=19, max_row=20))
    colors(ch3, [GREEN, ORANGE])
    style(ch3, "Hessians vs Paper ($)", 9.0, 8.0)
    ch3.x_axis.delete = ch3.y_axis.delete = False
    ws.add_chart(ch3, f"J{r0}")

    # chart 4: by coordinator (top 15)
    top = min(nc, 15)
    ch4 = BarChart()
    ch4.type, ch4.grouping, ch4.overlap = "bar", "stacked", 100
    ch4.add_data(Reference(ws_c, min_col=7, max_col=8, min_row=1, max_row=top + 1), titles_from_data=True)
    ch4.set_categories(Reference(ws_c, min_col=1, min_row=2, max_row=top + 1))
    ch4.x_axis.scaling.orientation = "maxMin"
    colors(ch4, [GREEN, ORANGE])
    style(ch4, f"Captured vs Hanging - top {top} coordinators (bales)", 21, 11.5)
    ch4.x_axis.delete = ch4.y_axis.delete = False
    ws.add_chart(ch4, f"B{r0 + 17}")

    # chart 5: province by week (follows the dropdown)
    ch5 = BarChart()
    ch5.type, ch5.grouping, ch5.overlap = "col", "stacked", 100
    ch5.add_data(Reference(ws, min_col=2, max_col=2 + nw, min_row=hdr + 1, max_row=hdr + npv),
                 from_rows=True, titles_from_data=True)
    ch5.set_categories(Reference(ws, min_col=3, max_col=2 + nw, min_row=hdr))
    style(ch5, "Province by week (measure chosen above)", 15.5, 11.5)
    ch5.x_axis.number_format = WEEK_FMT
    ch5.x_axis.delete = ch5.y_axis.delete = False
    ws.add_chart(ch5, f"L{r0 + 17}")

    # chart 6: by day
    ch6 = BarChart()
    ch6.type, ch6.grouping, ch6.overlap = "col", "stacked", 100
    ch6.add_data(Reference(ws_day, min_col=7, max_col=8, min_row=1, max_row=ndays + 1), titles_from_data=True)
    ch6.set_categories(Reference(ws_day, min_col=1, min_row=2, max_row=ndays + 1))
    colors(ch6, [GREEN, ORANGE])
    style(ch6, "Captured vs Hanging by day (bales)", 21.5, 8.5)
    ch6.x_axis.number_format = "dd-mmm"
    ch6.x_axis.delete = ch6.y_axis.delete = False
    ws.add_chart(ch6, f"B{r0 + 41}")

    ws.cell(r0 + 59, 2, "HANGING = delivered but not yet captured (LEFT). RECOVERY = captured bales x rate. "
                        "See the NOTES sheet for the rules.").font = f(italic=True, color="595959", size=9)

    # ------------------------------------------------------------ NOTES
    notes = [
        ("HOW TO READ THIS WORKBOOK", True),
        ("DELIVERED  = bales on the FTF and OLD COORD report lines (the receipts you collected).", False),
        ("CAPTURED   = bales of those lines whose stop order is captured (CAPTURED STOP ORDERS column + captures entered in the system).", False),
        ("HANGING / LEFT = delivered - captured, line by line (never below 0). It is carried forward day after day.", False),
        ("RECOVERY $ = captured bales x price per bale.  HANGING $ = hanging bales x price per bale.  Each bale = 1 hessian + 1 paper.", False),
        ("The price per bale is what your stop orders charged: AMOUNT / NO. OF BALES of the stop-order lines of the same grower and day "
         "(shown on the PRICES sheet and the DELIVERIES sheet). Nothing is taken from the program settings.", False),
        ("data\\prices.csv (one line per price change, with the date it starts) tells the system which lines are OLD or NEW hessian "
         "(the price the amount is closest to) and gives the paper price, so each amount splits into hessian and paper. "
         "When a price changes, add a line with its start date: older days keep their old price.", False),
        ("Lines marked 'made from stop orders' (DELIVERIES, SOURCE) were generated from a stop-order day that had no sheet "
         "in the FTF / OLD report yet: delivered = the stop-order bales until you confirm with the receipts.", False),
        ("STOP ORDER BALES = bales on the STOP ORDERS DOC sheets (MTRADE sheets included; scratch 'Sheet' tabs ignored).", False),
        ("A grower appears ONCE in LEDGER (all days added together).", False),
        ("", False),
        ("PROVINCE AND WEEK", True),
        ("A coordinator's province comes from the collection records (RECOVERY TRACK). Missing ones show as UNASSIGNED - "
         "add them in data\\coordinator_provinces.csv (they are listed on EXCEPTIONS).", False),
        ("Weeks start on Monday (the date shown is that Monday). On DASHBOARD choose DELIVERED / CAPTURED / HANGING in the yellow 'Show' cell.", False),
        ("", False),
        ("SHEETS", True),
        ("BY PROVINCE / BY COORDINATOR / BY DAY / LEDGER / HANGING: formulas over DELIVERIES and STOP_DATA.", False),
        ("BY COORDINATOR columns P-X (hessians / paper collected and recovered, $ balances) come from the collection records file.", False),
        ("EXCEPTIONS: report lines that look wrong (bad grower number, captured > delivered ...) and coordinators without a province. "
         "Lines with a bad grower number are NOT counted.", False),
        ("", False),
        ("SOURCE FILES", True),
        (", ".join(p.name for p in ledger.paths.values() if p), False),
        ("To refresh: run the system's 'Build dashboard' (it re-reads the files and the capture log).", False),
    ]
    ws_n.column_dimensions["A"].width = 150
    for i, (t, b) in enumerate(notes, 1):
        c = ws_n.cell(i, 1, t)
        c.font = f(b, NAVY if b else "000000", 12 if b else 10)
        c.alignment = Alignment(wrap_text=True, vertical="top")

    ws_d.page_setup.orientation = "landscape"
    ws_d.page_setup.fitToWidth, ws_d.page_setup.fitToHeight = 1, 0
    ws_d.sheet_properties.pageSetUpPr.fitToPage = True
    for sheet in wb.worksheets:
        sheet.sheet_properties.tabColor = {"DASHBOARD": NAVY, "HANGING": ORANGE, "EXCEPTIONS": RED,
                                           "BY PROVINCE": PURPLE}.get(sheet.title, TEAL)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return path
