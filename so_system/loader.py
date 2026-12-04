"""Reads the Excel workbooks (STOP ORDERS, FTF report, OLD COORD report, collection records).
Nothing here ever changes the original files."""
import fnmatch
import re
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

DATE_RE = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})")
PLAIN_DATE_RE = re.compile(r"^\s*\d{1,2}[-/.]\d{1,2}[-/.]\d{4}\s*$")
GROWER_RE = re.compile(r"^[A-Z]?\d{3,}[A-Z]?$")


# ---------------------------------------------------------------- formulas without stored results
_REF = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")


class FormulaReader:
    """A workbook saved by a program (not by Excel) keeps formulas but no stored results, so a cell such as
    '=25+12' or '=E3*4.85' reads as empty.  This works out such simple formulas (numbers, + - * /, cell
    references on the same sheet) so those lines are not lost."""

    def __init__(self, path):
        self.path = path
        self._wb = None
        self._grids = {}

    def _grid(self, sheet):
        if sheet not in self._grids:
            if self._wb is None:
                self._wb = load_workbook(self.path, read_only=True)
            ws = self._wb[sheet]
            self._grids[sheet] = {(r, c): v for r, row in enumerate(ws.iter_rows(values_only=True), 1)
                                  for c, v in enumerate(row, 1) if v is not None}
        return self._grids[sheet]

    def value(self, sheet, row, col, depth=0):
        raw = self._grid(sheet).get((row, col))
        if isinstance(raw, (int, float)) and not isinstance(raw, bool):
            return float(raw)
        if not (isinstance(raw, str) and raw.startswith("=")) or depth > 6:
            return None
        expr = raw[1:].strip()
        if re.search(r"[A-Za-z]{2,}\(|!|:|\"", expr):
            return None                                  # functions, other sheets, ranges: not handled

        def sub(m):
            v = self.value(sheet, int(m.group(2)), column_index_from_string(m.group(1)), depth + 1)
            return "0.0" if v is None else repr(v)
        expr = _REF.sub(sub, expr)
        if not re.fullmatch(r"[0-9eE+\-*/(). ]+", expr):
            return None
        try:
            return float(eval(expr, {"__builtins__": {}}, {}))
        except Exception:
            return None

    def close(self):
        if self._wb is not None:
            self._wb.close()


# ---------------------------------------------------------------- small helpers
_KIND_CACHE = {}


def detect_kind(path):
    """What is this workbook?  'stop' | 'ftf' | 'old' | 'records' | None  (judged by its contents)."""
    path = Path(path)
    st = path.stat()
    ck = (str(path), st.st_mtime, st.st_size)
    if ck in _KIND_CACHE:
        return _KIND_CACHE[ck]
    kind = None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        votes = {"stop": 0, "ftf": 0, "old": 0, "records": 0}
        for ws in wb.worksheets[:80]:
            if "RECOVERY TRACK" in ws.title.upper():
                votes["records"] += 1
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            for i, r in enumerate(ws.iter_rows(min_row=1, max_row=8, values_only=True)):
                t = " | ".join(str(c).upper() for c in r if c is not None)
                if "GROWER NO" not in t:
                    continue
                if "CREDIT" in t:
                    votes["stop"] += 1
                elif "FTF" in t:
                    votes["ftf"] += 1
                elif "CAPTURED" in t and "COORDINATOR" in t:
                    votes["old"] += 1
                break
        wb.close()
        best = max(votes, key=votes.get)
        kind = best if votes[best] else None
    except Exception:
        kind = None
    _KIND_CACHE[ck] = kind
    return kind


def find_documents(folder, patterns):
    """{'stop','ftf','old','records'} -> newest matching file in `folder` (or None)."""
    files = [p for p in Path(folder).glob("*.xlsx") if not p.name.startswith("~$")]
    found = {}
    for kind in ("stop", "ftf", "old", "records"):
        hits = [p for p in files if detect_kind(p) == kind]
        if not hits:                                   # fall back to the name pattern
            hits = [p for p in files if fnmatch.fnmatch(p.name.lower(), patterns[kind].lower())]
        found[kind] = max(hits, key=lambda p: p.stat().st_mtime) if hits else None
    return found


def parse_date(text):
    """First date inside `text` (DD-MM-YYYY, DD/MM/YYYY ...) or None."""
    if hasattr(text, "date") and callable(text.date):
        return text.date()
    m = DATE_RE.search(str(text or ""))
    if not m:
        return None
    d, mo, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000
    if not 2020 <= y <= 2100:              # "03-03-06" / "25-03-206" typos -> undated
        return None
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def norm_grower(value):
    """Grower numbers: '330061.0' -> '330061', '141457 A' -> '141457A'."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = re.sub(r"\s+", "", str(value)).upper()
    if s.endswith(".0"):
        s = s[:-2]
    return s if GROWER_RE.match(s) else None


def norm_credit(value):
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\s+", "", str(value)).upper()


def to_number(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return None


def _header(rows, needle="GROWER NO", look=8):
    """(row_index, [upper-case header texts]) of the first row containing `needle`."""
    for i, r in enumerate(rows[:look]):
        t = [str(c).strip().upper() if c is not None else "" for c in r]
        if any(needle in x for x in t):
            return i, t
    return None, None


def _col(headers, *keys, after=-1):
    for j, x in enumerate(headers):
        if j > after and any(k in x for k in keys):
            return j
    return None


# ---------------------------------------------------------------- stop orders
def load_stop_orders(path):
    """Returns (lines, layout).
    lines  = one dict per stop-order line: date, coordinator, creditor, grower, name, bales, sheet, row.
    layout = per sheet, the column numbers needed to write back (1-based)."""
    wb = load_workbook(path, data_only=True)
    fr = FormulaReader(path)
    out, layout = [], {}
    for order, ws in enumerate(wb.worksheets):
        if ws.sheet_state != "visible" or ws.title.strip().lower().startswith("sheet"):
            continue                                   # hidden / scratch sheets
        rows = list(ws.iter_rows(values_only=True))
        hi, hdr = _header(rows)
        if hi is None:
            continue
        c_g = _col(hdr, "GROWER NO")
        c_b = _col(hdr, "NO. OF BALES", "NO OF BALES")
        c_c = _col(hdr, "CREDIT")
        c_n = _col(hdr, "NAME", after=c_g)
        c_a = _col(hdr, "AMOUNT")
        if c_b is None:
            continue
        title_date = next((parse_date(c) for r in rows[:3] for c in r
                           if isinstance(c, str) and parse_date(c)), None)
        name_date = parse_date(ws.title)
        plain = PLAIN_DATE_RE.match(ws.title)
        sheet_date = name_date if plain else (title_date or name_date)
        alt_date = None if plain else (name_date if sheet_date == title_date else title_date)
        mtrade = "TRADE" in ws.title.upper() or "TARDE" in ws.title.upper() or ws.title.upper().startswith("M-")
        layout[ws.title] = {"header_row": hi + 1, "c_grower": c_g + 1, "c_bales": c_b + 1}
        coord = None
        for ri, r in enumerate(rows[hi + 1:], start=hi + 2):
            if r[0] is not None and str(r[0]).strip():
                coord = str(r[0]).strip()
            g, b = norm_grower(r[c_g]), to_number(r[c_b])
            if g and b is None and r[c_b] is None:
                b = fr.value(ws.title, ri, c_b + 1)
            if not g or not b:
                continue
            amount = to_number(r[c_a]) if c_a is not None else None
            if c_a is not None and amount is None and r[c_a] is None:
                amount = fr.value(ws.title, ri, c_a + 1)
            out.append({
                "date": sheet_date, "date_alt": alt_date, "sheet": ws.title, "sheet_order": order, "row": ri,
                "amount": amount,
                "note": str(r[c_a + 1]).strip() if c_a is not None and c_a + 1 < len(r)
                and isinstance(r[c_a + 1], str) else "",
                "coordinator": coord or "",
                "creditor": norm_credit(r[c_c]) if c_c is not None else None,
                "grower": g, "name": (r[c_n] if c_n is not None else None) or "",
                "bales": b, "mtrade": mtrade,
            })
    fr.close()
    return out, layout


# ---------------------------------------------------------------- FTF / OLD reports
def load_report(path, channel):
    """Delivery lines from an FTF or OLD COORD report.

    Returns (rows, layout, issues).
      layout[sheet] = column numbers needed to write back (1-based Excel numbers):
                      {'header_row','c_grower','c_deliv','c_capt'}
      issues        = lines that look wrong (bad grower number, captured > delivered ...)
    """
    wb = load_workbook(path, data_only=True)
    fr = FormulaReader(path)
    rows_out, layout, seen, issues = [], {}, {}, []
    for order, ws in enumerate(wb.worksheets):
        if ws.sheet_state != "visible":
            continue
        d = parse_date(ws.title) if PLAIN_DATE_RE.match(ws.title.split()[0] if ws.title.split() else "") else None
        if d is None:
            continue                                   # coordinator detail sheets etc.
        rows = list(ws.iter_rows(values_only=True))
        hi, hdr = _header(rows)
        if hi is None:
            continue
        c_g = _col(hdr, "GROWER NO")
        c_d = _col(hdr, "BALES DELIVERED")
        c_c = _col(hdr, "CAPTURED")
        c_co = _col(hdr, "COORDINATOR")
        c_n = _col(hdr, "FARMER NAME")
        if None in (c_g, c_d, c_c):
            continue
        layout[ws.title] = {"header_row": hi + 1, "c_grower": c_g + 1,
                            "c_deliv": c_d + 1, "c_capt": c_c + 1,
                            "c_coord": (c_co + 1) if c_co is not None else None,
                            "c_name": (c_n + 1) if c_n is not None else None}
        coord = None
        for ri, r in enumerate(rows[hi + 1:], start=hi + 2):
            if c_co is not None and r[c_co] is not None and str(r[c_co]).strip():
                coord = str(r[c_co]).strip()
            g = norm_grower(r[c_g])
            deliv, capt = to_number(r[c_d]), to_number(r[c_c])
            if g and deliv is None and r[c_d] is None:
                deliv = fr.value(ws.title, ri, c_d + 1)
            if g and capt is None and r[c_c] is None:
                capt = fr.value(ws.title, ri, c_c + 1)
            if not g:
                raw = r[c_g]
                if raw is not None and str(raw).strip() and (deliv or capt) \
                        and "TOTAL" not in str(raw).upper():
                    issues.append({"channel": channel, "sheet": ws.title, "row": ri,
                                   "grower": str(raw).strip(), "delivered": deliv or 0.0,
                                   "captured": capt or 0.0,
                                   "problem": "Grower number looks wrong - line is NOT counted"})
                continue
            if not deliv and not capt:
                continue
            deliv = deliv or 0.0
            capt = capt or 0.0
            if capt > deliv:
                issues.append({"channel": channel, "sheet": ws.title, "row": ri, "grower": g,
                               "delivered": deliv, "captured": capt,
                               "problem": "Captured is MORE than delivered"})
            elif capt != int(capt) or deliv != int(deliv):
                issues.append({"channel": channel, "sheet": ws.title, "row": ri, "grower": g,
                               "delivered": deliv, "captured": capt,
                               "problem": "Bales are not a whole number"})
            k = (ws.title, g, deliv)
            seen[k] = seen.get(k, 0) + 1
            rows_out.append({
                "key": f"{channel}|{ws.title}|{g}|{deliv:g}|{seen[k]}",
                "channel": channel, "sheet": ws.title, "sheet_order": order, "row": ri,
                "date": d, "coordinator_raw": coord or "", "grower": g,
                "name": (r[c_n] if c_n is not None else None) or "",
                "delivered": deliv, "captured_orig": capt,
            })
    fr.close()
    return rows_out, layout, issues


def load_prices(path):
    """data/prices.csv -> [{'from': date, 'old_h', 'new_h', 'paper'}] sorted by date.
    One line per price change:  from_date, old_hessian, new_hessian, paper   (lines starting with # ignored)."""
    import csv
    out = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for n, row in enumerate(csv.reader(f), 1):
            if not row or not row[0].strip() or row[0].lstrip().startswith("#"):
                continue
            if row[0].strip().lower() in ("from_date", "from", "date"):
                continue                                           # header line
            d = parse_date(row[0])
            nums = [to_number(x) for x in row[1:4]]
            if d is None or len(nums) < 3 or any(x is None for x in nums):
                raise ValueError(f"prices.csv line {n}: use  DD-MM-YYYY, old hessian, new hessian, paper  "
                                 f"(for example 01-03-2026,3.50,4.00,1.35)")
            out.append({"from": d, "old_h": nums[0], "new_h": nums[1], "paper": nums[2]})
    if not out:
        raise ValueError("prices.csv has no price line.")
    return sorted(out, key=lambda x: x["from"])


def report_sheets(path):
    """{sheet title: {'date': date, 'blank': bool}} for every visible plain-date sheet of a report.
    'blank' = the sheet exists but has no table yet (e.g. an empty 02-04-2026 tab)."""
    wb = load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        head = ws.title.split()[0] if ws.title.split() else ""
        d = parse_date(ws.title) if PLAIN_DATE_RE.match(head) else None
        if d is None:
            continue
        last_row = ws.max_row                       # read before iter_rows() widens the sheet
        rows = list(ws.iter_rows(min_row=1, max_row=8, values_only=True))
        hi, _ = _header(list(rows))
        out[ws.title] = {"date": d, "blank": hi is None and last_row <= 3}
    return out


# ---------------------------------------------------------------- collection records (optional)
def load_records(path):
    """Per-coordinator collected value / recovery / balance from RECOVERY TRACK (optional)."""
    try:
        wb = load_workbook(path, data_only=True)
    except Exception:
        return []
    ws = next((w for w in wb.worksheets if "RECOVERY" in w.title.upper()), None)
    if ws is None:
        return []
    rows = list(ws.iter_rows(values_only=True))
    hi, hdr = _header(rows, "NAME", 6)
    if hi is None:
        return []
    c_n = _col(hdr, "NAME")
    c_v = _col(hdr, "TOTAL VALUE")
    c_r = _col(hdr, "RECOVERY")
    c_b = _col(hdr, "BALANCE")
    c_p = _col(hdr, "PROVINCE")
    c_hc = _col(hdr, "HESSIAN COLLECTED")
    c_pc = _col(hdr, "PAPER COLLECTED")
    c_hr = _col(hdr, "HESSIAN RECOVERED")
    c_pr = _col(hdr, "PAPER RECOVERED")
    out = []
    for r in rows[hi + 1:]:
        if not r[c_n] or not str(r[c_n]).strip():
            continue
        v = to_number(r[c_v]) if c_v is not None else None
        if v is None:
            continue
        out.append({"name": str(r[c_n]).strip(),
                    "province": (r[c_p] if c_p is not None else "") or "",
                    "collected": v,
                    "recovered": to_number(r[c_r]) if c_r is not None else 0.0,
                    "balance": to_number(r[c_b]) if c_b is not None else 0.0,
                    "hess_collected": (to_number(r[c_hc]) if c_hc is not None else 0.0) or 0.0,
                    "paper_collected": (to_number(r[c_pc]) if c_pc is not None else 0.0) or 0.0,
                    "hess_recovered": (to_number(r[c_hr]) if c_hr is not None else 0.0) or 0.0,
                    "paper_recovered": (to_number(r[c_pr]) if c_pr is not None else 0.0) or 0.0})
    return out
