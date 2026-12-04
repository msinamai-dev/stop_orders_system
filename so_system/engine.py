"""The brain: reads the files, checks a grower, captures bales, keeps the ledger.

Rules (see README):
  * Every FTF / OLD COORD report line is a delivery:  delivered bales, captured bales.
    LEFT (hanging) = delivered - captured.
  * CHECK  (creditor, grower, bales): add up the grower's LEFT bales over ALL days from
    day one up to today (e.g. 4 on one day + 6 on another ...).
        enough bales found  -> DONE      (captured oldest day first)
        not enough          -> GROWER NOT FOUND, RECHECK AND TRY AGAIN (nothing is captured)
        already all captured-> ALREADY CAPTURED
        same entry twice    -> DUPLICATE
  * If only part of what is left is captured (7 left, 2 captured) the rest stays
    highlighted as LEFT and the next capture starts from it.
"""
import csv
import json
import shutil
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

import config
from . import loader
from .names import NameResolver, load_alias_file, load_pair_file

LOG_FIELDS = ["timestamp", "entry_date", "creditor", "grower", "bales",
              "status", "coordinator", "allocations"]


def fmt_date(d):
    return d.strftime("%d-%m-%Y") if d else "no date"


def week_start(d):
    """Monday of the week that contains `d`."""
    return d - timedelta(days=d.weekday())


def fmt_n(x):
    return f"{x:g}" if x is not None else "0"


@dataclass
class Allocation:
    key: str
    channel: str
    sheet: str
    date: date
    coordinator: str
    grower: str
    name: str
    delivered: float
    captured_before: float
    take: float

    @property
    def left_after(self):
        return max(self.delivered - self.captured_before - self.take, 0.0)


@dataclass
class Result:
    status: str                       # DONE | GROWER NOT FOUND, RECHECK AND TRY AGAIN | ALREADY CAPTURED | DUPLICATE | INVALID
    headline: str
    grower: str = ""
    creditor: str = ""
    coordinator: str = ""
    requested: float = 0.0
    found_left: float = 0.0           # LEFT bales found for the grower over all days
    captured_now: float = 0.0
    left_after: float = 0.0
    allocations: list = field(default_factory=list)
    breakdown: list = field(default_factory=list)   # [(date, channel, coordinator, delivered, captured, left)]
    lines: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    committed: bool = False

    @property
    def partial(self):
        return self.status == "DONE" and self.left_after > 0


class Ledger:
    def __init__(self, data_dir=None, output_dir=None, state_dir=None):
        self.data_dir = Path(data_dir or config.DATA_DIR)
        self.output_dir = Path(output_dir or config.OUTPUT_DIR)
        self.state_dir = Path(state_dir or config.STATE_DIR)
        for d in (self.output_dir, self.state_dir):
            d.mkdir(parents=True, exist_ok=True)
        self.log_path = self.state_dir / "entries_log.csv"
        self.reload()

    # ------------------------------------------------------------------ loading
    def reload(self):
        self.paths = loader.find_documents(self.data_dir, config.FILE_PATTERNS)
        missing = [k for k in ("stop", "ftf", "old") if not self.paths[k]]
        if missing:
            names = {"stop": "STOP ORDERS", "ftf": "FTF report", "old": "OLD COORD report"}
            raise FileNotFoundError(
                "Cannot find the Excel file(s) for: " + ", ".join(names[m] for m in missing) +
                f"\nPut them in: {self.data_dir}")
        pf = self.data_dir / "prices.csv"
        self.prices = loader.load_prices(pf) if pf.exists() else [
            {"from": date.min, "old_h": config.HESSIAN_OLD, "new_h": config.HESSIAN_NEW, "paper": config.PAPER}]
        stop, stop_layout = loader.load_stop_orders(self.paths["stop"])
        self.stop_layout = stop_layout
        self.report_sheets = {"FTF": loader.report_sheets(self.paths["ftf"]),
                              "OLD": loader.report_sheets(self.paths["old"])}
        ftf, lay_f, iss_f = loader.load_report(self.paths["ftf"], "FTF")
        old, lay_o, iss_o = loader.load_report(self.paths["old"], "OLD")
        self.issues = iss_f + iss_o
        for st in stop:
            if st["bales"] != int(st["bales"]):
                self.issues.append({"channel": "STOP", "sheet": st["sheet"], "row": "",
                                    "grower": st["grower"], "delivered": st["bales"], "captured": 0.0,
                                    "problem": "Stop order bales are not a whole number"})
        records = loader.load_records(self.paths["records"]) if self.paths["records"] else []

        counts = Counter(r["coordinator_raw"] for r in ftf + old)
        counts.update(r["coordinator"] for r in stop)
        counts.update(r["name"] for r in records)
        aliases = dict(config.COORDINATOR_ALIASES)
        aliases.update(load_alias_file(self.data_dir / "coordinator_aliases.csv"))
        self.resolver = NameResolver(counts.items(), config.NAME_MATCH_THRESHOLD, aliases)

        for r in ftf + old:
            r["coordinator"] = self.resolver.canon(r["coordinator_raw"]) or "(NO COORDINATOR)"
            r["captured"] = r["captured_orig"]
            r["generated"] = False
        for r in stop:
            r["coordinator_canon"] = self.resolver.canon(r["coordinator"]) or "(NO COORDINATOR)"
        # MTRADE sheets: when the title date and the name date disagree, keep the one that is a real report day
        known = {r["date"] for r in ftf + old}
        for rs in self.report_sheets.values():
            known |= {i["date"] for i in rs.values()}
        for st in stop:
            alt = st.get("date_alt")
            if alt and st["date"] not in known and alt in known:
                st["date"], st["date_alt"] = alt, st["date"]
        for st in stop:
            self._price_stop_line(st)

        # which channel (FTF / OLD) each coordinator belongs to
        votes = defaultdict(Counter)
        for r in ftf + old:
            votes[r["coordinator"]][r["channel"]] += r["delivered"]
        self.channel_of = {c: v.most_common(1)[0][0] for c, v in votes.items()
                           if c != "(NO COORDINATOR)"}
        for name, ch in load_pair_file(self.data_dir / "coordinator_channels.csv"):
            if ch.strip().upper() in ("FTF", "OLD"):
                self.channel_of[self.resolver.canon(name)] = ch.strip().upper()

        # a stop-order day with no sheet yet in the FTF / OLD report -> make its lines now
        self.generated, self.unassigned_stop = [], Counter()
        lay_all = {"FTF": lay_f, "OLD": lay_o}
        names = {}                                            # best known name of each grower
        for r in ftf + old:
            if str(r["name"]).strip():
                names[r["grower"]] = str(r["name"]).strip()
        for st in sorted(stop, key=lambda x: (x["date"] is None, x["date"] or date.min)):
            if str(st["name"]).strip():
                names[st["grower"]] = str(st["name"]).strip()
        made = self._generate_daily(stop, lay_all, names)
        ftf += [r for r in made if r["channel"] == "FTF"]
        old += [r for r in made if r["channel"] == "OLD"]
        self.layout = lay_all

        # price of every delivery line = what the stop-order lines of the same grower and day charged
        # (amount / bales); the paper part comes from data/prices.csv, the rest is hessian
        def acc():
            return {"charge": 0.0, "bales": 0.0, "cls": Counter()}
        by_gd, by_g = defaultdict(acc), defaultdict(acc)
        for st in stop:
            for e in (by_gd[(st["grower"], st["date"])], by_g[st["grower"]]):
                e["charge"] += st["charge"]
                e["bales"] += st["bales"]
                e["cls"][st["price_class"]] += st["bales"]
        for r in ftf + old:
            pr = self.price_at(r["date"])
            e = by_gd.get((r["grower"], r["date"]))
            if not e or e["bales"] <= 0:
                e = by_g.get(r["grower"])
            if e and e["bales"] > 0:
                price, cls = e["charge"] / e["bales"], e["cls"].most_common(1)[0][0]
            else:
                price, cls = pr["old_h"] + pr["paper"], "OLD"
            hessian_only = price <= max(pr["old_h"], pr["new_h"]) + 0.05       # e.g. 3.50 or 4.00 a bale
            r["price_class"], r["price_per_bale"] = cls, price
            r["paper_price"] = 0.0 if hessian_only else pr["paper"]

        self.deliveries = sorted(ftf + old, key=lambda r: (r["date"], r["channel"], r["row"]))
        self.by_key = {r["key"]: r for r in self.deliveries}
        self.stop_orders = stop

        # credit number -> coordinator (the most common spelling group wins)
        votes = defaultdict(Counter)
        for r in stop:
            if r["creditor"] and r["coordinator"]:
                votes[r["creditor"]][r["coordinator_canon"]] += 1
        self.cred_map = {c: v.most_common(1)[0][0] for c, v in votes.items()}

        # collection records matched to coordinators
        rec_keys = ("collected", "recovered", "balance", "hess_collected", "hess_recovered",
                    "paper_collected", "paper_recovered")
        self.records = defaultdict(lambda: {k: 0.0 for k in rec_keys})
        for rec in records:
            c = self.resolver.match_existing(rec["name"])
            if c:
                for k in rec_keys:
                    self.records[c][k] += rec[k] or 0.0

        # province of each coordinator: from the collection records, then data/coordinator_provinces.csv
        self.province = {}
        for rec in records:
            c = self.resolver.match_existing(rec["name"])
            if c and str(rec["province"]).strip():
                self.province[c] = str(rec["province"]).strip().upper()
        for name, prov in load_pair_file(self.data_dir / "coordinator_provinces.csv"):
            self.province[self.resolver.canon(name)] = prov.strip().upper()
        self.creditors_of = defaultdict(list)
        for cred, coord in sorted(self.cred_map.items()):
            self.creditors_of[coord].append(cred)

        self.entries = self._read_log()
        self._replay()
        self.unmatched_entries = self._count_unmatched()

    # ------------------------------------------------------------------ log
    def _read_log(self):
        if not self.log_path.exists():
            return []
        with open(self.log_path, newline="", encoding="utf-8") as f:
            return list(csv.DictReader(f))

    def _write_log(self):
        with open(self.log_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=LOG_FIELDS)
            w.writeheader()
            w.writerows(self.entries)

    def price_at(self, d):
        """The price line of data/prices.csv in force on day `d` (the latest one dated on or before it)."""
        chosen = self.prices[0]
        for row in self.prices:
            if d is None or row["from"] <= d:
                chosen = row
        return chosen

    def _price_stop_line(self, st):
        """Sets price_class (OLD / NEW hessian), charge and price_per_bale on one stop-order line.
        The charge is the AMOUNT written on the form; the class is whichever price it is closest to."""
        pr = self.price_at(st["date"])
        old_total, new_total = pr["old_h"] + pr["paper"], pr["new_h"] + pr["paper"]
        amount, bales = st.get("amount"), st["bales"]
        cls = "NEW" if "NEW" in (st.get("note") or "").upper() else None
        if amount and bales and amount > 0:
            per_bale = amount / bales
            if cls is None:
                cls = min((abs(per_bale - old_total), "OLD"), (abs(per_bale - new_total), "NEW"),
                          (abs(per_bale - pr["old_h"]), "OLD"), (abs(per_bale - pr["new_h"]), "NEW"))[1]
            st["charge"] = amount
        else:
            cls = cls or "OLD"
            st["charge"] = bales * (new_total if cls == "NEW" else old_total)
        st["price_class"] = cls
        st["price_per_bale"] = st["charge"] / bales if bales else 0.0

    def stop_price_table(self):
        """The prices found on the stop orders: [{price, lines, bales, first, last, type}] biggest first."""
        agg = {}
        for st in self.stop_orders:
            k = round(st["price_per_bale"], 2)
            a = agg.setdefault(k, {"price": k, "lines": 0, "bales": 0.0, "first": None, "last": None,
                                   "cls": Counter()})
            a["lines"] += 1
            a["bales"] += st["bales"]
            a["cls"][st["price_class"]] += st["bales"]
            if st["date"]:
                a["first"] = min(filter(None, [a["first"], st["date"]]))
                a["last"] = max(filter(None, [a["last"], st["date"]]))
        out = sorted(agg.values(), key=lambda a: -a["bales"])
        for a in out:
            a["type"] = a["cls"].most_common(1)[0][0]
        return out

    def price_summary(self):
        latest = self.prices[-1]
        return (f"Prices (data\\prices.csv, from {fmt_date(latest['from']) if latest['from'] != date.min else 'day one'}): "
                f"old hessian {latest['old_h']:.2f} | new hessian {latest['new_h']:.2f} | paper {latest['paper']:.2f}")

    def _generate_daily(self, stop, lay_all, names):
        """For every stop-order day that has no sheet in the FTF / OLD report (or only an empty tab),
        make that day's lines: the stop-order lines of the coordinators that belong to the channel."""
        have, blank = {"FTF": {}, "OLD": {}}, {"FTF": {}, "OLD": {}}
        for ch, sheets in self.report_sheets.items():
            for title, info in sheets.items():
                (blank if info["blank"] else have)[ch][info["date"]] = title
        todo = defaultdict(lambda: defaultdict(dict))        # (channel, date) -> coordinator -> grower -> line
        for st in sorted(stop, key=lambda x: (x["date"] is None, x["date"] or date.min,
                                              x["sheet_order"], x["row"])):
            c = st["coordinator_canon"]
            if st["date"] is None:
                self.unassigned_stop["(no date)"] += st["bales"]
                continue
            ch = self.channel_of.get(c)
            if not ch:
                self.unassigned_stop[c] += st["bales"]
                continue
            if st["date"] in have[ch]:
                continue                                      # that day already has its sheet
            line = todo[(ch, st["date"])][c].setdefault(st["grower"], {"name": st["name"], "bales": 0.0})
            line["bales"] += st["bales"]                      # the same grower is never listed twice
        made = []
        for (ch, d) in sorted(todo, key=lambda k: (k[1], k[0])):
            lay_src = lay_all[ch]
            dated = [(self.report_sheets[ch][t]["date"], t) for t in lay_src if t in self.report_sheets[ch]]
            if not dated:
                continue
            tmpl_title = max(dated)[1]
            layout = dict(lay_src[tmpl_title])
            title = blank[ch].get(d) or d.strftime("%d-%m-%Y")
            layout.update({"generated": True, "template": tmpl_title, "date": d,
                           "replace_blank": d in blank[ch]})
            lay_all[ch][title] = layout
            row, order, n_lines, bales = layout["header_row"] + 1, 10_000 + len(self.generated), 0, 0.0
            for coord, growers in todo[(ch, d)].items():
                for g, ln in growers.items():
                    made.append({
                        "key": f"{ch}|{title}|{g}|{ln['bales']:g}|1", "channel": ch, "sheet": title,
                        "sheet_order": order, "row": row, "date": d, "coordinator_raw": coord,
                        "coordinator": coord, "grower": g, "name": ln["name"] or names.get(g, ""),
                        "delivered": ln["bales"],
                        "captured_orig": 0.0, "captured": 0.0, "generated": True})
                    row += 1
                    n_lines += 1
                    bales += ln["bales"]
            self.generated.append({"channel": ch, "sheet": title, "date": d, "lines": n_lines,
                                   "bales": bales, "coordinators": len(todo[(ch, d)]),
                                   "filled_blank": d in blank[ch]})
        return made

    def generation_notes(self):
        """Plain-language lines about sheets made from the stop orders (shown after Reload / Export)."""
        out = []
        for g in self.generated:
            what = "empty tab filled" if g["filled_blank"] else "new sheet"
            out.append(f"{g['channel']} {g['sheet']}: {what} from the stop orders - {g['lines']} line(s), "
                       f"{fmt_n(g['bales'])} bales, {g['coordinators']} coordinator(s)")
        for who, bales in sorted(self.unassigned_stop.items()):
            if who == "(no date)":
                out.append(f"{fmt_n(bales)} stop-order bales have no date, so no sheet was made for them")
            elif who in ("(NO COORDINATOR)", ""):
                out.append(f"{fmt_n(bales)} stop-order bales have no coordinator name, so they were not placed "
                           f"in an FTF / OLD sheet")
            else:
                out.append(f"{who or '(no coordinator)'}: {fmt_n(bales)} stop-order bales not placed - "
                           f"unknown channel (add the coordinator to data\\coordinator_channels.csv)")
        return out

    def _count_unmatched(self):
        """Logged captures whose report line no longer exists in the files now in the data folder."""
        n = 0
        for e in self.entries:
            if any(a["key"] not in self.by_key for a in json.loads(e["allocations"] or "[]")):
                n += 1
        return n

    def province_of(self, coordinator):
        return self.province.get(coordinator, "UNASSIGNED")

    def provinces(self):
        found = {self.province_of(r["coordinator"]) for r in self.deliveries}
        return sorted(found - {"UNASSIGNED"}) + (["UNASSIGNED"] if "UNASSIGNED" in found else [])

    def weeks(self):
        """Monday dates of every week that has deliveries."""
        return sorted({week_start(r["date"]) for r in self.deliveries})

    def coordinators_without_province(self):
        return sorted({r["coordinator"] for r in self.deliveries
                       if self.province_of(r["coordinator"]) == "UNASSIGNED"
                       and r["coordinator"] != "(NO COORDINATOR)"})

    def files_summary(self):
        """One line per document in use (shown after Reload)."""
        label = {"stop": "STOP ORDERS", "ftf": "FTF report", "old": "OLD COORD report",
                 "records": "Collection records"}
        out = []
        for k in ("stop", "ftf", "old", "records"):
            p = self.paths.get(k)
            out.append(f"{label[k]}: " + (f"{p.name}  ({datetime.fromtimestamp(p.stat().st_mtime):%d-%m-%Y %H:%M})"
                                          if p else "GROWER NOT FOUND, RECHECK AND TRY AGAIN (optional)" if k == "records" else "GROWER NOT FOUND, RECHECK AND TRY AGAIN"))
        out.append(self.price_summary())
        return out

    def add_documents(self, files):
        """Copy Excel files into the data folder (same file names).  Returns [(name, kind)]."""
        done = []
        for f in files:
            src = Path(f)
            dst = self.data_dir / src.name
            if src.resolve() != dst.resolve():
                shutil.copyfile(src, dst)             # new modified time -> counts as the newest
            done.append((src.name, loader.detect_kind(dst)))
        return done

    def _replay(self):
        """captured = the value in the file, or the value a logged capture set - whichever is higher
        (so using an exported, already-updated file as your new original never double counts)."""
        for r in self.deliveries:
            r["captured"] = r["captured_orig"]
        for e in self.entries:
            for a in json.loads(e["allocations"] or "[]"):
                row = self.by_key.get(a["key"])
                if row:
                    row["captured"] = max(row["captured"], a["final"])

    def _rows_for(self, grower, on_date):
        start = config.START_DATE
        return [r for r in self.deliveries
                if r["grower"] == grower and r["date"] <= on_date and (not start or r["date"] >= start)]

    @staticmethod
    def _left(r):
        return max(r["delivered"] - r["captured"], 0.0)

    def check(self, creditor, grower, bales, on_date=None):
        on_date = on_date or date.today()
        g = loader.norm_grower(grower)
        cred = loader.norm_credit(creditor)
        try:
            n = float(str(bales).replace(",", "").strip())
        except ValueError:
            n = 0.0
        if not g:
            return Result("INVALID", "CHECK THE GROWER NUMBER",
                          lines=["Grower number must look like 111001 or 100111A."])
        if n <= 0:
            return Result("INVALID", "CHECK THE NUMBER OF BALES", grower=g,
                          lines=["Number of bales must be more than 0."])
        res = Result("", "", grower=g, creditor=cred or "", requested=n)

        # same entry twice?
        for e in self.entries:
            if (e["entry_date"] == on_date.isoformat() and e["grower"] == g
                    and e["creditor"] == (cred or "") and float(e["bales"]) == n
                    and e["status"] == "DONE"):
                res.status = "DUPLICATE"
                res.headline = "ALREADY ENTERED - NOT REPEATED"
                res.lines = [f"Grower {g}: {fmt_n(n)} bales were already captured on "
                             f"{fmt_date(on_date)} (entered {e['timestamp']}). Nothing was added again."]
                return res

        rows = self._rows_for(g, on_date)
        if not cred:
            res.warnings.append("No creditor number given - coordinator not verified.")
        else:
            coord = self.cred_map.get(cred)
            res.coordinator = coord or ""
            if not coord:
                res.warnings.append(f"Creditor {cred} is not in the STOP ORDERS file - coordinator not verified.")
            elif rows:
                mine = [r for r in rows if r["coordinator"] == coord]
                if mine:
                    rows = mine
                else:
                    others = ", ".join(sorted({r["coordinator"] for r in rows}))
                    res.warnings.append(f"Creditor {cred} belongs to {coord}, but grower {g} "
                                        f"is listed under {others}. Using those lines.")
        if not rows:
            res.status = "GROWER NOT FOUND, RECHECK AND TRY AGAIN"
            res.headline = "GROWER NOT FOUND, RECHECK AND TRY AGAIN"
            res.lines = [f"Grower {g} is not in the FTF or OLD COORD reports "
                         f"(day one to {fmt_date(on_date)})."]
            so = [s for s in self.stop_orders if s["grower"] == g]
            if so:
                tot = sum(s["bales"] for s in so)
                res.lines.append(f"It IS in the stop orders ({fmt_n(tot)} bales on "
                                 f"{', '.join(sorted({fmt_date(s['date']) for s in so}))}) "
                                 f"- add the delivery to the FTF or OLD COORD report first.")
            return res

        res.breakdown = [(r["date"], r["channel"], r["coordinator"], r["delivered"],
                          r["captured"], self._left(r)) for r in rows]
        open_rows = [r for r in rows if self._left(r) > 0]
        res.found_left = sum(self._left(r) for r in open_rows)

        if res.found_left == 0:
            res.status = "ALREADY CAPTURED"
            res.headline = "ALREADY CAPTURED"
            tot = sum(r["delivered"] for r in rows)
            res.lines = [f"All {fmt_n(tot)} delivered bales of grower {g} are already captured "
                         f"({self._days(rows, 'captured')})."]
            return res

        if n > res.found_left + 1e-9:
            res.status = "GROWER NOT FOUND, RECHECK AND TRY AGAIN"
            res.headline = "GROWER NOT FOUND, RECHECK AND TRY AGAIN"
            res.lines = [f"You entered {fmt_n(n)} bales for grower {g}, but only "
                         f"{fmt_n(res.found_left)} not-yet-captured bales were found "
                         f"over all days: {self._days(open_rows, 'left')}.",
                         f"{fmt_n(n - res.found_left)} bale(s) GROWER NOT FOUND, RECHECK AND TRY AGAIN. Nothing was captured."]
            return res

        # enough found: take the oldest days first
        remaining = n
        for r in open_rows:
            if remaining <= 0:
                break
            take = min(self._left(r), remaining)
            res.allocations.append(Allocation(r["key"], r["channel"], r["sheet"], r["date"],
                                              r["coordinator"], g, r["name"], r["delivered"],
                                              r["captured"], take))
            remaining -= take
        res.status = "DONE"
        res.captured_now = n
        res.left_after = res.found_left - n
        parts = [f"{fmt_n(a.take)} on {fmt_date(a.date)} ({a.channel})" for a in res.allocations]
        res.headline = "DONE"
        res.lines = [f"{fmt_n(n)} bales found for grower {g}: " + ", ".join(parts) + "."]
        if res.left_after > 0:
            res.headline = f"DONE - {fmt_n(n)} captured, {fmt_n(res.left_after)} LEFT"
            res.lines.append(f"{fmt_n(res.left_after)} bale(s) of this grower are still LEFT "
                             f"(highlighted). The next capture starts from them.")
        return res

    @staticmethod
    def _days(rows, what):
        out = []
        for r in rows:
            v = max(r["delivered"] - r["captured"], 0.0) if what == "left" else r["captured"]
            out.append(f"{fmt_n(v)} on {fmt_date(r['date'])} ({r['channel']})")
        return ", ".join(out)

    # ------------------------------------------------------------------ capture / undo
    def capture(self, creditor, grower, bales, on_date=None):
        on_date = on_date or date.today()
        res = self.check(creditor, grower, bales, on_date)
        if res.status != "DONE":
            return res
        allocs = []
        for a in res.allocations:
            row = self.by_key[a.key]
            row["captured"] = a.captured_before + a.take
            allocs.append({"key": a.key, "take": a.take, "final": row["captured"]})
        self.entries.append({
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "entry_date": on_date.isoformat(), "creditor": res.creditor, "grower": res.grower,
            "bales": f"{res.requested:g}", "status": "DONE", "coordinator": res.coordinator,
            "allocations": json.dumps(allocs)})
        self._write_log()
        res.committed = True
        return res

    def undo_last(self):
        if not self.entries:
            return None
        gone = self.entries.pop()
        self._write_log()
        self._replay()
        return gone

    def stop_line_status(self):
        """For every stop-order line: how many bales are captured / left.

        Each grower's captured bales (from the FTF + OLD reports) are given to that grower's
        stop-order lines oldest first.  Returns {(sheet, row): (captured, left, in_reports)}."""
        cap, seen = defaultdict(float), set()
        for r in self.deliveries:
            cap[r["grower"]] += r["captured"]
            seen.add(r["grower"])
        lines = sorted(self.stop_orders, key=lambda x: (x["date"] is None, x["date"] or date.min,
                                                        x["sheet_order"], x["row"]))
        out = {}
        for s in lines:
            g = s["grower"]
            take = min(s["bales"], cap[g])
            cap[g] -= take
            out[(s["sheet"], s["row"])] = (take, s["bales"] - take, g in seen)
        return out

    # ------------------------------------------------------------------ summaries
    def grower_summary(self, grower):
        g = loader.norm_grower(grower)
        rows = [r for r in self.deliveries if r["grower"] == g]
        stops = [s for s in self.stop_orders if s["grower"] == g]
        return {"grower": g, "rows": rows, "stop_orders": stops,
                "stop_bales": sum(s["bales"] for s in stops),
                "delivered": sum(r["delivered"] for r in rows),
                "captured": sum(r["captured"] for r in rows),
                "left": sum(self._left(r) for r in rows)}

    def ledger_rows(self):
        """One line per grower (a grower is never listed twice)."""
        agg = {}
        for r in self.deliveries:
            a = agg.setdefault(r["grower"], {"grower": r["grower"], "name": "", "coords": [],
                                             "channels": set(), "delivered": 0.0, "captured": 0.0,
                                             "left": 0.0, "stop": 0.0, "first": None, "last": None})
            a["delivered"] += r["delivered"]
            a["captured"] += r["captured"]
            a["left"] += self._left(r)
            a["channels"].add(r["channel"])
            if r["coordinator"] not in a["coords"]:
                a["coords"].append(r["coordinator"])
            if str(r["name"]).strip():
                a["name"] = str(r["name"]).strip()
            a["first"] = min(filter(None, [a["first"], r["date"]]))
            a["last"] = max(filter(None, [a["last"], r["date"]]))
        for s in self.stop_orders:
            a = agg.setdefault(s["grower"], {"grower": s["grower"], "name": "", "coords": [],
                                             "channels": set(), "delivered": 0.0, "captured": 0.0,
                                             "left": 0.0, "stop": 0.0, "first": None, "last": None})
            a["stop"] += s["bales"]
            if not a["name"] and str(s["name"]).strip():
                a["name"] = str(s["name"]).strip()
            if not a["coords"]:
                a["coords"].append(s["coordinator_canon"])
        out = list(agg.values())
        for a in out:
            a["channel"] = "+".join(sorted(a["channels"])) if a["channels"] else "-"
        return sorted(out, key=lambda a: (-a["left"], a["grower"]))

    def coordinator_rows(self):
        agg = {}

        def get(c):
            return agg.setdefault(c, {"coordinator": c, "FTF": 0.0, "OLD": 0.0, "stop": 0.0,
                                      "delivered": 0.0, "captured": 0.0, "left": 0.0})
        for r in self.deliveries:
            a = get(r["coordinator"])
            a[r["channel"]] += r["delivered"]
            a["delivered"] += r["delivered"]
            a["captured"] += r["captured"]
            a["left"] += self._left(r)
        for s in self.stop_orders:
            get(s["coordinator_canon"])["stop"] += s["bales"]
        out = []
        for c, a in agg.items():
            a["channel"] = ("FTF" if a["FTF"] > a["OLD"] else "OLD") if (a["FTF"] or a["OLD"]) else "-"
            a["province"] = self.province_of(c)
            a["creditor"] = ", ".join(self.creditors_of.get(c, []))
            rec = self.records.get(c, {})
            a["collected"] = rec.get("collected")
            a["rec_recovered"] = rec.get("recovered")
            a["rec_balance"] = rec.get("balance")
            for k in ("hess_collected", "hess_recovered", "paper_collected", "paper_recovered"):
                a[k] = rec.get(k)
            out.append(a)
        return sorted(out, key=lambda a: (-a["delivered"], a["coordinator"]))

    def daily_dates(self):
        return sorted({r["date"] for r in self.deliveries})

    def totals(self):
        d = sum(r["delivered"] for r in self.deliveries)
        c = sum(r["captured"] for r in self.deliveries)
        return {"stop": sum(s["bales"] for s in self.stop_orders), "delivered": d, "captured": c,
                "left": sum(self._left(r) for r in self.deliveries)}
