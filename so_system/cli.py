"""Terminal version (works in the VS Code terminal)."""
import os
import subprocess
import sys
from datetime import date, datetime

from .breakdown import make_all, make_breakdown
from .dashboard import build_dashboard
from .engine import Ledger, fmt_date, fmt_n
from .exporter import export_updated

KIND_NAMES = {"stop": "STOP ORDERS", "ftf": "FTF report", "old": "OLD COORD report",
              "records": "Collection records", None: "not recognised"}


def parse_when(text):
    text = (text or "").strip()
    if not text:
        return date.today()
    for pattern in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y"):
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            pass
    raise ValueError(f"Cannot read the date '{text}'. Use DD-MM-YYYY.")


def show_result(res):
    print()
    print("=" * 70)
    print(f"  {res.headline}" if res.headline.startswith(res.status) else f"  {res.status}: {res.headline}")
    print("=" * 70)
    for line in res.lines:
        print("  " + line)
    for w in res.warnings:
        print("  ! " + w)
    if res.breakdown:
        print("\n  Date        Ch   Coordinator                 Deliv  Capt  Left")
        for d, ch, co, dl, cp, lf in res.breakdown:
            mark = "  <== LEFT" if lf > 0 else ""
            print(f"  {fmt_date(d)}  {ch:<4} {co[:26]:<26} {fmt_n(dl):>5} {fmt_n(cp):>5} {fmt_n(lf):>5}{mark}")
    print()


def show_grower(ledger, grower):
    s = ledger.grower_summary(grower)
    if not s["rows"] and not s["stop_orders"]:
        print(f"\nGrower {s['grower']}: NOT FOUND anywhere.\n")
        return
    print(f"\nGrower {s['grower']}:  stop orders {fmt_n(s['stop_bales'])}  |  delivered "
          f"{fmt_n(s['delivered'])}  |  captured {fmt_n(s['captured'])}  |  LEFT {fmt_n(s['left'])}")
    for r in s["rows"]:
        left = max(r["delivered"] - r["captured"], 0)
        print(f"  {fmt_date(r['date'])}  {r['channel']:<4} {r['coordinator'][:26]:<26} delivered "
              f"{fmt_n(r['delivered']):>4}  captured {fmt_n(r['captured']):>4}  left {fmt_n(left):>4}")
    print()


def totals_line(ledger):
    t = ledger.totals()
    return (f"Delivered {fmt_n(t['delivered'])} | Captured {fmt_n(t['captured'])} | "
            f"HANGING {fmt_n(t['left'])} | Stop-order bales {fmt_n(t['stop'])}")


def open_folder(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)                      # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


def do_export(ledger):
    for label, path, changed, with_left in export_updated(ledger):
        what = "line(s) highlighted yellow, of which" if label == "STOP ORDERS" else "line(s) completed,"
        print(f"  {path.name}  ({changed} {what} {with_left} with bales LEFT)")
    for note in ledger.generation_notes():
        print("  * " + note)
    print(f"  Saved in {ledger.output_dir}")


def do_breakdown(ledger, creditor):
    if str(creditor).strip().lower() == "all":
        done = make_all(ledger)
        print(f"  {len(done)} breakdown file(s) saved in {ledger.output_dir / 'breakdowns'}")
    else:
        print(f"  Saved: {make_breakdown(ledger, creditor)}")


def do_add(ledger, files):
    for name, kind in ledger.add_documents(files):
        print(f"  {name}: {KIND_NAMES[kind]}")
    do_reload(ledger)


def do_reload(ledger):
    ledger.reload()
    for line in ledger.files_summary():
        print("  " + line)
    for note in ledger.generation_notes():
        print("  * " + note)
    if ledger.unmatched_entries:
        print(f"  ! {ledger.unmatched_entries} saved capture(s) no longer match a line in these files.")
    print("  " + totals_line(ledger))


def menu(ledger):
    print("\nSTOP ORDERS SYSTEM  -  " + totals_line(ledger))
    while True:
        print("\n 1  Check / capture bales (creditor, grower, bales)")
        print(" 2  Look up a grower")
        print(" 3  Export the 3 updated documents (STOP ORDERS, FTF, OLD COORD)")
        print(" 4  Build the Excel dashboard")
        print(" 5  Breakdown for one creditor number")
        print(" 6  Breakdowns for ALL creditors")
        print(" 7  Add documents to the data folder")
        print(" 8  Reload the files in the data folder")
        print(" 9  Undo the last capture")
        print(" 0  Exit")
        choice = input("Choose: ").strip()
        try:
            if choice == "1":
                cred = input("  Creditor number: ").strip()
                grower = input("  Grower number  : ").strip()
                bales = input("  Number of bales: ").strip()
                when = parse_when(input("  Date (Enter = today): "))
                res = ledger.check(cred, grower, bales, when)
                show_result(res)
                if res.status == "DONE" and input("  Capture and save this? (y/n): ").lower().startswith("y"):
                    res = ledger.capture(cred, grower, bales, when)
                    print("  SAVED." if res.committed else "  Not saved.")
                    show_grower(ledger, grower)
            elif choice == "2":
                show_grower(ledger, input("  Grower number: "))
            elif choice == "3":
                do_export(ledger)
            elif choice == "4":
                print("  Building ...")
                print(f"  Dashboard saved: {build_dashboard(ledger)}")
            elif choice == "5":
                do_breakdown(ledger, input("  Creditor number: ").strip())
            elif choice == "6":
                do_breakdown(ledger, "all")
            elif choice == "7":
                raw = input("  Path of the Excel file(s) (separate several with ;): ")
                files = [x.strip().strip('"') for x in raw.split(";") if x.strip()]
                do_add(ledger, files)
            elif choice == "8":
                do_reload(ledger)
            elif choice == "9":
                gone = ledger.undo_last()
                print("  Nothing to undo." if not gone else
                      f"  Undone: grower {gone['grower']}, {gone['bales']} bales ({gone['entry_date']}).")
            elif choice == "0":
                return
        except Exception as exc:                    # keep the menu alive
            print(f"\n  PROBLEM: {exc}\n")


def run(argv):
    try:
        _run(argv)
    except (ValueError, FileNotFoundError, PermissionError) as exc:
        print(f"\nPROBLEM: {exc}\n")
        if isinstance(exc, PermissionError):
            print("A file is probably open in Excel - close it and try again.\n")


def _run(argv):
    """python main.py cli | check C G N | capture C G N | grower G | export | dashboard
    | breakdown CREDITOR|all | add FILE... | reload | undo | totals"""
    ledger = Ledger()
    if not argv or argv[0] == "cli":
        return menu(ledger)
    cmd, rest = argv[0], argv[1:]
    if cmd in ("check", "capture") and len(rest) >= 3:
        when = parse_when(rest[3]) if len(rest) > 3 else date.today()
        res = (ledger.capture if cmd == "capture" else ledger.check)(rest[0], rest[1], rest[2], when)
        show_result(res)
        if cmd == "capture":
            print("SAVED." if res.committed else "Not saved.")
    elif cmd == "grower" and rest:
        show_grower(ledger, rest[0])
    elif cmd == "export":
        do_export(ledger)
    elif cmd == "dashboard":
        print("Dashboard saved:", build_dashboard(ledger))
    elif cmd == "breakdown" and rest:
        do_breakdown(ledger, rest[0])
    elif cmd == "add" and rest:
        do_add(ledger, rest)
    elif cmd == "reload":
        do_reload(ledger)
    elif cmd == "undo":
        gone = ledger.undo_last()
        print("Nothing to undo." if not gone else f"Undone: grower {gone['grower']}, {gone['bales']} bales.")
    elif cmd == "totals":
        print(totals_line(ledger))
    else:
        print(_run.__doc__)
