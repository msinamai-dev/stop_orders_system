"""Stop Orders system - start here.

    python main.py                 opens the form (check / capture)
    python main.py cli             terminal menu (if the form does not open)
    python main.py check 149 197332 24         check only
    python main.py capture 149 197332 24       check and save
    python main.py grower 197332               every line of one grower
    python main.py export                      the 3 updated documents (same names) in output
    python main.py dashboard                   Excel dashboard
    python main.py breakdown 107               breakdown for creditor 107 (or: breakdown all)
    python main.py add "C:\\path\\file.xlsx"      copy new documents into the data folder
    python main.py reload                      re-read the data folder
    python main.py undo                        remove the last capture
"""
import sys
from app_paths import ensure_folders
ensure_folders()

if __name__ == "__main__":
    args = sys.argv[1:]
    if args:
        from so_system import cli
        cli.run(args)
    else:
        try:
            from so_system import gui
        except ImportError as exc:                # real reason is shown, then the terminal menu
            print(f"The form could not start: {exc}\n")
            print("Using the terminal menu instead.\n")
            from so_system import cli
            cli.run([])
        else:
            gui.run()
