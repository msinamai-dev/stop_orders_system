"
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
