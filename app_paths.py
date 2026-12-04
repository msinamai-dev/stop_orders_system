"""
Where the program keeps its files on every computer.

On first run it creates:

    <Documents>\\StopOrders\\data      <- input files
    <Documents>\\StopOrders\\output    <- reports / results the program writes
    <Documents>\\StopOrders\\state     <- the program's saved state

Works the same when run as a normal Python script and when packaged as an .exe.
"""
import ctypes
import os
import shutil
import sys
from pathlib import Path

APP_FOLDER_NAME = "StopOrders"          # change this to rename the folder in Documents


def _documents_dir() -> Path:
    """The user's real Documents folder (also works when OneDrive redirects it)."""
    if sys.platform == "win32":
        try:
            buf = ctypes.create_unicode_buffer(260)
            CSIDL_PERSONAL = 5           # "My Documents"
            if ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_PERSONAL, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:
            pass
    return Path.home() / "Documents"


def _pick_app_dir() -> Path:
    """Documents\\StopOrders, or a fallback if Documents cannot be written to."""
    candidates = [
        _documents_dir() / APP_FOLDER_NAME,
        Path(os.environ.get("LOCALAPPDATA") or Path.home()) / APP_FOLDER_NAME,
    ]
    for folder in candidates:
        try:
            folder.mkdir(parents=True, exist_ok=True)
            probe = folder / ".write_test"
            probe.write_text("ok")
            probe.unlink()
            return folder
        except OSError:
            continue
    return candidates[-1]


APP_DIR = _pick_app_dir()
DATA_DIR = APP_DIR / "data"
OUTPUT_DIR = APP_DIR / "output"
STATE_DIR = APP_DIR / "state"


def bundled_path(*parts: str) -> Path:
    """A file shipped inside the program (works for .py and for the packaged .exe)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base.joinpath(*parts)


def ensure_folders() -> None:
    """Call once when the program starts. Safe to call every time."""
    for folder in (DATA_DIR, OUTPUT_DIR, STATE_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    # First run: copy any default files that were shipped with the program into
    # data\. Files that already exist are never overwritten.
    seed = bundled_path("data")
    if seed.is_dir():
        for src in seed.rglob("*"):
            if src.is_file():
                dest = DATA_DIR / src.relative_to(seed)
                if not dest.exists():
                    dest.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(src, dest)