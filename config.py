
from app_paths import DATA_DIR, OUTPUT_DIR, STATE_DIR


FILE_PATTERNS = {
    "stop":    "*stop*order*.xlsx",
    "ftf":     "*ftf*.xlsx",
    "old":     "*old*coord*.xlsx",
    "records": "*collection*record*.xlsx",
}

# Rate per bale
HESSIAN_OLD = 3.50
HESSIAN_NEW = 4.00
PAPER = 1.35


START_DATE = None


NAME_MATCH_THRESHOLD = 0.85


COORDINATOR_ALIASES = {}