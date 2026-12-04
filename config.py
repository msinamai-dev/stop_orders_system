"""
Settings for the Stop Orders system.  Edit this file if your file names or the
rate per bale change.  Everything else works out of the box.
"""
# Folders live in  Documents\StopOrders  (data, output, state).
# They are created by ensure_folders() in main.py on the first run.
from app_paths import DATA_DIR, OUTPUT_DIR, STATE_DIR

# Words in the Excel file names that the program looks for inside the data folder.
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

# Only count records from this date onward (None = everything)
START_DATE = None

# How closely two names must match to be treated as the same person
NAME_MATCH_THRESHOLD = 0.85

# Map different spellings of a coordinator to one name
COORDINATOR_ALIASES = {}