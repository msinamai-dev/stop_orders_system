"""Coordinator names are typed many ways ("GARIKAI" / "GARIKAYI MAVHUNGA" /
"Mavhunga Garikayi").  NameResolver groups the spellings that belong to one person."""
import csv
import re
from difflib import SequenceMatcher
from pathlib import Path


def clean(name):
    """Upper-case, only letters/digits/spaces, single spaces."""
    s = re.sub(r"[^A-Za-z0-9 ]+", " ", str(name or "")).upper()
    return re.sub(r"\s+", " ", s).strip()


def _key(name):
    return "".join(sorted(clean(name).split()))


def _tok_ratio(x, y):
    if len(x) == 1 and y.startswith(x):          # "A" for "AARON"
        return 1.0
    if len(y) == 1 and x.startswith(y):
        return 1.0
    return SequenceMatcher(None, x, y).ratio()


def _token_sim(ta, tb):
    """Pair the words of two names (same word count) and average how alike they are."""
    if len(ta) != len(tb):
        return 0.0
    left, total = list(tb), 0.0
    for x in ta:
        best = max(left, key=lambda y: _tok_ratio(x, y))
        total += _tok_ratio(x, best)
        left.remove(best)
    return total / len(ta)


def _similarity(a, b):
    la, lb = clean(a).split(), clean(b).split()
    if not la or not lb:
        return 0.0
    ta, tb = set(la), set(lb)
    small, big = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    # "ZVIITO" inside "ZVIITO MUCHASAPO": same person
    if len(small) == 1 and small <= big and len(next(iter(small))) >= 6:
        return 0.9
    return max(
        SequenceMatcher(None, _key(a), _key(b)).ratio(),
        SequenceMatcher(None, "".join(la), "".join(lb)).ratio(),
        _token_sim(la, lb),
    )


def load_alias_file(path):
    aliases = {}
    path = Path(path)
    if path.exists():
        with open(path, newline="", encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if len(row) >= 2 and row[0].strip() and not row[0].startswith("#"):
                    aliases[clean(row[0])] = clean(row[1])
    return aliases


class NameResolver:
    def __init__(self, counted_names, threshold=0.85, aliases=None):
        """counted_names: iterable of (raw_name, how_many_times_seen)."""
        self.threshold = threshold
        self.aliases = {clean(k): clean(v) for k, v in (aliases or {}).items()}
        self._cache = {}
        self._canon = []                      # canonical names, most frequent first
        totals = {}
        for raw, n in counted_names:
            c = clean(raw)
            if c:
                totals[c] = totals.get(c, 0) + n
        for name in sorted(totals, key=lambda x: (-totals[x], x)):
            self._cache[name] = self._place(name)

    def _place(self, name):
        if name in self.aliases:
            target = self.aliases[name]
            if target not in self._canon:
                self._canon.append(target)
            return target
        best, best_s = None, 0.0
        for c in self._canon:
            s = _similarity(name, c)
            if s > best_s:
                best, best_s = c, s
        if best is not None and best_s >= self.threshold:
            return best
        self._canon.append(name)
        return name

    def canon(self, raw):
        c = clean(raw)
        if not c:
            return ""
        if c not in self._cache:
            self._cache[c] = self._place(c)
        return self._cache[c]

    def match_existing(self, raw):
        """Canonical name only if it matches a known coordinator, else ''."""
        c = clean(raw)
        if not c:
            return ""
        if c in self._cache:
            return self._cache[c]
        best, best_s = "", 0.0
        for k in self._canon:
            s = _similarity(c, k)
            if s > best_s:
                best, best_s = k, s
        return best if best_s >= self.threshold else ""


def load_pair_file(path):
    """Two-column CSV -> list of (first, second); '#' lines and blank second columns are skipped."""
    out = []
    path = Path(path)
    if path.exists():
        with open(path, newline="", encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if len(row) >= 2 and row[0].strip() and row[1].strip() and not row[0].startswith("#"):
                    out.append((row[0].strip(), row[1].strip()))
    return out
