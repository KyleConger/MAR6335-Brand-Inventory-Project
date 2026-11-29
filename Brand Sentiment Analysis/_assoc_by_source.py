# -*- coding: utf-8 -*-
"""Association theme x subreddit crosstab using same rules as _oncloud_c2c_mine.py."""
from __future__ import annotations

import importlib.util
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("mine", BASE / "_oncloud_c2c_mine.py")
mine = importlib.util.module_from_spec(spec)
assert spec.loader is not None
spec.loader.exec_module(mine)

TOP8 = [
    "Style / fashion / aesthetics",
    "Fit / sizing / narrow",
    "Comfort",
    "Everyday / lifestyle wear",
    "Durability / longevity",
    "Performance / running / speed",
    "Injury / support concerns",
    "Cloud cushioning / cloud feel",
]

# normalize subreddit labels
def norm_sub(s: str) -> str:
    s = (s or "").strip()
    key = s.lower().replace(" ", "")
    mapping = {
        "onrunning": "ONrunning",
        "askrunningshoegeeks": "AskRunningShoeGeeks",
        "runningshoes": "runningshoes",
        "sneakers": "Sneakers",
        "runningfashion": "runningfashion",
    }
    return mapping.get(key, s or "(unknown)")


theme_total: Counter = Counter()
theme_by_sub: dict[str, Counter] = defaultdict(Counter)
on_by_sub: Counter = Counter()
scanned = 0
on_hits = 0

for fname in mine.INPUT_FILES:
    path = BASE / fname
    kind = "post" if "posts" in fname else "comment"
    with path.open(encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            scanned += 1
            try:
                obj = json.loads(line)
            except Exception:
                continue
            text = mine.extract_text(obj, kind)
            if not text:
                continue
            sub_raw = obj.get("subreddit") or ""
            ok, _tags = mine.is_on_relevant(text, sub_raw)
            if not ok:
                continue
            on_hits += 1
            sub = norm_sub(sub_raw)
            on_by_sub[sub] += 1
            for th in mine.theme_hits(text, mine.ASSOCIATION_THEMES):
                theme_total[th] += 1
                theme_by_sub[th][sub] += 1

# Excel totals for validation
import openpyxl

wb = openpyxl.load_workbook(BASE / "OnCloud_C2C_Brand_Exploratory.xlsx", data_only=True)
excel_totals = {}
for row in wb["Key_Associations"].iter_rows(values_only=True):
    if row and isinstance(row[0], int):
        excel_totals[row[1]] = {"rank": row[0], "n": row[2], "pct": row[3]}

excel_on = None
for row in wb["Executive_Summary"].iter_rows(values_only=True):
    if row and row[0] and "sample size" in str(row[0]).lower():
        excel_on = row[1]

out = {
    "method": (
        "Recomputed from local JSONL with _oncloud_c2c_mine.py is_on_relevant + "
        "ASSOCIATION_THEMES / theme_hits. Workbook has no association-by-subreddit sheet."
    ),
    "scanned_records": scanned,
    "on_relevant_hits_recomputed": on_hits,
    "on_relevant_by_subreddit_recomputed": dict(on_by_sub),
    "excel_sample_size_cell": excel_on,
    "top8": [],
}
for th in TOP8:
    by = theme_by_sub[th]
    rec = {
        "theme": th,
        "excel": excel_totals.get(th),
        "recomputed_total": theme_total[th],
        "by_subreddit": {
            "ONrunning": by.get("ONrunning", 0),
            "AskRunningShoeGeeks": by.get("AskRunningShoeGeeks", 0),
            "runningshoes": by.get("runningshoes", 0),
            "Sneakers": by.get("Sneakers", 0),
            "runningfashion": by.get("runningfashion", 0),
        },
        "match_excel": theme_total[th] == (excel_totals.get(th) or {}).get("n"),
    }
    # other subs if any
    others = {k: v for k, v in by.items() if k not in rec["by_subreddit"]}
    if others:
        rec["other_subreddits"] = others
    out["top8"].append(rec)

path_out = BASE / "_assoc_by_source.json"
path_out.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(out, ensure_ascii=False, indent=2))
print("Wrote", path_out)
