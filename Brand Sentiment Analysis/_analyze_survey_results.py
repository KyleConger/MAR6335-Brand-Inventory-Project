# -*- coding: utf-8 -*-
"""Analyze Athletic Shoe Survey Results.xlsx for On Cloud Brand Exploratory."""
from __future__ import annotations

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "Athletic Shoe Survey Results.xlsx"
OUT_JSON = Path(__file__).resolve().parent / "_survey_analysis.json"

wb = openpyxl.load_workbook(XLSX, data_only=True)
ws = wb["Responses"]
rows = list(ws.iter_rows(values_only=True))
headers = list(rows[0])
labels = list(rows[1])
# data from row 4 onward (1-index row 4 = index 3)
data_rows = [r for r in rows[3:] if any(c is not None and c != "" for c in r)]

df = pd.DataFrame(data_rows, columns=headers)

# --- Sample filters ---
# Status: 0=IP Address (real?), 1=Preview, 2=Test? Qualtrics: 0 Survey Preview sometimes inverted
# Row labels say Response Type. Values seen: 0 and 1. Keep Finished==1; exclude preview (Status==1) and incomplete.


def to_num(x):
    if x is None or x == "":
        return None
    try:
        return float(x)
    except Exception:
        return None


df["_finished"] = df["Finished"].map(lambda x: str(x).strip() in {"1", "True", "true"})
df["_status"] = df["Status"].map(lambda x: int(float(x)) if to_num(x) is not None else None)
df["_progress"] = df["Progress"].map(to_num)

# Primary analysis set: finished responses that are not Qualtrics Preview
complete = df[df["_finished"]].copy()
field = complete[complete["_status"] != 1].copy()  # drop preview
preview = complete[complete["_status"] == 1].copy()

# Label maps from questionnaire / observed values — document uncertainty where needed
PURPOSE = {
    "1": "Running/training",
    "2": "Gym",
    "3": "Walking/everyday",
    "4": "Sports",
    "5": "Fashion/lifestyle",
    "6": "Other",
}
# q3 multi-select brand familiarity — need codes. From q4 order:
# q4: Nike, Adidas, Hoka, On, Brooks, New Balance, ASICS = positions 1..7
AIDED_BRANDS = {
    "1": "Nike",
    "2": "Adidas",
    "3": "Hoka",
    "4": "On (On Running)",
    "5": "Brooks",
    "6": "New Balance",
    "7": "ASICS",
}
# q5 importance: Comfort Durability Style Lightweight Innovation Eco Affordability — 1-7 scale likely
# q9 purchase today brands — observe unique
# q10 On purchase likelihood
# q11 NPS 0-10
# q6 association multi-select — need to discover codes from questionnaire or frequencies
# q7_association_1..5 agree statements — labels truncated in export

# Print unique for key categoricals to build maps
report = {
    "file": str(XLSX),
    "n_rows_total": len(df),
    "n_finished": int(complete.shape[0]),
    "n_preview_finished": int(preview.shape[0]),
    "n_field_finished": int(field.shape[0]),
    "n_incomplete": int((~df["_finished"]).sum()),
    "column_labels": {h: labels[i] for i, h in enumerate(headers)},
}

# Use field finished as primary n
base = field


def freq(series, mapping=None):
    c = Counter()
    for v in series:
        if v is None or v == "":
            continue
        key = str(v).strip()
        if mapping:
            key = mapping.get(key, key)
        c[key] += 1
    return dict(c)


def multi_freq(series, mapping=None):
    c = Counter()
    for v in series:
        if v is None or v == "":
            continue
        parts = re.split(r"[,;]", str(v))
        for p in parts:
            p = p.strip()
            if not p:
                continue
            if mapping:
                p = mapping.get(p, p)
            c[p] += 1
    return dict(c)


def mean_sd(series):
    nums = [to_num(x) for x in series]
    nums = [x for x in nums if x is not None]
    if not nums:
        return {"n": 0, "mean": None, "sd": None, "min": None, "max": None}
    s = pd.Series(nums, dtype=float)
    return {
        "n": int(len(nums)),
        "mean": round(float(s.mean()), 3),
        "sd": round(float(s.std(ddof=1)), 3) if len(nums) > 1 else 0.0,
        "min": float(s.min()),
        "max": float(s.max()),
    }


# Unaided awareness from q2_awareness open text
ON_UNAIDED = re.compile(
    r"\b(?:on\s*clouds?|oncloud|on\s+running|\bons\b)\b",
    re.I,
)
# careful: "on" alone false positive — require cloud/running/ons patterns


def unaided_on(text) -> bool:
    if text is None or text == "":
        return False
    t = str(text)
    if ON_UNAIDED.search(t):
        return True
    # also "On," as brand in list like "Nike, On, Adidas"
    if re.search(r"(?:^|[,;/]\s*)on(?:\s*[,;/]|$)", t, re.I):
        # exclude "on average" etc already handled by pattern
        if re.search(r"\bon\s+(?:average|the|a|my|your|his|her)\b", t, re.I):
            return False
        return True
    return False


def brand_hits_unaided(text) -> list[str]:
    if not text:
        return []
    t = str(text).lower()
    brands = []
    checks = [
        ("Nike", r"\bnike\b"),
        ("Adidas", r"\badidas\b|\baddidas\b"),
        ("Hoka", r"\bhoka"),
        ("On", r"\bon\s*clouds?\b|\boncloud\b|\bon\s+running\b|(?:^|[,;/]\s*)on(?:\s*[,;/]|$)"),
        ("Brooks", r"\bbrooks\b"),
        ("New Balance", r"\bnew\s*balance\b|\bnb\b"),
        ("ASICS", r"\basics\b|\bacsics\b|\bascics\b"),
        ("Saucony", r"\bsaucony\b"),
        ("Under Armour", r"\bunder\s*armour\b|\bua\b"),
        ("Reebok", r"\breebok\b"),
        ("Jordan", r"\bjordan"),
        ("Salomon", r"\bsalomon\b"),
    ]
    for name, pat in checks:
        if re.search(pat, t, re.I):
            brands.append(name)
    return brands


unaided_any = 0
unaided_first = 0
unaided_brand_counts = Counter()
first_brand_counts = Counter()
for text in base["q2_awareness"]:
    hits = brand_hits_unaided(text)
    for h in hits:
        unaided_brand_counts[h] += 1
    if "On" in hits:
        unaided_any += 1
    # first brand heuristic: first token group
    if text and str(text).strip():
        first = re.split(r"[,;/]", str(text).strip())[0].strip()
        fb = brand_hits_unaided(first)
        if fb:
            first_brand_counts[fb[0]] += 1
            if fb[0] == "On":
                unaided_first += 1
        elif unaided_on(first):
            first_brand_counts["On"] += 1
            unaided_first += 1

# Aided: q3_awareness multi-select contains 4 = On
aided_on = 0
aided_counts = Counter()
for v in base["q3_awareness"]:
    if v is None or v == "":
        continue
    parts = [p.strip() for p in str(v).split(",") if p.strip()]
    for p in parts:
        aided_counts[AIDED_BRANDS.get(p, p)] += 1
    if "4" in parts:
        aided_on += 1

# Familiarity ratings q4
fam_cols = {
    "Nike": "q4_awareness_1",
    "Adidas": "q4_awareness_2",
    "Hoka": "q4_awareness_3",
    "On (On Running)": "q4_awareness_4",
    "Brooks": "q4_awareness_5",
    "New Balance": "q4_awareness_6",
    "ASICS": "q4_awareness_7",
}
familiarity = {k: mean_sd(base[c]) for k, c in fam_cols.items()}

# Importance KPC q5
imp_cols = {
    "Comfort": "q5_kpc_1",
    "Durability": "q5_kpc_2",
    "Style": "q5_kpc_3",
    "Lightweight": "q5_kpc_4",
    "Innovation": "q5_kpc_5",
    "Eco-friendliness": "q5_kpc_6",
    "Affordability": "q5_kpc_7",
}
importance = {k: mean_sd(base[c]) for k, c in imp_cols.items()}

# Purchase intent On q10
purchase_intent = mean_sd(base["q10_kpc"])
# NPS
nps_stats = mean_sd(base["q11_NPS"])
nps_vals = [to_num(x) for x in base["q11_NPS"] if to_num(x) is not None]
promoters = sum(1 for x in nps_vals if x >= 9)
passives = sum(1 for x in nps_vals if 7 <= x <= 8)
detractors = sum(1 for x in nps_vals if x <= 6)
nps_score = round(100 * (promoters - detractors) / len(nps_vals), 1) if nps_vals else None

# Most likely purchase brand q9
purchase_today = freq(base["q9_kpc"])

# Association multi-select q6 — discover codes via empty; print raw value freq
assoc_raw = multi_freq(base["q6_association"])

# Agree statements q7_1..5 — labels from row 2 truncated; print full labels
q7_labels = {}
for i in range(1, 6):
    col = f"q7_association_{i}"
    idx = headers.index(col)
    q7_labels[col] = labels[idx]
q7_means = {col: mean_sd(base[col]) for col in q7_labels}

# q8 description best matches
q8_freq = freq(base["q8_association"])

# Consider / avoid reasons
consider = freq(base["Q45"])
avoid = freq(base["Q49"])
consider_text = [str(x) for x in base["Q45_7_TEXT"] if x]
avoid_text = [str(x) for x in base["Q49_7_TEXT"] if x]

# Personality
pers_cols = {
    "Sincerity": "q12_Persona_1",
    "Excitement": "q12_Persona_2",
    "Competence": "q12_Persona_3",
    "Sophistication": "q12_Persona_4",
    "Ruggedness": "q12_Persona_5",
}
personality = {k: mean_sd(base[c]) for k, c in pers_cols.items()}

# Ownership
own_freq = freq(base["q13_ownership"])
# satisfaction among owners — typically 1=yes owned
# Need to know codes: observe
owners = base[base["q13_ownership"].map(lambda x: str(x).strip() == "1")].copy()
sat_cols = {
    "sat_1": "q15_ownership_1",
    "sat_2": "q15_ownership_2",
    "sat_3": "q15_ownership_3",
    "sat_4": "q15_ownership_4",
    "sat_5": "q15_ownership_5",
}
# get labels
sat_labels = {}
for k, c in sat_cols.items():
    sat_labels[c] = labels[headers.index(c)]
sat_means = {c: mean_sd(owners[c]) for c in sat_cols.values()} if len(owners) else {}

# Demographics
purpose = freq(base["q1_purpose"], PURPOSE)
age = freq(base["q18_profile"])
gender = freq(base["q19_profile"])
spend = freq(base["q16_profile"])
exercise = freq(base["q17_profile"])

# Full question labels for q7 - try reading from Qualtrics export row 2 more carefully
report.update(
    {
        "sample": {
            "n_field_finished": int(base.shape[0]),
            "n_preview_excluded": int(preview.shape[0]),
            "n_incomplete": int((~df["_finished"]).sum()),
            "n_owners_code1": int(len(owners)),
            "purpose": purpose,
            "age": age,
            "gender_desc": gender,
            "spend": spend,
            "exercise": exercise,
        },
        "awareness": {
            "unaided_any_On": unaided_any,
            "unaided_first_On": unaided_first,
            "unaided_brand_counts": dict(unaided_brand_counts),
            "first_brand_counts": dict(first_brand_counts),
            "aided_On": aided_on,
            "aided_brand_counts": dict(aided_counts),
            "familiarity_means": familiarity,
        },
        "importance_kpc": importance,
        "purchase_today_q9_raw": purchase_today,
        "on_purchase_likelihood_q10": purchase_intent,
        "nps": {
            **nps_stats,
            "promoters": promoters,
            "passives": passives,
            "detractors": detractors,
            "nps": nps_score,
        },
        "q6_association_multiselect_raw_codes": assoc_raw,
        "q7_labels": q7_labels,
        "q7_agree_means": q7_means,
        "q8_description_raw": q8_freq,
        "consider_On_raw": consider,
        "avoid_On_raw": avoid,
        "consider_other_text": consider_text[:20],
        "avoid_other_text": avoid_text[:20],
        "personality": personality,
        "ownership_raw": own_freq,
        "owner_satisfaction_labels": sat_labels,
        "owner_satisfaction_means": sat_means,
        "q14_last_purchase_raw": freq(base["q14_ownership"]),
        "q20_issues_raw": freq(base["q20_ownership"]),
    }
)

# Also compute means for ALL finished including preview separately flagged
report["note_svu"] = (
    "No classic Strength/Valence/Uniqueness triad columns found for A1–E4. "
    "Association measurement appears as multi-select attributes (q6) + five agree items (q7_1–5) + single description (q8)."
)

OUT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(report, ensure_ascii=False, indent=2))
print("\n--- q7 full labels ---")
for k, v in q7_labels.items():
    print(k, "=>", v)
print("\n--- sat labels ---")
for k, v in sat_labels.items():
    print(k, "=>", v)
print("\n--- Q45 / Q49 labels ---")
print("Q45", labels[headers.index("Q45")])
print("Q49", labels[headers.index("Q49")])
print("q8", labels[headers.index("q8_association")])
print("q6", labels[headers.index("q6_association")])
print("q9", labels[headers.index("q9_kpc")])
print("q10", labels[headers.index("q10_kpc")])
print("q13", labels[headers.index("q13_ownership")])
