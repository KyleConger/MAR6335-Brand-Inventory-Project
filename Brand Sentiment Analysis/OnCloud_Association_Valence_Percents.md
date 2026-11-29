# On Cloud — Association Valence Counts & Percents

**Answer:** **Yes** — `Key_Associations` stores **heuristic** valence counts per association (`valence_pos`, `valence_neg`, `valence_mixed_neutral`). Percents below are **derived** as count ÷ `frequency_n` (those three columns sum exactly to `frequency_n` for every theme in the live workbook). Excel does **not** store a separate % column; dominant label is `dominant_valence_heuristic`.

**Source:** `OnCloud_C2C_Brand_Exploratory.xlsx` → `Key_Associations` (live)  
**Denominator for %:** that theme’s `frequency_n` (On-relevant records with theme cues), **not** the 12,392 On-relevant pool  
**Method note (Methodology):** simple positive/negative keyword lexicon — **heuristic only**, not survey favorability / human coding

---

## Table (all 15 associations)

| Rank | Association | n | Dominant (heuristic) | pos n | % pos | neg n | % neg | mixed/neutral n | % mixed/neutral |
| ---: | --- | ---: | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | Style / fashion / aesthetics | 1,628 | mixed/neutral | 566 | **34.8%** | 112 | **6.9%** | 950 | **58.4%** |
| 2 | Fit / sizing / narrow | 1,080 | mixed/neutral | 327 | **30.3%** | 157 | **14.5%** | 596 | **55.2%** |
| 3 | Comfort | 874 | positive | 693 | **79.3%** | 61 | **7.0%** | 120 | **13.7%** |
| 4 | Everyday / lifestyle wear | 834 | positive | 384 | **46.0%** | 50 | **6.0%** | 400 | **48.0%** |
| 5 | Durability / longevity | 674 | mixed/neutral | 245 | **36.4%** | 63 | **9.3%** | 366 | **54.3%** |
| 6 | Performance / running / speed | 574 | positive | 273 | **47.6%** | 60 | **10.5%** | 241 | **42.0%** |
| 7 | Injury / support concerns | 489 | positive | 200 | **40.9%** | 74 | **15.1%** | 215 | **44.0%** |
| 8 | Cloud cushioning / cloud feel | 460 | positive | 219 | **47.6%** | 47 | **10.2%** | 194 | **42.2%** |
| 9 | Switching / comparison shopping | 434 | mixed/neutral | 161 | **37.1%** | 41 | **9.4%** | 232 | **53.5%** |
| 10 | Premium / expensive / price | 411 | mixed/neutral | 161 | **39.2%** | 45 | **10.9%** | 205 | **49.9%** |
| 11 | Swiss / European / design-led | 207 | mixed/neutral | 64 | **30.9%** | 15 | **7.2%** | 128 | **61.8%** |
| 12 | Lightweight / agile | 188 | positive | 99 | **52.7%** | 18 | **9.6%** | 71 | **37.8%** |
| 13 | Trendy / hype / status | 105 | mixed/neutral | 36 | **34.3%** | 9 | **8.6%** | 60 | **57.1%** |
| 14 | Celebrity / Roger Federer | 74 | mixed/neutral | 25 | **33.8%** | 2 | **2.7%** | 47 | **63.5%** |
| 15 | Unique / distinctive ride (CloudTec) | 59 | mixed/neutral | 23 | **39.0%** | 5 | **8.5%** | 31 | **52.5%** |

Percents rounded to 1 decimal; each row’s % pos + % neg + % mixed/neutral = 100% (within rounding).

---

## Quick reads (still heuristic)

- **Clearest positive skew:** Comfort (**79.3%** pos).  
- **Highest % neg among top themes:** Injury/support (**15.1%**), then Fit (**14.5%**).  
- **Most mixed/neutral-heavy:** Style (**58.4%**), Swiss (**61.8%**), Celebrity (**63.5%**).  
- **Injury/support** is labeled dominant **positive** in Excel but only **40.9%** pos — mixed/neutral is larger (**44.0%**); treat that dominant label cautiously (also flagged noisy in C2C drafts).

---

## What this is / isn’t

| Is | Isn’t |
| --- | --- |
| Lexicon valence split of theme-tagged On-relevant records | Human-coded sentiment |
| Comparable within a theme (pos vs neg vs mixed) | % of all 12,392 On-relevant hits that are “positive about On” |
| Useful directional proxy for Slide 3/4 | Survey Valence / Favorability (1–5) |
