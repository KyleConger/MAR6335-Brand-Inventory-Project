# On Cloud — Brand Associations by Source (Subreddit)

**Primary totals:** `OnCloud_C2C_Brand_Exploratory.xlsx` → `Key_Associations`  
**On-relevant denominator:** 12,392 hits (`Executive_Summary`; hit rate 4.15% of 298,854 scanned)  
**Source volume sheet:** `Mentions_By_Source` (On-relevant by file/subreddit only — **no** association×subreddit crosstab in workbook)  
**Crosstab:** Recomputed from local JSONL with `_oncloud_c2c_mine.py` rules (`is_on_relevant` + `ASSOCIATION_THEMES` / `theme_hits`). Recomputed theme totals **match Excel `frequency_n` exactly** for all top-8 themes below.  
**Machine copy of recomputation:** `_assoc_by_source.json`

---

## Slide 3 first half — order proof (exact Excel)

**Claim:** Style leads how consumers talk about On, followed by fit, comfort, lifestyle use, and durability.

| Rank | Association theme | n (`frequency_n`) | % of On-relevant hits (`pct_of_on_hits`) | Source sheet |
| ---: | --- | ---: | ---: | --- |
| 1 | Style / fashion / aesthetics | **1,628** | **13.14%** | Key_Associations |
| 2 | Fit / sizing / narrow | **1,080** | **8.72%** | Key_Associations |
| 3 | Comfort | **874** | **7.05%** | Key_Associations |
| 4 | Everyday / lifestyle wear | **834** | **6.73%** | Key_Associations |
| 5 | Durability / longevity | **674** | **5.44%** | Key_Associations |

**Order confirmed:** Style → Fit → Comfort → Everyday/lifestyle → Durability (ranks 1–5; each step down in n).  
Next theme is Performance / running / speed (rank 6, n=574, 4.63%) — below durability.

There is **no** separate “% of association hits” field in Excel. `pct_of_on_hits` = theme n ÷ 12,392 On-relevant records (multi-label: one record can count in multiple themes).

---

## Top 8 associations × subreddit (recomputed; totals = Excel)

| Association | Total n | ONrunning | AskRunningShoeGeeks | runningshoes | Sneakers | runningfashion | Brief consumer meaning |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | --- |
| Style / fashion / aesthetics | **1,628** | 1,149 | 283 | 125 | 44 | 27 | How On *looks* — fashion/aesthetic talk dominates brand meaning volume. |
| Fit / sizing / narrow | **1,080** | 763 | 206 | 81 | 11 | 19 | Fit/sizing (often narrow) as product friction / attribute talk. |
| Comfort | **874** | 660 | 111 | 64 | 31 | 8 | Comfort praise (walk, stand, daily wear, some running). |
| Everyday / lifestyle wear | **834** | 622 | 127 | 55 | 28 | 2 | Casual/walk/commute use — lifestyle job, not only racing. |
| Durability / longevity | **674** | 435 | 142 | 70 | 16 | 11 | Longevity / wear-out contested; quality risk theme. |
| Performance / running / speed | **574** | 169 | **249** | 133 | 2 | 21 | Race/tempo/trainer performance role — **geek/running subs lead** (not brand sub). |
| Injury / support concerns | **489** | 244 | 163 | 75 | 6 | 1 | Support/stability/injury-adjacent talk (valence heuristic noisy). |
| Cloud cushioning / cloud feel | **460** | 273 | 122 | 56 | 5 | 4 | Soft/cloud cushioning / bounce language — mid-tier vs style/lifestyle. |

**Subreddit On-relevant base (same recomputation; matches Mentions_By_Source sums):**  
ONrunning 10,991 · AskRunningShoeGeeks 693 · runningshoes 403 · runningfashion 159 · Sneakers 146 · **total 12,392**.

---

## Where each association “comes from” (read of the crosstab)

- **Volume majority for most themes = r/ONrunning** because that community is ~88.7% of On-relevant hits (10,991 / 12,392). Absolute n by sub is **not** density.
- **Outside the brand sub**, Style and Fit still show material AskRunningShoeGeeks + runningshoes volume (Style 283+125; Fit 206+81) — lifestyle/image and fit risk are not only owner-forum artifacts.
- **Performance is the exception:** AskRunningShoeGeeks (249) > ONrunning (169) > runningshoes (133). Performance meaning is concentrated in enthusiast running advice/review spaces.
- **Sneakers / runningfashion** contribute little absolute n; when present, lean Style/Comfort/Lifestyle more than Injury/CloudTec.

**% of each theme from non–ONrunning sources (derived from table above):**

| Association | Non–ONrunning n | % of theme outside ONrunning |
| --- | ---: | ---: |
| Style | 479 | 29.4% |
| Fit | 317 | 29.4% |
| Comfort | 214 | 24.5% |
| Everyday / lifestyle | 212 | 25.4% |
| Durability | 239 | 35.5% |
| Performance | 405 | **70.6%** |
| Injury / support | 245 | 50.1% |
| Cloud cushioning | 187 | 40.7% |

---

## Method (documented)

1. Workbook **does not** contain association × subreddit.  
2. Streamed the eight Methodology JSONL files (`INPUT_FILES` in `_oncloud_c2c_mine.py`).  
3. Kept records matching `is_on_relevant` (phrase/`Ons` rules; **all** r/ONrunning comments counted as On-relevant).  
4. Applied `theme_hits(..., ASSOCIATION_THEMES)` — same dictionaries as Key_Associations.  
5. Counted each On-relevant record **once per theme** if any theme pattern matched; multi-theme multi-label.  
6. Validated: recomputed theme totals = Excel `frequency_n` for top 8 (all `match_excel: true` in `_assoc_by_source.json`).

---

## Caveats

- **Overlapping codes:** One post/comment can hit Style *and* Comfort *and* Fit, etc. Theme n’s are not mutually exclusive and do **not** sum to 12,392.  
- **r/ONrunning inflation:** Absolute association counts are dominated by the brand community extract. For “market-like” image outside owners, weight AskRunningShoeGeeks + runningshoes (+ fashion/sneakers).  
- **Dictionary method:** Themes are lexicon hits, not hand-coded associations; false positives possible (e.g., generic “look,” “fit,” “miles”).  
- **Heuristic only for meaning:** Consumer-meaning column is interpretive framing of the theme label + C2C drafts — not an extra numeric field.  
- **No PPT edit / no commit** in this pass.

---

## Related files

- Ranked expandable detail: `OnCloud_Brand_Associations_Expandable.md`  
- Canvas: `canvases/oncloud-brand-associations.canvas.tsx` (may still show prior dump counts until refreshed)  
- Subreddit knowledge overview: `OnCloud_C2C_Subreddit_Sentiment_Knowledge.md`
