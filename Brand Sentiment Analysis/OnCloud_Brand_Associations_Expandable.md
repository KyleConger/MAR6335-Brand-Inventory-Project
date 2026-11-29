# On Cloud — Brand Associations (Expandable)

**Source:** `OnCloud_C2C_Brand_Exploratory.xlsx` → sheet `Key_Associations` (live workbook)  
**Mine context:** 12,392 On-relevant hits (Excel Executive_Summary; 4.15% of 298,854 scanned)  
**By subreddit:** `OnCloud_Associations_By_Source.md` (JSONL recomputation; theme totals match Excel)  
**Interactive twin:** [On Cloud brand associations canvas](C:/Users/Owner/.cursor/projects/c-Users-Owner-Desktop-UF-MBA-Y2-Projects-MAR6335-Brand-Inventory-Project/canvases/oncloud-brand-associations.canvas.tsx) (open beside chat; refresh counts from live Excel if they differ)  
**Course frame:** Associations = brand image / meaning (`01_04`); measure Strength / Valence / Uniqueness on survey (`03_08` + Brand Exploratory assignment).

---

## How to use

1. Scan the **ranked table** for volume.  
2. Expand a theme (`<details>`) for meaning, valence split, identity vs emergent, and equity implication.  
3. See **by-source** file for which subreddits drive each top theme.  
4. Do **not** treat frequency as a population %, survey Strength score, or official identity rating.

**Identity caveat:** Official Brand Identity Matrix is **not in this repo** (`OnCloud_IDENTITY_ASSOCIATIONS_STATUS.md`). “Provisional A1–A5” overlaps are scaffolding only.

---

## Ranked themes (exact Excel — live)

| Rank | Theme | n | % of On hits | Dominant valence (heuristic) | pos | neg | mixed/neutral | Matrix candidate |
| ---: | --- | ---: | ---: | --- | ---: | ---: | ---: | --- |
| 1 | Style / fashion / aesthetics | 1,628 | 13.14 | mixed/neutral | 566 | 112 | 950 | Yes — emergent |
| 2 | Fit / sizing / narrow | 1,080 | 8.72 | mixed/neutral | 327 | 157 | 596 | Yes — emergent |
| 3 | Comfort | 874 | 7.05 | positive | 693 | 61 | 120 | Yes — emergent |
| 4 | Everyday / lifestyle wear | 834 | 6.73 | positive | 384 | 50 | 400 | Yes — emergent |
| 5 | Durability / longevity | 674 | 5.44 | mixed/neutral | 245 | 63 | 366 | Yes — emergent |
| 6 | Performance / running / speed | 574 | 4.63 | positive | 273 | 60 | 241 | Yes — emergent |
| 7 | Injury / support concerns | 489 | 3.95 | positive* | 200 | 74 | 215 | Yes — emergent |
| 8 | Cloud cushioning / cloud feel | 460 | 3.71 | positive | 219 | 47 | 194 | Yes — emergent |
| 9 | Switching / comparison shopping | 434 | 3.50 | mixed/neutral | 161 | 41 | 232 | Yes — emergent |
| 10 | Premium / expensive / price | 411 | 3.32 | mixed/neutral | 161 | 45 | 205 | Yes — emergent |
| 11 | Swiss / European / design-led | 207 | 1.67 | mixed/neutral | 64 | 15 | 128 | Optional |
| 12 | Lightweight / agile | 188 | 1.52 | positive | 99 | 18 | 71 | Optional |
| 13 | Trendy / hype / status | 105 | 0.85 | mixed/neutral | 36 | 9 | 60 | Optional |
| 14 | Celebrity / Roger Federer | 74 | 0.60 | mixed/neutral | 25 | 2 | 47 | Optional |
| 15 | Unique / distinctive ride (CloudTec) | 59 | 0.48 | mixed/neutral | 23 | 5 | 31 | Optional |

**Slide 3 order proof:** Style (1,628) → Fit (1,080) → Comfort (874) → Everyday/lifestyle (834) → Durability (674).

\*Excel lists dominant valence as positive; C2C results draft notes injury/support heuristic valence is **noisy** — treat as theme presence.

**Excel strength note (all rows):** Higher frequency ≈ higher salience/strength **proxy only**; survey Strength item required.

### By subreddit (top 8 — see full table in `OnCloud_Associations_By_Source.md`)

| Theme | n | ONrunning | AskRunningShoeGeeks | runningshoes | Sneakers | runningfashion |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Style | 1,628 | 1,149 | 283 | 125 | 44 | 27 |
| Fit | 1,080 | 763 | 206 | 81 | 11 | 19 |
| Comfort | 874 | 660 | 111 | 64 | 31 | 8 |
| Everyday / lifestyle | 834 | 622 | 127 | 55 | 28 | 2 |
| Durability | 674 | 435 | 142 | 70 | 16 | 11 |
| Performance | 574 | 169 | 249 | 133 | 2 | 21 |
| Injury / support | 489 | 244 | 163 | 75 | 6 | 1 |
| Cloud cushioning | 460 | 273 | 122 | 56 | 5 | 4 |

Crosstab recomputed from JSONL with mine rules; totals match Excel. Performance is the main theme **not** dominated by ONrunning.

---

## Expandable theme cards

<details>
<summary><strong>1. Style / fashion / aesthetics</strong> — n=1,628 (13.14%) · mixed/neutral</summary>

**Meaning:** How On looks (fashion-forward athletic aesthetic) is the most frequent C2C theme — brand image often starts with appearance.

**Origin (JSONL):** ONrunning 1,149 · AskRunningShoeGeeks 283 · runningshoes 125 · Sneakers 44 · runningfashion 27

**Valence (Excel):** pos 566 · neg 112 · mixed/neutral 950 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Yes — emergent image association. Overlaps **provisional A4** (Stylish / design-forward athletic aesthetic). Official identity scores unknown.

**Equity implication:** Highest salience proxy. Include in Brand Image Matrix; measure Strength / Valence / Uniqueness. Excel uniqueness note: candidate POD if CloudTec/cloud-feel is distinctive vs Hoka max-cushion narrative — **confirm in survey**.

</details>

<details>
<summary><strong>2. Fit / sizing / narrow</strong> — n=1,080 (8.72%) · mixed/neutral</summary>

**Meaning:** Fit/sizing (often narrow) is a high-salience product attribute and frequent friction point.

**Origin (JSONL):** ONrunning 763 · AskRunningShoeGeeks 206 · runningshoes 81 · Sneakers 11 · runningfashion 19

**Valence (Excel):** pos 327 · neg 157 · mixed/neutral 596 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Yes — emergent (**E2**). Not in provisional A1–A5 labels.

**Equity implication:** Priority emergent image/risk theme. Favorability may be unfavorable for many — Valence measurement required. Do not assume POD from frequency.

</details>

<details>
<summary><strong>3. Comfort</strong> — n=874 (7.05%) · positive</summary>

**Meaning:** Comfort is frequently praised across walking, standing, and some running contexts.

**Origin (JSONL):** ONrunning 660 · AskRunningShoeGeeks 111 · runningshoes 64 · Sneakers 31 · runningfashion 8

**Valence (Excel):** pos 693 · neg 61 · mixed/neutral 120 · dominant **positive**

**Identity vs emergent:** Excel = Yes — emergent. May relate to provisional **A1** (soft/cloud ride) but Comfort is coded separately from Cloud cushioning.

**Equity implication:** Excel: likely POP or contested vs running peers; measure uniqueness explicitly.

</details>

<details>
<summary><strong>4. Everyday / lifestyle wear</strong> — n=834 (6.73%) · positive</summary>

**Meaning:** Use/application association — walk/work/casual jobs (Cloud 5/6–style), not only race use.

**Origin (JSONL):** ONrunning 622 · AskRunningShoeGeeks 127 · runningshoes 55 · Sneakers 28 · runningfashion 2

**Valence (Excel):** pos 384 · neg 50 · mixed/neutral 400 · dominant **positive**

**Identity vs emergent:** Excel = Yes — emergent (**E3**). Touches provisional **A5** (premium lifestyle) in use imagery; C2C often reads more casual than “elevated performance.”

**Equity implication:** High-frequency image theme for gap measurement; lifestyle salience may crowd running PODs — test in survey.

</details>

<details>
<summary><strong>5. Durability / longevity</strong> — n=674 (5.44%) · mixed/neutral</summary>

**Meaning:** Wear-out / longevity talk is common and contested — emergent perceived-quality risk.

**Origin (JSONL):** ONrunning 435 · AskRunningShoeGeeks 142 · runningshoes 70 · Sneakers 16 · runningfashion 11

**Valence (Excel):** pos 245 · neg 63 · mixed/neutral 366 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Yes — emergent (**E1**). Not in provisional A1–A5.

**Equity implication:** Excel: likely POP or contested vs peers; Valence critical for recommendation/loyalty implications.

</details>

<details>
<summary><strong>6. Performance / running / speed</strong> — n=574 (4.63%) · positive</summary>

**Meaning:** Running/performance role language appears, but ranks below style, fit, comfort, and lifestyle in this mine.

**Origin (JSONL):** AskRunningShoeGeeks **249** · runningshoes 133 · ONrunning 169 · runningfashion 21 · Sneakers 2 — geek/running spaces lead this theme.

**Valence (Excel):** pos 273 · neg 60 · mixed/neutral 241 · dominant **positive**

**Identity vs emergent:** Excel = Yes — emergent. Related to provisional **A2** (lightweight, energetic performance).

**Equity implication:** “Running brand” identity claims need survey Strength×Valence — C2C frequency is mid-pack vs lifestyle themes.

</details>

<details>
<summary><strong>7. Injury / support concerns</strong> — n=489 (3.95%) · positive*</summary>

**Meaning:** Support / stability / injury-adjacent talk appears in On-relevant texts.

**Origin (JSONL):** ONrunning 244 · AskRunningShoeGeeks 163 · runningshoes 75 · Sneakers 6 · runningfashion 1

**Valence (Excel):** pos 200 · neg 74 · mixed/neutral 215 · dominant **positive** (noisy — see note above)

**Identity vs emergent:** Excel = Yes — emergent. Not in provisional A1–A5.

**Equity implication:** Probe in qual/survey as risk or benefit by intended use; do not over-read the dominant-valence label.

</details>

<details>
<summary><strong>8. Cloud cushioning / cloud feel</strong> — n=460 (3.71%) · positive</summary>

**Meaning:** Cushioning / “cloud” ride language is present and positively skewed, but only rank #8.

**Origin (JSONL):** ONrunning 273 · AskRunningShoeGeeks 122 · runningshoes 56 · Sneakers 5 · runningfashion 4

**Valence (Excel):** pos 219 · neg 47 · mixed/neutral 194 · dominant **positive**

**Identity vs emergent:** Excel = Yes — emergent. Closest to provisional **A1** (soft / cushioned “cloud” ride).

**Equity implication:** Possible identity–image **strength gap** if inventory prioritizes CloudTec/cloud ride while C2C salience is mid-tier. Excel: candidate POD vs max-cushion peers — confirm Uniqueness.

</details>

<details>
<summary><strong>9. Switching / comparison shopping</strong> — n=434 (3.50%) · mixed/neutral</summary>

**Meaning:** Repertoire / comparison language (On vs others) — competitive behavior more than a product attribute.

**Valence (Excel):** pos 161 · neg 41 · mixed/neutral 232 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Yes — emergent. Not an identity association.

**Equity implication:** Useful for loyalty/switching and competitor design (`01_06` / `02_02`); reframing needed if used as an Image Matrix row.

</details>

<details>
<summary><strong>10. Premium / expensive / price</strong> — n=411 (3.32%) · mixed/neutral</summary>

**Meaning:** Price/premium talk mixes status cue and value objection.

**Valence (Excel):** pos 161 · neg 45 · mixed/neutral 205 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Yes — emergent (**E4**). Overlaps provisional **A5** on “premium”; C2C often contests value.

**Equity implication:** Measure relative price/value with perceived quality (`01_05`). Excel: likely POP or contested vs peers.

</details>

<details>
<summary><strong>11. Swiss / European / design-led</strong> — n=207 (1.67%) · mixed/neutral</summary>

**Meaning:** Country-of-origin / design-led cues appear at much lower frequency than style/lifestyle.

**Valence (Excel):** pos 64 · neg 15 · mixed/neutral 128 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Optional. Overlaps provisional **A3** (Swiss-engineered technical innovation).

**Equity implication:** If identity claims Swiss/tech, low C2C frequency is a hypothesized Strength gap. Excel: strong uniqueness candidate (geography) — verify Uniqueness scale.

</details>

<details>
<summary><strong>12. Lightweight / agile</strong> — n=188 (1.52%) · positive</summary>

**Meaning:** Lightweight/agile benefit language; positively skewed where coded; lower volume.

**Valence (Excel):** pos 99 · neg 18 · mixed/neutral 71 · dominant **positive**

**Identity vs emergent:** Excel = Optional. Overlaps provisional **A2**.

**Equity implication:** Secondary image theme — include if inventory A2 needs a matched image item.

</details>

<details>
<summary><strong>13. Trendy / hype / status</strong> — n=105 (0.85%) · mixed/neutral</summary>

**Meaning:** Hype/status talk is thinner than Style frequency but related (Excitement personality cues).

**Valence (Excel):** pos 36 · neg 9 · mixed/neutral 60 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Optional. Related to provisional **A4** / lifestyle signaling.

**Equity implication:** Supports Excitement personality hypothesis; keep separate from Style n=1,654.

</details>

<details>
<summary><strong>14. Celebrity / Roger Federer</strong> — n=74 (0.60%) · mixed/neutral</summary>

**Meaning:** Celebrity / Roger line mentions exist but are low-volume in this mine.

**Valence (Excel):** pos 25 · neg 2 · mixed/neutral 47 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Optional. Classic association type (`01_04`); not a provisional A1–A5 label.

**Equity implication:** Excel: strong uniqueness candidate (celebrity) — frequency ≠ Strength.

</details>

<details>
<summary><strong>15. Unique / distinctive ride (CloudTec)</strong> — n=59 (0.48%) · mixed/neutral</summary>

**Meaning:** Explicit CloudTec / distinctive-ride language is the **lowest** Key_Associations frequency — sharp contrast to Style (1,628).

**Valence (Excel):** pos 23 · neg 5 · mixed/neutral 31 · dominant **mixed/neutral**

**Identity vs emergent:** Excel = Optional. Closest to provisional **A3** tech + **A1** uniqueness claims.

**Equity implication:** If identity leans on CloudTec uniqueness, C2C salience is thin — priority survey Uniqueness × Strength check. Excel: strong uniqueness candidate (tech naming).

</details>

---

## Provisional identity ↔ C2C map (scaffolding only)

| Provisional code | Provisional label | Closest Key_Associations theme(s) | Excel n |
| --- | --- | --- | ---: |
| A1 | Soft / cushioned “cloud” ride | #8 Cloud cushioning / cloud feel | 460 |
| A2 | Lightweight, energetic performance | #12 Lightweight / agile; #6 Performance / running / speed | 188; 574 |
| A3 | Swiss-engineered technical innovation | #11 Swiss / European / design-led; #15 Unique / distinctive ride (CloudTec) | 207; 59 |
| A4 | Stylish / design-forward athletic aesthetic | #1 Style / fashion / aesthetics; #13 Trendy / hype / status | 1,628; 105 |
| A5 | Premium / elevated running lifestyle | #4 Everyday / lifestyle wear; #10 Premium / expensive / price | 834; 411 |

**Emergent (not in provisional A-list):** Fit #2 (1,080); Durability #5 (674); Injury/support #7 (489); Switching #9 (434). Comfort #3 (874) is emergent in Excel and may partially overlap A1.

---

## Limits

- Rank/valence numbers from live Excel `Key_Associations` (On-relevant denominator **12,392**).  
- Subreddit crosstab from JSONL recomputation (`OnCloud_Associations_By_Source.md`); theme totals match Excel.  
- Heuristic valence ≠ survey favorability.  
- Theme multi-label possible (one record can hit multiple themes).  
- r/OnRunning inflates absolute association volume (~88.7% of On-relevant hits).  
- Paste official Identity Matrix before final gap instruments.
