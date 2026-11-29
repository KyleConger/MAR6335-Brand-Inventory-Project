# On Cloud — Survey Results Analysis

**Source file:** `Athletic Shoe Survey Results.xlsx` (project root)  
**Sheets in workbook:** **1** — `Responses` only (Qualtrics export)  
**Analysis set:** Finished responses with Response Type ≠ Preview → **n = 130**  
(Finished total 131 including 1 preview excluded; 3 incomplete rows not in analysis set)  
**Field window (RecordedDate in file):** 2026-11-18 → 2026-11-25 (plus a few incomplete timeouts later)  
**GenAI note:** Composer computed means/frequencies from the export; student should verify against Qualtrics codebook for unlabeled choice codes.

**Critical measurement gap:** This fielded instrument does **not** contain assignment-style **Strength / Valence / Uniqueness (1–5)** batteries for provisional A1–A5 or emergent E1–E4. Brand Image Matrix SVU cells therefore **cannot** be filled from this file without inventing data. Proxies below use multi-select associations (q6), 1–7 agree items (q7), and other batteries.

---

## 0. Sample context

| Metric | Value |
| --- | --- |
| Analysis n | **130** |
| Ever owned On (q13 code **1**) | **74** (56.9%) |
| Never owned (q13 code **4**) | **55** (42.3%); 1 blank |
| Main shoe purpose (q1) | Walking/everyday **60**; Running/training **37**; Gym **22**; Other **8**; Sports **4** (codes mapped 3/1/2/6/4) |
| Age (q18 codes) | Code **2** = 94 (72.3%); code 3 = 24; others sparse — **codebook needed for age bands** |
| “What best describes you?” (q19) | Code **2** = 82; code 1 = 27; code 3 = 14; code 6 = 6 — **codebook needed** |
| Typical shoe spend (q16) | Code **2** = 82; code 3 = 32 — **codebook needed** |
| Run/exercise frequency (q17) | Code **4** = 68; code 5 = 41 — **codebook needed** |

**Context for Brand Exploratory:** Convenience / class-adjacent athletic-shoe survey with **high On ownership (74/130)** and high aided On awareness — **not** a general-population awareness study. Heavy walking/everyday use (60) alongside runners (37).

---

## 1. Awareness (`01_03` pyramid proxies)

| Stage | Operationalization in this export | Count | % of n=130 |
| --- | --- | ---: | ---: |
| Top-of-mind (first brand coded On) | First comma-segment of unaided list matches On/On Cloud/On Running | **10** | **7.7%** |
| Unaided recall (any) | Open “first three brands” mentions On / On Cloud / On Running | **36** | **27.7%** |
| Aided familiarity (select-all) | q3 includes brand code **4** = On (On Running) | **116** | **89.2%** |
| Rated familiarity (1–5) | q4 “How familiar… On (On Running)” mean | mean **4.05** (n=130; SD 1.17) | — |

### Unaided brand mentions (any of first-three list; multi-count)

| Brand | Count | % of n=130 |
| --- | ---: | ---: |
| Nike | 115 | 88.5% |
| Adidas | 80 | 61.5% |
| Brooks | 46 | 35.4% |
| Hoka | 42 | 32.3% |
| **On** | **36** | **27.7%** |
| New Balance | 34 | 26.2% |
| ASICS | 23 | 17.7% |

### Mean familiarity (1–5; higher = more familiar)

| Brand | Mean | SD | n |
| --- | ---: | ---: | ---: |
| Nike | 4.88 | 0.33 | 130 |
| Adidas | 4.37 | 1.02 | 130 |
| New Balance | 4.16 | 1.16 | 130 |
| **On (On Running)** | **4.05** | **1.17** | **130** |
| Hoka | 3.76 | 1.17 | 130 |
| ASICS | 3.40 | 1.44 | 130 |
| Brooks | 3.16 | 1.45 | 130 |

**Read:** Recognition/familiarity for On is **strong in this sample**; unaided presence is **moderate** (behind Nike/Adidas/Brooks/Hoka). Matches C2C “presence among footwear discussants” better than a mass-market TOM claim.

---

## 2. Associations / brand image (`01_04`)

### 2a. No SVU matrix in export

| Planned (questionnaire shell) | Fielded (`Athletic Shoe Survey Results.xlsx`) |
| --- | --- |
| A1–A5 + E1–E4 × Strength / Valence / Uniqueness 1–5 | **Not present** |
| Brand Image Matrix fill | **Blocked** — see `OnCloud_Brand_Image_Identity_Gap_Template.xlsx` notes updated |

### 2b. Agree statements about On (q7; scale **1–7** in data)

| Statement (from export column label) | Mean | SD | n |
| --- | ---: | ---: | ---: |
| On shoes are comfortable | **5.37** | 1.49 | 130 |
| On products are stylish | **5.21** | 1.14 | 130 |
| On is credible | **5.09** | 1.51 | 130 |
| On is different from other shoe brands | **4.57** | 1.47 | 130 |
| On products are worth their price | **3.84** | 1.84 | 130 |

**Among owners only (n=74):** comfortable **5.65**; stylish **5.22**; credible **5.23**; different **4.41**; worth price **3.97**.

### 2c. Multi-select “attributes associate with On” (q6)

Codes **1–11** appear; **choice text not in the xlsx**. Frequencies (% of n=130 selecting code):

| Code | Count | % of n |
| --- | ---: | ---: |
| 10 | 78 | 60.0% |
| 9 | 69 | 53.1% |
| 8 | 66 | 50.8% |
| 7 | 66 | 50.8% |
| 1 | 65 | 50.0% |
| 2 | 65 | 50.0% |
| 4 | 65 | 50.0% |
| 5 | 63 | 48.5% |
| 6 | 14 | 10.8% |
| 11 | 10 | 7.7% |
| 3 | 4 | 3.1% |

**Action:** Paste Qualtrics recode labels before interpreting which attributes are “style” vs “Swiss” vs “durable.”

### 2d. Best single description (q8)

Codes: **1**=45, **3**=42, **2**=21, **4**=22 (1 blank). Labels **not in export**.

### 2e. Consider / avoid On (Q45 / Q49)

**Consider (biggest reason) — codes only:** 3=34, 1=28, 2=26, 8=25, 5=8, 4=6, 7=1 (2 blank).  
**Avoid (biggest reason) — codes only:** **9=54**, 8=21, 2=18, 6=15, 1=11, 3=9, 5=1 (1 blank).  

Other-text consider replies are mostly “All of the above” (repeated). Avoid other-text empty.

---

## 3. Category importance & purchase (KPC / loyalty-adjacent)

### Importance when buying athletic shoes (q5; **1–7**)

| Attribute | Mean | SD | n |
| --- | ---: | ---: | ---: |
| Durability | **6.15** | 0.98 | 130 |
| Comfort | **5.97** | 1.63 | 130 |
| Style | **5.90** | 1.52 | 130 |
| Affordable price | **5.05** | 1.34 | 130 |
| Lightweight feel | **4.90** | 1.56 | 130 |
| Innovative technology | **3.93** | 1.52 | 130 |
| Eco-friendly materials | **3.25** | 1.37 | 130 |

### Most likely purchase brand today (q9)

Raw codes: **5**=58, **4**=19, **6**=16, **2**=10, **1**=8, **3**=6, **7**=6, **8**=6 (1 blank).  
**Inferred label map (same order as q4 familiarity brands; confirm in Qualtrics):** 1 Nike, 2 Adidas, 3 Hoka, **4 On**, 5 Brooks, 6 New Balance, 7 ASICS, 8 Other.  
Under that map: Brooks leads stated “purchase today”; **On = 19/130 (14.6%)**. Other-text = “Berkinstock” repeated.

### Purchase likelihood On next 12 months (q10; **1–7**)

| Group | n | Mean |
| --- | ---: | ---: |
| All | 129 | **4.03** |
| Owners | 74 | **4.19** |
| Non-owners | 55 | **3.82** |

---

## 4. Loyalty (`01_06`) — NPS & owners

### NPS (0–10 recommend On)

| Group | n | Mean | Promoters (9–10) | Passives (7–8) | Detractors (0–6) | NPS |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| All respondents | 129 | 5.24 | 33 | 36 | 60 | **−20.9** |
| Owners only | 74 | 5.97 | 25 | 21 | 28 | **−4.1** |
| Non-owners | 55 | 4.26 | 8 | 15 | 32 | **−43.6** |

**Caveat:** Asking non-owners to recommend On pulls NPS down; **owner NPS is still negative (−4.1)**. Not comparable to brand-published NPS without the same base.

### Owner satisfaction (q15; **1–10**; owners n=74)

| Dimension | Mean | SD |
| --- | ---: | ---: |
| Product quality | **8.78** | 1.58 |
| Overall satisfaction | **8.78** | 1.21 |
| Customer service | **8.42** | 1.26 |
| Product durability | **8.39** | 1.42 |
| Product value | **8.30** | 1.47 |

Experienced issues when purchasing On (q20): Yes code **1** = **20**; No code **2** = **56** (among those answering; aligns with owner path).

**Open issue themes (20 yes responses; only 9 unique strings — several exact repeats):** narrow toe box / hot spots; cloud foam flattens after ~mile 8; “dad-core fashion runners”; price vs Brooks; stylish but not durable for gym; blisters; Hoka switch comparison. Treat as **directional owner friction** matching C2C fit/durability/lifestyle; **data-quality caution** because identical strings repeat.

---

## 5. Brand personality (`02_03` Aaker cues; scale **1–8** in data)

| Facet | Mean | SD | n |
| --- | ---: | ---: | ---: |
| **Sophistication** | **6.09** | 1.59 | 130 |
| Competence | 5.28 | 1.90 | 130 |
| Excitement | 5.01 | 1.85 | 130 |
| Sincerity | 4.95 | 2.14 | 130 |
| **Ruggedness** | **3.39** | 2.40 | 130 |

---

## 6. Comparison to C2C findings

| Theme | C2C (live Excel Key_Associations / related) | Survey (this file) | Alignment |
| --- | --- | --- | --- |
| Style salience | Rank 1 style n=1,628 | Stylish agree mean **5.21**/7; style importance **5.90**/7 | **Aligned** — style is strong |
| Comfort | Rank 3 comfort; PQ comfort positive | Comfortable agree **5.37**/7 (highest q7); comfort importance **5.97** | **Aligned** |
| Lifestyle use | Rank 4 everyday/lifestyle n=834; VOC “suburbia” | Purpose walking/everyday **60**/130; style/lifestyle talk in open issues | **Aligned** directionally |
| Fit risk | Rank 2 fit n=1,080 mixed | Open issues: narrow toe box / hot spots / blisters (repeated) | **Aligned** (qualitative owner text) |
| Durability risk | Rank 5 n=674 mixed; Q16 “less durable” | Durability **most important** category attribute (6.15) but owner durability sat still high (8.39); issues mention flat foam / not durable for gym; worth-price agree **lowest** (3.84) | **Partially aligned** — importance + value tension clear; closed-end durability sat high among owners |
| Performance legitimacy doubt | Performance assoc #6; geek “Doubt” | On purchase-today inferred **14.6%**; q10 mid-scale 4.03; uniqueness/differentiation mid (4.57) | **Compatible** — On not default purchase brand |
| Premium / price | C2C premium theme; contested value | Worth price **3.84**; avoid reason code **9** most common (54) — likely price if codebook confirms | **Likely aligned** pending Q49 labels |
| Personality Excitement + Sophistication | C2C cue freqs Excitement 268 > Sophistication 239 | Survey means: **Sophistication 6.09 > Competence 5.28 > Excitement 5.01**; Ruggedness low | **Partially aligned** — sophistication confirmed; excitement not #1 in this sample |
| Competitor set Asics/Nike/Hoka | C2C co-mention leaders | Unaided Nike/Adidas/Brooks/Hoka strong; inferred purchase-today Brooks leads | **Aligned** competitive set (Brooks heavier here than in Reddit co-mentions) |

---

## 7. Brand Image Matrix status

| Item | Status |
| --- | --- |
| SVU means for A1–A5 / E1–E4 | **Not available** in survey export |
| `OnCloud_Brand_Image_Identity_Gap_Template.xlsx` → Brand_Image_Matrix | Strength/Valence/Uniqueness left **blank**; notes point to this analysis |
| Recommended next step | Re-field or add Qualtrics block with assignment SVU scales for A1–A5 + E1–E4; or map q7 proxies only as **non-SVU** image evidence in the report narrative |

**Proxy narrative (not SVU):** Consumers in this sample rate On highly on **comfortable** and **stylish**, moderately on **different/credible**, and weakly on **worth the price** — consistent with C2C style/comfort strength and value/durability tension.

---

## 8. Limits / data-quality notes

1. Single-sheet Qualtrics export — **no codebook** for q6/q8/Q45/Q49/q9/q16–q19 choice labels (except where column headers name brands).  
2. **No Strength/Valence/Uniqueness** association battery — Image Matrix cannot be completed to assignment spec from this file.  
3. Sample is On-heavy (56.9% owners) and likely class/network recruited — awareness %s are **not** population estimates.  
4. Owner open-end issues show **exact duplicate strings** — possible shared prompts, copy-paste, or synthetic fill; use cautiously.  
5. NPS among non-owners is hard to interpret; prefer owner NPS (−4.1) with caveat.  
6. Scales differ by battery (familiarity 1–5; importance/agree 1–7; personality 1–8; sat/NPS 0–10/1–10).

---

## 9. Top findings (for parent / slide narrative)

1. **n=130** finished field responses (preview excluded); **74 On owners**.  
2. **Awareness:** unaided On **27.7%**; aided **89.2%**; familiarity mean **4.05**/5 — strong recognition in-sample, modest unaided.  
3. **Image proxies:** highest agrees = **comfortable (5.37)** and **stylish (5.21)**; lowest = **worth price (3.84)** — echoes C2C style/comfort vs value tension.  
4. **Loyalty mixed/weak:** owner NPS **−4.1**; all-respondent NPS **−20.9**; purchase likelihood ~**4.0**/7.  
5. **Personality:** **Sophistication** leads (**6.09**/8); **Ruggedness** lowest (**3.39**) — partly confirms C2C sophistication skew.  
6. **SVU Image Matrix:** **cannot fill** — fielded survey lacks Strength/Valence/Uniqueness items.
