# On Cloud — Slide 4 Evidence Pack

**Slide title (deck):** C2C Findings: Quality, Loyalty, Personality  
**Slide claims (user text):**  
1. Serious runners often doubt On as a true performance brand.  
2. Fit and durability are contested versus Asics, Nike, and Hoka.  
3. Loyalty looks mixed; personality skews exciting and sophisticated.

**Primary workbook:** `OnCloud_C2C_Brand_Exploratory.xlsx` (live)  
**Denominator:** 12,392 On-relevant hits (`Executive_Summary`; 4.15% of 298,854 scanned)  
**Related:** `OnCloud_Associations_By_Source.md`, `OnCloud_C2C_Funny_Informative_Quotes.md`, `Quote_Bank`

**Rule:** Exact Excel / recomputed JSONL / curated Quote_Bank only. No invented counts. Co-mention ≠ preference. Heuristic valence ≠ survey favorability.

---

## Clause 1 — “Serious runners often doubt On as a true performance brand.”

### Quantitative / thematic evidence

| Metric | Value | Sheet / source |
| --- | --- | --- |
| Performance / running / speed association | **n=574** · **4.63%** of On-relevant · rank **#6** | Key_Associations |
| Everyday / lifestyle wear | **n=834** · **6.73%** · rank **#4** | Key_Associations |
| Style / fashion / aesthetics | **n=1,628** · **13.14%** · rank **#1** | Key_Associations |
| Unique / distinctive ride (CloudTec) | **n=59** · **0.48%** · rank **#15** (lowest) | Key_Associations |
| Perceived Quality — Performance / speed | **n=463** · dominant valence heuristic **positive** (pos 225 / neg 49) | Perceived_Quality |
| Lifestyle salience > performance salience | Lifestyle 834 + Style 1,628 both **above** Performance 574 | Key_Associations |

**Interpretation (analysis, not a new number):** In this C2C mine, lifestyle/style talk outranks performance talk; CloudTec uniqueness language is rare. That supports a **hypothesis** that many discussants do not treat On first as a serious performance brand — especially outside the brand sub.

### Subreddit origin (performance vs lifestyle)

From JSONL recomputation matching mine rules (`OnCloud_Associations_By_Source.md`; totals = Excel):

| Theme | Total n | ONrunning | AskRunningShoeGeeks | runningshoes | Sneakers | runningfashion |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Performance / running / speed | 574 | 169 | **249** | 133 | 2 | 21 |
| Everyday / lifestyle wear | 834 | 622 | 127 | 55 | 28 | 2 |
| Style / fashion / aesthetics | 1,628 | 1,149 | 283 | 125 | 44 | 27 |

- **Performance talk is mostly outside the brand sub:** 405 / 574 = **70.6%** from non–ONrunning (AskRunningShoeGeeks + runningshoes dominate).  
- **Lifestyle/style absolute volume is ONrunning-heavy**, but lifestyle still has material geek/running presence (127 + 55 lifestyle; 283 + 125 style).  
- Enthusiast spaces debate On as a **runner’s shoe**; brand-community volume alone does not prove performance legitimacy.

### Quote evidence (exact; verify permalinks)

| ID / note | Exact / core line | Score | Subreddit | Why it supports Clause 1 |
| --- | --- | ---: | --- | --- |
| Funny-quotes opener | `"On cloud has good running shoes" Doubt` | 55 | AskRunningShoeGeeks | Direct performance-brand skepticism in a geek advice sub. |
| Quote_Bank Q16 | “The brand is rarely recommended here… more expensive and less durable than your average asics/adidas/nike etc” | 17 | AskRunningShoeGeeks | Recommend norms among serious shoe discussants. |
| Quote_Bank Q01 | “…glorified Sketchers for people who work in offices…” / “finally made a shoe that I actually want to run in” | 84 | runningshoes | Prior disdain = lifestyle/office image; convert implies doubt was default. |
| Quote_Bank Q04 | “Ain't nobody hyping On Cloud 5s. It's just the default lifestyle shoe of suburbia.” | 53 | runningshoes | Lifestyle, not performance, framing. |
| Quote_Bank Q07 | Cloud 5s “everywhere… pods constantly trap rocks… way too stiff for actual distance running” | 39 | runningshoes | Distance-running rejection of lifestyle hero SKU. |
| Quote_Bank Q17 | “On Cloud 5/6 etc are for walking or wearing to work. On make actual road and trail running shoes such as Cloudboom, Cloudultra…” | 15 | ONrunning | Even owners fence lifestyle SKUs away from “true” running. |

**Caveat:** Performance PQ dominant valence is **positive** in the lexicon heuristic — that means *when* performance language appears it is not uniformly negative; the Slide 4 claim is about **doubt / legitimacy / recommend norms and lifestyle outranking performance**, not “zero positive performance talk.”

---

## Clause 2 — “Fit and durability are contested versus Asics, Nike, and Hoka.”

### Fit & durability — contested (Excel)

| Construct | Sheet | n | Dominant valence | pos | neg | mixed/neutral (assoc only) |
| --- | --- | ---: | --- | ---: | ---: | ---: |
| Fit / sizing / narrow | Key_Associations | **1,080** (8.72%, rank 2) | **mixed/neutral** | 327 | 157 | 596 |
| Fit / sizing | Perceived_Quality | **1,151** | **mixed/neutral** | 348 | 161 | — |
| Durability / longevity | Key_Associations | **674** (5.44%, rank 5) | **mixed/neutral** | 245 | 63 | 366 |
| Durability | Perceived_Quality | **790** | **mixed/neutral** | 310 | 65 | — |

Excel `Perceived_Quality` **Synthesis** (analysis cell, not a count): soft/cloud cushioning and aesthetics often praised; **fit (narrow) and durability/price frequently contested**; relative framing vs Hoka / Nike / Brooks/Asics common.

### Versus Asics, Nike, Hoka — co-mention evidence

`Competitor_Comparisons` (co-mentions **in On-relevant texts**; not win/loss):

| Competitor | co_mention_n | pct_of_on_hits | Sheet positioning hypothesis |
| --- | ---: | ---: | --- |
| **Asics** | **326** | 2.63% | Reliable daily-trainer / comfort POP comparison |
| **Nike** | **284** | 2.29% | Performance/racing or mainstream athletic benchmark |
| **Hoka** | **263** | 2.12% | Often max-cushion / stack alternative |

These three are the **top three** co-mentioned competitors in the sheet — exactly the set named on the slide.

### Fit / durability by subreddit (association themes)

| Theme | Total | ONrunning | AskRunningShoeGeeks | runningshoes | Sneakers | runningfashion |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Fit / sizing / narrow | 1,080 | 763 | 206 | 81 | 11 | 19 |
| Durability / longevity | 674 | 435 | 142 | 70 | 16 | 11 |

Non–ONrunning share: Fit **29.4%** (317); Durability **35.5%** (239) — contested talk is **not only** brand-sub volume.

### Quote evidence

| ID | Exact / core line | Score | Subreddit | Maps to |
| --- | --- | ---: | --- | --- |
| Q16 | “…more expensive and **less durable** than your average **asics/adidas/nike** etc” | 17 | AskRunningShoeGeeks | Durability + named peers (Asics/Nike; Adidas also) |
| Q05 | “ride is really amazing until the **numbness** ruins it” (fit/bloodflow) | 49 | AskRunningShoeGeeks | Fit contested |
| Q31 | “ON… tendency of feeling pretty dead after **600** [km]… average… about **800**” | 9 | ONrunning | Durability contested even among fans |
| Q07 | Cloud 5s stiff / rock-trapping for distance; Hoka Clifton named in same post | 39 | runningshoes | Quality + Hoka co-frame |

**Caveat:** Co-mention counts prove **comparative consideration**, not that On loses head-to-heads on fit/durability in a scored test. Q16 is the cleanest single line tying durability + Asics/Nike (Adidas also). Hoka is evidenced via Competitor_Comparisons n=263 + slide/synthesis framing, not that same Q16 sentence.

---

## Clause 3a — “Loyalty looks mixed”

### Exact Loyalty_Signals counts

| Signal | code | frequency_n | Pyramid link (sheet) |
| --- | --- | ---: | --- |
| Advocacy / recommend language | advocacy_recommend | **317** | 01_06 |
| Strong criticism | criticism_intensity | **286** | 01_06 |
| Switching / rejection | switching_away | **130** | 01_06 |
| Repurchase / multiple-pair | repurchase_intent | **130** | 01_06 |
| Affective commitment / favorite | committed_love | **124** | 01_06 |

**Mixed pattern (evidence arithmetic, not a new metric):** Advocacy (317) and criticism (286) are the two largest loyalty codes and are **close in magnitude**. Switching-away (130) ≈ repurchase (130). Committed-love (124) is the smallest of the five.

`Executive_Summary` restates the same five counts and notes NPS-style language is **not** a computed NPS.

### Quote evidence (mixed loyalty)

| ID | Point | Score | Sub |
| --- | --- | ---: | --- |
| Q12 | Third pair Cloudboom Strike; ~600 km — advocacy / repurchase | 30 | runningshoes |
| Q10 | “champion shoe” / 200-mile check-in — advocacy | 37 | runningshoes |
| Q11 | “loyal On fan” **replacing** Cloudmonster 2s with Saucony — repertoire / switch | 30 | runningshoes |
| Q01 | Prior disdain → performance convert — conditional loyalty | 84 | runningshoes |
| Q16 | “rarely recommended here” — weak advocacy norms | 17 | AskRunningShoeGeeks |

**Caveat:** Workbook has **no** loyalty×subreddit crosstab. Do not invent one. Pattern is pool-level among On-relevant texts (ONrunning-inflated).

---

## Clause 3b — “Personality skews exciting and sophisticated”

### Exact Brand_Personality cue frequencies (Aaker mapping)

| Aaker facet (sheet label) | cue_frequency_n | Rank among facets |
| --- | ---: | ---: |
| **Excitement** (trendy / up-to-date / daring) | **268** | **1st** |
| **Sophistication** (premium / design / Swiss) | **239** | **2nd** |
| Ruggedness (outdoorsy / athletic) | 181 | 3rd |
| Competence (technical / engineered) | 158 | 4th |
| Sincerity (honest / wholesome) | 67 | 5th (sparse) |

Sheet **ANALYSIS** hypothesis (analysis cell): On skews **Excitement + Sophistication**, with Competence secondary; Sincerity thinner — confirm with survey ratings (`02_03` / `03_08`).

Supporting association volume (not personality scores): Style n=1,628; Trendy/hype n=105; Swiss/design-led n=207; Premium/price n=411 — consistent with Excitement/Sophistication **language**, not survey personality means.

### Quote color (optional)

| ID | Line | Why |
| --- | --- | --- |
| Q01 | “glorified Sketchers… coworkers… athletic outside of work” | Status / Excitement-adjacent user imagery |
| Q04 | “default lifestyle shoe of suburbia” | Lifestyle sophistication/status frame (mixed valence) |

**Caveat:** Personality rows are **cue lexicon frequencies**, not rated Aaker scores. “Skews” = relative ordering of cues in this mine.

---

## One-page proof map (for parent / speaker)

| Slide clause | Strongest numeric anchors | Strongest quote anchors | Origin note |
| --- | --- | --- | --- |
| Performance doubt | Performance #6 (574) < Lifestyle (834) & Style (1,628); CloudTec 59 | “Doubt”; “rarely recommended”; Sketchers/office; suburbia; Cloud 5 not for distance | Performance 70.6% outside ONrunning |
| Fit & durability contested vs Asics/Nike/Hoka | Fit PQ 1,151 mixed; Durability PQ 790 mixed; Asics 326, Nike 284, Hoka 263 | Q16 durability vs asics/nike; Q05 numbness; Q31 600 vs 800 km | Fit/Durability ~29–36% outside ONrunning |
| Loyalty mixed | Advocacy 317 vs Criticism 286; switch 130 ≈ repurchase 130 | Loyal fan switching; rarely recommended; multi-pair Cloudboom | Pool-level only |
| Personality Excitement + Sophistication | Excitement 268 > Sophistication 239 > … > Sincerity 67 | Sketchers/suburbia status imagery | Cue frequencies, not survey |

---

## Method limits (apply to all clauses)

1. Multi-label theme coding — counts overlap across themes.  
2. r/ONrunning ≈ 88.7% of On-relevant hits — absolute volumes skewed.  
3. Competitor co-mention ≠ preference or quality ranking.  
4. Heuristic valence / personality cues are proxies.  
5. Quote_Bank is curated exhibits — verify permalinks before final slides.  
6. No PPT edit / no commit in this pass.
