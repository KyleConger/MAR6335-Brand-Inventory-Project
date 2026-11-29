# On Cloud — C2C Subreddit Sentiment & Knowledge Breakdown

**Course:** MAR6335 Brand Audit — Brand Exploratory  
**Brand:** On / On Cloud / On Running  
**Primary evidence:** `OnCloud_C2C_Brand_Exploratory.xlsx` (`Mentions_By_Source`, `Quote_Bank`, `Methodology`)  
**Supporting drafts:** `OnCloud_C2C_Results_Draft.md`, `OnCloud_Brand_Exploratory_FULL_DRAFT.md`, `OnCloud_QUOTE_VERIFICATION_LIST.md`  
**Generated for:** source-by-source interpretation of Reddit C2C (not a population sentiment score)

---

## How to read this note

| Layer | What it is | What it is not |
| --- | --- | --- |
| **Volume** | Exact counts from Excel `Mentions_By_Source` | Awareness % or market share |
| **Sentiment evidence** | Themes supported by curated `Quote_Bank` rows + draft framing | Per-subreddit % positive/negative across all hits (workbook does **not** roll valence up by subreddit) |
| **Knowledge level** | **Inferred** from community purpose + language depth in cited quotes | A scored survey construct; no knowledge scale was coded in the mine |

**Hard limits (apply to every row below):** Enthusiast Reddit ≠ general target market; heuristic valence is a keyword proxy; r/OnRunning treats nearly all comments as On-relevant by community context; Quote_Bank is curated/diversified for exhibits (not a random sample of hits). See Excel `Methodology` Limitations.

**Overall mine (context):** 298,854 records scanned → 12,492 On-relevant hits (4.18%). Association/loyalty/personality totals in the Excel are **pooled** across sources, not source-split.

---

## Volume summary (exact from Excel)

| Subreddit | Files in mine | Records scanned | On-relevant hits | Hit rate(s) |
| --- | --- | --- | --- | --- |
| **ONrunning** | comments only | 11,319 | **10,991** | 97.1% |
| **AskRunningShoeGeeks** | posts + comments | 23,668 posts; 53,300 comments | **496** posts; **251** comments (**747** combined) | 2.10% posts; 0.47% comments |
| **runningshoes** | posts + comments | 3,964 posts; 31,315 comments | **164** posts; **257** comments (**421** combined) | 4.14% posts; 0.82% comments |
| **runningfashion** | comments only | 47,823 | **167** | 0.35% |
| **Sneakers** | posts + comments | 12,150 posts; 115,315 comments | **42** posts; **124** comments (**166** combined) | 0.35% posts; 0.11% comments |

**Share of On-relevant hits (derived from table above; not a separate Excel field):** ONrunning ≈ 88.0% (10,991 / 12,492); AskRunningShoeGeeks ≈ 6.0%; runningshoes ≈ 3.4%; runningfashion ≈ 1.3%; Sneakers ≈ 1.3%. Volume is dominated by the brand community extract.

---

## 1. r/ONrunning (brand community)

### Volume
- **10,991** On-relevant of **11,319** comments scanned (97.1%).
- Comments-only extract; no posts file in this mine.
- Match rule `subreddit_onrunning` alone accounts for **10,991** tagged records (Excel rule-tag counts) — volume is structurally inflated vs phrase-matched hits elsewhere.

### Sentiment evidence (quote-backed; not a rate)
Curated Quote_Bank rows from this sub: **Q21, Q36, Q40** (2 mixed/neutral, 1 positive in the curated set — **not** a community sentiment %).

Documented tones:
- **SKU / use fencing (mixed/neutral):** Cloud 5/6 framed as walk/work, not running; performance SKUs (Cloudboom, Cloudultra) named as the “actual” runners (Q21). Aligns with draft “split intended purpose” finding.
- **Durability criticism among fans (mixed/neutral):** On said to feel “pretty dead” sooner (~600 km vs ~800 km for a typical shoe); speaker notes this is an On-fan page so others may disagree (Q36).
- **Lifestyle/travel comfort (positive):** Cloudtilt praised for long walking; Cloudmonster recommended for travel (Q40).

**Draft implication:** Brand-community talk can sound loyal *and* critical (durability, wrong-SKU use). Do not read raw hit volume as pure advocacy.

### Inferred knowledge level
**High brand/product knowledge (owner–insider).** Speakers distinguish lifestyle vs performance SKUs by name and use case, and cite mileage/durability benchmarks. Knowledge is **product-line literate**, not necessarily “geek comparison shopping” vs Asics/Saucony the way AskRunningShoeGeeks is. **Bias:** community self-selection may over-represent owners and under-represent rejectors.

---

## 2. r/AskRunningShoeGeeks (enthusiast advice)

### Volume
- **747** On-relevant combined (496 posts + 251 comments) from **76,968** scanned.
- Second-largest hit pool after ONrunning; strongest **non-brand-community** spontaneous mention volume in this mine.

### Sentiment evidence (quote-backed; not a rate)
Curated Quote_Bank rows: **12** from this sub (Excel diversifies up to ~12 per sub). Curated valence labels skew **mixed/neutral** with some **positive** — again, curated exhibit mix, not hit-level %.

Documented tones:
- **Recommendation friction (mixed/neutral):** “The brand is rarely recommended here… more expensive and less durable than your average asics/adidas/nike” (Q19) — key perceived-quality / value evidence used in `OnCloud_C2C_Results_Draft.md`.
- **Performance interest with fit risk (positive label, mixed substance):** Cloudmonster Hyper ride praised until numbness/fit concern (Q06).
- **Head-to-head consideration (mixed/neutral → positive):** Cloudmonster Hyper vs Megablast / race-pace shopping (Q07, Q26); midsole/version confusion on Cloudboom Strike (Q30).
- **Lifestyle vs running correction (mixed/neutral):** Cloudtilt called “not a running shoe… more of a lifestyle shoe” (Q39).
- **Caveat on some rows:** figurative “running on clouds” / weak On-primary text appears in the bank (e.g., Q02, Q38) — residual false-positive / weak-match risk noted in Methodology.

**Draft implication:** Among shoe geeks, On is in the consideration set for some performance SKUs but faces **durability, price, and “rarely recommend”** social proof risk.

### Inferred knowledge level
**Highest technical / comparison knowledge in this set.** Language includes model vs model (Megablast, Adizero, Novablast), race goals, midsole variants, and injury/fit troubleshooting. Treat as **enthusiast expert discourse**, not average consumer knowledge.

---

## 3. r/runningshoes (performance running talk)

### Volume
- **421** On-relevant combined (164 posts + 257 comments) from **35,279** scanned.
- Posts show a relatively high On hit rate (**4.14%**) vs comments (**0.82%**) — first-run / review-style posts are a meaningful On surface in this extract.

### Sentiment evidence (quote-backed; not a rate)
Largest curated quote presence (**12** rows). Curated labels include many **positive** performance reviews plus sharp **lifestyle / overhype** critique — mixed story, not a single score.

Documented tones:
- **Performance convert / praise (positive):** Cloudmonster 3 Hyper “finally… a shoe that I actually want to run in,” after prior “glorified Sketchers / office athletic” disdain (Q01); mileage check-ins and race use (Q12); Cloudboom Strike multi-pair advocacy (~600 km) (Q14).
- **Loyal fan still switching trainers (positive framing, repertoire behavior):** replacing Cloudmonster 2s with Saucony while still a “loyal On fan” (Q13) — mid-pyramid / repertoire loyalty per draft.
- **Lifestyle / overhype critique (mixed/neutral → negative):** Cloud 5s as “default lifestyle shoe of suburbia” (Q05); Cloud 5s as overhyped, stiff, rock-trapping for distance (Q09).

**Draft implication:** Same subreddit carries **both** performance-SKU rehabilitation and **Cloud 5 lifestyle stigma** — supports identity–image tension (running brand vs suburbia shoe).

### Inferred knowledge level
**High running-performance knowledge.** Speakers use rotation roles (easy/tempo/race), km/mile thresholds, and named performance models (Cloudmonster, Cloudboom). Slightly more “review / rotation narrative” than AskRunningShoeGeeks’ Q&A geek framing, but still **enthusiast**, not casual.

---

## 4. r/runningfashion (style / run-adjacent culture)

### Volume
- **167** On-relevant of **47,823** comments (0.35%).
- Comments-only extract; low absolute On volume relative to scan size.

### Sentiment evidence (quote-backed; not a rate)
Curated Quote_Bank rows: **Q10, Q15, Q18, Q25, Q27** — all labeled **mixed/neutral** in the bank (small curated set; do not generalize to “100% neutral community”).

Documented tones:
- **Casual vs performance user imagery (mixed/neutral):** Most casual “Ons” wearers are on Cloud 6 / Cloudtilt, not Cloudmonster; trend/fashion framing (Q18) — used in results draft for lifestyle association.
- **Apparel use norms (mixed/neutral):** On running clothes for running, not other purposes (Q15); broader fashion-curve talk with weak On-shoe focus (Q10, Q27 — verify On-primary before citing).
- **Some durability/mileage voice (mixed/neutral):** ~400 km on Cloudmonster with traction still good (Q25) — fashion sub can still host runner-literate comments.

**Draft implication:** Strongest **style / casual-wear meaning** signal among the five for Cloud lifestyle SKUs; thin volume means treat as directional, not dominant proof.

### Inferred knowledge level
**Medium — fashion/use-context knowledge, variable shoe-tech depth.** Clear awareness of which On models read as casual vs serious running (Cloud 6/Tilt vs Cloudmonster), but discourse centers on **look, trend, and apparel crossover** more than foam/stack comparisons. Not “low awareness”; **different expertise axis** (style literacy > lab-geek specs).

---

## 5. r/Sneakers (general sneaker / lifestyle)

### Volume
- **166** On-relevant combined (42 posts + 124 comments) from **127,465** scanned.
- Lowest hit rates in the mine (**0.11%** comments; **0.35%** posts) despite the largest scan — On is sparsely present in broad sneaker talk relative to volume searched.

### Sentiment evidence (quote-backed; not a rate)
Curated Quote_Bank rows: **8** (mix of positive comfort praise and mixed/negative Skechers-style digs).

Documented tones:
- **Comfort / walking praise (positive):** Multiple OnCloud models for walking/hiking/long standing — “yet to wear a more comfortable shoe” (Q11).
- **Casual / gym-adjacent recommendation (mixed/neutral):** On Cloud suggested as more shock-absorbing than light casual shoes for steps/workouts (Q22).
- **Dismissive lifestyle framing (mixed/neutral):** “Ons are trash… 1 step up from Sketchers” (Q24); competitor comfort framed as better than “oncloud fad” (Q23).
- **False-positive / figurative risk:** Some bank rows use “walking on clouds” for **other** brands (e.g., Q08 NB 9060) — Methodology residual risk; verify before exhibit use (`OnCloud_QUOTE_VERIFICATION_LIST.md`).

**Draft implication:** When On appears, meaning skews to **comfort / casual / fad**, with polarized slang — less performance-SKU rehabilitation than r/runningshoes.

### Inferred knowledge level
**Lower running-tech knowledge; moderate lifestyle footwear familiarity.** Talk emphasizes comfort, dirtability, and casual use more than race rotations or midsole variants. Model specificity is thinner than geek/running subs. Interpret as **broader sneaker culture**, not On-expert or shoe-geek knowledge.

---

## Cross-source comparison

| Dimension | Highest / strongest signal | Lowest / weakest signal | Takeaway |
| --- | --- | --- | --- |
| **On-relevant volume** | ONrunning (10,991) | runningfashion (167) ≈ Sneakers (166) | Brand sub dominates; non-brand C2C is sparse but more “market-like” for image outside owners |
| **Spontaneous mention density (hit rate)** | ONrunning (97.1% by design); then runningshoes posts (4.14%) | Sneakers comments (0.11%) | Outside the brand sub, On is uncommon in general sneaker chatter relative to scan size |
| **Critical / skeptical edge** | AskRunningShoeGeeks (“rarely recommended”; price/durability); runningshoes Cloud 5 overhype | ONrunning still voices durability concerns but from fan context | Enthusiast non-brand spaces surface recommendation barriers |
| **Performance rehabilitation** | runningshoes (Cloudmonster Hyper / Cloudboom Strike reviews) | Sneakers / runningfashion (lifestyle/comfort) | Performance meaning is concentrated in running-specialty subs |
| **Lifestyle / suburbia / fad image** | runningshoes (Q05/Q09), runningfashion (Q18), Sneakers (Q24) | — | Lifestyle stigma appears across multiple non-geek and geek spaces |
| **Inferred knowledge** | AskRunningShoeGeeks ≥ runningshoes > ONrunning (brand-SKU) > runningfashion (style) > Sneakers (casual) | Sneakers | Knowledge is multi-dimensional: geek ≠ fashion literacy |

**Pooled Excel findings to keep source-aware:** Top associations (style, fit, comfort, lifestyle, durability, performance) and loyalty/personality counts are **not** broken out by subreddit in the workbook. r/OnRunning’s weight means pooled frequencies likely over-index brand-community language unless you privilege AskRunningShoeGeeks + runningshoes for “outside-in” image.

---

## Limits (do not overclaim)

1. **No fake / invented per-subreddit sentiment %.** The Excel does not publish positive/negative counts by subreddit for all 12,492 hits. Quote_Bank valence tallies are **curated exhibit mixes** only.
2. **ONrunning inflation.** Treating the brand sub as On-relevant by default drives ~88% of hits; loyalty and association frequencies can skew owner-heavy (Methodology + Executive_Summary caveat).
3. **Incomplete extracts.** ONrunning and runningfashion are comments-only in this mine; posts may exist on Reddit but are not in the scanned files listed in Methodology.
4. **Heuristic valence & residual false positives.** Keyword valence; figurative “clouds” / weak matches can enter Quote_Bank — verify permalinks before report citation.
5. **Knowledge is inferred.** No unaided/aided knowledge or expertise scale was measured; levels above are qualitative judgments from community role + quote language for exploratory design (qual probes / survey segments), not CBBE awareness scores (`01_03` / `03_08`).
6. **Stratified sample JSON (`_c2c_sample_summary.json`) is a separate, earlier/partial pass** with different scan totals — do **not** mix those hit counts with the Excel 12,492 figure. This note uses the Excel workbook as primary.

---

## Implications for Brand Exploratory methods

- **Qualitative probes:** Sample both geek (fit, durability, recommend norms) and lifestyle/sneaker speakers (suburbia/fad, comfort) — meanings diverge by knowledge community.
- **Survey:** Do not use Reddit volume as awareness %. Use unaided → aided → recognition (`03_08`). Consider segmenting respondents by running expertise vs lifestyle footwear use when rating Strength/Valence/Uniqueness.
- **Image matrix:** Weight AskRunningShoeGeeks + runningshoes + runningfashion/Sneakers quotes for **outside** image; use ONrunning for owner vocabulary and SKU fencing, with explicit bias note.

---

## Source map

| Artifact | Use in this note |
| --- | --- |
| `OnCloud_C2C_Brand_Exploratory.xlsx` → Mentions_By_Source | Exact volumes / hit rates |
| Same → Quote_Bank | Sentiment evidence quotes (Q01–Q40) |
| Same → Methodology / Executive_Summary | Matching rules, limitations, pooled study size |
| `OnCloud_C2C_Results_Draft.md` | Course framing; which quotes already carry into results prose |
| `OnCloud_QUOTE_VERIFICATION_LIST.md` | Reminder that exhibit quotes still need permalink checks |
