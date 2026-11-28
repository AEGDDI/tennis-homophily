# Tennis Homophily — Project Rules for Claude

## Mandatory sync rule
Any change to the regression models MUST update all four files atomically:

1. **`code/analysis/homophily.ipynb`** — re-execute the relevant cells after editing
2. **`code/stata/homophily.do`** — keep in sync with the notebook (same spec, same controls, same FE)
3. **`output/report.html`** — update every affected table with new AME values, SEs, p-values, N
4. **`output/report.pdf`** — regenerate from report.html using:
   ```
   msedge.exe --headless --print-to-pdf="<TEMP>/report_out.pdf" \
     "file:///<repo>/output/report.html"
   cp <TEMP>/report_out.pdf output/report.pdf
   ```
   (or `python code/to_pdf.py`, which tries Edge first)

(Folder layout reorganized 2026-11-26: `homophily.do` → `code/stata/`, `report.*` and
`stata_homophily_results.txt` → `output/`, notebook figures → `output/figures/`, posters →
`presentations/`, emails/notes → `docs/`. Older entries below refer to these files by bare name.)

Never update one file without updating the others. After any model change, run a three-way comparison (Stata / notebook / report) before declaring done.

## Current specification (as of 2026-08)

**Report scope (updated 2026-08-19):** `report.html`/`report.pdf` (the Grand-Slams
regression report) remain **Part 1, Grand Slams only** — zero Olympic data mixed into
any count, table, or cross-reference there (the Observation Breakdown funnel starts
from a GS-only raw count, not a GS+Olympics combined one).

The overleaf paper (`overleaf/main.tex`) is broader than `report.html` and now
**does** include Olympic-cycle descriptive team-formation evidence (Tables 2A/2B,
Tokyo and Paris cycles — nationality/language/ling_prox composition around each
Games, no performance outcomes) in its main-text §6.3, per Lingqing's 2026-08-19
rewrite. This supersedes the earlier "Olympics deferred entirely" rule for the paper
specifically; `report.html` itself is unaffected and still excludes Olympics
entirely, since it is Part 1 in the narrower sense (the regression tables only).

**Sample:** Grand Slams only, N = 3,728 team-obs, 1,864 matches (2018–2025 incl. 2020).
Of the 14 matches originally dropped for incomplete doubles ranking, 4 were retrieved and restored
(Guillermo García-López's ranking merge fixed for match_id 6/35/49; Alejandro Davidovich Fokina's
full profile reconstructed for match_id 913) — 10 remain dropped as unretrievable.
**⚠ This fix lives ONLY in the currently-committed `data/atp/men_matches_with_ranks_cleaned.xlsx`
— confirmed 2026-09-11 that it is not encoded anywhere in `code/` (checked `final_ds.ipynb`,
`code/merging/`, and `homophily.ipynb` — only a markdown cell in the latter describes it,
none of it is executable).** `men_matches_with_ranks.xlsx` (the raw input to `final_ds.ipynb`)
lacks it. **Never run `final_ds.ipynb` end-to-end and overwrite `men_matches_with_ranks_cleaned.xlsx`
with its output** — doing so silently regresses the sample to 1,860 matches / 3,720 team-obs
(discovered the hard way 2026-09-11, when adding the continuous-linguistic-proximity columns
via a full notebook re-run did exactly this; fixed by `git checkout` on the cleaned file plus a
standalone column-only patch script instead of a full re-run). If you need to add a column to
this file, read the already-cleaned file and add the column with a standalone script/cell,
the way the continuous linguistic-proximity columns were ultimately added — do not regenerate
it from `INPUT_FILE`.
`exp_mean` imputed to 1 (not 0) for rookies (turned pro in/after the tournament year, so raw
tenure ≤0) — a nominal first-year tenure rather than zero, per reviewer feedback; no observations
are dropped. Demeaned against each estimation sample's own mean to form `exp_mean_dm` (see
Controls below).

**Sample correction (found 2026-09-03): Wimbledon 2018 qualifying-round contamination.**
The raw scrape for Wimbledon 2018 alone included 12 qualifying-round doubles matches (8 "1st
Round Qualifying" + 4 "2nd Round Qualifying") mixed in with the 63 main-draw matches — no other
tournament-year in the dataset has any qualifying-round rows. These are now excluded, which is what moved the
sample from the previously-documented 1,876 matches / 3,752 team-obs down to the current 1,864 /
3,728 (Wimbledon: 437 → 425 matches). This is a genuine data-quality fix, not an error in either
the notebook or the paper — `overleaf/main.tex` (Lingqing's 2026-09 revision) already reflects the
corrected sample throughout and was independently verified against a fresh end-to-end re-execution
of `homophily.ipynb` (e.g. Table 3 same-nationality AME = 0.0361, matching exactly).
**(moved 2026-09-11)** This filter now lives in `code/cleaning/final_ds.ipynb` (per the project
principle that all cleaning/filtering/merging belongs in the cleaning pipeline, not the analysis
notebook) — `men_matches_with_ranks_cleaned.xlsx` is already qualifying-round-free (1,985 rows,
was 1,997). Applied via the same safe non-destructive patch pattern as the linguistic-proximity
columns (see the warning above) — NOT via a full `final_ds.ipynb` re-run — after confirming none
of the 4 manually-fixed matches (6, 35, 49, 913) were among the 12 dropped rows.
`homophily.ipynb` cell 1 now just asserts no qualifying rows remain, rather than filtering them.
**Resync status (updated 2026-09-08): complete.** `report.html`/`report.pdf` were re-audited
table-by-table against a fresh notebook execution — every table (Section 2 breakdown, Tables
3–6b, Section 6/6.1/6.2 partner-selection, age/double-counting appendix tables) already carried
the corrected 1,864/3,728 sample with no stale numbers found; `report.pdf`'s text was extracted
and confirmed to match. `homophily.do` had one substantive gap — it never dropped the Wimbledon
2018 qualifying-round matches, so its regression sample would have computed to the stale
1,876/3,752 rather than 1,864/3,728 — fixed by adding the same `strpos(stage, "Qualifying")`
drop immediately after loading the raw Excel, mirroring the notebook's `_qualifying_mask`
(cell 1). A handful of cosmetic stale numbers in `homophily.do` comments/display strings
(1,876/1,886/3,752/4,202/4,198) were also corrected to 1,864/1,874/3,728/4,178/4,175.
`data/atp/partner_selection_ego.csv` was checked directly (header + row count) and is current
(then 4,175 data rows; 3,887 since the 2026-09-30 player-key fix) — the earlier claim above that
it was stale was itself outdated by the time it was checked.

**Tiebreak classification:** A standard tiebreak is a 7-pt breaker at 6-6 (any set, 1–5). An
**advantage-set decider with no breaker played** (e.g. 8–6, natural 2-game margin) is **not** a
tiebreak — confirmed directly from the raw `winners_setN_tiebreak`/`losers_setN_tiebreak` score
columns, which are null for all 15 such cases in this dataset. It is excluded from every tiebreak
count and from Table 4 entirely. A **12-12 breaker** (deciding set reaches 12-12, then a real
breaker decides it, e.g. 13–12) genuinely IS a tiebreak — a real breaker score is recorded (e.g.
loser scores 4, 6, or 2 points) — but is not currently included in Table 4 either, since it isn't
a standard 7-pt format (3 such cases exist). No genuine 10-point super-tiebreak exists anywhere in
this GS dataset, so Table 4 currently has no valid robustness spec — main spec (7pt, sets 1–5) only.

**`gravity_lang_lookup.xlsx` coverage gap, found and fixed 2026-09-16.** This lookup
table (CEPII `comlang_off`/`comlang_ethno` by country pair) was built once, early in the
project, and was missing 17 entire countries that later entered the match data (BLR, BOL,
CHE, CYP, DOM, GEO, HUN, JAM, KOR, LBN, LTU, MAR, NOR, PER, RUS, SVN, UZB) — any pair
involving one of these defaulted to `same_language`/`ling_prox_binary` = 0 even when the
two countries genuinely share a language. All 88 country pairs actually occurring in the
match data that involve one of these 17 were spot-checked individually (including
player-level birthplace checks where the country-level fact was ambiguous). Two separate
overrides resulted, both in `code/cleaning/final_ds.ipynb` (`lang-override-20260916` and
`ling-prox-binary-override-20260916` cells, both unexecuted per the standing rule below —
applied instead via standalone patch scripts to `data/atp/men_matches_with_ranks_cleaned.xlsx`,
`data/atp/tiebreak_panel.csv`, and `data/gravity/gravity_lang_lookup.xlsx` directly):
- **`same_language` (comlang\_off) override — 8 pairs kept, 1 explicitly excluded.**
  Kept: ARG-BOL, ARG-DOM, ARG-PER, BOL-ESP, BOL-PER (Spanish, cross-validated against
  ARG-ESP/ARG-MEX/ARG-CHL etc., all coded 1 in the table), JAM-USA (English, cross-validated
  against GBR-USA/AUS-USA), BLR-RUS (Russian, full co-official status in Belarus), KAZ-RUS
  (Russian, "equal basis" status in Kazakhstan — the most borderline case, included after
  explicit deliberation). **Excluded: CHE-ITA** — Switzerland is constitutionally
  quadrilingual including Italian, but every CHE-ITA pairing in this dataset is the same
  player, Dominic Stricker, born in Grosshöchstetten, Canton of Bern (German-speaking
  Switzerland, nowhere near Italian-speaking Ticino) — the country-level fact does not
  reflect this specific player's own language, so it was reverted to 0 after being briefly
  patched to 1. 15 team-obs affected (2 team-obs for CHE-ITA reverted back out).
- **`ling_prox_binary` (comlang\_ethno) override — same 8 pairs, no exclusions.** Once the
  8 pairs above were confirmed to share an *official* language, also checked whether CEPII
  would code them as sharing an *ethnic/native* language (comlang\_ethno, ≥9% native-speaker
  threshold in both countries) — cross-validated the same way: ARG-ESP and GBR-USA are both
  coded `comlang_ethno=1` in the existing table, confirming CEPII applies this to ordinary
  >9%-native-speaker cases, not just official status. All 8 pairs involve languages with a
  large native-speaker majority in both countries, so `comlang_ethno` was set to 1 for all 8
  (unlike the `same_language` list, no CHE-ITA-style exception applies here, since CHE-ITA
  was never in the `same_language` override list to begin with).
  **Downstream impact:** `ling_prox_binary` only feeds Appendix Tables A3/A4/A5/A6/A6b in
  `overleaf/main.tex` (the CEPII-binary robustness column) — it is *not* used anywhere in
  `report.html`/`report.pdf`, nor in the Section 6 random-matching benchmark or
  `composition_lang` (both of those use `comlang_off` for same-language and `prox1` for
  ling_prox; the `comlang_ethno` value fetched in that lookup code is computed but discarded
  — confirmed by reading `homophily.ipynb` cell 61's `_bench_stats`/`_lang_value`). All five
  Appendix tables were updated in `overleaf/main.tex` (`\label{app:langprox}`); the
  qualitative finding flagged elsewhere in this file — binary measure's culture×experience
  interaction significant (now p=0.031, was p=0.034) where the continuous measures are not —
  is unchanged. `report.html`/`report.pdf` needed **no changes** for the `comlang_ethno` part
  of this fix, only for the earlier `same_language` part (already resynced).
  `homophily.do`/Stata still needs a manual re-run by the user to cross-check both parts.

**Outcome variables:**
- Table 3: `win` (match win, binary)
- Table 4: `won_tb` (tiebreak win, binary) — unit = one team per tiebreak, N = 2,354 (7pt tiebreaks, sets 1–5; no robustness spec — see above; N post-2026-09-03 qualifying-round fix, was 2,364)

**Culture measures (enter one at a time):**
- `same_country` — same nationality (binary)
- `same_language` — same official language (binary)
- `ling_prox` — **changed 2026-09-10: now `prox1`, continuous on [0,1]**, not the binary
  CEPII `comlang_ethno` measure documented in earlier versions of this file. `prox1`
  \citep{melitztoubal2014} is Ethnologue-tree-based linguistic proximity — the same measure
  \citet{bekesottaviano2025} use for their own language-similarity variable, retrieved from
  Farid Toubal's site (`data/gravity/melitz_toubal_proxling.dta`; CEPII's own download link
  for this file is dead) since CEPII's public gravity table only ever exposed the
  pre-binarized `comlang_ethno`. Same-country pairs are forced to 1.0; Monaco (absent from
  the raw Melitz-Toubal table) uses France's value as a stand-in, or 1.0 against another
  French-official country; a handful of remaining pairs (mostly involving South Korea,
  entirely absent from this table) fall back to 0. 100% coverage on this sample.
  **(moved 2026-09-11)** All raw ingestion + Monaco/KOR fallback resolution now lives in
  `code/merging/merge_linguistic_proximity.ipynb`, which exports a complete, closed
  country-pair lookup to `data/gravity/ling_prox_pairs_final.csv` (65 countries × all pairs
  + self-pairs, no missing values). `homophily.ipynb` and `final_ds.ipynb` just read that
  file — no raw Melitz-Toubal data or fallback logic in either of them anymore. Similarly,
  `code/merging/merge_psw2024.ipynb` resolves the two PSW2024 robustness measures (below)
  into `data/gravity/psw2024_pairs_final.csv` (100% coverage directly from the raw file, no
  fallback needed). All four non-ATP reference datasets — `gravity_lang_lookup.xlsx`,
  `melitz_toubal_proxling.dta`, `linguistic_distance_PSW2024.csv`, and the two `_final.csv`
  outputs — live in `data/gravity/` alongside `hofstede.csv`, not `data/atp/` (which holds
  only ATP match/ranking data).
  **Estimator implication:** `ling_prox` is now continuous, so wherever `ling_prox` is the
  *outcome* variable (Section 6.1/6.2 partner-selection regressions, `homophily.ipynb`
  cells 59/61, `homophily.do` Section 8), it uses OLS/LPM, not logit — same_country/
  same_language there still use logit+AME as before. Wherever `ling_prox` is a *regressor*
  (Tables 3–6b), logit+AME is unchanged; only the AME's underlying regressor changed from
  binary to continuous, so the reported number is now "AME per full 0→1 change," directly
  comparable in magnitude to the old binary AME.
  **Appendix (Tables A3–A6b in `main.tex`, `\label{app:langprox}`):** the original binary
  `comlang_ethno` (now `ling_prox_binary`) plus two further continuous robustness measures
  from `data/gravity/linguistic_distance_PSW2024.csv` \citep{psw2024} — `ling_prox_psw_tree`
  (inverted tree distance) and `ling_prox_psw_cognet` (cognate/lexical proximity) — are
  relocated there. All tables agree qualitatively with the `prox1` main text with one
  exception: Table 6 (culture × `exp_mean`)'s interaction is significant (p=0.034) for the
  binary measure but *not* for `prox1` (p=0.211) or either PSW measure (p=0.305, p=0.265) —
  the experience-amplification finding holds for shared language but not for linguistic
  proximity once measured continuously. Every other table's conclusion is unchanged across
  all four measures. Distinct from `same_language` only in using linguistic closeness
  rather than official designation — the two can diverge, e.g. Italian/Spanish speakers
  score high `prox1` without sharing an official language.

**Controls:** `rank_mean`, `opp_rank_mean`, `single_top100`, `exp_mean_dm`, `exp_mean_dm_sq`
(`exp_mean` = tournament year − year turned pro, i.e. years of professional tenure, averaged
across the two teammates — NOT a count of prior Grand Slam appearances, despite the variable
name; imputed to 1 for rookies whose raw tenure is ≤0. `exp_mean_dm = exp_mean − mean`;
`exp_mean_dm_sq = exp_mean_dm²`; demeaning is a pure reparameterization of the quadratic and
leaves the culture AMEs, other controls' AMEs, and fitted model unchanged — it only shifts
what the linear "years since turning pro" AME represents, from the effect at zero tenure to
the effect at mean tenure)

**Fixed effects:** `C(tournament):C(year)` + `C(stage_code)` (tournament×year + round)

**Standard errors:** clustered by `match_id`

**Estimator:** logit; report Average Marginal Effects (AME, dP/dx) — NOT logit coefficients

**Heterogeneity tables:**
- Table 5: culture × surface (two specs: grass-vs-rest, clay-vs-rest; no tournament×year FE),
  plus a robustness spec restoring tournament×year FE with only Culture×grass/Culture×clay
  (no separate surface main effect) — the two specs agree (interactions insignificant throughout)
- Table 6 (report.html only — not in `main.tex`, which uses "Table 6" for the experience
  heterogeneity table below instead): culture × `ic_team_dm` (Hofstede IDV, demeaned; mean =
  62.98, SD = 20.85), spec 2 only, plus a Tier-2-proxy-excluded robustness cut (N = 3,577;
  drops 151 team-obs)
- Table 6a: culture × `exp_mean` (years since turning pro, demeaned; mean = 11.90, SD = 5.17),
  plus a robustness spec adding the quadratic interaction Culture × `exp_mean_dm_sq`
  (insignificant throughout — linear-interaction finding holds)
- Table 6b (new, per reviewer request 2026-08-11): culture × `exp_gap_dm` (within-team
  experience gap, `|exp_i − exp_j|` between the two teammates' own tenure, demeaned; mean =
  5.48, SD = 4.92), plus a quadratic-interaction robustness spec. Interaction is positive
  throughout but insignificant (p 0.24–0.34) — no evidence culture compensates for an
  experience mismatch within a team.

**Section 6 (new, per reviewer request 2026-08-11): partner-selection sorting check.**
Descriptive comparison of actual vs. random-matching-benchmark same-nationality/language/
ling_prox rates among realized doubles partnerships (deduped to one row per tournament×team,
N = 1,945 after the 2026-09-30 player-key fix below; was 2,089 before it, 2,101 before the
2026-09-03 qualifying-round fix), split by All / both-top-100 /
both-top-50 (ranking at time of tournament).
Random benchmark is closed-form (not simulated): Σ over C(n,2) pairs in that tournament's
actual field, using the same CEPII `comlang_off`/`comlang_ethno` country-pair lookup that
`same_language`/`ling_prox` are themselves built from. Finding: partner selection is far more
culturally assortative than chance at every skill level (6–8× benchmark for nationality,
3–4× for language), but the degree of excess is essentially flat across brackets — elite
players are not disproportionately more assortative. A follow-up continuous test (§6.1,
logit AME of same_country/same_language/ling_prox on the ego player's own ranking, 3,890
ego-rows (was 4,178 before the 2026-09-30 player-key fix), clustered by partnership) confirms this: the AME on own rank is positive
and significant for all three outcomes, meaning *worse*-ranked players sort into
same-culture partnerships slightly *more*, not less — the reverse of the "stronger players
have more choice and sort more" concern.
**Estimator fix, two parts (2026-09-10):** Part 1 — back when `ling_prox` meant the binary
`comlang_ethno`, it was inconsistently estimated with OLS/LPM in §6.1/6.2 while
`same_country`/`same_language` used logit AME; switched to logit AME for all three. Part 2 —
once `ling_prox` was redefined to mean `prox1` (continuous, same day), logit AME no longer
applies to it (it's not a binary outcome), so §6.1/6.2 reverted `ling_prox` specifically back
to OLS/LPM — `same_country`/`same_language` stayed on logit AME. **Current, correct state
(verified 2026-09-11 against a fresh `homophily.do` run): `ling_prox` uses OLS coef in §6.1/6.2
throughout `homophily.ipynb`, `homophily.do`, and `main.tex`.** `report.html` had been left on
the intermediate Part-1-only (logit AME) numbers and was out of sync — fixed 2026-09-11 to the
correct OLS coefficients (§6.1: own_rank=+0.000098\*\*, se=0.000044, p=0.026, N=4,178; §6.2 Spec
1/2/3: own_rank=+0.000098\*\*/—/+0.000088\*\*, composition=—/+1.249\*\*\*/+1.247\*\*\*, N=4,175),
matching `main.tex`/Stata exactly; `report.pdf` regenerated. Sign/significance/qualitative
finding unchanged throughout — only report.html's stale AME labeling/numbers were wrong.

**Partner-selection player-key fix (2026-09-30).** The Section 6/6.1/6.2 partnership dedup
(`homophily.ipynb` cell 60, `_team_pkeys`) and the field roster (cell 65) used to key players on
full first name + surname + iso3. The raw data records first names inconsistently across rounds
of one event (`b mclachlan` R64–R16 vs `ben mclachlan` QF+), so every quarter-finalist team was
double-counted in 18 of 31 draws (72 "distinct" teams instead of 64). Key is now first initial +
surname + iso3, with a name-swap fix for Zhang Zhizhen and full-first-name fallback when both
teammates collide (Ratiwatana twins). Verified: exactly 64 teams / 128 players per draw (32/64 at
US Open 2020), 1,952 teams total → 1,945 rank-complete, 3,890 ego-rows, 3,887 after singleton
exclusion. Tables 3–6b and appendices unaffected (no player-level dedup). Qualitative findings
unchanged; §6.2 Spec 3 own_rank for same_country dropped from ** to * (p=0.078). Old N's quoted
below in this file (2,089 / 4,178 / 4,175 and the §6.1/6.2 coefficients) are pre-fix.

**Section 6.2 (new, per Lingqing's 2026-08 meeting notes; finalized 2026-09): tournament-field
composition.** Extends the §6.1 ego-row regression from `own_rank` alone to three specs: (1)
own_rank alone; (2) the outcome-matched field-composition variable alone; (3) own_rank + field
composition together. Field composition = share of every *other* player in that tournament-year's
full field (all entrants, not just rank-complete partnerships) sharing the focal player's
nationality (or the analogous mean pairwise same_language/ling_prox value). All three specs
exclude the 3 ego-rows whose own nationality is represented by exactly one player in the
ego-row sample (N=4,175, from 4,178). An own-nationality (country FE) specification — `own_rank`
replaced by `C(own_iso3)`, a 60-level categorical — was tried and dropped entirely, not just
partially reported: it produces no single reportable coefficient, and its binary-outcome logits
(same_country, same_language) fail to converge (quasi-complete separation) regardless. Only
Spec 1/2/3 above are estimated or reported anywhere. Reported in `main.tex` §6.2, `report.html`
§6.2, and `homophily.do` Section 8.

## File structure: homophily.ipynb / homophily.do (updated 2026-09-11)
Both files are reordered to follow `overleaf/main.tex`'s table order: main-text tables
(every table/float with its own `\label{tab:...}` or `\label{tab:a...}` — Tables 3, 4, 5,
6a, 6b, 6/Hofstede-excluded from this list since it's report.html-only, 8/9, plus
Appendices A3-A6b) come first, everything else (age/joint diagnostics, no-intercept and
random-one-team-per-match checks, quadratic/TxY-FE-restored robustness specs, Tier-2
Hofstede robustness) is moved to the end.
- `homophily.ipynb`: cleanly split into "PART A — Main-Text Tables" then "PART B —
  Additional/Robustness Tables" (two banner cells), since each notebook cell runs in an
  independent shared namespace with no execution-order dataset constraint. Re-executed
  end-to-end after reordering; all numbers unchanged (N=3,728 team-obs / 1,864 matches).
- `homophily.do`: **cannot** use one single Part A/Part B split, because Stata runs as ONE
  continuous in-memory dataset — `import ..., clear` permanently replaces it, so a block
  can't be revisited after a later import switches datasets. The file has three sequential
  dataset sessions (raw excel setup → `team_gs_panel.csv` → `tiebreak_panel.csv` →
  `partner_selection_ego.csv`), and Part A/Part B are nested WITHIN each session rather than
  once for the whole file. The only deviation from main.tex's literal order: Table 4 (which
  needs `tiebreak_panel.csv`) runs after Table 6b's block (still on `team_gs_panel.csv`), not
  immediately after Table 3, because Table 3/5/6a/6b all share the `team_gs_panel.csv`
  session and must stay contiguous. Banner comments in the file spell this out. Not
  independently re-executed (no Stata in this environment) — hand off to the user to run and
  cross-check `stata_homophily_results.txt` against the notebook's numbers.

## Key file locations
- Data (GS panel): `data/atp/team_gs_panel.csv`
- Data (tiebreak panel): `data/atp/tiebreak_panel.csv`
- Stata do-file: `code/stata/homophily.do` (writes its log to `output/stata_homophily_results.txt`)
- Stata results: `output/stata_homophily_results.txt`
- Report: `output/report.html` → `output/report.pdf`. **Restructured 2026-11-28 to follow
  `overleaf/main.tex`**: sections 2, 4.1–4.4, 5.1–5.2, Appendices A/B/C, then "D. Additional
  checks (not in the paper)" (player FE, age, Hofstede). Table numbers are the paper's printed
  numbers (Table 4 = surfaces, Table 5 = tiebreaks, Tables 6–7 = experience, 10–14 = App. A,
  15 = App. B, 16 = App. C) — not the notebook's internal labels (Table 5/6a/6b). Column 3 is
  `prox1` everywhere. Keep this order when adding tables.
- Notebook figures: `output/figures/` (plus `overleaf/plot/homophily_nationality_only.png` for the paper)
- Paper: `overleaf/main.tex`, `overleaf/reference.bib`; slides/posters in `presentations/`

## Notebook execution
```bash
cd code/analysis
python -m nbconvert --to notebook --execute --inplace \
  --ExecutePreprocessor.timeout=600 \
  --ExecutePreprocessor.kernel_name=python3 homophily.ipynb
```
