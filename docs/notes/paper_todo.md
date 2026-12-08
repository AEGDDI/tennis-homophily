# Paper to-do (`overleaf/main.tex`)

Last updated: 2026-11-28, after Lingqing's reply on the working-paper comments.

## 1. Decide how to handle the player fixed-effects result (highest priority)

New robustness check (`homophily.ipynb` "Table 3-PFE", `report.html` §4.6): LPM with one dummy
per player, same controls and FE as Table 3, SE clustered by match.

| | LPM, no player FE | LPM + player FE |
|---|---|---|
| Same nationality | 0.0330** (0.0164) | 0.0232 (0.0321), p = 0.47 |
| Same language | 0.0423*** (0.0159) | 0.0346 (0.0297), p = 0.25 |
| Ling. proximity | 0.0494** (0.0204) | −0.0016 (0.0411), p = 0.97 |

- Nothing is significant with player FE. Nationality and language keep 70–80% of their size
  (standard errors double); linguistic proximity drops to zero.
- 541 players, 241–310 of them switch between similar and dissimilar partners.
- To discuss with Lingqing after the workshop: report it as a robustness table (where? main text
  or appendix), and how it changes the framing of the main result (association vs. effect).
- Possible follow-ups: partnership tenure (matches played together before) as a control;
  player FE restricted to players with many appearances; more data would help precision
  (Lingqing prefers Grand Slams only unless a referee asks).

## 2. Reframe the tiebreak "boundary condition"

New test (`homophily.ipynb` "Table 4-DIFF", `report.html` §4.5): the difference between the match
AME and the tiebreak AME is not significant (p = 0.80 nationality, 0.10 language, 0.67 proximity;
cluster bootstrap over matches, confirmed by a stacked LPM with a culture × tiebreak interaction).
So the paper can say the association is "not detectable" in tiebreaks, not that it "disappears".

Lines to change:
- [ ] Abstract (line ~63): "it disappears in tiebreaks"
- [ ] Introduction (line ~97): "This association, however, disappears in tiebreaks"
- [ ] §4.3 (line ~427): "substantially smaller than those observed for match outcomes" — false for
      nationality (0.031 vs 0.036) and proximity (0.039 vs 0.050)
- [ ] §4.3 (lines ~429, ~481): "disappear" / "its absence in tiebreaks"
- [ ] §4.3: lines ~427 and ~477 both describe Table 4 (duplicate paragraph)
- [ ] The "if culturally similar teams were simply stronger…" argument appears three times
      (lines ~98, ~429, ~481)
- [ ] Add the difference test to the paper (table or footnote) once the wording is agreed

## 2b. Opponent's cultural similarity (added 2026-12-08, per Lingqing)

New robustness check (`homophily.ipynb` "Table 3-OPP", `homophily.do`, `report.html` §4.1):
Table 3 plus the opponent team's value of the same culture measure. The own association is
unchanged (0.036 / 0.041 / 0.049); own and opponent similarity are uncorrelated (≈ 0). The
opponent's similarity is negative: −0.022 (p = 0.17), −0.034 (p = 0.03), −0.036 (p = 0.07).
- [x] Added to the paper (2026-12-08) as columns (4)–(6) of Table 3, plus a paragraph in §4.1
      (both in blue). Lingqing: check the wording.

## 3. Language vs nationality (Appendix C)

Lingqing presents it at the workshop (30 Nov); move to main text depending on feedback.

## 4. Other open items

- [ ] Experience: only significant for shared language — check the wording everywhere it is
      claimed (abstract and contributions are already fixed).
- [ ] Olympics section is commented out — decide whether it stays in.
- [ ] Gompers et al. (2016) sentence: the paper is about venture capitalists co-investing, not
      "self-selected entrepreneurial teams". Suggested: "In venture capital, \citet{gompersetal2016}
      find that investors who share ethnic or educational backgrounds are more likely to co-invest,
      and that such affinity-based collaboration reduces investment success."
- [ ] Introduction and conclusion still repeat parts of earlier drafts.
- [ ] Blue highlighting: remove in the final pass (Lingqing wants changes marked in blue until then).
- [ ] Small number mismatches with the notebook (found when rebuilding `output/report.html`):
      Table 5 (tiebreaks) top-100 singles, col. 2: paper −0.0646, notebook −0.0647;
      Table 7 (experience gap) exp_gap_dm main effect, col. 2: paper −0.0045, notebook −0.0046.
- [ ] Tables 6 and 13 (A6) show an "exp_mean_dm (main)" row (0.0041*, 0.0002, 0.0007) that the
      notebook does not print — check where these numbers come from, or print them in the
      notebook's Table 6a cell.

## 5. Replication

- [ ] Re-run `code/stata/homophily.do` and compare `output/stata_homophily_results.txt` with the
      notebook. New blocks: Table 3-PFE (should match exactly) and Table 4-DIFF (LPM column only;
      the bootstrap part is Python-only). Random-team draws differ across engines by design.

## How the tiebreak test works (for Lingqing)

The paper compares two separate results: significant in matches, not significant in tiebreaks.
That does not show the two effects are different — the tiebreak estimate could be just as large
but too imprecise to be significant. The test asks directly whether the *gap* between the match
effect and the tiebreak effect is different from zero:

1. Bootstrap: draw matches at random with replacement (300 times), re-estimate both the Table 3
   and Table 4 logits on each rebuilt sample, and record the difference in AMEs. The spread of
   these 300 differences gives the standard error of the gap. Whole matches are drawn, because a
   match's result and its tiebreaks come from the same teams.
2. Cross-check: put match rows and tiebreak rows in one regression and add a culture × tiebreak
   interaction; its coefficient is the gap.

Both give the same answer: the gap is not significant for nationality or proximity, and only
marginal (10%) for language.
