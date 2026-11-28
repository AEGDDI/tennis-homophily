# Tennis Doubles Homophily

*Cultural Similarity and Performance of Self-Organised Teams: Evidence from Professional Doubles Tennis*
— Alessandro Di Mattia and Lingqing Jiang

When individuals choose their own collaborators, is cultural similarity associated with better team
performance? We study men's doubles at the four Grand Slams (2018–2025), measuring cultural
similarity between partners by shared nationality, shared official language, and linguistic
proximity (Melitz & Toubal 2014), and relate it to match and tiebreak outcomes.

- **Sample:** 1,864 Grand Slam matches, 3,728 team-observations (two teams per match)
- **Estimator:** logit, average marginal effects; tournament×year and round fixed effects; SEs clustered by match
- **Results:** see the paper (`overleaf/main.tex`) and the regression report (`output/report.pdf`).
  Numbers are deliberately not duplicated here so they cannot go stale.

## Repository layout

```
code/
  scraping/     Wikipedia bracket scraper, ATP profiles, Hofstede
  merging/      match/ranking merges; linguistic-proximity and PSW2024 lookups
  cleaning/     final dataset and tiebreak panel
  analysis/     homophily.ipynb — every regression table (source of truth)
  stata/        homophily.do — Stata replication of the notebook
  run_pipeline.py   runs the notebook chain end to end (see warning below)
  to_pdf.py         output/report.html → output/report.pdf
data/
  atp/          match, ranking and panel data (team_gs_panel.csv, tiebreak_panel.csv, ...)
  gravity/      language, linguistic-proximity and Hofstede reference data
output/
  report.html / report.pdf         Grand-Slam regression report
  stata_homophily_results.txt      Stata log from homophily.do
  figures/                         figures written by homophily.ipynb
overleaf/       the paper (main.tex, reference.bib, plot/)
presentations/  posters and slides
literature/     key reference papers
docs/           correspondence (emails/) and working notes (notes/)
```

## Running

```bash
# regression tables
cd code/analysis
python -m nbconvert --to notebook --execute --inplace homophily.ipynb

# report PDF
python code/to_pdf.py
```

Stata: run `code/stata/homophily.do`. It finds the project root from the Windows user name
(`C:/Users/<user>/Documents/GitHub/tennis-homophily`) and stops with a clear message if the
folder is elsewhere.

**Warning:** do not re-run `code/cleaning/final_ds.ipynb` end to end (including via
`run_pipeline.py`). The committed `data/atp/men_matches_with_ranks_cleaned.xlsx` contains manual
fixes that the notebook does not reproduce; see `CLAUDE.md` for details.

## Requirements

Python 3.10+: `pandas`, `numpy`, `statsmodels`, `scipy`, `matplotlib`, `nbformat`, `nbclient`,
`selenium` (scraping only).
