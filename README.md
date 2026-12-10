# Excel Cleaner

Open-source Python tool that turns a messy `.xlsx` into a clean one — built for
MLH Global Hack Week: Open Source Week (4–10 Dec 2026).

## What it does

- Cleans headers (trim + snake_case) and drops fully-empty rows/columns
- Removes exact duplicate rows and reports how many
- Normalises dates (`2024-01-05`, `05/02/2024`, `Jan 3, 2024` → real dates)
  and numbers (`"1,200"` → `1200`), strips extra spaces in text
- `--dry-run` prints a before/after report without writing a file

## Try it

```bash
pip install -r requirements.txt
python make_sample.py            # builds sample_messy.xlsx
python clean_excel.py sample_messy.xlsx -o cleaned.xlsx --report
```

Expected report: 6 rows before → 4 after, 1 duplicate removed, 1 empty row dropped.

## Publish it

See `PUBLISH.md` — create a GitHub account, make a public repo called
`excel-cleaner`, upload these files. MIT licensed (`LICENSE`).

## Demo video

Script for a 2–3 minute demo is in `DEMO_SCRIPT.md` — same repo + video
also serve SourceHacks (11–12 Dec).

## Roadmap for Hack Week

1. Fill/flag missing values per column
2. `--dry-run` already done; add a `--sheet` option for multi-sheet files
3. Before/after report as a second sheet inside the output file
4. README before/after screenshots + MIT licence + contribution notes

The same repo + a 2–5 min demo video also serve SourceHacks (11–12 Dec),
and the tool doubles as a freelance portfolio piece for Excel-cleaning jobs.
