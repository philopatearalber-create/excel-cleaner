# Contributing

Thanks for stopping by! This is a small open-source tool from MLH Global Hack Week: Open Source Week.

## How to contribute

1. Fork the repo and create a branch for your change.
2. Keep changes small and focused — one idea per pull request.
3. Test with the sample file before opening a PR:
   ```bash
   pip install -r requirements.txt
   python make_sample.py
   python clean_excel.py sample_messy.xlsx -o cleaned.xlsx --report
   ```
4. Describe what your change does and show the before/after report.

## Ideas for next steps

- `--sheet` option for multi-sheet files
- Fill/flag missing values per column
- Before/after report as a second sheet inside the output file
- Support `.csv` input
