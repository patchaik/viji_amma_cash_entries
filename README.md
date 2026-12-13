# viji_amma_cash_entries

`monthly_cash_entries.py` is a small local web page for entering India cash
transactions (Viji's cash book) month by month, in an items × months grid.

## Requirements
- Python 3
- `pip install openpyxl`
- `indian_accounts_dashboard.py` in the same folder (it supplies the plan
  loading and the "Rebuild dashboard" button). It is not in this repo.

## Run
```
python3 monthly_cash_entries.py 2026
```
Opens http://127.0.0.1:8765/ in the browser. Options: `--port`, `--no-browser`.
Stop with Ctrl+C.

It reads and writes `<year>/viji_cashbook_<year>.xlsx` and reads
`india_plan.xlsx`. Those data files stay on your computer and are excluded
by `.gitignore`.
