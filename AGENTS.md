# AGENTS.md — cpm

## Weekly Cashflow status

- Source: `weekly/CPM-ProcurementForecasting-Status.xlsx` (sheet `Backlog`)
- Generator: `weekly/generate_cashflow_status_pptx.py`
- Output: `/Users/msanes/Cursor/aes/cashflow/weekly/CASHFLOW_Status_YYYYMMDD.pptx`
- Remote: https://github.com/solzito148/cpm

After any weekly status update, **commit and push to `main`** on `solzito148/cpm` (see `.cursor/rules/cpm-weekly-status.mdc`).

```bash
cd weekly && python3 generate_cashflow_status_pptx.py
```

Dependencies: `openpyxl`, `python-pptx`, `Pillow`.

## Cursor Cloud specific instructions

Single-script Python 3 project (no test suite, no linter config, no build step). Dependencies (`openpyxl`, `python-pptx`, `Pillow`) are installed by the startup update script.

- Run / "hello world": `cd weekly && python3 generate_cashflow_status_pptx.py` — reads the Excel backlog and writes the status PPTX (exit 0, prints `Saved: ...` and task count).
- Output directory gotcha: the script computes its output path as `<repo_parent>/cashflow/weekly` (a sibling of the repo, `OUTPUT_DIR` in the script). On the original dev machine the repo lives under `.../aes/cpm`, so output lands in `.../aes/cashflow/weekly`. In cloud the repo is `/workspace`, so it resolves to `/cashflow/weekly`, which does not exist by default and needs root to create. Create it once before running (not needed if it already exists):
  ```bash
  sudo mkdir -p /cashflow/weekly && sudo chown -R "$(id -u):$(id -g)" /cashflow
  ```
  The generated `.pptx` lives outside the repo and is intentionally not committed.
- Change the deck date by editing `report_date` in `main()`.
- Syntax check (there is no configured linter): `python3 -m py_compile weekly/generate_cashflow_status_pptx.py`.
- Optional visual preview of the deck: `soffice --headless --convert-to pdf --outdir <dir> <file>.pptx` then `pdftoppm -png -r 110 <file>.pdf slide` (requires `libreoffice-impress` + `poppler-utils`, not part of app dependencies).
