# Weekly status artifacts

Two independent weekly deliverables.

## 1. SCI-31 weekly status board (every Monday EOD ART)

For epic `https://aes-digital.atlassian.net/browse/SCI-31` (Cashflow 2.0 /
Cashflow Monitor).

- **Layout:** Progress Overview + User Story Breakdown — Done / In Progress /
  To Do counts, a stacked progress bar, and a story list with status badges.
- **Generate:** `python3 generate_sci31_weekly_status.py`
- **Outputs:**
  - `reports/SCI-31-weekly-status-YYYY-MM-DD.html`
  - `reports/SCI-31-weekly-status-latest.html`
- Also refresh the Cursor/Claude canvas `sci31-weekly-status.canvas.tsx` with
  live Jira data when preparing the board.
- **Data:** live Jira **children of SCI-31 only** (never mix SCI-32).
- **Labels:** English.

## 2. CPM cashflow status deck

Repo `cpm`, work directory `weekly/`.

- **Source:** `weekly/CPM-ProcurementForecasting-Status.xlsx` (sheet `Backlog`).
- **Generator:** `weekly/generate_cashflow_status_pptx.py`.
- **Output deck:** written **outside** the repo to
  `/Users/msanes/Cursor/aes/cashflow/weekly/CASHFLOW_Status_YYYYMMDD.pptx`
  (intentionally **not** committed).
- **Dependencies:** `openpyxl`, `python-pptx`, `Pillow`.

Regenerate:
```bash
cd weekly && python3 generate_cashflow_status_pptx.py
```

Change the deck date by editing `report_date` in `main()`.

### Deck conventions

- Tables: max **10 rows per slide**; title suffix `(page/total)` when paginated.
- AES logo on the **first** and **last** slide (`assets/aes-logo.png`).

### After any weekly status change

1. If Excel or generator changed, regenerate the deck.
2. Commit the **source** changes (`.xlsx`, generator, logo) to `main`; do **not**
   commit the generated `.pptx`.
3. Push to `origin main` as `solzito148` (see `git-and-accounts.md`).

### Cloud environment note (output path)

The script computes its output as `<repo_parent>/cashflow/weekly`. In a cloud
checkout at `/workspace` this resolves to `/cashflow/weekly`, which may not exist.
Create it once before running:
```bash
sudo mkdir -p /cashflow/weekly && sudo chown -R "$(id -u):$(id -g)" /cashflow
```

Syntax check (no configured linter):
```bash
python3 -m py_compile weekly/generate_cashflow_status_pptx.py
```
