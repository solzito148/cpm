# SCI-31 — Cashflow 2.0

- **Application:** Cashflow 2.0 (Jira project `SCI`, "SAP - Cashflow Improvements")
- **Epic:** `SCI-31`
- **Excel source (SharePoint):**
  `https://inclusionservices2.sharepoint.com/:x:/s/OPERACIONES/AES0705/IQAUBuCxWGLaSJVAD3FJwjG5ATp-zdSANPsqXSR49byz3Lo?e=6Lix9F`
  (local file: `Cashflow 2.0-Plan.xlsx`)
- **Sync config:** `config.sci.sync.json`

> `SCI-31` (Cashflow 2.0) and `SCI-32` (Project Accounting Monitor) are **different
> applications** in the same `SCI` project. Never mix them. Use only the live
> Jira **children of SCI-31** for SCI-31 work.

## Sync scope (no auto-create)

SCI-31 runs do **not** create tickets. Each run:

1. **Status sync** against the Excel plan.
2. **Missing-in-Jira report** (rows present in Excel but absent in Jira).
3. **Sprint start/due dates** sync.

All content remains **English only**.

## Weekly status board (every Monday EOD ART)

Prepare the SCI-31 weekly status board for epic
`https://aes-digital.atlassian.net/browse/SCI-31`.

- Layout: **Progress Overview + User Story Breakdown** — Done / In Progress /
  To Do counts, a stacked progress bar, and a story list with status badges.
- Generator: `python3 generate_sci31_weekly_status.py`
- Outputs:
  - `reports/SCI-31-weekly-status-YYYY-MM-DD.html`
  - `reports/SCI-31-weekly-status-latest.html`
- Also refresh the canvas `sci31-weekly-status.canvas.tsx` with live Jira data
  when asked to prepare the weekly board.
- Use **live Jira children of SCI-31 only** (do not mix SCI-32). **English labels.**

See `docs/weekly-status.md` for details shared with the CPM cashflow deck.
