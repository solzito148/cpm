# Scheduler — automatic Excel ⇆ Jira sync

Automation name: `com.aes.jira-excel-sync-all`
Entry script: `run_all_excel_syncs.sh`
Install / reinstall: `./install_sync_scheduler.sh`

## Cadence

- Runs **every 3 hours during daytime** America/Argentina/Buenos_Aires:
  **09:00, 12:00, 15:00, 18:00**.
- **Quiet hours:** do **not** run automatic updates from **20:00 (8pm) until
  09:00** next day ART.
- **Manual runs** via `./run_all_excel_syncs.sh` (or when the user says "run
  updates") are allowed **anytime** the user explicitly requests them.

## What each run does

Each run processes the three applications **independently**, from their own Excel
sources and Jira epics. Never mix tickets/rows/data between them.

### CTRC-411 (Time Record) — `config.sync.json` / `TCR - Findings INTERNO.xlsx`

1. **Auto-create** missing actionable tickets under `CTRC-411`
   (English-only; skip `ON-HOLD`/`STOP`/`BLOCKED`/`BLOCK`/`DELETE`).
2. **Sync due dates** from Excel column **N**.
3. **Sync priority** from Excel column **F**.
4. **Write a missing-in-Jira report** to `logs/missing-YYYY-MM-DD-CTRC.json`.

Plus: CTRC due dates from Excel column N; RPC comment rule for "Ready to Move to
RPC"; DELETE comment rule.

### SCI-31 (Cashflow 2.0) — `config.sci.sync.json` / `Cashflow 2.0-Plan.xlsx`

- Status sync + missing-in-Jira report + sprint start/due dates. **No auto-create.**

### SCI-32 (Project Accounting Monitor) — `config.sci32.sync.json`

- Status sync + missing-in-Jira report + sprint start/due dates. **No auto-create.**

## Invariants

- **English-only** titles, descriptions, and comments across all apps.
- Apply the **RPC** comment rule and **DELETE** comment rule for CTRC.
- Respect **quiet hours** for automatic runs.
