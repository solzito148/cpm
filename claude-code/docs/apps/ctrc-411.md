# CTRC-411 — Time Record

- **Application:** Time Record (project `CTRC`, "CE - Time record Capitalization")
- **Epic:** `CTRC-411` (the CTRC Excel policy also covers `CTRC-295`)
- **Excel source:** `TCR - Findings INTERNO.xlsx`
- **Sync config:** `config.sync.json`
- **Default assignee:** Pablo Bianco (`712020:4321b247-525e-4a62-bbcc-432bb27532a8`)

## Script

`sync_excel_status.py` driven by `config.sync.json` (language policy
`policy.language=en`).

## Rules specific to CTRC

1. **English only** for titles, descriptions, and comments.
2. **Never create** tickets for `ON-HOLD` / `ON HOLD` / `STOP` / `BLOCKED` /
   `BLOCK`. Only create/update for actionable statuses (To Do, In Progress,
   To Test, Ready to Move to RPC, Done; plus DELETE comments as requested).
3. **Ready to Move to RPC** → set status **Ready for Deployment** and upsert the
   English comment `Move to RPC + <date from column N "Moved to RPC">`.
4. **DELETE** → add English comment `This ticket will not be performed.`
5. Mirror the Excel `ID` (e.g. `DINT-190`) into the Jira summary.

## What a full CTRC all-apps run must include

1. **Auto-create** missing actionable tickets under `CTRC-411` (English-only;
   skip `ON-HOLD`/`STOP`/`BLOCKED`/`BLOCK`/`DELETE`).
2. **Sync due dates** from Excel column **N**.
3. **Sync priority** from Excel column **F**.
4. **Write a missing-in-Jira report** to `logs/missing-YYYY-MM-DD-CTRC.json`.

(CTRC is the only app that auto-creates. SCI-31/SCI-32 do not.)

## General update per Excel (field reconciliation)

For every row with a Jira key, reconcile and apply only deltas:

- **Status** — via the status map (`docs/jira-reference.md`), honoring RPC/DELETE.
- **Priority** — via the priority map (set by id for the top level).
- **Sprint** — assign the active/future sprint, or clear to backlog
  (`customfield_10020 = null`). Closed sprints can't be assigned via API.
- **Initial date** (`customfield_10015`) and **Due date** (`duedate`).

Follow the procedure in `docs/sync-workflow.md`.

## Conflict handling (known cases)

- **Duplicate/conflicting Excel keys:** honor the Excel. The last/current row for
  a key wins (e.g. `CTRC-565` resolved to its current "To-Do" row).
- Resolve ambiguous items to the row that actually represents the ticket (e.g.
  `CTRC-435` is the PopUp defect → To Do; the separate "blank period/Done" item
  lives in `CTRC-748`).
