# Jira ⇆ Excel sync — overview

## Model

Each AES application is an **epic** in Jira whose child issues (Stories) mirror
rows in an Excel tracker. The Excel tracker is the **source of truth**. A sync
reconciles Jira to match Excel for a fixed set of fields.

Three applications, never mixed:

- `CTRC-411` — Time Record — `TCR - Findings INTERNO.xlsx` / `config.sync.json`
- `SCI-31` — Cashflow 2.0 — `Cashflow 2.0-Plan.xlsx` / `config.sci.sync.json`
- `SCI-32` — Project Accounting Monitor — `config.sci32.sync.json`

> The CTRC Excel policy (create/skip rules, RPC/DELETE comments) also covers epic
> `CTRC-295` in addition to `CTRC-411`.

## Excel columns (CTRC tracker)

The CTRC table columns, in order, are:

```
ID | App | Description | Type | Priority | Status | comments |
Assignment | Due Date to be in RQC | Moved to RPC | Percentage |
Initial Date | Due date | Jira | Sprint
```

Key columns referenced by automation:

| Column | Meaning | Maps to |
|--------|---------|---------|
| `ID` | External id (e.g. `DINT-190`) | Mirrored into the Jira summary |
| `Priority` (**F**) | Excel priority | Jira priority (see mapping) |
| `Status` | Excel status | Jira status via status map |
| `Moved to RPC` (**N**) | Date moved to RPC | Used in the RPC comment and CTRC due dates |
| `Initial Date` | Start date | `customfield_10015` |
| `Due date` | Due date | `duedate` |
| `Jira` | Jira key (e.g. `CTRC-434`) | Target issue; skip row if empty |
| `Sprint` | `BACKLOG` / `SPRINT-12..17` | `customfield_10020` |

## Field scope of a general sync

A "general update per Excel" reconciles, for each row that has a Jira key:

1. **Status** (via the status map; honoring RPC/DELETE rules)
2. **Priority** (via the priority map)
3. **Sprint** (assign active/future sprint, or clear to backlog)
4. **Initial date** (`customfield_10015`) and **Due date** (`duedate`)

It applies **only the deltas** (fields that differ from current Jira state).

## Policies (apply to all apps unless noted)

- **English only** for all created/updated titles, descriptions, comments
  (`policy.language=en`).
- **Never create** tickets for `ON-HOLD` / `ON HOLD` / `STOP` / `BLOCKED` /
  `BLOCK` statuses.
- **Ready to Move to RPC** → Jira **Ready for Deployment** + upsert comment
  `Move to RPC + <Moved to RPC date>`.
- **DELETE** → comment `This ticket will not be performed.`
- **Skip rows with no Jira key** for status/field reconciliation.
- **Quiet hours** 20:00–09:00 ART for *automatic* runs; manual runs anytime.

## Auto-create (CTRC only)

Only CTRC-411 auto-creates missing actionable tickets. SCI-31 and SCI-32 do
**not** auto-create — they only sync status, write a missing-in-Jira report, and
sync sprint start/due dates. See `scheduler.md`.
