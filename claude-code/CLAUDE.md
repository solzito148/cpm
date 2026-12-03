# CLAUDE.md — AES Jira ⇆ Excel synchronization

This project keeps three AES Jira epics in sync with their Excel trackers, and
produces weekly status artifacts. This file is the entry point for Claude Code.
Read the linked docs under `docs/` before acting.

> Migrated from a Cursor setup (AGENTS.md + `.cursor/rules/*.mdc` + user rules).
> The behavior described here is authoritative; follow it exactly.

---

## The three applications (NEVER mix them)

In Jira project **SCI** and project **CTRC**, each epic is a **separate
application**. Never mix tickets, rows, identifiers, statuses, or data between
them.

| Epic | Application | Excel source | Sync config |
|------|-------------|--------------|-------------|
| `CTRC-411` | Time Record (CE - Time record Capitalization) | `TCR - Findings INTERNO.xlsx` | `config.sync.json` |
| `SCI-31` | Cashflow 2.0 | `Cashflow 2.0-Plan.xlsx` | `config.sci.sync.json` |
| `SCI-32` | Project Accounting Monitor | (its own plan) | `config.sci32.sync.json` |

If it is ever unclear which epic/application applies, **ask before acting**.

See:
- `docs/apps/ctrc-411.md`
- `docs/apps/sci-31.md`
- `docs/apps/sci-32.md`

---

## Non-negotiable rules

1. **English only.** All Jira titles, descriptions, and comments are created and
   updated in **English**. Never Spanish. (Config enforces `policy.language=en`.)
2. **Never create tickets** for Excel statuses `ON-HOLD` / `ON HOLD` / `STOP` /
   `BLOCKED` / `BLOCK`. Skip them when creating missing tickets.
3. **Ready to Move to RPC** → set Jira status **Ready for Deployment** and upsert
   the English comment: `Move to RPC + <date from the "Moved to RPC" column (N)>`.
4. **DELETE** (Excel) → add the English comment: `This ticket will not be performed.`
5. **Skip rows without a Jira key** during status/field reconciliation.
6. **Quiet hours:** no *automatic* updates from **20:00 to 09:00** America/Argentina/Buenos_Aires.
   Manual runs are allowed anytime when the user explicitly requests them.
7. **Git identity:** in repo `cpm`, always push as GitHub account **`solzito148`**,
   never `msanes_meli`. Prefer HTTPS. See `docs/git-and-accounts.md`.

---

## How a sync is performed

The reconciliation workflow (target map → fetch current → diff → apply only
deltas → verify) is documented in `docs/sync-workflow.md`. All Jira IDs, custom
fields, transition IDs, priority/status/sprint mappings are in
`docs/jira-reference.md`.

- `docs/sync-workflow.md` — the repeatable diff-and-apply procedure + Jira MCP/API tools.
- `docs/jira-reference.md` — cloudId, field IDs, transition IDs, mappings, sprints.
- `docs/scheduler.md` — the every-3-hours scheduler and what each run must do.
- `docs/weekly-status.md` — SCI-31 weekly board + CPM cashflow deck.
- `docs/git-and-accounts.md` — GitHub account, remote, push rules.

---

## Document index

| File | Contents |
|------|----------|
| `docs/jira-sync-overview.md` | Big-picture model, Excel columns, policies |
| `docs/apps/ctrc-411.md` | Time Record epic rules |
| `docs/apps/sci-31.md` | Cashflow 2.0 epic rules |
| `docs/apps/sci-32.md` | Project Accounting Monitor epic rules |
| `docs/jira-reference.md` | IDs, fields, transitions, mappings, sprints |
| `docs/sync-workflow.md` | Diff-and-apply procedure + tooling |
| `docs/scheduler.md` | Scheduler cadence, quiet hours, per-run tasks |
| `docs/weekly-status.md` | Weekly status artifacts |
| `docs/git-and-accounts.md` | Git/GitHub conventions |
