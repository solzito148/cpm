# SCI-32 — Project Accounting Monitor

- **Application:** Project Accounting Monitor (Jira project `SCI`, "SAP - Cashflow
  Improvements")
- **Epic:** `SCI-32`
- **Sync config:** `config.sci32.sync.json`
- Uses its own plan/application (distinct from SCI-31's Cashflow 2.0 plan).

> `SCI-32` is a **separate application** from `SCI-31` (Cashflow 2.0). Never mix
> tickets, rows, identifiers, or data between them. If it is unclear whether a
> request targets SCI-31 or SCI-32, **ask first**.

## Sync scope (no auto-create)

Like SCI-31, SCI-32 runs do **not** create tickets. Each run:

1. **Status sync** against its Excel source.
2. **Missing-in-Jira report**.
3. **Sprint start/due dates** sync.

All content remains **English only**.

## Not included

- No auto-create of tickets.
- Not part of the SCI-31 weekly status board (that board uses SCI-31 children
  only).
