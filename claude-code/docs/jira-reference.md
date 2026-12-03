# Jira reference — IDs, fields, transitions, mappings

All values below are for the AES Jira Cloud instance used by these syncs.

## Instance

| Item | Value |
|------|-------|
| Site | `https://aes-digital.atlassian.net` |
| `cloudId` | `bfa2b122-cd3b-4e04-887d-9be92de4faef` |
| CTRC project key / id | `CTRC` / `10559` ("CE - Time record Capitalization") |
| Story issue type id | `11060` |

## People

| Name | accountId |
|------|-----------|
| Pablo Bianco (default CTRC assignee) | `712020:4321b247-525e-4a62-bbcc-432bb27532a8` |

> By default CTRC tickets are assigned to Pablo Bianco. Only apply per-row Excel
> assignees (Demian Palaveccino, Gianmarco Castañeda, etc.) when the user
> explicitly confirms it.

## Custom fields

| Field | Id | Format |
|-------|----|--------|
| Start / Initial date | `customfield_10015` | `YYYY-MM-DD` |
| Sprint | `customfield_10020` | integer sprint id (or `null` to clear) |
| Due date | `duedate` | `YYYY-MM-DD` |

## Workflow transition ids (global)

Use with `transitionJiraIssue` (`transition.id`):

| Target status | Transition id |
|---------------|---------------|
| To Do | `11` |
| In Progress | `21` |
| Testing | `2` |
| Ready for Deployment | `3` |
| Done | `31` |
| Functional / Technical Validation | `4` |
| DELETED | `32` |

Status ids seen in reads (for reference): To Do `11192`, In Progress `11193`,
Testing `11761`, Done `11194`.

## Status mapping (Excel → Jira)

| Excel status | Jira action |
|--------------|-------------|
| To Do / TO-DO | To Do |
| In Progress | In Progress |
| To Test | **Testing** (To Test maps to Testing) |
| Ready to Move to RPC | **Ready for Deployment** + comment `Move to RPC + <date>` |
| Done | Done |
| DELETE | comment `This ticket will not be performed.` |
| ON-HOLD / ON HOLD / STOP / BLOCKED / BLOCK | **skip** (never create; do not transition) |

## Priority mapping

This instance's priority scheme (note the top level is named **"Very High"** but
renders with the "Highest" icon):

| Excel priority | Jira priority name | Priority id |
|----------------|--------------------|-------------|
| Very High / Highest | Very High | `1` |
| High | High | `2` |
| Medium | Medium | `3` |
| Low | Low | `4` |

> Gotcha: setting priority by `{"name": "..."}` sometimes fails validation for
> the top priority. Set it by id instead: `{"priority": {"id": "1"}}`.

## Sprints (CTRC board 532)

| Sprint | Id | State (as last observed) |
|--------|----|--------------------------|
| CTRC Sprint 14 | `6176` | closed |
| CTRC Sprint 15 | `6228` | closed |
| CTRC Sprint 16 | `6306` | closed |
| CTRC Sprint 17 | `6417` | closed |

Sprint behavior and limitations:

- You can only assign an issue to an **active or future** sprint. Assigning to a
  **closed** sprint fails: `Issue can be assigned only active or future sprints`.
- Setting `customfield_10020 = null` removes **active/future** membership →
  moves the issue to the **backlog**.
- **Closed-sprint history cannot be removed via the API.** An issue keeps its
  past closed-sprint tags on the Sprint field; that is historical metadata only
  and does not place it in any live sprint. To physically strip closed-sprint
  tags, use the Jira UI.
- Excel `Sprint` column values: `BACKLOG` (clear → null), `SPRINT-15` (assign if
  active), `SPRINT-12/13/14/16/17` (closed → cannot assign via API; move to
  backlog or report, per the user's instruction).
