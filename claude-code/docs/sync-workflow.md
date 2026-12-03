# Sync workflow — diff-and-apply procedure

A repeatable, safe procedure for reconciling one epic to its Excel. Apply **only
deltas** (never blindly re-write fields that already match).

## Steps

1. **Build a target map** from the Excel/table. One entry per Jira key:
   ```json
   {
     "CTRC-434": { "st": "Testing", "pr": "Medium", "sp": "BL",
                    "init": "2026-07-01", "due": "2026-07-31" }
   }
   ```
   - `st` = target status (use `"RPC"` marker → Ready for Deployment).
   - `pr` = target priority name.
   - `sp` = sprint code: `"15"` assign active sprint 6228, `"BL"` backlog (null),
     `""` leave unchanged, closed sprints = report/backlog per instruction.
   - `init` / `due` = `YYYY-MM-DD` or omit.

2. **Fetch current Jira state** in chunks. JQL `key in (...)` with **≤100 keys**
   per call; request only the fields you diff:
   ```
   fields: ["key","status","priority","customfield_10015","duedate","customfield_10020"]
   ```

3. **Compute diffs** — compare target vs current; keep only fields that differ.

4. **Apply deltas:**
   - Status → `transitionJiraIssue` with the transition id (see reference).
   - Priority → `editJiraIssue` `{"priority": {"id": "<id>"}}` (id is safest).
   - Dates → `editJiraIssue` `{"customfield_10015": "...", "duedate": "..."}`.
   - Sprint assign → `editJiraIssue` `{"customfield_10020": <sprintId>}`
     (active/future only).
   - Sprint clear → `editJiraIssue` `{"customfield_10020": null}` (→ backlog).
   - RPC comment / DELETE comment → `addCommentToJiraIssue` (upsert; English).

5. **Verify** — re-query the affected keys and confirm each field matches target.

6. **Report** — summarize applied changes, skipped rows (no key / ON-HOLD etc.),
   and anything the API could not do (e.g. closed-sprint assignment).

## Tools

Atlassian Jira MCP (and the equivalent REST calls):

| Purpose | Tool |
|---------|------|
| Search / fetch current fields | `searchJiraIssuesUsingJql` |
| Read one issue (bypass index lag) | `getJiraIssue` |
| Edit fields (priority, dates, sprint, assignee) | `editJiraIssue` |
| Change status | `transitionJiraIssue` |
| List available transitions | `getTransitionsForJiraIssue` |
| Create an issue (CTRC only) | `createJiraIssue` |
| Add/upsert a comment | `addCommentToJiraIssue` |

> In Claude Code, invoke these via the configured Atlassian MCP server, or call
> the Jira Cloud REST API v3 against `cloudId`
> `bfa2b122-cd3b-4e04-887d-9be92de4faef` with the same field/transition ids.

## Gotchas

- **Search index lag:** right after a create/transition, `searchJiraIssuesUsingJql`
  may return empty for that key. Use `getJiraIssue` to confirm instead.
- **Priority by name** can fail validation for the top level — set by **id**.
- **Closed sprints** cannot be assigned; `customfield_10020=null` only clears
  active/future membership; closed-sprint history is immutable via API.
- **Large tool outputs** are better parsed programmatically (write to a temp file
  and parse with a script) than read inline.
- Chunk JQL `key in (...)` to **≤100 keys** per request.
