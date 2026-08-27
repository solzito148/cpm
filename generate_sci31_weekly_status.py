#!/usr/bin/env python3
"""Generate SCI-31 weekly status board (Progress Overview + User Story Breakdown).

Reads a JSON snapshot produced from live Jira children of SCI-31
(reports/sci31-weekly-status-data.json or --from-json PATH).

Outputs:
  reports/SCI-31-weekly-status-YYYY-MM-DD.html
  reports/SCI-31-weekly-status-latest.html

English labels only. Does not mix SCI-32.
"""

from __future__ import annotations

import argparse
import base64
import html
import json
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent
REPORTS = ROOT / "reports"
DEFAULT_DATA = REPORTS / "sci31-weekly-status-data.json"
LOGO = ROOT / "weekly" / "assets" / "aes-logo.png"

BAR = {"Done": "#2da44e", "In Progress": "#e39b00", "To Do": "#3584e4"}
BADGE_FG = {"Done": "#1f7a3f", "In Progress": "#a15c00", "To Do": "#1a5fb4"}
ORDER = {"In Progress": 0, "To Do": 1, "Done": 2}


def load_data(path: Path) -> dict:
    data = json.loads(path.read_text())
    issues = data["issues"]
    issues.sort(key=lambda s: (ORDER.get(s["bucket"], 9), s["key"]))
    data["issues"] = issues
    counts = {"Done": 0, "In Progress": 0, "To Do": 0}
    for s in issues:
        counts[s["bucket"]] = counts.get(s["bucket"], 0) + 1
    data["counts"] = counts
    data["total"] = len(issues)
    return data


def due_note(due: str | None, as_of: date, bucket: str | None = None) -> str:
    if not due:
        return "—"
    # Completed work keeps the planned due date without overdue noise.
    if bucket == "Done":
        return due
    d = date.fromisoformat(due)
    days = (d - as_of).days
    if days < 0:
        return f'{due} <span class="overdue">(overdue {-days}d)</span>'
    if days == 0:
        return f'{due} <span class="soon">(today)</span>'
    if days <= 7:
        return f'{due} <span class="soon">({days}d)</span>'
    return due


def badge(bucket: str) -> str:
    return (
        f'<span class="badge" style="background:{BADGE_FG[bucket]}">'
        f"{html.escape(bucket)}</span>"
    )


def attention_html(issues: list[dict], as_of: date) -> str:
    overdue: list[str] = []
    soon: list[str] = []
    for s in issues:
        if s["bucket"] == "Done" or not s.get("duedate"):
            continue
        days = (date.fromisoformat(s["duedate"]) - as_of).days
        summary = html.escape((s["summary"] or "")[:48])
        key = html.escape(s["key"])
        if days < 0:
            overdue.append(
                f"<strong>{key}</strong> ({summary}) overdue since {s['duedate']} ({-days}d)"
            )
        elif days <= 7:
            soon.append(
                f"<strong>{key}</strong> ({summary}) due {s['duedate']} ({days}d)"
            )
    shared: list[str] = []
    ip_due: dict[str, list[str]] = {}
    for s in issues:
        if s["bucket"] == "In Progress" and s.get("duedate"):
            ip_due.setdefault(s["duedate"], []).append(s["key"])
    for d, keys in sorted(ip_due.items()):
        if len(keys) >= 3:
            sample = ", ".join(keys[:3])
            shared.append(
                f"{len(keys)} In Progress stories share due date {d} ({sample}…)."
            )
    parts = overdue + shared + soon
    if not parts:
        return ""
    items = "".join(f"<li>{p}</li>" for p in parts[:8])
    return (
        '<div class="warn"><div class="warn-title">Attention</div>'
        f"<ul>{items}</ul></div>"
    )



def render_html(data: dict) -> str:
    as_of_s = data.get("as_of") or date.today().isoformat()
    as_of = date.fromisoformat(as_of_s)
    counts = data["counts"]
    total = data["total"]
    pct = round(100 * counts.get("Done", 0) / total) if total else 0
    w_done = 100 * counts.get("Done", 0) / total if total else 0
    w_ip = 100 * counts.get("In Progress", 0) / total if total else 0
    w_todo = 100 * counts.get("To Do", 0) / total if total else 0

    rows = []
    for s in data["issues"]:
        bucket = s["bucket"]
        cls = "row-" + bucket.lower().replace(" ", "-")
        rows.append(
            f'<tr class="{cls}">'
            f'<td class="key"><a href="{html.escape(s["url"])}">{html.escape(s["key"])}</a></td>'
            f'<td class="sum">{html.escape(s["summary"])}</td>'
            f"<td>{badge(bucket)}</td>"
            f'<td>{html.escape(s.get("priority") or "—")}</td>'
            f'<td>{html.escape(s.get("assignee") or "Unassigned")}</td>'
            f'<td class="due">{due_note(s.get("duedate"), as_of, bucket)}</td>'
            "</tr>"
        )

    logo_tag = ""
    if LOGO.exists():
        b64 = base64.b64encode(LOGO.read_bytes()).decode()
        logo_tag = f"<img src='data:image/png;base64,{b64}' alt='AES'/>"

    epic = html.escape(data.get("epic") or "SCI-31")
    epic_summary = html.escape(data.get("epic_summary") or "Cashflow Monitor")
    epic_url = html.escape(data.get("epic_url") or "")
    jql = html.escape(data.get("jql") or "parent = SCI-31")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>SCI-31 Weekly Status — {as_of_s}</title>
<style>
:root {{
  --bg: #eef1f5; --card: #ffffff; --ink: #1c2430; --muted: #5b6573; --line: #dde2ea;
}}
* {{ box-sizing: border-box; }}
body {{
  margin: 0; padding: 28px 24px 40px;
  font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif;
  background: linear-gradient(180deg, #e8edf4 0%, #f4f6f9 40%, #eef1f5 100%);
  color: var(--ink);
}}
.board {{
  max-width: 1120px; margin: 0 auto; background: var(--card);
  border: 1px solid var(--line); border-radius: 14px;
  box-shadow: 0 8px 28px rgba(28,36,48,.08); overflow: hidden;
}}
.hero {{
  display: flex; align-items: center; justify-content: space-between; gap: 16px;
  padding: 22px 28px;
  background: linear-gradient(110deg, #0b3d5c 0%, #145a86 55%, #1a6fa3 100%);
  color: #fff;
}}
.hero-left {{ display:flex; align-items:center; gap:16px; }}
.hero img {{ height: 42px; width: auto; background:#fff; border-radius:6px; padding:4px 8px; }}
.hero h1 {{ margin:0; font-size:1.45rem; font-weight:700; }}
.hero .sub {{ margin:4px 0 0; opacity:.9; font-size:.92rem; }}
.hero .sub a {{ color:#cfe8ff; }}
.hero .datepill {{
  background: rgba(255,255,255,.16); border:1px solid rgba(255,255,255,.28);
  padding:8px 14px; border-radius:999px; font-weight:600; font-size:.9rem; white-space:nowrap;
}}
.body {{ padding: 24px 28px 28px; }}
h2 {{
  margin: 0 0 14px; font-size:1.05rem; font-weight:700;
  text-transform: uppercase; letter-spacing:.06em; color:#334155;
}}
.section {{ margin-bottom: 26px; }}
.cards {{ display:grid; grid-template-columns: repeat(4, 1fr); gap:12px; }}
.card {{ border:1px solid var(--line); border-radius:12px; padding:16px 18px; background:#fafbfc; }}
.card .v {{ font-size:2rem; font-weight:750; line-height:1.1; }}
.card .l {{ margin-top:4px; font-size:.85rem; color:var(--muted); font-weight:600; }}
.card.done .v {{ color: #1f7a3f; }}
.card.ip .v {{ color: #a15c00; }}
.card.todo .v {{ color: #1a5fb4; }}
.barwrap {{ margin-top: 14px; }}
.bar {{
  display:flex; height:16px; border-radius:999px; overflow:hidden;
  background:#e6eaf0; border:1px solid #d5dbe5;
}}
.bar span {{ display:block; height:100%; }}
.legend {{
  display:flex; flex-wrap:wrap; gap:14px; margin-top:10px;
  font-size:.88rem; color:var(--muted); font-weight:600;
}}
.legend i {{ display:inline-block; width:10px; height:10px; border-radius:50%; margin-right:6px; }}
.warn {{
  margin-top:16px; background:#fff8e8; border:1px solid #f0d48a;
  border-radius:12px; padding:12px 16px; font-size:.92rem;
}}
.warn-title {{ font-weight:700; margin-bottom:6px; color:#8a5a00; }}
.warn ul {{ margin:0; padding-left:18px; }}
.warn li {{ margin:3px 0; }}
table {{
  width:100%; border-collapse:collapse; border:1px solid var(--line);
  border-radius:12px; overflow:hidden; background:#fff;
}}
th, td {{ padding:11px 12px; text-align:left; border-bottom:1px solid #eef1f5; font-size:.9rem; vertical-align:middle; }}
th {{
  background:#f3f5f8; font-size:.72rem; text-transform:uppercase;
  letter-spacing:.05em; color:#526072; font-weight:700;
}}
tr:last-child td {{ border-bottom:none; }}
tr.row-in-progress {{ background: #fffaf2; }}
tr.row-to-do {{ background: #f7faff; }}
tr.row-done {{ background: #f6fbf7; }}
.key a {{ color:#0b5cab; font-weight:700; text-decoration:none; }}
.key a:hover {{ text-decoration:underline; }}
.sum {{ max-width: 420px; }}
.badge {{
  display:inline-block; padding:3px 10px; border-radius:999px;
  color:#fff; font-size:11px; font-weight:700; letter-spacing:.02em;
}}
.overdue {{ color:#b42318; font-weight:700; }}
.soon {{ color:#a15c00; font-weight:700; }}
footer {{
  margin-top:18px; padding-top:12px; border-top:1px solid var(--line);
  font-size:.78rem; color:var(--muted);
}}
@media (max-width:760px) {{
  .cards {{ grid-template-columns:1fr 1fr; }}
  .hero {{ flex-direction:column; align-items:flex-start; }}
}}
</style>
</head>
<body>
<div class="board">
  <div class="hero">
    <div class="hero-left">
      {logo_tag}
      <div>
        <h1>SCI-31 Weekly Status — Cashflow 2.0</h1>
        <p class="sub">Epic <a href="{epic_url}">{epic} — {epic_summary}</a> · Live Jira children only (excludes SCI-32)</p>
      </div>
    </div>
    <div class="datepill">As of {as_of_s}</div>
  </div>
  <div class="body">
    <div class="section">
      <h2>Progress Overview</h2>
      <div class="cards">
        <div class="card"><div class="v">{total}</div><div class="l">Total stories</div></div>
        <div class="card done"><div class="v">{counts.get('Done', 0)}</div><div class="l">Done</div></div>
        <div class="card ip"><div class="v">{counts.get('In Progress', 0)}</div><div class="l">In Progress</div></div>
        <div class="card todo"><div class="v">{counts.get('To Do', 0)}</div><div class="l">To Do</div></div>
      </div>
      <div class="barwrap">
        <div class="bar">
          <span style="width:{w_done:.2f}%;background:{BAR['Done']}" title="Done"></span>
          <span style="width:{w_ip:.2f}%;background:{BAR['In Progress']}" title="In Progress"></span>
          <span style="width:{w_todo:.2f}%;background:{BAR['To Do']}" title="To Do"></span>
        </div>
        <div class="legend">
          <span><i style="background:{BAR['Done']}"></i>{pct}% Done</span>
          <span><i style="background:{BAR['Done']}"></i>{counts.get('Done', 0)} Done</span>
          <span><i style="background:{BAR['In Progress']}"></i>{counts.get('In Progress', 0)} In Progress</span>
          <span><i style="background:{BAR['To Do']}"></i>{counts.get('To Do', 0)} To Do / {total}</span>
        </div>
      </div>
      {attention_html(data['issues'], as_of)}
    </div>

    <div class="section">
      <h2>User Story Breakdown</h2>
      <table>
        <thead><tr><th>Key</th><th>Summary</th><th>Status</th><th>Priority</th><th>Assignee</th><th>Due</th></tr></thead>
        <tbody>
{''.join(rows)}
        </tbody>
      </table>
    </div>

    <footer>
      JQL: {jql}<br/>
      Source: Atlassian Jira · parent = SCI-31 · generated {as_of_s} · English labels
    </footer>
  </div>
</div>
</body>
</html>
"""


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument(
        "--from-json",
        type=Path,
        default=DEFAULT_DATA,
        help="JSON snapshot of SCI-31 children (default: reports/sci31-weekly-status-data.json)",
    )
    args = ap.parse_args()
    if not args.from_json.exists():
        raise SystemExit(f"Missing data file: {args.from_json}")

    data = load_data(args.from_json)
    REPORTS.mkdir(parents=True, exist_ok=True)
    as_of = data.get("as_of") or date.today().isoformat()
    html_doc = render_html(data)
    dated = REPORTS / f"SCI-31-weekly-status-{as_of}.html"
    latest = REPORTS / "SCI-31-weekly-status-latest.html"
    dated.write_text(html_doc)
    latest.write_text(html_doc)
    print(f"Wrote {dated}")
    print(f"Wrote {latest}")
    print(
        f"Counts: Done={data['counts'].get('Done', 0)} "
        f"In Progress={data['counts'].get('In Progress', 0)} "
        f"To Do={data['counts'].get('To Do', 0)} "
        f"Total={data['total']}"
    )


if __name__ == "__main__":
    main()
