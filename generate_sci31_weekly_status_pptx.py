#!/usr/bin/env python3
"""Generate SCI-31 weekly status PowerPoint from Jira snapshot JSON.

Layout: Progress Overview + User Story Breakdown (Done / In Progress / To Do).
Source: reports/sci31-weekly-status-data.json (live Jira children of SCI-31 only).

Outputs:
  reports/SCI-31-weekly-status-YYYYMMDD.pptx
"""

from __future__ import annotations

import argparse
import json
from datetime import date
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
REPORTS = ROOT / "reports"
DEFAULT_DATA = REPORTS / "sci31-weekly-status-data.json"
LOGO = ROOT / "weekly" / "assets" / "aes-logo.png"

NAVY = RGBColor(0x0B, 0x3D, 0x5C)
BLUE = RGBColor(0x1A, 0x5F, 0xB4)
GREEN = RGBColor(0x1F, 0x7A, 0x3F)
ORANGE = RGBColor(0xA1, 0x5C, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG = RGBColor(0xEE, 0xF1, 0xF5)
CARD = RGBColor(0xFA, 0xFB, 0xFC)
LINE = RGBColor(0xDD, 0xE2, 0xEA)
TEXT = RGBColor(0x1C, 0x24, 0x30)
MUTED = RGBColor(0x5B, 0x65, 0x73)
WARN_BG = RGBColor(0xFF, 0xF8, 0xE8)
WARN_FG = RGBColor(0x8A, 0x5A, 0x00)

BAR_DONE = RGBColor(0x2D, 0xA4, 0x4E)
BAR_IP = RGBColor(0xE3, 0x9B, 0x00)
BAR_TODO = RGBColor(0x35, 0x84, 0xE4)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
FONT = "Segoe UI"
ORDER = {"In Progress": 0, "To Do": 1, "Done": 2}
BUCKET_COLOR = {"Done": GREEN, "In Progress": ORANGE, "To Do": BLUE}
ROWS_PER_SLIDE = 10


def set_run(paragraph, text: str, *, size=12, bold=False, color=TEXT, name=FONT):
    run = paragraph.add_run() if paragraph.runs else paragraph.runs[0] if False else None
    if run is None:
        paragraph.text = ""
        run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    return run


def add_text(
    slide,
    left,
    top,
    width,
    height,
    text,
    *,
    size=14,
    bold=False,
    color=TEXT,
    align=PP_ALIGN.LEFT,
):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = FONT
    return box


def add_rect(slide, left, top, width, height, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    return shape


def add_round(slide, left, top, width, height, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    return shape


def set_cell(cell, text, *, size=10, bold=False, color=TEXT, align=PP_ALIGN.LEFT, fill=None):
    cell.text = str(text)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Pt(5)
    cell.margin_right = Pt(5)
    cell.margin_top = Pt(2)
    cell.margin_bottom = Pt(2)
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    for p in tf.paragraphs:
        p.alignment = align
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.font.name = FONT


def load_data(path: Path) -> dict:
    data = json.loads(path.read_text())
    issues = list(data["issues"])
    issues.sort(key=lambda s: (ORDER.get(s["bucket"], 9), s["key"]))
    data["issues"] = issues
    counts = {"Done": 0, "In Progress": 0, "To Do": 0}
    for s in issues:
        counts[s["bucket"]] = counts.get(s["bucket"], 0) + 1
    data["counts"] = counts
    data["total"] = len(issues)
    return data


def attention_lines(issues: list[dict], as_of: date) -> list[str]:
    overdue: list[str] = []
    soon: list[str] = []
    for s in issues:
        if s["bucket"] == "Done" or not s.get("duedate"):
            continue
        days = (date.fromisoformat(s["duedate"]) - as_of).days
        label = f'{s["key"]} — {s["summary"][:50]}'
        if days < 0:
            overdue.append(f"{label} overdue since {s['duedate']} ({-days}d)")
        elif days <= 7:
            soon.append(f"{label} due {s['duedate']} ({days}d)")
    shared: list[str] = []
    ip_due: dict[str, list[str]] = {}
    for s in issues:
        if s["bucket"] == "In Progress" and s.get("duedate"):
            ip_due.setdefault(s["duedate"], []).append(s["key"])
    for d, keys in sorted(ip_due.items()):
        if len(keys) >= 3:
            shared.append(f"{len(keys)} In Progress stories share due date {d}")
    return (overdue + shared + soon)[:5]



def add_header(slide, as_of: str, page_label: str | None = None):
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.95), NAVY)
    if LOGO.exists():
        slide.shapes.add_picture(str(LOGO), Inches(0.35), Inches(0.22), height=Inches(0.5))
        title_left = Inches(1.55)
    else:
        title_left = Inches(0.4)
    add_text(
        slide,
        title_left,
        Inches(0.18),
        Inches(9.5),
        Inches(0.4),
        "SCI-31 Weekly Status — Cashflow 2.0",
        size=22,
        bold=True,
        color=WHITE,
    )
    add_text(
        slide,
        title_left,
        Inches(0.55),
        Inches(9.5),
        Inches(0.3),
        "Epic SCI-31 — Cashflow Monitor · Live Jira children only (excludes SCI-32)",
        size=11,
        color=RGBColor(0xCF, 0xE8, 0xFF),
    )
    pill = add_round(slide, Inches(11.15), Inches(0.28), Inches(1.85), Inches(0.4), RGBColor(0x14, 0x5A, 0x86))
    add_text(
        slide,
        Inches(11.15),
        Inches(0.32),
        Inches(1.85),
        Inches(0.32),
        page_label or f"As of {as_of}",
        size=11,
        bold=True,
        color=WHITE,
        align=PP_ALIGN.CENTER,
    )
    return pill


def add_footer(slide, jql: str, as_of: str):
    add_text(
        slide,
        Inches(0.4),
        Inches(7.15),
        Inches(12.5),
        Inches(0.25),
        f"JQL: {jql}  ·  Generated {as_of}  ·  English labels",
        size=9,
        color=MUTED,
    )


def build_overview_slide(prs: Presentation, data: dict) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, BG)
    as_of = data["as_of"]
    add_header(slide, as_of)
    counts = data["counts"]
    total = data["total"]
    pct = round(100 * counts.get("Done", 0) / total) if total else 0

    add_text(
        slide,
        Inches(0.4),
        Inches(1.15),
        Inches(6),
        Inches(0.35),
        "PROGRESS OVERVIEW",
        size=14,
        bold=True,
        color=MUTED,
    )

    cards = [
        ("Total stories", str(total), TEXT),
        ("Done", str(counts.get("Done", 0)), GREEN),
        ("In Progress", str(counts.get("In Progress", 0)), ORANGE),
        ("To Do", str(counts.get("To Do", 0)), BLUE),
    ]
    card_w = Inches(2.95)
    gap = Inches(0.18)
    left0 = Inches(0.4)
    for i, (label, value, color) in enumerate(cards):
        left = left0 + i * (card_w + gap)
        add_round(slide, left, Inches(1.55), card_w, Inches(1.15), WHITE)
        add_text(slide, left + Inches(0.15), Inches(1.65), card_w - Inches(0.3), Inches(0.55), value, size=32, bold=True, color=color)
        add_text(slide, left + Inches(0.15), Inches(2.25), card_w - Inches(0.3), Inches(0.3), label, size=12, bold=True, color=MUTED)

    # stacked bar
    bar_left = Inches(0.4)
    bar_top = Inches(2.95)
    bar_w = Inches(12.5)
    bar_h = Inches(0.28)
    add_round(slide, bar_left, bar_top, bar_w, bar_h, LINE)
    x = bar_left
    for bucket, color in (("Done", BAR_DONE), ("In Progress", BAR_IP), ("To Do", BAR_TODO)):
        n = counts.get(bucket, 0)
        if n <= 0:
            continue
        w = int(bar_w * n / total)
        add_rect(slide, x, bar_top, w, bar_h, color)
        x += w

    legend = f"{pct}% Done   ·   {counts.get('Done', 0)} Done   ·   {counts.get('In Progress', 0)} In Progress   ·   {counts.get('To Do', 0)} To Do / {total}"
    add_text(slide, Inches(0.4), Inches(3.35), Inches(12.5), Inches(0.3), legend, size=12, bold=True, color=MUTED)

    # attention
    as_of_d = date.fromisoformat(as_of)
    attn = attention_lines(data["issues"], as_of_d)
    if attn:
        add_round(slide, Inches(0.4), Inches(3.8), Inches(12.5), Inches(1.35), WARN_BG)
        add_text(slide, Inches(0.6), Inches(3.95), Inches(12), Inches(0.3), "ATTENTION", size=12, bold=True, color=WARN_FG)
        y = Inches(4.25)
        for line in attn:
            add_text(slide, Inches(0.6), y, Inches(12), Inches(0.28), f"•  {line}", size=12, color=TEXT)
            y += Inches(0.28)

    # mini table preview of In Progress
    ip = [s for s in data["issues"] if s["bucket"] == "In Progress"]
    add_text(
        slide,
        Inches(0.4),
        Inches(5.35),
        Inches(8),
        Inches(0.3),
        "IN PROGRESS SNAPSHOT",
        size=12,
        bold=True,
        color=MUTED,
    )
    if ip:
        rows = min(len(ip), 4)
        table = slide.shapes.add_table(rows + 1, 4, Inches(0.4), Inches(5.7), Inches(12.5), Inches(0.35) * (rows + 1)).table
        table.columns[0].width = Inches(1.2)
        table.columns[1].width = Inches(7.4)
        table.columns[2].width = Inches(1.8)
        table.columns[3].width = Inches(2.1)
        headers = ["Key", "Summary", "Status", "Due"]
        for c, h in enumerate(headers):
            set_cell(table.cell(0, c), h, size=10, bold=True, color=MUTED, fill=CARD)
        for r, s in enumerate(ip[:rows], start=1):
            set_cell(table.cell(r, 0), s["key"], size=10, bold=True, color=BLUE)
            set_cell(table.cell(r, 1), s["summary"][:70], size=10)
            set_cell(table.cell(r, 2), s["bucket"], size=10, bold=True, color=ORANGE)
            set_cell(table.cell(r, 3), s.get("duedate") or "—", size=10)

    add_footer(slide, data.get("jql", "parent = SCI-31"), as_of)


def build_breakdown_slides(prs: Presentation, data: dict) -> None:
    issues = data["issues"]
    as_of = data["as_of"]
    chunks = [issues[i : i + ROWS_PER_SLIDE] for i in range(0, len(issues), ROWS_PER_SLIDE)] or [[]]
    total_pages = len(chunks)

    for page_idx, chunk in enumerate(chunks, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, BG)
        label = f"As of {as_of}  ({page_idx}/{total_pages})"
        add_header(slide, as_of, page_label=label)
        add_text(
            slide,
            Inches(0.4),
            Inches(1.15),
            Inches(10),
            Inches(0.35),
            "USER STORY BREAKDOWN",
            size=14,
            bold=True,
            color=MUTED,
        )
        add_text(
            slide,
            Inches(0.4),
            Inches(1.45),
            Inches(12),
            Inches(0.25),
            "Ordered In Progress → To Do → Done  ·  Status badges from Jira status category",
            size=11,
            color=MUTED,
        )

        n = len(chunk)
        table = slide.shapes.add_table(
            n + 1,
            6,
            Inches(0.4),
            Inches(1.8),
            Inches(12.5),
            Inches(0.42) * (n + 1),
        ).table
        widths = [1.15, 5.6, 1.7, 1.1, 1.7, 1.25]
        for i, w in enumerate(widths):
            table.columns[i].width = Inches(w)

        headers = ["Key", "Summary", "Status", "Priority", "Assignee", "Due"]
        for c, h in enumerate(headers):
            set_cell(table.cell(0, c), h, size=10, bold=True, color=MUTED, fill=CARD)

        for r, s in enumerate(chunk, start=1):
            bucket = s["bucket"]
            tone = BUCKET_COLOR.get(bucket, TEXT)
            row_fill = {
                "Done": RGBColor(0xF6, 0xFB, 0xF7),
                "In Progress": RGBColor(0xFF, 0xFA, 0xF2),
                "To Do": RGBColor(0xF7, 0xFA, 0xFF),
            }.get(bucket, WHITE)
            set_cell(table.cell(r, 0), s["key"], size=10, bold=True, color=BLUE, fill=row_fill)
            set_cell(table.cell(r, 1), s["summary"][:72], size=10, fill=row_fill)
            set_cell(table.cell(r, 2), bucket, size=10, bold=True, color=tone, fill=row_fill)
            set_cell(table.cell(r, 3), s.get("priority") or "—", size=10, fill=row_fill)
            set_cell(table.cell(r, 4), s.get("assignee") or "Unassigned", size=10, fill=row_fill)
            set_cell(table.cell(r, 5), s.get("duedate") or "—", size=10, fill=row_fill)

        add_footer(slide, data.get("jql", "parent = SCI-31"), as_of)


def build_closing_slide(prs: Presentation, data: dict) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    if LOGO.exists():
        slide.shapes.add_picture(str(LOGO), Inches(5.7), Inches(2.0), height=Inches(0.7))
    add_text(
        slide,
        Inches(1),
        Inches(3.0),
        Inches(11.3),
        Inches(0.5),
        "SCI-31 — Cashflow 2.0 / Cashflow Monitor",
        size=28,
        bold=True,
        color=WHITE,
        align=PP_ALIGN.CENTER,
    )
    counts = data["counts"]
    add_text(
        slide,
        Inches(1),
        Inches(3.7),
        Inches(11.3),
        Inches(0.4),
        f"{counts.get('Done', 0)} Done  ·  {counts.get('In Progress', 0)} In Progress  ·  {counts.get('To Do', 0)} To Do  ·  {data['total']} total",
        size=16,
        color=RGBColor(0xCF, 0xE8, 0xFF),
        align=PP_ALIGN.CENTER,
    )
    add_text(
        slide,
        Inches(1),
        Inches(4.3),
        Inches(11.3),
        Inches(0.35),
        f"Weekly status as of {data['as_of']}",
        size=14,
        color=RGBColor(0xA8, 0xC8, 0xE0),
        align=PP_ALIGN.CENTER,
    )


def generate(data_path: Path, out_path: Path) -> Path:
    data = load_data(data_path)
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    build_overview_slide(prs, data)
    build_breakdown_slides(prs, data)
    build_closing_slide(prs, data)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return out_path


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--from-json", type=Path, default=DEFAULT_DATA)
    ap.add_argument("--out", type=Path, default=None)
    args = ap.parse_args()
    if not args.from_json.exists():
        raise SystemExit(f"Missing data file: {args.from_json}")
    data = json.loads(args.from_json.read_text())
    as_of = (data.get("as_of") or date.today().isoformat()).replace("-", "")
    out = args.out or (REPORTS / f"SCI-31-weekly-status-{as_of}.pptx")
    path = generate(args.from_json, out)
    print(f"Wrote {path}")


if __name__ == "__main__":
    main()
