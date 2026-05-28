#!/usr/bin/env python3
"""Generate Cashflow weekly status PPTX from CPM-ProcurementForecasting-Status.xlsx."""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

NAVY = RGBColor(0x1B, 0x2A, 0x4A)
BLUE = RGBColor(0x34, 0x83, 0xFA)
CYAN = RGBColor(0x00, 0xBC, 0xD4)
GREEN = RGBColor(0x00, 0xA6, 0x50)
PURPLE = RGBColor(0x9C, 0x7C, 0xDB)
RED = RGBColor(0xF2, 0x3D, 0x4F)
ORANGE = RGBColor(0xFF, 0x77, 0x33)
GRAY = RGBColor(0x9E, 0x9E, 0x9E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG_LIGHT = RGBColor(0xEE, 0xF2, 0xF7)
TEXT_PRI = RGBColor(0x1B, 0x2A, 0x4A)
TEXT_SEC = RGBColor(0x66, 0x66, 0x66)
SLATE = RGBColor(0x78, 0x90, 0x9C)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

STATUS_ORDER = [
    "Done",
    "Ready to move to RPC",
    "In Development",
    "In Progress",
    "In analysis",
    "To Do",
]

STATUS_COLORS = {
    "Done": GREEN,
    "Ready to move to RPC": PURPLE,
    "Ready for deployment": PURPLE,
    "In Development": BLUE,
    "In Progress": BLUE,
    "In analysis": CYAN,
    "To Do": GRAY,
    "To test": BLUE,
    "Testing": PURPLE,
}

IN_PROGRESS_STATUSES = {"In Development", "In Progress", "In analysis"}

CONTENT_LEFT = Inches(0.4)
CONTENT_WIDTH = Inches(12.55)
TABLE_TOP = Inches(1.05)
FONT = "Segoe UI"


def truncate_words(text: str, max_len: int) -> str:
    text = clean(text)
    if len(text) <= max_len:
        return text
    cut = text[: max_len - 1].rsplit(" ", 1)[0]
    return (cut or text[: max_len - 1]).rstrip(",.;") + "…"


def style_cell(
    cell,
    *,
    font_size: int = 9,
    bold: bool = False,
    color=TEXT_PRI,
    align=PP_ALIGN.LEFT,
    wrap: bool = True,
):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Pt(4)
    cell.margin_right = Pt(4)
    cell.margin_top = Pt(2)
    cell.margin_bottom = Pt(2)
    tf = cell.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    for paragraph in tf.paragraphs:
        paragraph.font.size = Pt(font_size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color
        paragraph.font.name = FONT
        paragraph.alignment = align
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)


def set_cell_text(cell, text: str, **kwargs):
    cell.text = str(text)
    style_cell(cell, **kwargs)


def add_multiline_text_box(
    slide,
    left,
    top,
    width,
    height,
    lines: list[str],
    font_size=12,
    bold=False,
    color=TEXT_PRI,
    align=PP_ALIGN.LEFT,
    line_spacing=1.15,
):
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.font.name = FONT
        p.alignment = align
        p.line_spacing = line_spacing
    return tx_box


def clean(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").strip()
    return re.sub(r"\s+", " ", text)


def fmt_date(value) -> str:
    if value in (None, "", "TBD"):
        return "TBD"
    if isinstance(value, datetime):
        return value.strftime("%d-%b")
    if isinstance(value, date):
        return value.strftime("%d-%b")
    return clean(value)


def fmt_priority(value) -> str:
    if value in (None, "", "-"):
        return "-"
    return str(value)


def sci_code(raw: str) -> str:
    text = clean(raw).upper().replace("SCI-", "SCI-")
    match = re.search(r"SCI[-\s]?(\d+)", text, re.I)
    if not match:
        return clean(raw)
    return f"SCI-{int(match.group(1)):02d}"


def sci_sort_key(code: str) -> tuple[int, str]:
    match = re.search(r"SCI-(\d+)", code)
    return (int(match.group(1)) if match else 999, code)


def load_tasks(xlsx_path: Path) -> list[dict]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["Backlog"]
    tasks: list[dict] = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        task_type, ritm, item_id, jira, name, status = row[:6]
        assigned, requestor, priority, due, initial, deployment, change_req = row[6:13]
        details = row[13] if len(row) > 13 else ""

        if not any(clean(v) for v in (jira, name, status)):
            continue

        code = sci_code(jira)
        if not code.startswith("SCI-"):
            continue

        status_text = clean(status)
        tasks.append(
            {
                "type": clean(task_type) or "Enhancement",
                "ritm": clean(ritm) or "-",
                "id": clean(item_id) or "-",
                "code": code,
                "name": clean(name),
                "status": status_text,
                "assigned": clean(assigned) or "TBD",
                "requestor": clean(requestor) or "-",
                "priority": fmt_priority(priority),
                "due": fmt_date(due),
                "initial": fmt_date(initial),
                "deployment": fmt_date(deployment),
                "change_request": clean(change_req) or "-",
                "details": clean(details),
            }
        )

    tasks.sort(key=lambda t: sci_sort_key(t["code"]))
    return tasks


def add_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def add_rounded_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def add_oval(slide, left, top, width, height, fill_color, alpha=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    if alpha is not None:
        from lxml import etree
        from pptx.oxml.ns import qn

        sp_pr = shape._element.spPr
        solid_fill = sp_pr.find(qn("a:solidFill"))
        if solid_fill is not None:
            srgb_clr = solid_fill.find(qn("a:srgbClr"))
            if srgb_clr is not None:
                srgb_clr.append(srgb_clr.makeelement(qn("a:alpha"), {"val": str(alpha)}))
    return shape


def add_text_box(
    slide,
    left,
    top,
    width,
    height,
    text,
    font_size=14,
    bold=False,
    color=TEXT_PRI,
    align=PP_ALIGN.LEFT,
):
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tx_box.text_frame.word_wrap = True
    p = tx_box.text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = FONT
    p.alignment = align
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    return tx_box


def add_header_bar(slide):
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.9), NAVY)
    add_text_box(slide, Inches(11), Inches(0.22), Inches(2.1), Inches(0.5),
                 "Cashflow Project", 16, False, CYAN, PP_ALIGN.RIGHT)


def set_header_title(slide, title):
    font_size = 20 if len(title) > 34 else 24
    add_text_box(
        slide,
        Inches(0.45),
        Inches(0.16),
        Inches(10.2),
        Inches(0.65),
        title,
        font_size,
        True,
        WHITE,
    )


DATA_DIR = Path(__file__).resolve().parent
LOGO_PATH = DATA_DIR / "assets" / "aes-logo.png"
OUTPUT_DIR = Path("/Users/msanes/Cursor/aes/cashflow/weekly")


def add_aes_logo(slide, left=Inches(8.15), top=Inches(6.05), width=Inches(3.0)):
    if LOGO_PATH.exists():
        slide.shapes.add_picture(str(LOGO_PATH), left, top, width=width)
        return

    tx_logo = slide.shapes.add_textbox(left, top, Inches(2.5), Inches(1))
    p = tx_logo.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    for char, clr in [("a", BLUE), ("e", PURPLE), ("s", GREEN)]:
        run = p.add_run()
        run.text = char
        run.font.size = Pt(56)
        run.font.bold = True
        run.font.color.rgb = clr
        run.font.name = "Segoe UI"


def create_table_slide(slide, title, rows, cols_spec, *, row_height=Inches(0.38), font_size=9):
    add_bg(slide, BG_LIGHT)
    add_header_bar(slide)
    set_header_title(slide, title)

    n_cols = len(cols_spec)
    n_rows = len(rows) + 1
    tbl_left = CONTENT_LEFT
    tbl_top = TABLE_TOP
    tbl_w = sum(width for _, width in cols_spec)
    tbl_h = row_height * n_rows

    table_shape = slide.shapes.add_table(n_rows, n_cols, tbl_left, tbl_top, tbl_w, tbl_h)
    table = table_shape.table

    for ci, (_, width) in enumerate(cols_spec):
        table.columns[ci].width = width

    for ci, (header, _) in enumerate(cols_spec):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        set_cell_text(cell, header, font_size=10, bold=True, color=WHITE)

    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE
            header = cols_spec[ci][0]
            color = TEXT_PRI
            bold = False
            if header == "SCI":
                color = CYAN
                bold = True
            elif header == "Status":
                color = STATUS_COLORS.get(str(val), TEXT_PRI)
                bold = True
            elif header == "Due" and str(val) not in ("-", "TBD", ""):
                color = ORANGE
                bold = True
            set_cell_text(cell, val, font_size=font_size, bold=bold, color=color)


def detail_card(slide, x, y, task, accent=BLUE):
    card_w = Inches(6.05)
    card_h = Inches(1.62)
    add_rect(slide, x, y, card_w, card_h, WHITE)
    add_rect(slide, x, y, Inches(0.07), card_h, accent)

    add_rounded_rect(slide, x + Inches(0.14), y + Inches(0.12), Inches(0.78), Inches(0.3), CYAN)
    add_text_box(
        slide,
        x + Inches(0.14),
        y + Inches(0.12),
        Inches(0.78),
        Inches(0.3),
        task["code"],
        10,
        True,
        WHITE,
        PP_ALIGN.CENTER,
    )

    meta_x = x + Inches(0.98)
    if task["priority"] not in ("-", ""):
        badge_color = RED if task["priority"] == "1" else BLUE
        add_rounded_rect(slide, meta_x, y + Inches(0.12), Inches(0.38), Inches(0.3), badge_color)
        add_text_box(
            slide,
            meta_x,
            y + Inches(0.12),
            Inches(0.38),
            Inches(0.3),
            f"P{task['priority']}",
            9,
            True,
            WHITE,
            PP_ALIGN.CENTER,
        )
        meta_x += Inches(0.45)

    owner = task["requestor"] if task["requestor"] != "-" else "—"
    add_text_box(
        slide,
        x + Inches(2.55),
        y + Inches(0.12),
        Inches(3.35),
        Inches(0.32),
        f"Requestor: {owner} · Assigned: {task['assigned']}",
        8,
        False,
        TEXT_SEC,
        PP_ALIGN.RIGHT,
    )

    add_text_box(
        slide,
        x + Inches(0.14),
        y + Inches(0.48),
        Inches(5.75),
        Inches(0.55),
        truncate_words(task["name"], 95),
        11,
        True,
        TEXT_PRI,
    )

    detail = task["details"] or task["ritm"]
    add_text_box(
        slide,
        x + Inches(0.14),
        y + Inches(0.98),
        Inches(5.75),
        Inches(0.38),
        truncate_words(detail, 110),
        8,
        False,
        TEXT_SEC,
    )

    add_text_box(
        slide,
        x + Inches(0.14),
        y + Inches(1.28),
        Inches(2.4),
        Inches(0.24),
        task["status"],
        9,
        True,
        STATUS_COLORS.get(task["status"], TEXT_PRI),
    )

    due_text = task["due"] if task["due"] not in ("TBD", "-", "") else "No due date"
    due_color = ORANGE if due_text != "No due date" else GRAY
    add_text_box(
        slide,
        x + Inches(4.35),
        y + Inches(1.28),
        Inches(1.55),
        Inches(0.24),
        due_text,
        9,
        True,
        due_color,
        PP_ALIGN.RIGHT,
    )


def chunk(items, size):
    for i in range(0, len(items), size):
        yield items[i : i + size]


ROWS_PER_TABLE_PAGE = 10

FORTY_FIVE_DAY_CODES = frozenset(
    {
        "SCI-01",
        "SCI-02",
        "SCI-03",
        "SCI-04",
        "SCI-06",
        "SCI-07",
        "SCI-09",
        "SCI-20",
        "SCI-22",
    }
)

STATUS_BG = {
    "Done": RGBColor(0xC6, 0xEF, 0xCE),
    "Ready to move to RPC": RGBColor(0xFF, 0xE0, 0xB2),
}
DEPLOY_BG = RGBColor(0xC6, 0xEF, 0xCE)

TYPE_COLORS = {
    "BreakFix": BLUE,
    "Enhancement": PURPLE,
    "Bug": ORANGE,
}
TYPE_BG = {
    "BreakFix": RGBColor(0xE3, 0xF2, 0xFD),
    "Enhancement": RGBColor(0xF3, 0xE5, 0xF5),
    "Bug": RGBColor(0xFF, 0xF3, 0xE0),
}


def milestone_tasks(tasks: list[dict]) -> list[dict]:
    selected = [t for t in tasks if t["code"] in FORTY_FIVE_DAY_CODES]
    selected.sort(key=lambda t: sci_sort_key(t["code"]))
    return selected


WHATS_NEXT_CODES = frozenset({"SCI-11", "SCI-14", "SCI-15", "SCI-24", "SCI-25"})

WHATS_NEXT_ITEMS = [
    {
        "type": "Enhancement",
        "code": "SCI-11",
        "name": "Attachment Report external share (SAP - Sharepoint link share)",
        "status": "To Do",
        "assigned": "TBD",
        "requestor": "Jenn / Julia",
    },
    {
        "type": "Enhancement",
        "code": "SCI-14",
        "name": "Check WBS_ID in Procurement FC internal table",
        "status": "To Do",
        "assigned": "Evelyn Rocha",
        "requestor": "Alec Bone",
    },
    {
        "type": "Enhancement",
        "code": "SCI-15",
        "name": "Review consistency between PROJNR and WBS in internal table",
        "status": "To Do",
        "assigned": "Evelyn Rocha",
        "requestor": "Alec Bone",
    },
    {
        "type": "Enhancement",
        "code": "SCI-24",
        "name": "New logic for assigning automatically the provisional record for PO + Additional Field (Remaining Amount)",
        "status": "To Do",
        "assigned": "Camilo Amaury",
        "requestor": "Jenn / Julia",
    },
    {
        "type": "Bug",
        "code": "SCI-25",
        "name": "Amounts in Procurement Forecasting must have 2 decimas and thousands separators",
        "status": "To test",
        "assigned": "Camilo Amaury",
        "requestor": "Carlos Olivencia",
    },
]

NEXT_CARD_BG = RGBColor(0xFF, 0xF9, 0xC4)
NEXT_STATUS_BG = {
    "To Do": RGBColor(0xFF, 0xEB, 0x3B),
    "To test": RGBColor(0xBB, 0xDE, 0xFB),
}


def whats_next_tasks(tasks: list[dict]) -> list[dict]:
    by_code = {t["code"]: t for t in tasks if t["code"] in WHATS_NEXT_CODES}
    result: list[dict] = []
    for item in WHATS_NEXT_ITEMS:
        base = dict(item)
        excel = by_code.get(item["code"])
        if excel:
            for key in ("priority", "due", "deployment", "change_request", "details"):
                if excel.get(key):
                    base[key] = excel[key]
        result.append(base)
    return result


def add_section_banner(slide, x, y, width, label, fill_color, text_color=WHITE) -> None:
    add_rounded_rect(slide, x, y, width, Inches(0.34), fill_color)
    add_text_box(slide, x + Inches(0.18), y + Inches(0.05), width - Inches(0.36), Inches(0.26), label, 11, True, text_color)


STATUS_SHORT = {
    "Done": "Done",
    "Ready to move to RPC": "Ready RPC",
}


def add_work_row(slide, x, y, width, task: dict, *, featured: bool = False) -> Inches:
    row_h = Inches(0.88) if featured else Inches(0.7)
    accent = TYPE_COLORS.get(task["type"], SLATE)
    row_bg = STATUS_BG.get(task["status"], WHITE)

    add_rect(slide, x, y, width, row_h, row_bg)
    add_rect(slide, x, y, Inches(0.07), row_h, accent)

    type_w = Inches(1.02)
    add_rounded_rect(
        slide,
        x + Inches(0.12),
        y + Inches(0.16),
        type_w,
        Inches(0.38),
        TYPE_BG.get(task["type"], BG_LIGHT),
    )
    add_text_box(
        slide,
        x + Inches(0.12),
        y + Inches(0.2),
        type_w,
        Inches(0.32),
        task["type"],
        9,
        True,
        accent,
        PP_ALIGN.CENTER,
    )

    code_x = x + Inches(1.24)
    add_text_box(slide, code_x, y + Inches(0.18), Inches(0.78), Inches(0.36), task["code"], 11, True, CYAN)

    title_x = x + Inches(2.08)
    if task["priority"] == "1":
        add_rounded_rect(slide, x + Inches(1.98), y + Inches(0.18), Inches(0.36), Inches(0.36), RED)
        add_text_box(
            slide,
            x + Inches(1.98),
            y + Inches(0.18),
            Inches(0.36),
            Inches(0.36),
            "P1",
            8,
            True,
            WHITE,
            PP_ALIGN.CENTER,
        )
        title_x = x + Inches(2.42)

    deploy = task["deployment"] if task["deployment"] not in ("TBD", "-", "") else ""
    chg = task["change_request"] if task["change_request"] not in ("-", "") else ""
    right_w = Inches(1.35)
    title_w = width - (title_x - x) - right_w - Inches(0.12)

    title_size = 12 if featured else 10
    title_limit = 145 if featured else 72
    add_text_box(
        slide,
        title_x,
        y + Inches(0.14),
        title_w,
        row_h - Inches(0.22),
        truncate_words(task["name"], title_limit),
        title_size,
        True,
        TEXT_PRI,
    )

    right_x = x + width - right_w - Inches(0.08)
    status_label = STATUS_SHORT.get(task["status"], task["status"])
    status_color = STATUS_COLORS.get(task["status"], TEXT_PRI)
    add_text_box(
        slide,
        right_x,
        y + Inches(0.12),
        right_w,
        Inches(0.24),
        status_label,
        9,
        True,
        status_color,
        PP_ALIGN.RIGHT,
    )
    deploy_line = deploy or "—"
    if chg:
        deploy_line = f"{deploy_line}\n{chg}" if deploy else chg
    add_text_box(
        slide,
        right_x,
        y + Inches(0.36),
        right_w,
        Inches(0.38),
        deploy_line,
        8,
        True,
        GREEN if deploy else TEXT_SEC,
        PP_ALIGN.RIGHT,
    )

    return row_h + Inches(0.06)


def add_type_legend(slide, x, y) -> None:
    items = [("BreakFix", BLUE), ("Enhancement", PURPLE), ("Bug", ORANGE)]
    cursor = x
    for label, color in items:
        add_rect(slide, cursor, y + Inches(0.06), Inches(0.14), Inches(0.14), color)
        add_text_box(slide, cursor + Inches(0.2), y, Inches(1.05), Inches(0.24), label, 9, False, TEXT_SEC)
        cursor += Inches(1.35)


def create_forty_five_days_slide(slide, tasks: list[dict]) -> None:
    add_bg(slide, BG_LIGHT)
    add_rect(slide, Inches(0), Inches(0), Inches(0.1), SLIDE_H, GREEN)

    hero_h = Inches(1.05)
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, hero_h, NAVY)
    add_rect(slide, Inches(0), hero_h - Inches(0.08), SLIDE_W, Inches(0.08), GREEN)
    add_oval(slide, Inches(11.15), Inches(-0.4), Inches(3.4), Inches(3.4), RGBColor(0x25, 0x3A, 0x5C), 35000)

    add_text_box(
        slide,
        Inches(0.55),
        Inches(0.12),
        Inches(9.5),
        Inches(0.5),
        "WHAT WE DID IN 45 DAYS",
        28,
        True,
        WHITE,
    )
    n_done = sum(1 for t in tasks if t["status"] == "Done")
    n_ready = sum(1 for t in tasks if t["status"] == "Ready to move to RPC")
    add_text_box(
        slide,
        Inches(0.55),
        Inches(0.58),
        Inches(9.2),
        Inches(0.34),
        f"{len(tasks)} deliverables · {n_done} completed · {n_ready} ready for RPC · target 02-Jun · CHG1026240",
        11,
        False,
        CYAN,
    )
    add_text_box(
        slide,
        Inches(10.85),
        Inches(0.32),
        Inches(2.1),
        Inches(0.4),
        "Cashflow Project",
        13,
        True,
        WHITE,
        PP_ALIGN.RIGHT,
    )

    done_tasks = [t for t in tasks if t["status"] == "Done"]
    ready_tasks = [t for t in tasks if t["status"] == "Ready to move to RPC"]

    y = Inches(1.1)
    if done_tasks:
        add_section_banner(slide, CONTENT_LEFT, y, CONTENT_WIDTH, "✓  COMPLETED IN 45 DAYS", GREEN)
        y += Inches(0.38)
        for task in done_tasks:
            y += add_work_row(slide, CONTENT_LEFT, y, CONTENT_WIDTH, task, featured=True)

    if ready_tasks:
        add_section_banner(
            slide,
            CONTENT_LEFT,
            y,
            CONTENT_WIDTH,
            "→  READY TO MOVE TO RPC  ·  02-JUN  ·  CHG1026240",
            PURPLE,
        )
        y += Inches(0.38)

        col_gap = Inches(0.22)
        col_w = (CONTENT_WIDTH - col_gap) / 2
        left_x = CONTENT_LEFT
        right_x = CONTENT_LEFT + col_w + col_gap
        mid = (len(ready_tasks) + 1) // 2
        left_tasks = ready_tasks[:mid]
        right_tasks = ready_tasks[mid:]

        left_y = y
        for task in left_tasks:
            left_y += add_work_row(slide, left_x, left_y, col_w, task)

        right_y = y
        for task in right_tasks:
            right_y += add_work_row(slide, right_x, right_y, col_w, task)

    add_type_legend(slide, CONTENT_LEFT, Inches(6.88))
    add_aes_logo(slide, left=Inches(9.15), top=Inches(6.52), width=Inches(2.75))


def add_next_task_card(slide, x, y, width, task: dict) -> Inches:
    name_len = len(clean(task["name"]))
    card_h = Inches(1.18) if name_len > 65 else Inches(1.02)
    gap = Inches(0.08)
    accent = TYPE_COLORS.get(task["type"], SLATE)

    add_rect(slide, x, y, width, card_h, WHITE)
    add_rect(slide, x + Inches(0.02), y + Inches(0.02), width - Inches(0.04), card_h - Inches(0.04), NEXT_CARD_BG)
    add_rect(slide, x, y, Inches(0.09), card_h, accent)

    pill_w = Inches(1.15)
    add_rounded_rect(
        slide,
        x + Inches(0.16),
        y + Inches(0.14),
        pill_w,
        Inches(0.32),
        TYPE_BG.get(task["type"], WHITE),
    )
    add_text_box(
        slide,
        x + Inches(0.16),
        y + Inches(0.16),
        pill_w,
        Inches(0.28),
        task["type"],
        8,
        True,
        accent,
        PP_ALIGN.CENTER,
    )

    add_text_box(
        slide,
        x + Inches(1.38),
        y + Inches(0.14),
        Inches(0.85),
        Inches(0.32),
        task["code"],
        12,
        True,
        CYAN,
    )

    status = task["status"]
    badge_w = Inches(0.98)
    badge_x = x + width - badge_w - Inches(0.14)
    add_rounded_rect(slide, badge_x, y + Inches(0.12), badge_w, Inches(0.34), NEXT_STATUS_BG.get(status, NEXT_CARD_BG))
    add_text_box(
        slide,
        badge_x,
        y + Inches(0.14),
        badge_w,
        Inches(0.3),
        status,
        9,
        True,
        STATUS_COLORS.get(status, TEXT_PRI),
        PP_ALIGN.CENTER,
    )

    title_limit = 120 if name_len > 65 else 95
    add_text_box(
        slide,
        x + Inches(0.16),
        y + Inches(0.5),
        width - Inches(0.32),
        card_h - Inches(0.72),
        truncate_words(task["name"], title_limit),
        11,
        True,
        TEXT_PRI,
    )

    meta = f"Assigned: {task['assigned']}  ·  Requestor: {task['requestor']}"
    add_text_box(
        slide,
        x + Inches(0.16),
        y + card_h - Inches(0.28),
        width - Inches(0.32),
        Inches(0.22),
        meta,
        9,
        False,
        TEXT_SEC,
    )

    return card_h + gap


def create_whats_next_slide(slide, tasks: list[dict]) -> None:
    add_bg(slide, BG_LIGHT)
    add_header_bar(slide)
    set_header_title(slide, "WHAT'S NEXT")

    add_text_box(
        slide,
        CONTENT_LEFT,
        Inches(1.05),
        CONTENT_WIDTH,
        Inches(0.35),
        "The project team will continue working on:",
        14,
        True,
        NAVY,
    )

    y = Inches(1.45)
    for task in whats_next_tasks(tasks):
        y += add_next_task_card(slide, CONTENT_LEFT, y, CONTENT_WIDTH, task)

    add_type_legend(slide, CONTENT_LEFT, Inches(6.95))
    add_aes_logo(slide, left=Inches(9.15), top=Inches(6.52), width=Inches(2.75))


AES_SUPPORT_CODES = frozenset({"SCI-05", "SCI-08", "SCI-10", "SCI-12", "SCI-19", "SCI-21", "SCI-23"})

AES_SUPPORT_ITEMS = [
    {
        "type": "Enhacement",
        "ritm": "Without RITM",
        "id": "",
        "code": "SCI-05",
        "name": "Implementation to Reports views",
        "status": "To Do",
    },
    {
        "type": "Enhacement",
        "ritm": "Without RITM",
        "id": "455",
        "code": "SCI-08",
        "name": "Default PO Owner filtering and limitation of records displayed",
        "status": "To Do",
    },
    {
        "type": "Enhacement",
        "ritm": "Without RITM",
        "id": "456",
        "code": "SCI-10",
        "name": "Adjustments to the Procurement Forecasting Massive app (remaining payments)",
        "status": "In Progress",
    },
    {
        "type": "Enhacement",
        "ritm": "Without RITM",
        "id": "458",
        "code": "SCI-12",
        "name": "Mass Procurement Forecasting - Eye Sore Adjustments (mail with massive change)",
        "status": "In Progress",
    },
    {
        "type": "Bug",
        "ritm": "RITM1185647",
        "id": "",
        "code": "SCI-19",
        "name": "Rol assigment - ask with AES Security Team if it's ok to assign role to Caily",
        "status": "In Progress",
    },
    {
        "type": "Bug",
        "ritm": "",
        "id": "466",
        "code": "SCI-21",
        "name": "Forecasting status revision under forecasting",
        "status": "To Do",
    },
    {
        "type": "Bug",
        "ritm": "Without RITM",
        "id": "",
        "code": "SCI-23",
        "name": "PO 4501754428 - Sycamore Cross - MILL CREEK RENEWABLES LLC",
        "status": "In Progress",
    },
]

AES_SUPPORT_COLS = [
    ("Type", Inches(1.05)),
    ("RITM / INC Related", Inches(1.45)),
    ("ID", Inches(0.55)),
    ("JIRA code", Inches(0.9)),
    ("Task name", Inches(7.35)),
    ("Status", Inches(1.25)),
]


def aes_support_tasks(tasks: list[dict]) -> list[dict]:
    by_code = {t["code"]: t for t in tasks if t["code"] in AES_SUPPORT_CODES}
    result: list[dict] = []
    for item in AES_SUPPORT_ITEMS:
        base = dict(item)
        excel = by_code.get(item["code"])
        if excel:
            for key in ("priority", "due", "assigned", "requestor", "deployment", "details"):
                if excel.get(key):
                    base[key] = excel[key]
        result.append(base)
    return result


def support_table_row(task: dict) -> list[str]:
    item_id = task.get("id") or "-"
    ritm = task.get("ritm") or "-"
    if ritm == "-":
        ritm = ""
    return [
        task["type"],
        ritm,
        item_id if item_id != "-" else "",
        task["code"],
        task["name"],
        task["status"],
    ]


def create_aes_support_team_slide(slide, tasks: list[dict]) -> None:
    add_bg(slide, BG_LIGHT)
    add_header_bar(slide)
    set_header_title(slide, "AES SUPPORT TEAM")

    add_text_box(
        slide,
        CONTENT_LEFT,
        Inches(1.05),
        CONTENT_WIDTH,
        Inches(0.35),
        "Items that the support team will take care of:",
        14,
        True,
        NAVY,
    )

    rows = [support_table_row(task) for task in aes_support_tasks(tasks)]
    n_cols = len(AES_SUPPORT_COLS)
    n_rows = len(rows) + 1
    row_height = Inches(0.5)
    tbl_left = CONTENT_LEFT
    tbl_top = Inches(1.45)
    tbl_w = sum(width for _, width in AES_SUPPORT_COLS)
    tbl_h = row_height * n_rows

    table_shape = slide.shapes.add_table(n_rows, n_cols, tbl_left, tbl_top, tbl_w, tbl_h)
    table = table_shape.table

    for ci, (_, width) in enumerate(AES_SUPPORT_COLS):
        table.columns[ci].width = width

    header_bg = RGBColor(0xBD, 0xD7, 0xEE)
    for ci, (header, _) in enumerate(AES_SUPPORT_COLS):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_bg
        set_cell_text(cell, header, font_size=10, bold=True, color=TEXT_PRI)

    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE
            header = AES_SUPPORT_COLS[ci][0]
            color = TEXT_PRI
            bold = False
            if header == "JIRA code":
                color = CYAN
                bold = True
            elif header == "Status":
                color = STATUS_COLORS.get(str(val), TEXT_PRI)
                bold = True
            elif header == "Type":
                if str(val).startswith("Bug"):
                    color = ORANGE
                elif "Enhace" in str(val):
                    color = PURPLE
            set_cell_text(cell, val, font_size=9, bold=bold, color=color)

    add_aes_logo(slide, left=Inches(9.35), top=Inches(6.55), width=Inches(2.8))


def create_end_thanks_slide(slide, report_date: date) -> None:
    add_bg(slide, WHITE)
    add_rect(slide, Inches(0), Inches(0), Inches(0.08), SLIDE_H, CYAN)
    add_oval(slide, Inches(9.8), Inches(-1), Inches(4.8), Inches(4.8), RGBColor(0xD6, 0xE4, 0xF7), 30000)
    add_oval(slide, Inches(10.5), Inches(5.2), Inches(3.5), Inches(3.5), RGBColor(0xD0, 0xF0, 0xF4), 20000)
    add_text_box(slide, Inches(1), Inches(2.55), Inches(8), Inches(0.55), "END", 28, True, CYAN)
    add_text_box(slide, Inches(1), Inches(3.15), Inches(8), Inches(1), "Thank you", 52, True, NAVY)
    add_rect(slide, Inches(1), Inches(4.2), Inches(5.5), Inches(0.03), RGBColor(0xC0, 0xC8, 0xD4))
    add_text_box(
        slide,
        Inches(1),
        Inches(4.5),
        Inches(8),
        Inches(0.4),
        f"Cashflow Project Team · {report_date.strftime('%B %d, %Y')}",
        16,
        False,
        TEXT_SEC,
    )
    add_aes_logo(slide, left=Inches(8.15), top=Inches(5.75), width=Inches(3.2))


def table_page_suffix(page_idx: int, total_pages: int) -> str:
    return f" ({page_idx}/{total_pages})" if total_pages > 1 else ""


def add_paginated_table_slides(
    prs,
    blank,
    title: str,
    rows: list,
    cols_spec,
    *,
    row_height=Inches(0.42),
    font_size=9,
):
    total_pages = max(1, (len(rows) + ROWS_PER_TABLE_PAGE - 1) // ROWS_PER_TABLE_PAGE)
    for page_idx, page_rows in enumerate(chunk(rows, ROWS_PER_TABLE_PAGE), start=1):
        slide = prs.slides.add_slide(blank)
        create_table_slide(
            slide,
            f"{title}{table_page_suffix(page_idx, total_pages)}",
            page_rows,
            cols_spec,
            row_height=row_height,
            font_size=font_size,
        )


def build_presentation(tasks: list[dict], report_date: date, output_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    ready = [t for t in tasks if t["status"] == "Ready to move to RPC"]
    active = [t for t in tasks if t["status"] in IN_PROGRESS_STATUSES]
    todo = [t for t in tasks if t["status"] == "To Do"]
    done = [t for t in tasks if t["status"] == "Done"]
    priority_items = [t for t in tasks if t["priority"] == "1"]

    # Slide 1 — title
    slide1 = prs.slides.add_slide(blank)
    add_bg(slide1, WHITE)
    add_rect(slide1, Inches(0), Inches(0), Inches(0.08), SLIDE_H, CYAN)
    add_oval(slide1, Inches(9.8), Inches(-1), Inches(4.8), Inches(4.8), RGBColor(0xD6, 0xE4, 0xF7), 30000)
    add_oval(slide1, Inches(10.5), Inches(5.2), Inches(3.5), Inches(3.5), RGBColor(0xD0, 0xF0, 0xF4), 20000)
    add_text_box(slide1, Inches(1), Inches(2), Inches(8), Inches(1.2), "CASHFLOW PROJECT", 52, True, NAVY)
    add_text_box(slide1, Inches(1), Inches(3.4), Inches(8), Inches(0.5),
                 f"Status Update  |  {report_date.strftime('%B %d, %Y')}", 22, False, BLUE)
    add_rect(slide1, Inches(1), Inches(4.05), Inches(5.5), Inches(0.03), RGBColor(0xC0, 0xC8, 0xD4))
    add_text_box(slide1, Inches(1), Inches(4.3), Inches(8), Inches(0.4),
                 f"{len(tasks)} items tracked · SCI-01 through SCI-{max(int(t['code'].split('-')[1]) for t in tasks):02d}",
                 14, False, TEXT_SEC)
    add_aes_logo(slide1)

    # Slide 2 — resume
    slide2 = prs.slides.add_slide(blank)
    add_bg(slide2, BG_LIGHT)
    add_header_bar(slide2)
    set_header_title(slide2, "RESUME")

    kpi_data = [
        (str(len(done)), "Done", GREEN),
        (str(len(ready)), "Ready to move to RPC", PURPLE),
        (str(len(active)), "In Progress / Analysis / Dev", BLUE),
        (str(len(todo)), "To Do", GRAY),
    ]
    card_w = Inches(2.8)
    card_h = Inches(1.8)
    start_x = Inches(0.6)
    gap = Inches(0.25)
    for i, (num, label, color) in enumerate(kpi_data):
        x = start_x + i * (card_w + gap)
        y = Inches(1.4)
        add_rect(slide2, x, y, card_w, card_h, WHITE)
        add_rect(slide2, x, y, card_w, Inches(0.07), color)
        add_text_box(slide2, x, y + Inches(0.25), card_w, Inches(0.9), num, 52, True, color, PP_ALIGN.CENTER)
        add_text_box(slide2, x, y + Inches(1.15), card_w, Inches(0.55), label, 14, True, TEXT_SEC, PP_ALIGN.CENTER)

    badge = add_rounded_rect(slide2, Inches(11.5), Inches(1.5), Inches(1.3), Inches(1), NAVY)
    add_text_box(slide2, Inches(11.5), Inches(1.55), Inches(1.3), Inches(0.6),
                 str(len(tasks)), 32, True, WHITE, PP_ALIGN.CENTER)
    add_text_box(slide2, Inches(11.5), Inches(2.05), Inches(1.3), Inches(0.35),
                 "Total Items", 11, True, CYAN, PP_ALIGN.CENTER)

    ready_codes = ", ".join(t["code"] for t in ready)
    active_codes = ", ".join(t["code"] for t in active)
    todo_codes = ", ".join(t["code"] for t in todo)
    p1_codes = ", ".join(t["code"] for t in priority_items)
    bullets = [
        f"SCI-01 is done ({len(done)} completed item).",
        truncate_words(
            f"Ready to move to RPC ({len(ready)}): {ready_codes}. Deployment target: 02-Jun · CHG1026240.",
            140,
        ),
        truncate_words(
            f"In Progress / Analysis / Development ({len(active)}): {active_codes}.",
            140,
        ),
        truncate_words(f"To Do backlog ({len(todo)}): {todo_codes}.", 140),
        truncate_words(f"Priority 1 focus: {p1_codes}.", 140),
    ]
    add_text_box(slide2, CONTENT_LEFT, Inches(3.45), Inches(4), Inches(0.4), "Overview", 18, True, TEXT_PRI)
    add_multiline_text_box(
        slide2,
        CONTENT_LEFT + Inches(0.2),
        Inches(3.95),
        CONTENT_WIDTH,
        Inches(3.2),
        [f"•  {b}" for b in bullets],
        font_size=12,
        color=TEXT_SEC,
        line_spacing=1.25,
    )

    # Slide 3 — What we did (milestone tickets)
    slide3 = prs.slides.add_slide(blank)
    create_forty_five_days_slide(slide3, milestone_tasks(tasks))

    # Slide 4 — What's Next
    slide4 = prs.slides.add_slide(blank)
    create_whats_next_slide(slide4, tasks)

    # Slide 5 — AES Support Team
    slide5 = prs.slides.add_slide(blank)
    create_aes_support_team_slide(slide5, tasks)

    # Slide 6 — END and thanks
    slide6 = prs.slides.add_slide(blank)
    create_end_thanks_slide(slide6, report_date)

    prs.save(output_path)


def main():
    xlsx_path = DATA_DIR / "CPM-ProcurementForecasting-Status.xlsx"
    report_date = date(2026, 5, 29)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = OUTPUT_DIR / f"CASHFLOW_Status_{report_date.strftime('%Y%m%d')}.pptx"

    tasks = load_tasks(xlsx_path)
    build_presentation(tasks, report_date, output_path)
    print(f"Saved: {output_path}")
    print(f"Tasks loaded: {len(tasks)}")


if __name__ == "__main__":
    main()
