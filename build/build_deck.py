# -*- coding: utf-8 -*-
"""Build the opportunity-manager training deck (32 slides, every slide has notes)."""
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

import theme as T
from theme import (INK, NAVY, BLUE, COP, MUT, LINE, PAPER, WHITE, GREEN, RED, SOFT,
                   ML, MR, CW, SW, SH, text, rich, rect, hline, vline, bullets, card,
                   chip, callout, table, notes, page_header, page_footer)
from content import S as SLIDES

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "deck" / "opportunity-manager-training.pptx"
ASSETS = ROOT / "deck" / "assets"

STATE_COLOR = {
    "待分配": ("#8A94A0", RGBColor(0x8A, 0x94, 0xA0)),
    "跟进中": ("#1F5C8B", BLUE),
    "匹配中": ("#C98A1E", RGBColor(0xC9, 0x8A, 0x1E)),
    "待引荐": ("#6F5AA8", RGBColor(0x6F, 0x5A, 0xA8)),
    "洽谈中": ("#16706E", RGBColor(0x16, 0x70, 0x6E)),
    "已成交": ("#2E7D5B", GREEN),
    "已关闭": ("#8A94A0", RGBColor(0x8A, 0x94, 0xA0)),
}
PURPLE = RGBColor(0x6F, 0x5A, 0xA8)
TEAL = RGBColor(0x16, 0x70, 0x6E)
AMBER = RGBColor(0xC9, 0x8A, 0x1E)
TINT = RGBColor(0xF7, 0xF5, 0xF0)


def page_of(kind):
    return [i + 1 for i, s in enumerate(SLIDES) if s["kind"] == kind]


def chapter_pages():
    divs = page_of("divider")
    return {str(i + 1).zfill(2): p for i, p in enumerate(divs)}


def new_slide(prs, bg=WHITE):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    if bg is not None:
        rect(s, 0, 0, SW, SH, bg)
    return s


# ------------------------------------------------------------------ layouts
def lay_cover(d, prs, page, total):
    s = new_slide(prs, NAVY)
    for i in range(1, 9):
        x = 0.78 + i * 1.42
        vline(s, x, 0, SH, RGBColor(0x1B, 0x38, 0x58), 0.6)
    for y in (1.0, 3.2, 5.4):
        hline(s, 0, y, SW, RGBColor(0x1E, 0x3D, 0x5E), 0.75)
    rect(s, 0, 0, 0.10, SH, COP)
    text(s, ML, 1.30, CW, 0.3, d["eyebrow"], 11, True, RGBColor(0xD8, 0xA8, 0x6A))
    text(s, ML, 1.85, 10.6, 1.1, d["title"], 54, True, WHITE)
    text(s, ML, 3.05, 10.4, 0.6, d["subtitle"], 24, False, RGBColor(0xC9, 0xD6, 0xE4))
    rect(s, ML, 3.95, 1.3, 0.06, COP)
    text(s, ML, 4.25, CW, 0.3, d["meta"], 12, False, RGBColor(0xA9, 0xBB, 0xCC))
    hline(s, ML, 6.28, CW, RGBColor(0x2A, 0x4C, 0x70), 0.75)
    text(s, ML, 6.45, 9.6, 0.6,
         "本课件界面、企业、人员与金额均为虚构示例，仅用于内部培训；实际金额与条款以签署合同为准。",
         10.5, False, RGBColor(0x8E, 0xA3, 0xB8))
    text(s, SW - MR - 1.4, 7.04, 1.4, 0.24, "内部培训材料", 9, True,
         RGBColor(0x8E, 0xA3, 0xB8), align=PP_ALIGN.RIGHT)
    notes(s, d["notes"])


def lay_agenda(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    y = 1.98
    for i, (lead, body) in enumerate(d["objectives"]):
        rect(s, ML, y + 0.06, 0.42, 0.42, SOFT, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.22)
        text(s, ML, y + 0.11, 0.42, 0.3, str(i + 1).zfill(2), 12, True, BLUE, align=PP_ALIGN.CENTER)
        text(s, ML + 0.62, y, 5.9, 0.3, lead, 15, True, INK)
        text(s, ML + 0.62, y + 0.34, 5.95, 0.5, body, 11.5, False, RGBColor(0x4A, 0x57, 0x66),
             spacing=1.3)
        y += 1.12
    box = rect(s, 7.55, 1.9, 5.0, 4.62, PAPER, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
    text(s, 7.82, 2.08, 4.4, 0.3, "100 分钟怎么排", 13, True, INK)
    hline(s, 7.82, 2.44, 4.45, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
    yy = 2.6
    for t, label in d["timeline"]:
        text(s, 7.82, yy, 1.35, 0.26, t, 10.5, True, COP)
        text(s, 9.25, yy, 3.05, 0.4, label, 11, False, RGBColor(0x3C, 0x49, 0x57))
        yy += 0.63
    page_footer(s, page, total, "  ·  课程说明")
    notes(s, d["notes"])


def lay_toc(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    pages = chapter_pages()
    cols = [(ML, 5.55), (6.95, 5.55)]
    for i, (num, title, desc) in enumerate(d["chapters"]):
        col = 0 if i < 4 else 1
        row = i % 4
        x, w = cols[col]
        y = 1.92 + row * 1.06
        text(s, x, y, 0.7, 0.4, num, 24, True, RGBColor(0xC9, 0xB9, 0xA2))
        text(s, x + 0.72, y + 0.02, 3.5, 0.3, title, 15, True, INK)
        text(s, x + 0.72, y + 0.36, 3.9, 0.3, desc, 10.5, False, MUT)
        hline(s, x + 0.72, y + 0.72, 3.78, RGBColor(0xDE, 0xD8, 0xCC), 0.75)
        text(s, x + w - 0.62, y + 0.04, 0.62, 0.3, "P" + str(pages[num]), 13, True, BLUE,
             align=PP_ALIGN.RIGHT)
    case0 = page_of("case")[0]
    callout(s, ML, 6.22, CW, 0.62, "案例串讲",
            "第 " + str(case0) + "–" + str(total) + " 页：一条虚构商机走完需求、匹配、引荐、洽谈、结案 5 个环节，逐环节对应第 1–7 章的动作标准。",
            BLUE, RGBColor(0xF2, 0xF6, 0xFA), 11.5)
    page_footer(s, page, total, "  ·  目录")
    notes(s, d["notes"])


def lay_divider(d, prs, page, total):
    s = new_slide(prs, NAVY)
    rect(s, 0, 0, 0.10, SH, COP)
    text(s, ML, 0.66, 4.0, 0.28, "CHAPTER " + d["num"], 11.5, True,
         RGBColor(0xD8, 0xA8, 0x6A))
    text(s, ML, 0.98, 4.0, 1.7, d["num"], 104, True, RGBColor(0x25, 0x48, 0x6C))
    text(s, ML, 2.88, 10.8, 0.72, d["title"], 40, True, WHITE)
    text(s, ML, 3.78, 9.6, 0.72, d["lead"], 14.5, False, RGBColor(0xC3, 0xD0, 0xDE), spacing=1.4)
    hline(s, ML, 4.76, 4.2, RGBColor(0x3A, 0x5C, 0x80), 0.75)
    yy = 5.02
    for p in d["points"]:
        rect(s, ML, yy + 0.08, 0.12, 0.12, COP)
        text(s, ML + 0.32, yy, 9.6, 0.3, p, 12.5, False, RGBColor(0xDF, 0xE7, 0xEF))
        yy += 0.44
    text(s, SW - MR - 1.4, 7.04, 1.4, 0.24, str(page) + " / " + str(total), 9, False,
         RGBColor(0x7E, 0x95, 0xAC), align=PP_ALIGN.RIGHT)
    notes(s, d["notes"])


def lay_table(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    table(s, ML, 1.92, CW, d["widths"], d["cols"], d["rows"], row_h=d["row_h"],
          header_h=0.42, size=d["size"], header_size=10.5, first_bold=True)
    bottom = 1.92 + 0.42 + d["row_h"] * len(d["rows"])
    if d.get("callout"):
        label, body = d["callout"]
        callout(s, ML, bottom + 0.22, CW, 0.78, label, body, COP, RGBColor(0xFB, 0xF6, 0xEE), 11.5)
    page_footer(s, page, total, "  ·  " + d["kicker"].split("/")[-1].strip())
    notes(s, d["notes"])


def lay_intake(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    text(s, ML, 1.9, 5.9, 0.26, "8 个必填字段", 12, True, BLUE)
    for i, (label, desc) in enumerate(d["fields"]):
        c, r = i % 2, i // 2
        x = ML + c * 2.95
        y = 2.22 + r * 0.93
        rect(s, x, y, 2.76, 0.78, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
        rect(s, x, y, 0.045, 0.78, BLUE)
        text(s, x + 0.18, y + 0.12, 2.4, 0.24, label, 11.5, True, INK)
        text(s, x + 0.18, y + 0.4, 2.45, 0.3, desc, 9.5, False, MUT)
    vline(s, 6.72, 1.9, 4.9, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
    text(s, 7.05, 1.9, 5.4, 0.26, "3 条录入纪律", 12, True, COP)
    y = 2.26
    for i, (label, body) in enumerate(d["rules"]):
        text(s, 7.05, y, 4.9, 0.26, "0" + str(i + 1) + "　" + label, 13, True, INK)
        text(s, 7.05, y + 0.34, 5.2, 0.85, body, 11, False, RGBColor(0x4A, 0x57, 0x66), spacing=1.36)
        y += 1.42
    page_footer(s, page, total, "  ·  商机来源")
    notes(s, d["notes"])


def lay_wire(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    img = ASSETS / d["image"]
    s.shapes.add_picture(str(img), Inches(ML), Inches(1.88), width=Inches(7.68),
                         height=Inches(4.8))
    px, pw = 8.72, 3.83
    yy = 1.9
    for lead, body in d["points"]:
        text(s, px, yy, pw, 0.22, lead, 10.5, True, BLUE)
        text(s, px, yy + 0.24, pw, 0.58, body, 9.5, False, RGBColor(0x4A, 0x57, 0x66),
             spacing=1.28)
        yy += 0.86
    hline(s, px, yy - 0.04, pw, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
    text(s, px, yy + 0.06, pw, 0.6, d["note"], 9.5, False, COP, spacing=1.3)
    page_footer(s, page, total, "  ·  界面速读")
    notes(s, d["notes"])


def lay_standards(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 5.78
    for i, b in enumerate(d["blocks"]):
        x = ML + i * (colw + 0.26)
        y = 1.92
        h = 4.82
        rect(s, x, y, colw, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
        color = STATE_COLOR[b["state"]][1]
        rect(s, x, y, colw, 0.06, color)
        text(s, x + 0.28, y + 0.24, 2.2, 0.36, b["state"], 19, True, INK)
        chip(s, x + 2.3, y + 0.3, 1.62, 0.28, "5 项完成标准", color, WHITE, 9)
        text(s, x + 0.28, y + 0.68, colw - 0.5, 0.24, b["owner"], 10, False, MUT)
        text(s, x + 0.28, y + 0.94, colw - 0.5, 0.24, b["sla"], 10, False, MUT)
        hline(s, x + 0.28, y + 1.26, colw - 0.56, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
        yy = y + 1.38
        for it in b["items"]:
            text(s, x + 0.28, yy, 0.24, 0.24, "✓", 11, True, GREEN)
            text(s, x + 0.56, yy - 0.01, colw - 0.86, 0.44, it, 10.6, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.2)
            yy += 0.49
        rect(s, x + 0.28, y + h - 1.02, colw - 0.56, 0.78, RGBColor(0xF4, 0xF2, 0xEC),
             MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
        text(s, x + 0.44, y + h - 0.94, colw - 0.86, 0.24, b["exit"], 10, True, color)
        text(s, x + 0.44, y + h - 0.68, colw - 0.86, 0.3, b["risk"], 9.5, False, MUT)
    page_footer(s, page, total, "  ·  完成标准")
    notes(s, d["notes"])


def lay_standards3(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 3.76
    for i, b in enumerate(d["blocks"]):
        x = ML + i * (colw + 0.28)
        y, h = 1.92, 4.72
        color = STATE_COLOR[b["state"]][1]
        rect(s, x, y, colw, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, y, colw, 0.055, color)
        text(s, x + 0.22, y + 0.24, colw - 0.4, 0.34, b["state"], 17, True, INK)
        hline(s, x + 0.22, y + 0.72, colw - 0.44, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
        yy = y + 0.86
        for it in b["items"]:
            text(s, x + 0.22, yy, 0.22, 0.22, "✓", 9.5, True, GREEN)
            text(s, x + 0.46, yy - 0.02, colw - 0.68, 0.56, it, 9.8, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.2)
            yy += 0.61
        rect(s, x + 0.2, y + h - 0.78, colw - 0.4, 0.6, RGBColor(0xF4, 0xF2, 0xEC),
             MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
        text(s, x + 0.34, y + h - 0.68, colw - 0.62, 0.44, b["exit"], 9, True, color,
             spacing=1.2)
    page_footer(s, page, total, "  ·  完成标准")
    notes(s, d["notes"])


def lay_flow(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    x = ML
    w = 1.66
    for i, st in enumerate(d["flow"]):
        color = STATE_COLOR[st][1]
        sh = rect(s, x, 1.86, w, 0.48, color, MSO_SHAPE.CHEVRON)
        tf = sh.text_frame
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = st
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = WHITE
        r.font.name = T.FONT
        x += w + 0.04
    bx = x + 0.06
    b = rect(s, bx, 1.86, 1.42, 0.48, RGBColor(0xF0, 0xEE, 0xE8), MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3)
    b.line.color.rgb = RGBColor(0xB9, 0xB2, 0xA4)
    tf = b.text_frame
    tf.margin_left = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "已关闭"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x6B, 0x7A, 0x89)
    r.font.name = T.FONT
    text(s, bx, 2.4, 1.5, 0.2, "任意状态可进入", 8, False, MUT)
    table(s, ML, 2.72, CW, [1.15, 1.5, 6.55, 2.6], ["状态", "谁在动", "完成标准（一句话）", "出口"],
          d["rows"], row_h=0.42, header_h=0.4, size=10.8, header_size=10.2, first_bold=True)
    callout(s, ML, 5.98, CW, 0.76, d["callout"][0], d["callout"][1], RED, RGBColor(0xFD, 0xF3, 0xF0), 11)
    page_footer(s, page, total, "  ·  状态总表")
    notes(s, d["notes"])


def lay_three(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 3.76
    for i, (title, items) in enumerate(d["cards"]):
        x = ML + i * (colw + 0.28)
        rect(s, x, 1.92, colw, 3.62, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, 1.92, colw, 0.055, [BLUE, TEAL, RED][i])
        text(s, x + 0.24, 2.1, colw - 0.4, 0.3, title, 15, True, INK)
        hline(s, x + 0.24, 2.52, colw - 0.48, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
        yy = 2.66
        for it in items:
            text(s, x + 0.24, yy, 0.2, 0.2, "·", 14, True, [BLUE, TEAL, RED][i])
            text(s, x + 0.46, yy, colw - 0.68, 0.66, it, 10.5, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.3)
            yy += 0.7
    callout(s, ML, 5.72, CW, 0.92, d["bottom"][0], d["bottom"][1], COP,
            RGBColor(0xFB, 0xF6, 0xEE), 11.5)
    page_footer(s, page, total, "  ·  匹配复核")
    notes(s, d["notes"])


def lay_conflicts(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    table(s, ML, 1.92, CW, [1.55, 5.5, 4.78], ["情形", "判定事实", "处置动作"], d["rows"],
          row_h=0.86, header_h=0.4, size=11, header_size=10.5, first_bold=True)
    callout(s, ML, 5.92, CW, 0.82, d["rule"][0], d["rule"][1], BLUE,
            RGBColor(0xF2, 0xF6, 0xFA), 11)
    page_footer(s, page, total, "  ·  利益冲突")
    notes(s, d["notes"])


def lay_brief(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    y = 1.92
    for label, desc, note in d["blocks"]:
        rect(s, ML, y, 7.55, 0.86, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
        rect(s, ML, y, 0.05, 0.86, COP)
        text(s, ML + 0.22, y + 0.13, 1.85, 0.26, label, 12.5, True, INK)
        text(s, ML + 0.22, y + 0.44, 3.5, 0.3, desc, 10, False, MUT)
        text(s, ML + 3.85, y + 0.44, 3.5, 0.3, note, 9.5, False, RGBColor(0x8A, 0x6A, 0x3E))
        y += 0.94
    rect(s, 8.55, 1.92, 4.0, 4.42, PAPER, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
    text(s, 8.8, 2.1, 3.5, 0.3, d["side"][0], 13, True, INK)
    hline(s, 8.8, 2.46, 3.5, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
    yy = 2.62
    for it in d["side"][1]:
        text(s, 8.8, yy, 0.24, 0.24, "✕", 10.5, True, RED)
        text(s, 9.1, yy - 0.01, 3.25, 0.6, it, 10.5, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.3)
        yy += 0.62
    page_footer(s, page, total, "  ·  引荐简报")
    notes(s, d["notes"])


def lay_confirm(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    for i, (title, items) in enumerate([d["left"], d["right"]]):
        x = ML + i * 6.0
        rect(s, x, 1.92, 5.75, 2.5, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, 1.92, 5.75, 0.055, [BLUE, TEAL][i])
        text(s, x + 0.24, 2.1, 5.0, 0.3, title, 14.5, True, INK)
        yy = 2.52
        for it in items:
            text(s, x + 0.24, yy, 0.2, 0.2, "·", 13, True, [BLUE, TEAL][i])
            text(s, x + 0.46, yy - 0.02, 5.05, 0.4, it, 10.5, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.24)
            yy += 0.46
    text(s, ML, 4.68, 6.0, 0.26, "留痕：五个要素缺一不可", 12.5, True, COP)
    y = 5.02
    for label, body in d["records"]:
        text(s, ML, y, 1.35, 0.24, label, 11, True, INK)
        text(s, ML + 1.45, y, 10.3, 0.5, body, 11, False, RGBColor(0x4A, 0x57, 0x66),
             spacing=1.3)
        y += 0.62
    page_footer(s, page, total, "  ·  双方确认")
    notes(s, d["notes"])


def lay_sensitive(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    rect(s, ML, 1.92, 4.55, 3.95, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
    rect(s, ML, 1.92, 4.55, 0.055, RED)
    text(s, ML + 0.24, 2.1, 4.0, 0.26, "判定四条：满足任一即敏感", 12.5, True, INK)
    yy = 2.5
    for i, c in enumerate(d["criteria"]):
        text(s, ML + 0.24, yy, 0.36, 0.24, "0" + str(i + 1), 11, True, RED)
        text(s, ML + 0.66, yy - 0.02, 3.6, 0.66, c, 10.3, False,
             RGBColor(0x3C, 0x49, 0x57), spacing=1.3)
        yy += 0.82
    x0 = 5.65
    text(s, x0, 1.92, 6.9, 0.26, "隔离五步：每一步都有可检查的产物", 12.5, True, INK)
    y = 2.26
    for i, (label, body) in enumerate(d["steps"]):
        rect(s, x0, y, 0.34, 0.34, [RED, COP, BLUE, TEAL, NAVY][i],
             MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3)
        text(s, x0, y + 0.06, 0.34, 0.22, str(i + 1), 10, True, WHITE, align=PP_ALIGN.CENTER)
        text(s, x0 + 0.48, y, 6.2, 0.24, label, 11.5, True, INK)
        text(s, x0 + 0.48, y + 0.28, 6.25, 0.5, body, 10.3, False,
             RGBColor(0x4A, 0x57, 0x66), spacing=1.28)
        y += 0.74
    callout(s, ML, 6.0, CW, 0.78, d["boundary"][0], d["boundary"][1], RED,
            RGBColor(0xFD, 0xF3, 0xF0), 11)
    page_footer(s, page, total, "  ·  员工撮合")
    notes(s, d["notes"])


def lay_meeting(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    text(s, ML, 1.9, 5.4, 0.26, "排期清单：五件事", 12.5, True, BLUE)
    y = 2.24
    for label, body in d["checklist"]:
        rect(s, ML, y, 5.5, 0.62, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
        text(s, ML + 0.18, y + 0.09, 1.0, 0.24, label, 10.5, True, BLUE)
        text(s, ML + 1.16, y + 0.09, 4.2, 0.46, body, 9.8, False,
             RGBColor(0x3C, 0x49, 0x57), spacing=1.2)
        y += 0.7
    text(s, 6.35, 1.9, 5.4, 0.26, "陪谈五个动作", 12.5, True, COP)
    y = 2.24
    for i, (label, body) in enumerate(d["actions"]):
        text(s, 6.35, y, 0.3, 0.24, str(i + 1), 10.5, True, COP)
        text(s, 6.68, y, 1.35, 0.24, label, 10.5, True, INK)
        text(s, 8.05, y - 0.01, 4.4, 0.5, body, 10, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.26)
        y += 0.68
    callout(s, ML, 5.92, CW, 0.72, "会后 24 小时", d["after"].replace("会后 24 小时：", ""),
            BLUE, RGBColor(0xF2, 0xF6, 0xFA), 11.5)
    page_footer(s, page, total, "  ·  洽谈室")
    notes(s, d["notes"])


def lay_closing(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    text(s, ML, 1.9, 6.4, 0.26, "结案六件套", 12.5, True, BLUE)
    for i, (label, body) in enumerate(d["docs"]):
        c, r = i % 2, i // 2
        x = ML + c * 3.35
        y = 2.24 + r * 1.06
        rect(s, x, y, 3.18, 0.92, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
        rect(s, x, y, 0.045, 0.92, BLUE)
        text(s, x + 0.18, y + 0.12, 2.8, 0.24, label, 11.5, True, INK)
        text(s, x + 0.18, y + 0.42, 2.85, 0.42, body, 9.5, False, MUT, spacing=1.2)
    vline(s, 7.05, 1.9, 4.9, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
    text(s, 7.35, 1.9, 5.2, 0.26, "撮合证明：字段、确认与边界", 12.5, True, COP)
    y = 2.26
    for label, body in d["proof"]:
        text(s, 7.35, y, 1.1, 0.24, label, 10.5, True, INK)
        text(s, 7.35, y + 0.3, 5.2, 0.8, body, 10.3, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.32)
        y += 1.28
    page_footer(s, page, total, "  ·  结案")
    notes(s, d["notes"])


def lay_agents(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 5.78
    for i, (name, when, items) in enumerate(d["cards"]):
        x = ML + i * (colw + 0.26)
        rect(s, x, 1.9, colw, 2.42, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, 1.9, colw, 0.055, [BLUE, TEAL][i])
        text(s, x + 0.26, 2.08, 3.4, 0.3, name, 14.5, True, INK)
        chip(s, x + colw - 2.0, 2.1, 1.72, 0.28, when, RGBColor(0xEE, 0xF1, 0xF5),
             [BLUE, TEAL][i], 8.5)
        yy = 2.52
        for it in items:
            text(s, x + 0.26, yy, 0.2, 0.2, "·", 12, True, [BLUE, TEAL][i])
            text(s, x + 0.46, yy - 0.02, colw - 0.72, 0.46, it, 10, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.24)
            yy += 0.52
    text(s, ML, 4.56, 6.0, 0.26, "三条红线（违反按信息泄露处理）", 12.5, True, RED)
    y = 4.9
    for label, body in d["redlines"]:
        rect(s, ML, y, CW, 0.58, RGBColor(0xFD, 0xF3, 0xF0), MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
        rect(s, ML, y, 0.05, 0.58, RED)
        text(s, ML + 0.22, y + 0.16, 1.0, 0.24, label, 11, True, RED)
        text(s, ML + 1.3, y + 0.12, CW - 1.6, 0.36, body, 10.8, False,
             RGBColor(0x3C, 0x49, 0x57))
        y += 0.66
    page_footer(s, page, total, "  ·  两个 Agent")
    notes(s, d["notes"])


def lay_case(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    rect(s, ML, 1.9, 4.62, 3.9, PAPER, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
    text(s, ML + 0.24, 2.05, 4.0, 0.24, "案例事实", 11.5, True, COP)
    y = 2.4
    for label, body in d["facts"]:
        text(s, ML + 0.24, y, 0.95, 0.22, label, 9.8, True, MUT)
        text(s, ML + 1.24, y - 0.03, 3.2, 0.62, body, 10.2, False,
             RGBColor(0x33, 0x40, 0x4E), spacing=1.24)
        y += 0.66
    x0 = 5.85
    text(s, x0, 1.9, 6.6, 0.24, "动作与状态", 11.5, True, BLUE)
    y = 2.26
    for when, body in d["steps"]:
        text(s, x0, y + 0.02, 0.72, 0.24, when, 10, True, BLUE)
        rect(s, x0 + 0.78, y + 0.06, 0.1, 0.1, BLUE, MSO_SHAPE.OVAL)
        if y < 2.26 + 3 * 0.86:
            vline(s, x0 + 0.825, y + 0.18, 0.68, RGBColor(0xC9, 0xD4, 0xE0), 0.75)
        text(s, x0 + 1.0, y, 5.85, 0.6, body, 10.8, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.26)
        y += 0.86
    callout(s, ML, 5.84, CW, 0.72, "课堂练习", d["quiz"], COP, RGBColor(0xFB, 0xF6, 0xEE), 10.6)
    page_footer(s, page, total, "  ·  案例")
    notes(s, d["notes"])


def lay_case_match(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 3.76
    for i, (name, score, verdict, items, color) in enumerate(d["candidates"]):
        x = ML + i * (colw + 0.28)
        c = {"green": GREEN, "amber": AMBER, "red": RED}[color]
        rect(s, x, 1.9, colw, 3.5, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, 1.9, colw, 0.055, c)
        text(s, x + 0.24, 2.08, colw - 0.5, 0.3, name, 15, True, INK)
        text(s, x + 0.24, 2.42, colw - 0.5, 0.24, score, 9.5, False, MUT)
        chip(s, x + 0.24, 2.74, 1.55, 0.3, verdict, c, WHITE, 9.5)
        hline(s, x + 0.24, 3.18, colw - 0.48, RGBColor(0xE2, 0xDD, 0xD2), 0.75)
        yy = 3.3
        for it in items:
            text(s, x + 0.24, yy, colw - 0.5, 0.6, it, 9.8, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.26)
            yy += 0.64
    callout(s, ML, 5.36, CW, 0.72, "结果", d["result"], BLUE, RGBColor(0xF2, 0xF6, 0xFA), 10.2)
    callout(s, ML, 6.16, CW, 0.72, "课堂追问", d["quiz"], COP, RGBColor(0xFB, 0xF6, 0xEE), 10.2)
    page_footer(s, page, total, "  ·  案例")
    notes(s, d["notes"])


def lay_case_referral(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    text(s, ML, 1.9, 6.6, 0.24, "简报 v1.1（节选）", 11.5, True, COP)
    y = 2.24
    for label, body in d["brief"]:
        text(s, ML, y, 1.62, 0.24, label, 10.3, True, INK)
        text(s, ML + 1.7, y - 0.02, 5.0, 0.5, body, 9.8, False,
             RGBColor(0x3C, 0x49, 0x57), spacing=1.24)
        y += 0.78
    x0 = 8.05
    text(s, x0, 1.9, 4.5, 0.24, "确认与留痕", 11.5, True, BLUE)
    y = 2.26
    for when, body in d["timeline"]:
        text(s, x0, y + 0.02, 0.75, 0.22, when, 10, True, BLUE)
        rect(s, x0 + 0.8, y + 0.06, 0.1, 0.1, BLUE, MSO_SHAPE.OVAL)
        text(s, x0 + 1.0, y, 3.5, 0.76, body, 10, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.24)
        y += 0.86
    page_footer(s, page, total, "  ·  案例")
    notes(s, d["notes"])


def lay_case_meeting(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    colw = 3.76
    for i, (when, where, items, color) in enumerate(d["meetings"]):
        x = ML + i * (colw + 0.28)
        rect(s, x, 1.9, colw, 3.1, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, x, 1.9, colw, 0.055, BLUE)
        text(s, x + 0.24, 2.06, 0.9, 0.26, when, 11.5, True, BLUE)
        text(s, x + 1.05, 2.06, colw - 1.25, 0.26, where, 9.8, True, INK)
        yy = 2.44
        for it in items:
            text(s, x + 0.24, yy, 0.2, 0.2, "·", 12, True, BLUE)
            text(s, x + 0.44, yy - 0.02, colw - 0.66, 0.6, it, 9.6, False,
                 RGBColor(0x3C, 0x49, 0x57), spacing=1.24)
            yy += 0.64
    text(s, ML, 5.2, 6.0, 0.24, "金额与记录纪律", 11.5, True, COP)
    y = 5.5
    for label, body in d["rules"]:
        text(s, ML, y, 1.15, 0.24, label, 10.3, True, INK)
        text(s, ML + 1.25, y, 10.5, 0.32, body, 10.3, False, RGBColor(0x3C, 0x49, 0x57))
        y += 0.46
    page_footer(s, page, total, "  ·  案例")
    notes(s, d["notes"])


def lay_case_close(d, prs, page, total):
    s = new_slide(prs)
    page_header(s, d["kicker"], d["title"], d["lead"])
    text(s, ML, 1.9, 6.4, 0.24, "收口时间线", 11.5, True, BLUE)
    y = 2.24
    for when, body in d["facts"]:
        text(s, ML, y + 0.02, 0.7, 0.22, when, 10, True, BLUE)
        rect(s, ML + 0.76, y + 0.07, 0.1, 0.1, BLUE, MSO_SHAPE.OVAL)
        if y < 2.24 + 3 * 0.62:
            vline(s, ML + 0.805, y + 0.19, 0.5, RGBColor(0xC9, 0xD4, 0xE0), 0.75)
        text(s, ML + 0.98, y, 5.4, 0.44, body, 10.5, False, RGBColor(0x3C, 0x49, 0x57),
             spacing=1.24)
        y += 0.62
    rect(s, 7.2, 1.9, 5.35, 2.7, PAPER, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
    text(s, 7.44, 2.06, 4.8, 0.24, "复盘三问", 11.5, True, COP)
    yy = 2.42
    for label, body in d["review"]:
        text(s, 7.44, yy, 1.05, 0.22, label, 9.8, True, MUT)
        text(s, 8.6, yy - 0.02, 3.7, 0.6, body, 10, False, RGBColor(0x33, 0x40, 0x4E),
             spacing=1.24)
        yy += 0.72
    rect(s, ML, 5.42, CW, 1.05, RGBColor(0xF2, 0xF6, 0xFA), MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
    rect(s, ML, 5.42, 0.06, 1.05, BLUE)
    text(s, ML + 0.32, 5.6, CW - 0.7, 0.7, d["ending"], 14, True, NAVY, spacing=1.3)
    page_footer(s, page, total, "  ·  案例收尾")
    notes(s, d["notes"])


LAYOUT = {
    "cover": lay_cover,
    "agenda": lay_agenda,
    "toc": lay_toc,
    "divider": lay_divider,
    "table": lay_table,
    "intake": lay_intake,
    "wire": lay_wire,
    "standards": lay_standards,
    "standards3": lay_standards3,
    "flow": lay_flow,
    "three": lay_three,
    "conflicts": lay_conflicts,
    "brief": lay_brief,
    "confirm": lay_confirm,
    "sensitive": lay_sensitive,
    "meeting": lay_meeting,
    "closing": lay_closing,
    "agents": lay_agents,
    "case": lay_case,
    "case_match": lay_case_match,
    "case_referral": lay_case_referral,
    "case_meeting": lay_case_meeting,
    "case_close": lay_case_close,
}


def main():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    total = len(SLIDES)
    for i, d in enumerate(SLIDES, start=1):
        LAYOUT[d["kind"]](d, prs, i, total)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT))
    print("slides:", len(prs.slides.__iter__.__self__._sldIdLst))
    print("saved:", OUT.relative_to(ROOT.parent))
    print("bytes:", OUT.stat().st_size)


if __name__ == "__main__":
    main()
