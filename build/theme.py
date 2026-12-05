# -*- coding: utf-8 -*-
"""Design system helpers for the training deck (python-pptx)."""
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

FONT = "Microsoft YaHei"
INK = RGBColor(0x1B, 0x27, 0x33)
NAVY = RGBColor(0x13, 0x2E, 0x4C)
BLUE = RGBColor(0x1F, 0x5C, 0x8B)
COP = RGBColor(0xB8, 0x74, 0x2A)
MUT = RGBColor(0x6B, 0x7A, 0x89)
LINE = RGBColor(0xDC, 0xD6, 0xCA)
PAPER = RGBColor(0xF6, 0xF4, 0xEF)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x2E, 0x7D, 0x5B)
RED = RGBColor(0xA8, 0x44, 0x2A)
SOFT = RGBColor(0xEA, 0xF0, 0xF6)

SW, SH = 13.333, 7.5
ML, MR = 0.78, 0.78
CW = SW - ML - MR


def solid(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE, radius=None):
    sh = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    solid(sh, color)
    sh.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = radius
    return sh


def hline(slide, x, y, w, color=LINE, width=0.75):
    from pptx.enum.shapes import MSO_CONNECTOR
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y),
                                    Inches(x + w), Inches(y))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    return ln


def vline(slide, x, y, h, color=LINE, width=0.75):
    from pptx.enum.shapes import MSO_CONNECTOR
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y),
                                    Inches(x), Inches(y + h))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    return ln


def _font(run, size, bold, color, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = FONT
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", FONT)


def text(slide, x, y, w, h, s, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT,
         spacing=1.28, anchor=MSO_ANCHOR.TOP, italic=False, space_after=0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = spacing
    if space_after:
        p.space_after = Pt(space_after)
    r = p.add_run()
    r.text = s
    _font(r, size, bold, color, italic)
    return tb


def rich(slide, x, y, w, h, parts, size=14, spacing=1.3, anchor=MSO_ANCHOR.TOP,
         align=PP_ALIGN.LEFT, space_after=0):
    """parts: list of (text, bold, color) for one paragraph."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = spacing
    if space_after:
        p.space_after = Pt(space_after)
    for s, bold, color in parts:
        r = p.add_run()
        r.text = s
        _font(r, size, bold, color)
    return tb


def bullets(slide, x, y, w, items, size=13, color=INK, gap=10, marker="▪",
            marker_color=COP, spacing=1.32, lead_bold=True):
    """items: str, or (lead, body) tuple rendered as 'lead：body'."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    first = True
    for it in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.line_spacing = spacing
        p.space_after = Pt(gap)
        r = p.add_run()
        r.text = marker + "  "
        _font(r, size * 0.82, True, marker_color)
        if isinstance(it, tuple):
            lead, body = it
            r = p.add_run()
            r.text = lead + "　"
            _font(r, size, lead_bold, color)
            r = p.add_run()
            r.text = body
            _font(r, size, False, color)
        else:
            r = p.add_run()
            r.text = it
            _font(r, size, False, color)
    return tb


def card(slide, x, y, w, h, title, lines, accent=BLUE, fill=WHITE, size=12,
         title_size=14, dashed=False, border=None):
    box = rect(slide, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    box.line.color.rgb = border or LINE
    box.line.width = Pt(1.0)
    if dashed:
        box.line.dash_style = 4  # dash
    rect(slide, x, y, w, 0.055, accent)
    ty = y + 0.22
    if title:
        text(slide, x + 0.22, ty, w - 0.44, 0.32, title, title_size, True, INK)
        ty += 0.44
    if lines:
        body = text(slide, x + 0.22, ty, w - 0.44, h - (ty - y) - 0.18,
                    "\n".join(lines), size, False, RGBColor(0x3C, 0x49, 0x57), spacing=1.34)
        body.text_frame.paragraphs[0].space_after = Pt(4)
    return box


def chip(slide, x, y, w, h, label, fill, color=WHITE, size=10.5, bold=True):
    sh = rect(slide, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    _font(r, size, bold, color)
    return sh


def callout(slide, x, y, w, h, label, body, color=COP, fill=RGBColor(0xFB, 0xF6, 0xEE),
            size=12.5):
    rect(slide, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
    rect(slide, x, y, 0.055, h, color)
    text(slide, x + 0.24, y + 0.16, w - 0.45, 0.26, label, 11.5, True, color)
    text(slide, x + 0.24, y + 0.46, w - 0.45, h - 0.6, body, size, False,
         RGBColor(0x3C, 0x49, 0x57), spacing=1.34)


def set_cell(cell, s, size=11.5, bold=False, color=INK, fill=None, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.MIDDLE, spacing=1.2):
    cell.margin_left = Inches(0.12)
    cell.margin_right = Inches(0.1)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)
    cell.vertical_anchor = anchor
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    lines = s.split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        r = p.add_run()
        r.text = ln
        _font(r, size, bold, color)


def table(slide, x, y, w, col_w, header, rows, row_h=0.44, header_h=0.4,
          size=11.5, header_size=11, zebra=True, first_bold=False,
          header_fill=NAVY, aligns=None):
    nrows, ncols = len(rows) + 1, len(header)
    shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w),
                                   Inches(header_h + row_h * len(rows)))
    tbl = shape.table
    tbl.first_row = False
    tbl.horz_banding = False
    for i, cw in enumerate(col_w):
        tbl.columns[i].width = Inches(cw)
    tbl.rows[0].height = Inches(header_h)
    for i in range(1, nrows):
        tbl.rows[i].height = Inches(row_h)
    for j, h in enumerate(header):
        set_cell(tbl.cell(0, j), h, header_size, True, WHITE, header_fill)
    for i, row in enumerate(rows, start=1):
        fill = WHITE if (i % 2 == 1 or not zebra) else RGBColor(0xF7, 0xF5, 0xF0)
        for j, val in enumerate(row):
            al = aligns[j] if aligns else PP_ALIGN.LEFT
            set_cell(tbl.cell(i, j), str(val), size, first_bold and j == 0,
                     INK if j else NAVY, fill, al)
    return tbl


def notes(slide, s):
    slide.notes_slide.notes_text_frame.text = s.strip()


def page_header(slide, kicker, title, lead=None):
    text(slide, ML, 0.46, CW, 0.24, kicker, 10.5, True, COP)
    text(slide, ML, 0.72, CW, 0.52, title, 26, True, INK)
    hline(slide, ML, 1.36, 1.05, COP, 2.2)
    if lead:
        text(slide, ML, 1.5, CW, 0.3, lead, 12.5, False, MUT)


def page_footer(slide, num, total, tag=""):
    hline(slide, ML, 6.96, CW, LINE, 0.6)
    text(slide, ML, 7.04, 7.0, 0.22, "商机经理培训 · 100 分钟 · 虚构示例数据" + tag, 8.5, False, MUT)
    text(slide, SW - MR - 1.2, 7.04, 1.2, 0.22, f"{num} / {total}", 8.5, False, MUT,
         align=PP_ALIGN.RIGHT)
