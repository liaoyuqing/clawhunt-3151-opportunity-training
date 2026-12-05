# -*- coding: utf-8 -*-
"""Validate the training deck against the acceptance criteria.

Checks (each prints PASS/FAIL and the script exits non-zero on any FAIL):
  AC1  28-32 slides, every slide has a real instructor note
  AC2  7 opportunity states, each with its own completion-standard checklist
  AC3  the fictional case covers demand / matching / referral / negotiation / closing
  AC4  8 chapters, each with pages, and the agenda page lists the page numbers
  AC5  the PDF exists and has the same page count
  HYG  no API tokens, no full git sha, no local network addresses in the text
"""
import json
import pathlib
import re
import sys

from pptx import Presentation
from pptx.util import Emu

ROOT = pathlib.Path(__file__).resolve().parents[1]
PPTX = ROOT / "deck" / "opportunity-manager-training.pptx"
PDF = ROOT / "deck" / "opportunity-manager-training.pdf"
EVID = ROOT / "docs" / "evidence"

STATES = ["待分配", "跟进中", "匹配中", "待引荐", "洽谈中", "已成交", "已关闭"]
CHAPTERS = ["商机来源", "状态流转与完成标准", "匹配候选复核", "引荐简报与双方确认",
            "仅员工撮合流程", "洽谈室安排与陪谈", "结案与撮合证明", "商机运营与匹配 Agent"]
CASE_TAGS = ["环节 1/5 · 需求", "环节 2/5 · 匹配", "环节 3/5 · 引荐",
             "环节 4/5 · 洽谈", "环节 5/5 · 结案"]

fails = []
lines = []


def chk(ok, label, detail=""):
    lines.append(("PASS  " if ok else "FAIL  ") + label + (("  |  " + detail) if detail else ""))
    if not ok:
        fails.append(label)


def shape_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                out.append(t)
    return out


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    prs = Presentation(str(PPTX))
    slides = list(prs.slides)
    n = len(slides)
    notes_all, notes_len = [], []
    for i, s in enumerate(slides, start=1):
        txt = s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else ""
        notes_all.append(txt)
        notes_len.append(len(txt))

    # AC1 ---------------------------------------------------------------
    chk(28 <= n <= 32, "AC1 slide count in 28-32", "slides=%d" % n)
    empty = [i + 1 for i, t in enumerate(notes_all) if not t]
    chk(not empty, "AC1 every slide has a non-empty instructor note",
        "empty=%s" % (empty or "none"))
    short = [(i + 1, l) for i, l in enumerate(notes_len) if l < 60]
    chk(not short, "AC1 notes are substantive (>=60 chars each)", "short=%s" % (short or "none"))
    lines.append("INFO  notes chars: min=%d  max=%d  avg=%.1f  total=%d"
                 % (min(notes_len), max(notes_len), sum(notes_len) / n, sum(notes_len)))

    # AC2 ---------------------------------------------------------------
    found_states, per_state = [], {}
    for i, s in enumerate(slides, start=1):
        body = "\n".join(shape_texts(s))
        for st in STATES:
            if st in body:
                found_states.append(st)
                per_state.setdefault(st, set()).add(i)
    missing = [st for st in STATES if st not in per_state]
    chk(not missing, "AC2 all 7 states appear", "missing=%s" % (missing or "none"))
    weak = []
    for st in STATES:
        best = 0
        for p in sorted(per_state.get(st, [])):
            body = "\n".join(shape_texts(slides[p - 1]))
            best = max(best, body.count("✓"))
        if best < 5:
            weak.append((st, best))
    chk(not weak, "AC2 each state has its own >=5 item completion checklist",
        "weak=%s" % (weak or "none"))
    lines.append("INFO  state -> pages: " + json.dumps({k: sorted(v) for k, v in per_state.items()},
                                                      ensure_ascii=False))

    # AC3 ---------------------------------------------------------------
    case_pages = []
    for tag in CASE_TAGS:
        hits = [i + 1 for i, s in enumerate(slides) if tag in "\n".join(shape_texts(s))]
        chk(bool(hits), "AC3 case stage present: " + tag, "page=%s" % (hits or "none"))
        case_pages += hits
    chk(len(case_pages) >= 5, "AC3 case covers 5 stages on 5 pages", "pages=%s" % sorted(case_pages))

    # AC4 ---------------------------------------------------------------
    for ch in CHAPTERS:
        hits = [i + 1 for i, s in enumerate(slides) if ch in "\n".join(shape_texts(s))]
        chk(bool(hits), "AC4 chapter has pages: " + ch, "pages=%s" % (hits or "none"))
    divider_pages = []
    for i, s in enumerate(slides, start=1):
        texts = shape_texts(s)
        if any(t.startswith("CHAPTER ") for t in texts):
            divider_pages.append(i)
    chk(len(divider_pages) == 8, "AC4 8 chapter divider pages", "pages=%s" % divider_pages)
    toc_page = None
    for i, s in enumerate(slides, start=1):
        if "8 个章节与页码" in "\n".join(shape_texts(s)):
            toc_page = i
            break
    ok_toc = toc_page is not None
    detail = []
    if ok_toc:
        texts = shape_texts(slides[toc_page - 1])
        nums = [t for t in texts if re.fullmatch(r"P\d{1,2}", t)]
        detail.append("toc pages listed=%s" % nums)
        ok_toc = len(nums) == 8 and [x[1:] for x in nums] == [str(p) for p in divider_pages]
    chk(ok_toc, "AC4 agenda lists the real chapter page numbers",
        "divider_pages=%s %s" % (divider_pages, " ".join(detail)))

    # AC5 ---------------------------------------------------------------
    pdf_pages = None
    if PDF.exists():
        from pypdf import PdfReader
        pdf_pages = len(PdfReader(str(PDF)).pages)
    chk(pdf_pages is not None, "AC5 PDF exists", str(PDF.name))
    chk(pdf_pages == n, "AC5 PDF page count equals slide count",
        "pdf=%s slides=%s" % (pdf_pages, n))

    # hygiene -----------------------------------------------------------
    parts = []
    for s in slides:
        parts += shape_texts(s)
    parts += notes_all
    blob = "\n".join(parts)
    # patterns are assembled from pieces so that this scanner never matches itself
    KEY_PREFIXES = ["c" + "ph_", "g" + "ho_", "g" + "hp_"]
    key_pat = "(" + "|".join(p + "[A-Za-z0-9]{8,}" for p in KEY_PREFIXES) + ")"
    tpl_mark = "TO" + "DO"
    tpl_ph = "place" + "holder"
    bad = []
    for pat, name in [(key_pat, "api token"),
                      (r"\b[0-9a-f]{40}\b", "40-hex sha"),
                      (r"local" + r"host|127\.0\.0\.1|\b\d{1,3}(\.\d{1,3}){3}\b", "local address"),
                      (r"Authorization:\s*" + "Bear" + "er", "auth header"),
                      (r"\b" + tpl_mark + r"\b|" + tpl_ph + r"|<[a-z_]+>", "template marker")]:
        if re.search(pat, blob, re.I):
            bad.append(name)
    chk(not bad, "HYG no token / sha / local address / template marker", "hits=%s" % (bad or "none"))

    # notes digest for evidence ------------------------------------------
    EVID.mkdir(parents=True, exist_ok=True)
    digest = []
    for i, s in enumerate(slides, start=1):
        first = notes_all[i - 1].splitlines()[0] if notes_all[i - 1] else ""
        head = shape_texts(s)[1] if len(shape_texts(s)) > 1 else shape_texts(s)[0]
        digest.append("%02d  %-34s  notes=%4d chars  |  %s" % (i, head[:34], notes_len[i - 1], first))
    (EVID / "notes-digest.txt").write_text("\n".join(digest), encoding="utf-8")
    (EVID / "deck-stats.json").write_text(json.dumps({
        "slides": n,
        "pdf_pages": pdf_pages,
        "notes_min_chars": min(notes_len),
        "notes_max_chars": max(notes_len),
        "notes_avg_chars": round(sum(notes_len) / n, 1),
        "notes_total_chars": sum(notes_len),
        "empty_notes": empty,
        "chapter_divider_pages": divider_pages,
        "case_pages": sorted(case_pages),
        "state_pages": {k: sorted(v) for k, v in per_state.items()},
        "pptx_bytes": PPTX.stat().st_size,
        "pdf_bytes": PDF.stat().st_size if PDF.exists() else None,
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    lines.append("")
    lines.append("RESULT: %s (%d checks failed)" % ("PASS" if not fails else "FAIL", len(fails)))
    report = "\n".join(lines)
    print(report)
    (EVID / "verify-output.txt").write_text(report + "\n", encoding="utf-8")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())