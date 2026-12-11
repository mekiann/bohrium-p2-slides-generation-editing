#!/usr/bin/env python3
"""deckkit — build, edit, verify and preview academic slide decks.

Core ideas (see SKILL.md):
  * One claim per slide: the slide title IS the claim, bullets are evidence.
  * Every slide carries an evidence footer (paper section / figure / table)
    and speaker notes with the claim, talk track and evidence mapping.
  * Edits are instruction-driven, scoped to named slides, and provably do
    not touch other slides (per-slide XML hashes before/after).
  * After export the deck is re-opened and checked: bounds, text-overflow
    estimate, font-size floor, title/notes/evidence presence, table data.

Requires python-pptx >= 0.6.19 (pip install python-pptx). No network use.
"""
from __future__ import annotations

import hashlib
import json
import math
import re
import unicodedata
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt

DEFAULT_THEME = {
    "slide_width_in": 13.333, "slide_height_in": 7.5,   # 16:9
    "font": "Calibri", "font_cjk": "Microsoft YaHei",
    "title_pt": 30, "body_pt": 20, "small_pt": 12, "footer_pt": 10,
    "min_body_pt": 14,
    "ink": "1A1A2E", "accent": "0F4C81", "muted": "5A5A6E",
    "band": "EAF1F8", "warn": "B03A2E",
    "margin_in": 0.6,
}


# ---------------------------------------------------------------- helpers
def _rgb(hexstr):
    return RGBColor.from_string(hexstr.lstrip("#"))


def _set_run(run, text, size_pt, theme, bold=False, color=None, italic=False):
    run.text = text
    f = run.font
    f.size = Pt(size_pt)
    f.bold = bold
    f.italic = italic
    f.name = theme["font"]
    f.color.rgb = _rgb(color or theme["ink"])
    # east-asian font so CJK text does not fall back unpredictably
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(f"{{{rPr.nsmap['a']}}}{tag[2:]}")
        if el is None:
            el = rPr.makeelement(f"{{{rPr.nsmap['a']}}}{tag[2:]}", {})
            rPr.append(el)
        el.set("typeface", theme["font_cjk"])


def _textbox(slide, x, y, w, h, name=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    return box, tf


def _para(tf, first=False):
    return tf.paragraphs[0] if first else tf.add_paragraph()


def slide_hash(slide) -> str:
    """Hash of a slide's XML — used to prove untouched slides stay untouched."""
    from lxml import etree
    notes = (slide.notes_slide.notes_text_frame.text
             if slide.has_notes_slide else "")
    return hashlib.sha256(etree.tostring(slide._element)
                          + notes.encode("utf-8")).hexdigest()[:16]


def slide_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                out.append(t)
        if sh.has_table:
            for row in sh.table.rows:
                out.append(" | ".join(c.text.strip() for c in row.cells))
    return out


def slide_title(slide):
    for sh in slide.shapes:
        if sh.name == "claim-title" and sh.has_text_frame:
            return sh.text_frame.text.strip()
    if slide.shapes.title is not None:
        return slide.shapes.title.text.strip()
    texts = slide_texts(slide)
    return texts[0].split("\n")[0] if texts else ""


# ------------------------------------------------------------------- build
def _add_chrome(slide, spec, idx, total, theme):
    """Accent band, claim title, evidence footer, slide number."""
    W, H, m = theme["slide_width_in"], theme["slide_height_in"], theme["margin_in"]
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                  Inches(W), Inches(0.14))
    band.name = "accent-band"
    band.fill.solid(); band.fill.fore_color.rgb = _rgb(theme["accent"])
    band.line.fill.background()
    band.shadow.inherit = False

    _, tf = _textbox(slide, m, 0.30, W - 2 * m, 1.12, "claim-title")
    p = _para(tf, True)
    claim = spec.get("claim") or spec.get("title", "")
    # long claims shrink a step instead of overflowing the title box
    title_pt = theme["title_pt"] if len(claim) <= 68 else max(22, theme["title_pt"] - 5)
    _set_run(p.add_run(), claim, title_pt, theme, bold=True, color=theme["accent"])
    if spec.get("role"):
        _, tf2 = _textbox(slide, m, 1.32, W - 2 * m, 0.34, "role-line")
        _set_run(_para(tf2, True).add_run(),
                 f"{spec['role']}" + (f"  ·  {spec['kicker']}" if spec.get("kicker") else ""),
                 theme["small_pt"], theme, color=theme["muted"], italic=True)

    ev = spec.get("evidence") or []
    ev_text = "Evidence: " + ("; ".join(ev) if ev else "— (none recorded)")
    _, tf3 = _textbox(slide, m, H - 0.52, W - 2 * m - 1.2, 0.4, "evidence-footer")
    _set_run(_para(tf3, True).add_run(), ev_text, theme["footer_pt"],
             theme, color=theme["muted"])
    _, tf4 = _textbox(slide, W - m - 1.0, H - 0.52, 1.0, 0.4, "slide-number")
    p4 = _para(tf4, True); p4.alignment = PP_ALIGN.RIGHT
    _set_run(p4.add_run(), f"{idx} / {total}", theme["footer_pt"],
             theme, color=theme["muted"])


def _add_bullets(slide, bullets, x, y, w, h, theme):
    _, tf = _textbox(slide, x, y, w, h, "bullets")
    for i, b in enumerate(bullets):
        if isinstance(b, str):
            b = {"text": b}
        p = _para(tf, i == 0)
        p.space_after = Pt(10)
        p.level = int(b.get("level", 0))
        _set_run(p.add_run(), "•  " if p.level == 0 else "–  ",
                 theme["body_pt"] - 2 * p.level, theme, color=theme["accent"], bold=True)
        _set_run(p.add_run(), b["text"], theme["body_pt"] - 2 * p.level, theme,
                 bold=bool(b.get("bold")))
        if b.get("source"):
            _set_run(p.add_run(), f"  [{b['source']}]", theme["small_pt"],
                     theme, color=theme["muted"], italic=True)


def _add_figure(slide, fig, x, y, w, h, theme):
    """Figure placeholder that records redraw-vs-cite and its source.

    Never invents a curve: if data are supplied the caller redraws and
    passes image_path; otherwise this labelled placeholder is the honest
    deliverable and the caption states exactly what must be inserted.
    """
    if fig.get("image_path") and Path(fig["image_path"]).exists():
        slide.shapes.add_picture(fig["image_path"], Inches(x), Inches(y),
                                 Inches(w), Inches(h - 0.75))
    else:
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                     Inches(x), Inches(y), Inches(w), Inches(h - 0.75))
        box.name = "figure-placeholder"
        box.fill.solid(); box.fill.fore_color.rgb = _rgb(theme["band"])
        box.line.color.rgb = _rgb(theme["accent"]); box.line.width = Pt(1.25)
        box.line.dash_style = 5  # dash
        box.shadow.inherit = False
        tf = box.text_frame; tf.word_wrap = True
        mode = fig.get("mode", "cite-original")
        lines = [f"[Figure placeholder — {mode}]",
                 fig.get("label", "Fig. ?"),
                 fig.get("insert", "Insert the original figure here; do not redraw from memory."),
                 f"Source: {fig.get('source', 'not recorded')}"]
        for i, ln in enumerate(lines):
            p = _para(tf, i == 0); p.alignment = PP_ALIGN.CENTER
            _set_run(p.add_run(), ln, theme["small_pt"] + (2 if i == 1 else 0),
                     theme, bold=(i == 1), color=theme["accent"] if i < 2 else theme["muted"])
    cap = fig.get("caption", "")
    if cap:
        _, tf = _textbox(slide, x, y + h - 0.68, w, 0.62, "figure-caption")
        p = _para(tf, True); p.alignment = PP_ALIGN.CENTER
        _set_run(p.add_run(), cap, theme["small_pt"], theme, color=theme["muted"], italic=True)


def _add_table(slide, table, x, y, w, theme):
    rows = table["rows"]
    n_r, n_c = len(rows), max(len(r) for r in rows)
    row_h = 0.42
    shape = slide.shapes.add_table(n_r, n_c, Inches(x), Inches(y),
                                   Inches(w), Inches(row_h * n_r))
    shape.name = "data-table"
    tbl = shape.table
    widths = table.get("col_widths")
    for j in range(n_c):
        tbl.columns[j].width = Inches(widths[j] if widths else w / n_c)
    for i, row in enumerate(rows):
        for j in range(n_c):
            cell = tbl.cell(i, j)
            cell.text = ""
            tf = cell.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT
            _set_run(p.add_run(), str(row[j]) if j < len(row) else "",
                     theme["small_pt"] + 2, theme, bold=(i == 0),
                     color="FFFFFF" if i == 0 else theme["ink"])
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(theme["accent"] if i == 0 else
                                            ("FFFFFF" if i % 2 else theme["band"]))
    if table.get("caption"):
        _, tf = _textbox(slide, x, y + row_h * n_r + 0.08, w, 0.4, "table-caption")
        p = _para(tf, True); p.alignment = PP_ALIGN.CENTER
        _set_run(p.add_run(), table["caption"], theme["small_pt"], theme,
                 color=theme["muted"], italic=True)
    return row_h * n_r + 0.55


def _set_notes(slide, spec):
    lines = [f"Claim: {spec.get('claim') or spec.get('title','')}"]
    if spec.get("role"):
        lines.append(f"Narrative role: {spec['role']}")
    if spec.get("talk_track"):
        lines.append(f"Talk track: {spec['talk_track']}")
    ev = spec.get("evidence") or []
    lines.append("Evidence mapping: " + ("; ".join(ev) if ev else "NONE RECORDED — fix before presenting"))
    for b in spec.get("bullets") or []:
        if isinstance(b, dict) and b.get("source"):
            lines.append(f"  - “{b['text']}” ← {b['source']}")
    if spec.get("uncertainty"):
        lines.append(f"Uncertainty: {spec['uncertainty']}")
    if spec.get("transition"):
        lines.append(f"Transition: {spec['transition']}")
    slide.notes_slide.notes_text_frame.text = "\n".join(lines)


def render_slide(prs, spec, idx, total, theme):
    blank = min(prs.slide_layouts, key=lambda l: len(l.placeholders))
    slide = prs.slides.add_slide(blank)
    W, H, m = theme["slide_width_in"], theme["slide_height_in"], theme["margin_in"]
    kind = spec.get("kind", "content")
    if kind == "title":
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                      Inches(W), Inches(H))
        band.fill.solid(); band.fill.fore_color.rgb = _rgb(theme["accent"])
        band.line.fill.background(); band.shadow.inherit = False
        _, tf = _textbox(slide, m, 2.2, W - 2 * m, 1.8, "claim-title")
        _set_run(_para(tf, True).add_run(), spec.get("claim") or spec.get("title", ""),
                 40, theme, bold=True, color="FFFFFF")
        if spec.get("subtitle"):
            _, tf2 = _textbox(slide, m, 4.1, W - 2 * m, 1.0, "subtitle")
            for i, ln in enumerate(spec["subtitle"] if isinstance(spec["subtitle"], list)
                                    else [spec["subtitle"]]):
                _set_run(_para(tf2, i == 0).add_run(), ln, 20, theme, color="FFFFFF")
        _, tf3 = _textbox(slide, m, H - 0.52, W - 2 * m - 1.2, 0.4, "evidence-footer")
        ev = spec.get("evidence") or []
        _set_run(_para(tf3, True).add_run(),
                 "Evidence: " + ("; ".join(ev) if ev else "—"), theme["footer_pt"],
                 theme, color="FFFFFF")
        _, tf4 = _textbox(slide, W - m - 1.0, H - 0.52, 1.0, 0.4, "slide-number")
        p4 = _para(tf4, True); p4.alignment = PP_ALIGN.RIGHT
        _set_run(p4.add_run(), f"{idx} / {total}", theme["footer_pt"], theme, color="FFFFFF")
    else:
        _add_chrome(slide, spec, idx, total, theme)
        top, body_h = 1.78, H - 1.78 - 0.72
        bullets = spec.get("bullets") or []
        fig, table, formula = spec.get("figure"), spec.get("table"), spec.get("formula")
        if fig and bullets:
            _add_bullets(slide, bullets, m, top, 5.6, body_h, theme)
            _add_figure(slide, fig, m + 5.95, top, W - 2 * m - 5.95, body_h, theme)
        elif fig:
            _add_figure(slide, fig, m + 1.4, top, W - 2 * m - 2.8, body_h, theme)
        elif table and bullets:
            used = _add_table(slide, table, m, top, W - 2 * m, theme)
            _add_bullets(slide, bullets, m, top + used, W - 2 * m, body_h - used, theme)
        elif table:
            _add_table(slide, table, m + 0.8, top + 0.3, W - 2 * m - 1.6, theme)
        else:
            _add_bullets(slide, bullets, m, top, W - 2 * m, body_h, theme)
        if formula:
            _, tf = _textbox(slide, m, H - 1.35, W - 2 * m, 0.55, "formula")
            p = _para(tf, True); p.alignment = PP_ALIGN.CENTER
            _set_run(p.add_run(), formula, theme["body_pt"], theme,
                     color=theme["accent"], italic=True)
    _set_notes(slide, spec)
    return slide


def build_deck(outline: dict, out_path, template_path=None) -> dict:
    """Build a deck from an outline dict. If template_path is given, its
    slide size / master are kept (we add slides on its emptiest layout and
    never rewrite the master)."""
    theme = {**DEFAULT_THEME, **(outline.get("theme") or {})}
    if template_path:
        prs = Presentation(str(template_path))
        theme["slide_width_in"] = prs.slide_width / 914400
        theme["slide_height_in"] = prs.slide_height / 914400
        # remove template's example slides, keep master/layouts
        while len(prs.slides._sldIdLst):
            rId = prs.slides._sldIdLst[0].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[0]
    else:
        prs = Presentation()
        prs.slide_width = Inches(theme["slide_width_in"])
        prs.slide_height = Inches(theme["slide_height_in"])
    slides = outline["slides"]
    for i, spec in enumerate(slides, 1):
        render_slide(prs, spec, i, len(slides), theme)
    cp = prs.core_properties
    cp.title = outline.get("title", "Academic presentation")
    cp.author = outline.get("author", "")
    cp.comments = "Built with deckkit: one claim per slide; evidence footer + notes on every slide."
    prs.save(str(out_path))
    return {"out": str(out_path), "slides": len(slides),
            "template": str(template_path) if template_path else None,
            "theme": {k: theme[k] for k in ("slide_width_in", "slide_height_in", "font")}}


# -------------------------------------------------------------------- edit
class EditError(Exception):
    pass


def _find_shape(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    return None


def _replace_in_shape(shape, old, new):
    count = 0
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        if old in r.text:
                            count += r.text.count(old)
                            r.text = r.text.replace(old, new)
        return count
    if not shape.has_text_frame:
        return 0
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if old in r.text:
                count += r.text.count(old)
                r.text = r.text.replace(old, new)
    return count


def _count_in_slide(slide, needle):
    return sum(t.count(needle) for t in slide_texts(slide))


def apply_edits(in_path, instructions: dict, out_path) -> dict:
    """Apply scoped edit instructions; prove untouched slides are unchanged.

    Ops (slide numbers are 1-based, evaluated against the deck state at the
    moment the op runs; the log records the title seen so a human can audit):
      set_title {slide, text}          set_bullets {slide, bullets[]}
      replace_text {slide|"all", old, new, allow_multiple?}
      add_slide {after, spec}          delete_slide {slide}
      move_slide {from, to}            set_notes {slide, text|append}
      set_table {slide, table}         add_figure {slide, figure}
      set_evidence {slide, evidence[]}
    Ambiguous replace_text (matches != 1 on a scoped slide) is refused
    unless allow_multiple is true. Nothing is written if any op fails.
    """
    prs = Presentation(str(in_path))
    theme = {**DEFAULT_THEME, **(instructions.get("theme") or {})}
    theme["slide_width_in"] = prs.slide_width / 914400
    theme["slide_height_in"] = prs.slide_height / 914400
    before = {i + 1: slide_hash(s) for i, s in enumerate(prs.slides)}
    before_titles = {i + 1: slide_title(s) for i, s in enumerate(prs.slides)}
    touched, log = set(), []

    def slide_at(n):
        if not (1 <= n <= len(prs.slides._sldIdLst)):
            raise EditError(f"slide {n} out of range 1..{len(prs.slides._sldIdLst)}")
        return prs.slides[n - 1]

    for k, op in enumerate(instructions.get("operations", []), 1):
        kind = op.get("op")
        entry = {"step": k, "op": kind, "reason": op.get("reason", "")}
        if kind == "set_title":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            entry["slide"], entry["before"] = op["slide"], slide_title(s)
            sh = _find_shape(s, "claim-title") or s.shapes.title
            if sh is None:
                raise EditError(f"step {k}: slide {op['slide']} has no title shape")
            # keep first run's formatting
            tf = sh.text_frame
            if tf.paragraphs and tf.paragraphs[0].runs:
                tf.paragraphs[0].runs[0].text = op["text"]
                for r in tf.paragraphs[0].runs[1:]:
                    r.text = ""
            else:
                tf.text = op["text"]
            entry["after"] = op["text"]
        elif kind == "set_bullets":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            entry["slide"] = op["slide"]
            old = _find_shape(s, "bullets")
            if old is None:
                raise EditError(f"step {k}: slide {op['slide']} has no bullets shape")
            x, y, w, h = old.left / 914400, old.top / 914400, old.width / 914400, old.height / 914400
            old._element.getparent().remove(old._element)
            _add_bullets(s, op["bullets"], x, y, w, h, theme)
            entry["bullets"] = len(op["bullets"])
        elif kind == "replace_text":
            scope = op.get("slide", "all")
            targets = list(range(1, len(prs.slides._sldIdLst) + 1)) if scope == "all" else [scope]
            total_matches = sum(_count_in_slide(slide_at(n), op["old"]) for n in targets)
            if total_matches == 0:
                raise EditError(f"step {k}: {op['old']!r} not found in scope {scope}")
            if total_matches > 1 and not op.get("allow_multiple"):
                raise EditError(
                    f"step {k}: {op['old']!r} matches {total_matches} times in scope "
                    f"{scope}; refusing ambiguous edit (set allow_multiple to override)")
            done = 0
            for n in targets:
                s = slide_at(n)
                c = sum(_replace_in_shape(sh, op["old"], op["new"]) for sh in s.shapes)
                if c:
                    touched.add(n); done += c
            entry.update({"scope": scope, "old": op["old"], "new": op["new"],
                          "replacements": done})
        elif kind == "add_slide":
            after = op.get("after", len(prs.slides._sldIdLst))
            total = len(prs.slides._sldIdLst) + 1
            render_slide(prs, op["spec"], after + 1, total, theme)
            lst = prs.slides._sldIdLst
            new_el = lst[-1]
            lst.remove(new_el)
            lst.insert(after, new_el)
            touched.add(after + 1)
            entry.update({"after": after, "title": op["spec"].get("claim", "")})
            # renumber footers of following slides would touch them; instead
            # record that numbering is stale and let verify flag it.
            entry["note"] = "slide-number footers after insertion point need renumber op or rebuild"
        elif kind == "delete_slide":
            s = slide_at(op["slide"])
            entry.update({"slide": op["slide"], "title": slide_title(s)})
            rId = prs.slides._sldIdLst[op["slide"] - 1].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[op["slide"] - 1]
            touched.add(op["slide"])
        elif kind == "move_slide":
            slide_at(op["from"]); slide_at(op["to"])
            lst = prs.slides._sldIdLst
            el = lst[op["from"] - 1]
            lst.remove(el); lst.insert(op["to"] - 1, el)
            touched.update({op["from"], op["to"]})
            entry.update({"from": op["from"], "to": op["to"]})
        elif kind == "set_notes":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            tf = s.notes_slide.notes_text_frame
            tf.text = (tf.text + "\n" + op["append"]) if op.get("append") else op["text"]
            entry["slide"] = op["slide"]
        elif kind == "set_table":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            old = _find_shape(s, "data-table")
            if old is None:
                raise EditError(f"step {k}: slide {op['slide']} has no data table")
            x, y, w = old.left / 914400, old.top / 914400, old.width / 914400
            old._element.getparent().remove(old._element)
            cap = _find_shape(s, "table-caption")
            if cap is not None:
                cap._element.getparent().remove(cap._element)
            _add_table(s, op["table"], x, y, w, theme)
            entry.update({"slide": op["slide"], "rows": len(op["table"]["rows"])})
        elif kind == "add_figure":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            W, m = theme["slide_width_in"], theme["margin_in"]
            _add_figure(s, op["figure"], W - m - 5.2, 1.78, 5.2, 4.6, theme)
            entry.update({"slide": op["slide"], "label": op["figure"].get("label", "")})
        elif kind == "set_evidence":
            s = slide_at(op["slide"]); touched.add(op["slide"])
            sh = _find_shape(s, "evidence-footer")
            if sh is None:
                raise EditError(f"step {k}: slide {op['slide']} has no evidence footer")
            tf = sh.text_frame
            txt = "Evidence: " + "; ".join(op["evidence"])
            if tf.paragraphs and tf.paragraphs[0].runs:
                tf.paragraphs[0].runs[0].text = txt
            else:
                tf.text = txt
            entry.update({"slide": op["slide"], "evidence": op["evidence"]})
        else:
            raise EditError(f"step {k}: unknown op {kind!r}")
        log.append(entry)

    prs.save(str(out_path))
    # prove untouched slides (same index, no structural op) are byte-identical
    structural = any(o.get("op") in ("add_slide", "delete_slide", "move_slide")
                     for o in instructions.get("operations", []))
    after = {i + 1: slide_hash(s) for i, s in enumerate(Presentation(str(out_path)).slides)}
    untouched_ok, changed = [], []
    if not structural:
        for n, h in before.items():
            if n in touched:
                if after.get(n) != h:
                    changed.append(n)
            else:
                untouched_ok.append(n) if after.get(n) == h else changed.append(n)
    return {"in": str(in_path), "out": str(out_path), "operations": log,
            "touched_slides": sorted(touched), "structural_change": structural,
            "untouched_slides_verified": untouched_ok,
            "changed_slides": changed,
            "titles_before": before_titles}


# ------------------------------------------------------------------ verify
def _char_width_pt(ch, size_pt):
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return size_pt * 1.0
    if ch == " ":
        return size_pt * 0.28
    if ch in "iljtf.,:;'|":
        return size_pt * 0.32
    if ch in "MW@%":
        return size_pt * 0.92
    return size_pt * 0.52


def estimate_overflow(shape):
    """Estimate rendered text height vs box height (points). Ratio > 1
    means likely overflow/cropping when rendered."""
    if not shape.has_text_frame or not shape.width or not shape.height:
        return None
    width_pt = shape.width / 12700 - 14   # EMU->pt minus insets
    height_pt = shape.height / 12700 - 7
    if width_pt <= 0 or height_pt <= 0:
        return None
    needed = 0.0
    for p in shape.text_frame.paragraphs:
        size = max([(r.font.size.pt if r.font.size else 18) for r in p.runs] or [18])
        text = "".join(r.text for r in p.runs)
        if not text:
            needed += size * 1.2
            continue
        lines, cur = 1, 0.0
        for word in re.split(r"(\s+)", text):
            ww = sum(_char_width_pt(c, size) for c in word)
            if cur + ww > width_pt and cur > 0:
                lines += 1
                cur = ww
                while cur > width_pt:      # single over-long token (CJK runs)
                    lines += 1
                    cur -= width_pt
            else:
                cur += ww
        needed += lines * size * 1.22
        if p.space_after:
            needed += p.space_after.pt
    return round(needed / height_pt, 3)


def verify_deck(path, outline=None, theme=None) -> dict:
    theme = {**DEFAULT_THEME, **(theme or {})}
    prs = Presentation(str(path))
    W, H = prs.slide_width / 914400, prs.slide_height / 914400
    issues, warnings, slides_info = [], [], []
    fonts, title_sizes = set(), set()
    for i, slide in enumerate(prs.slides, 1):
        info = {"slide": i, "title": slide_title(slide), "shapes": len(slide.shapes)}
        if not info["title"]:
            issues.append(f"slide {i}: no title/claim")
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        info["notes_chars"] = len(notes)
        if len(notes) < 20:
            warnings.append(f"slide {i}: speaker notes missing or trivial")
        if "Evidence mapping:" in notes and "NONE RECORDED" in notes:
            warnings.append(f"slide {i}: notes say evidence mapping is missing")
        footers = [sh.text_frame.text for sh in slide.shapes
                   if sh.name == "evidence-footer" and sh.has_text_frame]
        if not footers:
            warnings.append(f"slide {i}: no evidence footer")
        elif "none recorded" in footers[0] or footers[0].strip().endswith("—"):
            warnings.append(f"slide {i}: evidence footer is empty")
        for sh in slide.shapes:
            if sh.left is None:
                continue
            x, y = sh.left / 914400, sh.top / 914400
            w = (sh.width or 0) / 914400
            h = (sh.height or 0) / 914400
            if x < -0.02 or y < -0.02 or x + w > W + 0.02 or y + h > H + 0.02:
                issues.append(f"slide {i}: shape '{sh.name}' extends past slide edge "
                              f"({x:.2f},{y:.2f})-({x+w:.2f},{y+h:.2f}) vs {W:.2f}x{H:.2f}")
            ratio = estimate_overflow(sh)
            if ratio is not None and sh.has_text_frame and sh.text_frame.text.strip():
                if ratio > 1.0:
                    issues.append(f"slide {i}: text likely overflows '{sh.name}' "
                                  f"(est. {ratio:.2f}x box height)")
                elif ratio > 0.85:
                    warnings.append(f"slide {i}: text tight in '{sh.name}' (est. {ratio:.2f}x)")
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.name:
                            fonts.add(r.font.name)
                        if sh.name == "claim-title" and r.font.size:
                            title_sizes.add(r.font.size.pt)
                        if (r.font.size and r.font.size.pt < theme["min_body_pt"]
                                and sh.name in ("bullets", "data-table")
                                and not r.text.strip().startswith("[")):  # source tags are small on purpose
                            warnings.append(f"slide {i}: body text {r.font.size.pt}pt "
                                            f"below floor {theme['min_body_pt']}pt")
            if sh.has_table:
                info["table_rows"] = len(sh.table.rows)
                info["table_cols"] = len(sh.table.columns)
        slides_info.append(info)
    if outline:
        spec_slides = outline.get("slides", [])
        if len(spec_slides) != len(slides_info):
            warnings.append(f"slide count {len(slides_info)} != outline {len(spec_slides)}")
        for spec, info in zip(spec_slides, slides_info):
            want = spec.get("claim") or spec.get("title", "")
            if want and want != info["title"]:
                warnings.append(f"slide {info['slide']}: title differs from outline")
            tbl = spec.get("table")
            if tbl:
                slide = prs.slides[info["slide"] - 1]
                cells = []
                for sh in slide.shapes:
                    if sh.has_table:
                        cells = [[c.text for c in row.cells] for row in sh.table.rows]
                want_cells = [[str(c) for c in row] for row in tbl["rows"]]
                if cells != want_cells:
                    issues.append(f"slide {info['slide']}: table cells differ from outline data")
    return {"deck": str(path), "slides": len(slides_info),
            "slide_size_in": [round(W, 3), round(H, 3)],
            "fonts_used": sorted(fonts), "title_sizes_pt": sorted(title_sizes),
            "issues": sorted(set(issues)), "warnings": sorted(set(warnings)),
            "verdict": "PASS" if not issues else "FAIL",
            "per_slide": slides_info}


# -------------------------------------------------------------------- diff
def diff_decks(old_path, new_path) -> dict:
    def snapshot(p):
        prs = Presentation(str(p))
        return [{"slide": i + 1, "title": slide_title(s), "hash": slide_hash(s),
                 "texts": slide_texts(s),
                 "notes": s.notes_slide.notes_text_frame.text.strip()
                 if s.has_notes_slide else ""}
                for i, s in enumerate(prs.slides)]
    old, new = snapshot(old_path), snapshot(new_path)
    old_by_hash = {}
    for s in old:
        old_by_hash.setdefault(s["hash"], []).append(s["slide"])
    changes = []
    unmatched_new = []
    for s in new:
        if s["hash"] in old_by_hash and old_by_hash[s["hash"]]:
            was = old_by_hash[s["hash"]].pop(0)
            if was != s["slide"]:
                changes.append({"type": "moved", "from": was, "to": s["slide"],
                                "title": s["title"]})
        else:
            unmatched_new.append(s)
    remaining_old = [old[n - 1] for v in old_by_hash.values() for n in v]
    for s in unmatched_new:
        match = next((o for o in remaining_old if o["title"] == s["title"] and s["title"]), None)
        if match is None:
            # title itself may have been edited: fall back to same position
            match = next((o for o in remaining_old if o["slide"] == s["slide"]), None)
        if match is not None:
            remaining_old.remove(match)
            changes.append({"type": "modified", "slide": s["slide"],
                            "was_slide": match["slide"], "title": s["title"],
                            "removed_text": [t for t in match["texts"] if t not in s["texts"]],
                            "added_text": [t for t in s["texts"] if t not in match["texts"]],
                            "notes_changed": match["notes"] != s["notes"]})
        else:
            changes.append({"type": "added", "slide": s["slide"], "title": s["title"]})
    for o in remaining_old:
        changes.append({"type": "removed", "slide": o["slide"], "title": o["title"]})
    order = {"modified": 0, "added": 1, "removed": 2, "moved": 3}
    changes.sort(key=lambda c: (c.get("slide", c.get("to", 0)), order[c["type"]]))
    return {"old": str(old_path), "new": str(new_path),
            "old_slides": len(old), "new_slides": len(new), "changes": changes}


def diff_markdown(diff: dict) -> str:
    lines = [f"# Deck change list", "",
             f"- Old: `{diff['old']}` ({diff['old_slides']} slides)",
             f"- New: `{diff['new']}` ({diff['new_slides']} slides)", ""]
    if not diff["changes"]:
        lines.append("No changes detected.")
    for c in diff["changes"]:
        if c["type"] == "modified":
            lines.append(f"## Slide {c['slide']} modified — {c['title']}")
            for t in c["removed_text"]:
                lines.append(f"- removed: {t[:200]}")
            for t in c["added_text"]:
                lines.append(f"- added: {t[:200]}")
            if c["notes_changed"]:
                lines.append("- speaker notes changed")
        elif c["type"] == "moved":
            lines.append(f"- Slide moved {c['from']} → {c['to']}: {c['title']}")
        elif c["type"] == "added":
            lines.append(f"- Slide added at {c['slide']}: {c['title']}")
        else:
            lines.append(f"- Slide removed (was {c['slide']}): {c['title']}")
    return "\n".join(lines) + "\n"


# ----------------------------------------------------------------- preview
def _esc(t):
    return (t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def preview_html(path) -> str:
    """Self-contained HTML preview: one card per slide with title, body text,
    table cells, figure placeholders, evidence footer and notes. This is a
    content preview for inspection, not a pixel render."""
    prs = Presentation(str(path))
    cards = []
    for i, slide in enumerate(prs.slides, 1):
        parts = [f"<h2>{i}. {_esc(slide_title(slide))}</h2>"]
        for sh in slide.shapes:
            if sh.name in ("claim-title", "accent-band", "slide-number"):
                continue
            if sh.has_table:
                rows = "".join("<tr>" + "".join(f"<td>{_esc(c.text)}</td>"
                                                for c in row.cells) + "</tr>"
                               for row in sh.table.rows)
                parts.append(f"<table>{rows}</table>")
            elif sh.has_text_frame and sh.text_frame.text.strip():
                cls = "footer" if sh.name == "evidence-footer" else \
                      "fig" if sh.name == "figure-placeholder" else "body"
                body = "<br>".join(_esc(ln) for ln in sh.text_frame.text.split("\n"))
                parts.append(f'<div class="{cls}">{body}</div>')
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                parts.append('<details><summary>Speaker notes / evidence mapping</summary>'
                             f"<pre>{_esc(notes)}</pre></details>")
        cards.append('<section class="slide">' + "\n".join(parts) + "</section>")
    return ("<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\">"
            f"<title>Deck preview — {_esc(Path(path).name)}</title><style>"
            "body{font-family:system-ui,sans-serif;background:#eef1f5;margin:24px}"
            ".slide{background:#fff;border-radius:10px;padding:20px 26px;margin:0 auto 22px;"
            "max-width:960px;box-shadow:0 2px 10px rgba(0,0,0,.12)}"
            "h2{color:#0f4c81;margin:.1em 0 .5em}.body{white-space:pre-wrap;line-height:1.55}"
            ".footer{color:#5a5a6e;font-size:.85em;margin-top:14px;border-top:1px solid #dde}"
            ".fig{background:#eaf1f8;border:1.5px dashed #0f4c81;border-radius:8px;"
            "padding:14px;text-align:center;white-space:pre-wrap;margin:10px 0}"
            "table{border-collapse:collapse;margin:10px 0}td{border:1px solid #b9c6d4;padding:5px 12px}"
            "pre{white-space:pre-wrap;background:#f6f8fa;padding:10px;border-radius:6px}"
            "</style></head><body>\n" + "\n".join(cards) + "\n</body></html>\n")


def preview_svg(path, cols=3) -> str:
    """Contact-sheet SVG: slide thumbnails with titles (text only, checkable)."""
    prs = Presentation(str(path))
    n = len(prs.slides._sldIdLst)
    rows = math.ceil(n / cols) if n else 1
    tw, th, gap = 400, 225, 16
    W = cols * tw + (cols + 1) * gap
    H = rows * th + (rows + 1) * gap
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
           f'viewBox="0 0 {W} {H}">',
           f'<rect width="{W}" height="{H}" fill="#eef1f5"/>']
    for i, slide in enumerate(prs.slides):
        x = gap + (i % cols) * (tw + gap)
        y = gap + (i // cols) * (th + gap)
        title = slide_title(slide)
        wrapped, cur = [], ""
        for word in title.split():
            if len(cur) + len(word) > 34 and cur:
                wrapped.append(cur); cur = word
            else:
                cur = (cur + " " + word).strip()
        if cur:
            wrapped.append(cur)
        out.append(f'<rect x="{x}" y="{y}" width="{tw}" height="{th}" rx="8" fill="#ffffff"/>')
        out.append(f'<rect x="{x}" y="{y}" width="{tw}" height="7" fill="#0f4c81"/>')
        for j, ln in enumerate(wrapped[:3]):
            out.append(f'<text x="{x+18}" y="{y+42+j*24}" font-family="sans-serif" '
                       f'font-size="17" font-weight="bold" fill="#0f4c81">{_esc(ln)}</text>')
        body = [t for t in slide_texts(slide) if t != title]
        shown = 0
        for t in body:
            for ln in t.split("\n"):
                if shown >= 5 or not ln.strip():
                    continue
                out.append(f'<text x="{x+18}" y="{y+118+shown*20}" font-family="sans-serif" '
                           f'font-size="12.5" fill="#333">{_esc(ln[:58])}</text>')
                shown += 1
        out.append(f'<text x="{x+tw-14}" y="{y+th-12}" text-anchor="end" '
                   f'font-family="sans-serif" font-size="12" fill="#5a5a6e">{i+1} / {n}</text>')
    out.append("</svg>")
    return "\n".join(out) + "\n"


def deck_structure(path) -> dict:
    prs = Presentation(str(path))
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        entry = {"slide": i, "title": slide_title(slide), "hash": slide_hash(slide),
                 "shapes": []}
        for sh in slide.shapes:
            s = {"name": sh.name,
                 "x_in": round((sh.left or 0) / 914400, 2),
                 "y_in": round((sh.top or 0) / 914400, 2),
                 "w_in": round((sh.width or 0) / 914400, 2),
                 "h_in": round((sh.height or 0) / 914400, 2)}
            if sh.has_table:
                s["table"] = [[c.text for c in row.cells] for row in sh.table.rows]
            elif sh.has_text_frame and sh.text_frame.text.strip():
                s["text"] = sh.text_frame.text
            entry["shapes"].append(s)
        entry["notes"] = (slide.notes_slide.notes_text_frame.text.strip()
                          if slide.has_notes_slide else "")
        slides.append(entry)
    return {"deck": str(path), "slides": len(slides), "per_slide": slides}


if __name__ == "__main__":
    raise SystemExit("deckkit is a library; use build_deck.py / edit_deck.py / "
                     "verify_deck.py / preview.py / diff_deck.py")
