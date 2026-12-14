"""outline_to_pptx: structured outline JSON -> polished 16:9 PPTX."""
from __future__ import annotations

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from .common import ensure_output_path, file_result

TEAL = RGBColor(0x0B, 0x35, 0x42)
TEAL_LIGHT = RGBColor(0x0E, 0x7C, 0x8C)
GOLD = RGBColor(0xF0, 0xB8, 0x4B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1A, 0x2B, 0x33)
GREY = RGBColor(0x5A, 0x6D, 0x75)
BG = RGBColor(0xF4, 0xF7, 0xF8)
CARD = RGBColor(0xE8, 0xF1, 0xF3)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _box(slide, x, y, w, h, fill=None, line=None):
    from pptx.enum.shapes import MSO_SHAPE

    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.line.fill.background()
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if line is not None:
        shape.line.color.rgb = line
        shape.line.width = Pt(1)
    shape.shadow.inherit = False
    return shape


def _text(slide, x, y, w, h, text, size=18, bold=False, color=INK,
          align=PP_ALIGN.LEFT, font_name="Calibri"):
    tx = slide.shapes.add_textbox(x, y, w, h)
    tf = tx.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = str(text)
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = align
    return tx


def _header(slide, kicker, title):
    _bg(slide, BG)
    _box(slide, Inches(0), Inches(0), SLIDE_W, Inches(1.35), fill=TEAL)
    _text(slide, Inches(0.7), Inches(0.18), Inches(11.9), Inches(0.35),
          kicker, size=13, bold=True, color=GOLD)
    _text(slide, Inches(0.7), Inches(0.5), Inches(11.9), Inches(0.75),
          title, size=30, bold=True, color=WHITE)


def _footer(slide, idx, total_hint=""):
    _text(slide, Inches(12.1), Inches(7.05), Inches(0.8), Inches(0.3),
          str(idx), size=11, color=GREY, align=PP_ALIGN.RIGHT)


def _bullet_items(section):
    items = []
    for b in section.get("bullets", []) or []:
        if isinstance(b, dict):
            items.append((str(b.get("text", "")), int(b.get("level", 0))))
        else:
            items.append((str(b), 0))
    return [(t, lv) for t, lv in items if t.strip()]


def outline_to_pptx(outline: dict, output_path: str) -> dict:
    """Build a 16:9 deck from a structured outline.

    outline: {title, subtitle?, author?, sections: [{title, bullets?,
              metrics?: [{label, value}], table?: {headers, rows}, notes?}]}
    """
    if not isinstance(outline, dict):
        raise ValueError("outline must be an object")
    title = str(outline.get("title", "")).strip()
    if not title:
        raise ValueError("outline.title is required")
    sections = outline.get("sections") or []
    if not isinstance(sections, list) or not sections:
        raise ValueError("outline.sections must be a non-empty array")
    path = ensure_output_path(output_path, {".pptx"})

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    prs.core_properties.title = title
    if outline.get("author"):
        prs.core_properties.author = str(outline["author"])

    # Cover
    slide = _blank(prs)
    _bg(slide, TEAL)
    _box(slide, Inches(0.9), Inches(1.5), Inches(0.9), Inches(0.09), fill=GOLD)
    _text(slide, Inches(0.9), Inches(1.85), Inches(11.5), Inches(1.9),
          title, size=44, bold=True, color=WHITE)
    if outline.get("subtitle"):
        _text(slide, Inches(0.9), Inches(3.9), Inches(11.5), Inches(0.8),
              outline["subtitle"], size=22, color=RGBColor(0xC7, 0xDE, 0xE4))
    meta = " · ".join(str(x) for x in [outline.get("author"), outline.get("date")] if x)
    if meta:
        _text(slide, Inches(0.9), Inches(6.4), Inches(11.5), Inches(0.4),
              meta, size=15, color=RGBColor(0x9F, 0xC6, 0xD1))

    # Agenda
    if len(sections) > 1:
        slide = _blank(prs)
        _header(slide, "AGENDA", "What we will cover")
        cols = 2
        rows = (len(sections) + cols - 1) // cols
        cw, ch = Inches(5.85), Inches(0.95)
        for i, sec in enumerate(sections):
            x = Inches(0.7) + (i % cols) * Inches(6.1)
            y = Inches(1.75) + (i // cols) * Inches(1.12)
            _box(slide, x, y, cw, ch, fill=WHITE)
            _text(slide, x + Inches(0.3), y + Inches(0.24), Inches(0.9), Inches(0.5),
                  f"{i + 1:02d}", size=20, bold=True, color=TEAL_LIGHT)
            _text(slide, x + Inches(1.2), y + Inches(0.27), Inches(4.4), Inches(0.5),
                  sec.get("title", f"Section {i + 1}"), size=18, bold=True)
        _footer(slide, len(prs.slides.__iter__.__self__._sldIdLst))

    for i, sec in enumerate(sections):
        if not isinstance(sec, dict):
            raise ValueError(f"sections[{i}] must be an object")
        sec_title = str(sec.get("title", f"Section {i + 1}"))
        slide = _blank(prs)
        _header(slide, f"SECTION {i + 1:02d}", sec_title)
        y = Inches(1.75)

        metrics = sec.get("metrics") or []
        if metrics:
            n = min(len(metrics), 4)
            cw = Inches(11.93 / n - 0.25)
            for j, m in enumerate(metrics[:4]):
                x = Inches(0.7) + j * (cw + Inches(0.25))
                _box(slide, x, y, cw, Inches(1.45), fill=WHITE)
                _text(slide, x + Inches(0.25), y + Inches(0.15), cw - Inches(0.5),
                      Inches(0.65), m.get("value", ""), size=30, bold=True,
                      color=TEAL)
                _text(slide, x + Inches(0.25), y + Inches(0.9), cw - Inches(0.5),
                      Inches(0.45), m.get("label", ""), size=14, color=GREY)
            y += Inches(1.75)

        bullets = _bullet_items(sec)
        if bullets:
            tx = slide.shapes.add_textbox(Inches(0.9), y, Inches(11.5),
                                          Inches(6.9) - y)
            tf = tx.text_frame
            tf.word_wrap = True
            for k, (text, level) in enumerate(bullets[:10]):
                p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                p.text = ("•  " if level == 0 else "–  ") + text
                p.level = min(level, 2)
                p.font.size = Pt(20 if level == 0 else 17)
                p.font.color.rgb = INK if level == 0 else GREY
                p.font.name = "Calibri"
                p.space_after = Pt(10)

        table = sec.get("table")
        if isinstance(table, dict) and table.get("headers"):
            headers = [str(h) for h in table["headers"]]
            rows = [[str(c) for c in r] for r in (table.get("rows") or [])][:8]
            tslide = _blank(prs)
            _header(tslide, f"SECTION {i + 1:02d} · DATA", sec_title)
            shape = tslide.shapes.add_table(
                len(rows) + 1, len(headers), Inches(0.7), Inches(1.8),
                Inches(11.93), Inches(0.55 * (len(rows) + 1)))
            tbl = shape.table
            for c, h in enumerate(headers):
                cell = tbl.cell(0, c)
                cell.text = h
                cell.fill.solid()
                cell.fill.fore_color.rgb = TEAL
                for par in cell.text_frame.paragraphs:
                    par.font.size = Pt(15)
                    par.font.bold = True
                    par.font.color.rgb = WHITE
                    par.font.name = "Calibri"
            for r, row in enumerate(rows):
                for c in range(len(headers)):
                    cell = tbl.cell(r + 1, c)
                    cell.text = row[c] if c < len(row) else ""
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = WHITE if r % 2 == 0 else CARD
                    for par in cell.text_frame.paragraphs:
                        par.font.size = Pt(14)
                        par.font.color.rgb = INK
                        par.font.name = "Calibri"

        if sec.get("notes"):
            slide.notes_slide.placeholders[1].text = str(sec["notes"])

    # Closing
    slide = _blank(prs)
    _bg(slide, TEAL)
    _text(slide, Inches(0.9), Inches(2.9), Inches(11.5), Inches(1.0),
          outline.get("closing", "Thank you"), size=40, bold=True, color=WHITE)
    _text(slide, Inches(0.9), Inches(4.1), Inches(11.5), Inches(0.6),
          title, size=18, color=RGBColor(0x9F, 0xC6, 0xD1))

    prs.save(str(path))
    result = file_result(path)
    result.update({"slides": len(prs.slides._sldIdLst), "title": title,
                   "sections": len(sections), "aspect_ratio": "16:9"})
    return result
