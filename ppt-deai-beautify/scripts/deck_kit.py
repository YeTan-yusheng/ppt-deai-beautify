#!/usr/bin/env python3
"""Reusable 16:9 PPTX helper kit for ppt-deai-beautify.

Avoids rewriting OOXML/font/background boilerplate on every deck.
Requires python-pptx (already used when building native PPTX decks).
Never touches slide.notes_slide so no empty notes slides are created.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Iterable, Sequence

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

PALETTES_PATH = Path(__file__).resolve().parent.parent / "assets" / "palettes.json"

SLIDE_W = Emu(12192000)   # 13.333 in
SLIDE_H = Emu(6858000)    # 7.5 in
MARGIN_X = 0.6            # in
MARGIN_TOP = 0.5          # in
MARGIN_BOTTOM = 0.4       # in
GUTTER = 0.2              # in
GRID_COLS = 12
CONTENT_W = 13.333 - 2 * MARGIN_X
COL_W = (CONTENT_W - GUTTER * (GRID_COLS - 1)) / GRID_COLS


def hex_to_rgb(hex_color: str) -> RGBColor:
    s = hex_color.lstrip("#").strip()
    if len(s) != 6:
        raise ValueError(f"Invalid hex color: {hex_color}")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _hex_bare(hex_color: str) -> str:
    return hex_color.lstrip("#").strip().upper()


def load_style(style_id: str) -> dict:
    """Load one style dict (colors + fonts) from assets/palettes.json."""
    data = json.loads(PALETTES_PATH.read_text(encoding="utf-8"))
    for style in data.get("styles", []):
        if style["id"] == style_id or style["name"] == style_id:
            return style
    valid = ", ".join(s["id"] for s in data.get("styles", []))
    raise KeyError(f"Unknown style '{style_id}'. Valid: {valid}")


def new_deck_16x9() -> Presentation:
    """Create a blank 16:9 Presentation (13.333 x 7.5 in)."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def add_blank_slide(prs: Presentation, bg_hex: str | None = None):
    """Append a blank slide and optionally set explicit solid p:bg."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if bg_hex:
        set_solid_bg(slide, bg_hex)
    return slide


def grid_box(start_col: int, span: int, top_in: float, height_in: float):
    """Return (left, top, width, height) in EMU for 1-based 12-column grid."""
    if not (1 <= start_col <= GRID_COLS) or span < 1 or start_col + span - 1 > GRID_COLS:
        raise ValueError(f"Invalid grid range: start={start_col}, span={span}")
    left_in = MARGIN_X + (start_col - 1) * (COL_W + GUTTER)
    width_in = span * COL_W + (span - 1) * GUTTER
    return Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)


def set_solid_bg(slide, hex_color: str) -> None:
    """Set explicit solidFill p:bg with empty effectLst (passes background gate)."""
    cSld = slide._element.find(qn("p:cSld"))
    for old in cSld.findall(qn("p:bg")):
        cSld.remove(old)
    bg = etree.Element(qn("p:bg"))
    bgPr = etree.SubElement(bg, qn("p:bgPr"))
    fill = etree.SubElement(bgPr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", _hex_bare(hex_color))
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.insert(0, bg)


def strip_bg_decor(slide, min_area_ratio: float = 0.25) -> int:
    """Remove large non-text decorative shapes (gradient/alpha/glow/blur/softEdge)."""
    slide_area = float(SLIDE_W) * float(SLIDE_H)
    removed = 0
    for shape in list(slide.shapes):
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue
        if shape.has_chart or shape.has_table:
            continue
        try:
            area_ratio = (float(shape.width) * float(shape.height)) / slide_area
        except Exception:
            continue
        if area_ratio <= min_area_ratio:
            continue
        xml = shape._element
        has_bad = any(
            xml.find(f".//{qn(tag)}") is not None
            for tag in ("a:gradFill", "a:alpha", "a:glow", "a:blur", "a:softEdge", "a:pattFill")
        )
        if has_bad:
            parent = xml.getparent()
            if parent is not None:
                parent.remove(xml)
                removed += 1
    return removed


def _set_font_slots(props_el, latin: str, ea: str) -> None:
    for tag, face in (("a:latin", latin), ("a:ea", ea)):
        el = props_el.find(qn(tag))
        if el is None:
            el = etree.SubElement(props_el, qn(tag))
        el.set("typeface", face)


def set_run_font(
    run,
    latin: str = "Inter",
    ea: str = "思源黑体",
    size_pt: float | None = None,
    color_hex: str | None = None,
    bold: bool = False,
) -> None:
    """Apply both Latin (a:latin) and CJK (a:ea) font slots plus style."""
    run.font.name = latin
    run.font.bold = bold
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if color_hex is not None:
        run.font.color.rgb = hex_to_rgb(color_hex)
    rPr = run._r.get_or_add_rPr()
    _set_font_slots(rPr, latin, ea)


def add_text(
    slide,
    text: str,
    left,
    top,
    width,
    height,
    size_pt: float = 20,
    color_hex: str = "#111111",
    latin: str = "Inter",
    ea: str = "思源黑体",
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.25,
    space_after_pt: float = 0,
):
    """Add a clean editable textbox with CJK/Latin font slots and zero padding."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = valign
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0

    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_after_pt:
            p.space_after = Pt(space_after_pt)
        pPr = p._p.get_or_add_pPr()
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
        _set_font_slots(defRPr, latin, ea)
        run = p.add_run()
        run.text = line
        set_run_font(run, latin=latin, ea=ea, size_pt=size_pt, color_hex=color_hex, bold=bold)
    return box


def add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_hex: str | None = None,
    line_hex: str | None = None,
    line_pt: float = 0.75,
):
    """Add a sharp rectangle without shadow; fill XOR outline."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(fill_hex)
        shape.line.fill.background()
    elif line_hex:
        shape.fill.background()
        shape.line.color.rgb = hex_to_rgb(line_hex)
        shape.line.width = Pt(line_pt)
    else:
        shape.fill.background()
        shape.line.fill.background()
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    etree.SubElement(spPr, qn("a:effectLst"))
    return shape


def add_hairline(
    slide,
    left,
    top,
    length,
    color_hex: str = "#D8D8D4",
    width_pt: float = 0.75,
    vertical: bool = False,
):
    """Draw a crisp horizontal or vertical hairline using a shadowless rectangle."""
    thickness = Pt(width_pt)
    w, h = (thickness, length) if vertical else (length, thickness)
    return add_rect(slide, left, top, w, h, fill_hex=color_hex)


def add_image_masked(
    slide,
    img_path: str | Path,
    left=0,
    top=0,
    width=SLIDE_W,
    height=SLIDE_H,
    mask_hex: str = "#111111",
    mask_alpha: float = 0.75,
):
    """Insert a real photo (as p:pic, never p:bg) with a translucent solid scrim."""
    pic = slide.shapes.add_picture(str(img_path), left, top, width=width, height=height)
    overlay = add_rect(slide, left, top, width, height, fill_hex=mask_hex)
    srgb = overlay.fill.fore_color._xFill.find(qn("a:srgbClr"))
    if srgb is not None:
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", str(int(round(max(0.0, min(1.0, mask_alpha)) * 100000))))
    return pic, overlay


def _set_cell_borders(cell, bottom_hex: str | None = None, bottom_pt: float = 0.75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag))
        if tag == "a:lnB" and bottom_hex:
            ln.set("w", str(int(bottom_pt * 12700)))
            sf = etree.SubElement(ln, qn("a:solidFill"))
            clr = etree.SubElement(sf, qn("a:srgbClr"))
            clr.set("val", _hex_bare(bottom_hex))
        else:
            etree.SubElement(ln, qn("a:noFill"))


def _looks_numeric(val: str) -> bool:
    s = str(val).strip().replace(",", "").replace("%", "").replace("+", "").replace("-", "")
    if not s:
        return False
    try:
        float(s)
        return True
    except ValueError:
        return False


def add_table_clean(
    slide,
    headers: Sequence[str],
    rows: Sequence[Sequence[object]],
    left,
    top,
    width,
    height,
    style: dict,
    header_pt: float = 16,
    body_pt: float = 15,
    col_ratios: Sequence[float] | None = None,
):
    """Add a clean hairline table: text left-aligned, numbers right-aligned."""
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")
    ea = fonts.get("body", "思源黑体")
    n_rows = 1 + len(rows)
    n_cols = len(headers)

    gf = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    table = gf.table
    if col_ratios:
        total = sum(col_ratios)
        for i, r in enumerate(col_ratios):
            table.columns[i].width = int(width * r / total)

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = hex_to_rgb(colors["surface"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.1)
        cell.margin_right = Inches(0.1)
        _set_cell_borders(cell, bottom_hex=colors["ink"], bottom_pt=1.0)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = str(h_text)
        set_run_font(run, latin=latin, ea=ea, size_pt=header_pt, color_hex=colors["ink"], bold=True)

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            s_val = str(val)
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_rgb(colors["bg"])
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.1)
            cell.margin_right = Inches(0.1)
            _set_cell_borders(cell, bottom_hex=colors["hairline"], bottom_pt=0.75)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if _looks_numeric(s_val) else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = s_val
            set_run_font(run, latin=latin, ea=ea, size_pt=body_pt, color_hex=colors["ink"])
    return gf


def add_chart_clean(
    slide,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
    left,
    top,
    width,
    height,
    style: dict,
    chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
    accent_index: int = 0,
    font_pt: float = 13,
    show_data_labels: bool = True,
):
    """Add a flat native chart with one accented series and muted others."""
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")

    data = CategoryChartData()
    data.categories = list(categories)
    for name, values in series:
        data.add_series(name, tuple(values))

    gf = slide.shapes.add_chart(chart_type, left, top, width, height, data)
    chart = gf.chart
    chart.has_title = False
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(font_pt)
        chart.legend.font.name = latin
        chart.legend.font.color.rgb = hex_to_rgb(colors["muted"])

    chart.font.size = Pt(font_pt)
    chart.font.name = latin
    chart.font.color.rgb = hex_to_rgb(colors["ink"])

    for idx, s in enumerate(chart.series):
        is_accent = idx == accent_index
        fill_hex = colors["accent"] if is_accent else colors["hairline"]
        if chart_type in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS):
            s.format.line.color.rgb = hex_to_rgb(fill_hex)
            s.format.line.width = Pt(2.5 if is_accent else 1.5)
        else:
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = hex_to_rgb(fill_hex)
            s.format.line.fill.background()
        if show_data_labels and is_accent:
            s.has_data_labels = True
            s.data_labels.font.size = Pt(max(11, font_pt - 1))
            s.data_labels.font.name = latin
            s.data_labels.font.color.rgb = hex_to_rgb(colors["ink"])

    try:
        plot = chart.plots[0]
        plot.has_data_labels = show_data_labels and len(series) == 1
    except Exception:
        pass

    return gf


def add_source_footer(
    slide,
    text: str,
    style: dict,
    page_no: int | None = None,
):
    """Add unified 11pt source line (left) and optional page number (right)."""
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")
    ea = fonts.get("body", "思源黑体")
    y = Inches(7.5 - MARGIN_BOTTOM - 0.15)
    add_text(
        slide, text,
        Inches(MARGIN_X), y, Inches(CONTENT_W - 1.0), Inches(0.3),
        size_pt=11, color_hex=colors["muted"], latin=latin, ea=ea, line_spacing=1.1,
    )
    if page_no is not None:
        add_text(
            slide, f"{page_no:02d}",
            Inches(MARGIN_X + CONTENT_W - 0.8), y, Inches(0.8), Inches(0.3),
            size_pt=11, color_hex=colors["muted"], latin=latin, ea=ea,
            align=PP_ALIGN.RIGHT, line_spacing=1.1,
        )
