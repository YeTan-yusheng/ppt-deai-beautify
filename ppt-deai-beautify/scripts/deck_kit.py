#!/usr/bin/env python3
"""Reusable 16:9 PPTX layout & micro-typography engine (v2) for ppt-deai-beautify.

Key upgrades over v1:
- CJK/Latin font metrics & wrapping estimator (no blind Y-coordinate guessing).
- Flow layout primitives: VStack, split_columns, optical_center_y, fit_pill.
- Inline rich-text runs (**bold ink**, `mono accent`, *muted*), eyebrow kicker
  with OOXML letter-spacing (spc), and true hanging indent (marL/indent).
- Semantic shape roles (cNvPr/@descr = "role:<name>") for audit_deck v2.
- 6 consulting/editorial composite components: add_slide_header,
  add_chart_refline / add_chart_callout, add_big_number_block,
  add_quadrant_matrix, add_process_track, add_pull_quote.

Requires only python-pptx (standard library + lxml). Never touches slide.notes_slide.
"""

from __future__ import annotations

import json
import math
import re
from pathlib import Path
from typing import Sequence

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
SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.5
MARGIN_X = 0.6            # in
MARGIN_TOP = 0.5          # in
MARGIN_BOTTOM = 0.4       # in
GUTTER = 0.2              # in
GRID_COLS = 12
CONTENT_W = SLIDE_W_IN - 2 * MARGIN_X
COL_W = (CONTENT_W - GUTTER * (GRID_COLS - 1)) / GRID_COLS


# ---------------------------------------------------------------------------
# Color, style & semantic role helpers
# ---------------------------------------------------------------------------

def hex_to_rgb(hex_color: str) -> RGBColor:
    s = hex_color.lstrip("#").strip()
    if len(s) != 6:
        raise ValueError(f"Invalid hex color: {hex_color}")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _hex_bare(hex_color: str) -> str:
    return hex_color.lstrip("#").strip().upper()


def _blend_hex(hex_a: str, hex_b: str, weight_a: float = 0.12) -> str:
    """Blend hex_a over hex_b with weight_a (0..1) to produce soft flat tints."""
    a = _hex_bare(hex_a)
    b = _hex_bare(hex_b)
    r = int(round(int(a[0:2], 16) * weight_a + int(b[0:2], 16) * (1 - weight_a)))
    g = int(round(int(a[2:4], 16) * weight_a + int(b[2:4], 16) * (1 - weight_a)))
    bl = int(round(int(a[4:6], 16) * weight_a + int(b[4:6], 16) * (1 - weight_a)))
    return f"#{r:02X}{g:02X}{bl:02X}"


def set_role(shape, role: str | None) -> None:
    """Tag a shape with semantic role metadata for audit_deck v2."""
    if not role:
        return
    cNvPr = shape._element.find(f".//{qn('p:cNvPr')}")
    if cNvPr is not None:
        cNvPr.set("descr", f"role:{role}")


_INSTALLED_FONTS_CACHE: set[str] | None = None


def get_installed_fonts() -> set[str]:
    """Return installed font family names (Windows GDI/PowerShell cached)."""
    global _INSTALLED_FONTS_CACHE
    if _INSTALLED_FONTS_CACHE is not None:
        return _INSTALLED_FONTS_CACHE
    found: set[str] = set()
    try:
        import sys
        import subprocess
        if sys.platform == "win32":
            out = subprocess.check_output(
                ["powershell", "-NoProfile", "-Command",
                 "Add-Type -AssemblyName System.Drawing; (New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }"],
                text=True, encoding="utf-8", errors="ignore", timeout=8,
            )
            found = {line.strip() for line in out.splitlines() if line.strip()}
    except Exception:
        pass
    _INSTALLED_FONTS_CACHE = found
    return found


def resolve_font(preferred: str | None, fallbacks: Sequence[str], default: str) -> str:
    """Pick preferred font if installed locally, otherwise first installed fallback."""
    installed = get_installed_fonts()
    if not installed:
        return preferred or default
    lower_map = {name.lower(): name for name in installed}
    for cand in [preferred, *fallbacks]:
        if cand and cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return preferred or default


def load_style(style_id: str) -> dict:
    """Load one style dict (colors + fonts) from assets/palettes.json with local font resolution."""
    data = json.loads(PALETTES_PATH.read_text(encoding="utf-8"))
    for style in data.get("styles", []):
        if style["id"] == style_id or style["name"] == style_id:
            s = json.loads(json.dumps(style))
            f = s.get("fonts", {})
            f["display"] = resolve_font(
                f.get("display"),
                ("Noto Serif SC", "STZhongsong", "Noto Sans SC", "MiSans", "STSong"),
                "Noto Serif SC",
            )
            f["body"] = resolve_font(
                f.get("body"),
                ("Noto Sans SC", "MiSans", "Noto Serif SC", "STSong"),
                "Noto Sans SC",
            )
            f["latin"] = resolve_font(
                f.get("latin"),
                ("Georgia", "Segoe UI", "Bahnschrift", "Calibri"),
                "Segoe UI",
            )
            f["latin_display"] = resolve_font(
                f.get("latin_display") or f.get("latin"),
                ("Georgia", "Palatino Linotype", "Bahnschrift", "Segoe UI"),
                f["latin"],
            )
            f["mono"] = resolve_font(
                f.get("mono"),
                ("Cascadia Mono", "Consolas"),
                "Consolas",
            )
            s["fonts"] = f
            return s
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


def grid_span_in(start_col: int, span: int) -> tuple[float, float]:
    """Return (left_in, width_in) in inches for 1-based 12-column grid."""
    if not (1 <= start_col <= GRID_COLS) or span < 1 or start_col + span - 1 > GRID_COLS:
        raise ValueError(f"Invalid grid range: start={start_col}, span={span}")
    left_in = MARGIN_X + (start_col - 1) * (COL_W + GUTTER)
    width_in = span * COL_W + (span - 1) * GUTTER
    return left_in, width_in


def split_columns(
    ratios: Sequence[float],
    left_in: float = MARGIN_X,
    total_width_in: float = CONTENT_W,
    gap_in: float = 0.35,
) -> list[tuple[float, float]]:
    """Split a horizontal span by ratios into [(col_left_in, col_width_in), ...]."""
    n = len(ratios)
    if n == 0:
        return []
    usable = total_width_in - gap_in * (n - 1)
    total_r = sum(ratios)
    cols: list[tuple[float, float]] = []
    x = left_in
    for r in ratios:
        w = usable * (r / total_r)
        cols.append((x, w))
        x += w + gap_in
    return cols


# ---------------------------------------------------------------------------
# Font metrics & auto-layout helpers
# ---------------------------------------------------------------------------

_INLINE_TOKEN_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*)")


def strip_rich_markup(text: str) -> str:
    """Remove lightweight inline markup (**, `, *) for accurate measuring."""
    return re.sub(r"\*\*([^*]+)\*\*|`([^`]+)`|\*([^*]+)\*", lambda m: m.group(1) or m.group(2) or m.group(3), text)


def _char_width_em(ch: str) -> float:
    code = ord(ch)
    if 0x4E00 <= code <= 0x9FFF or 0x3000 <= code <= 0x303F or 0xFF00 <= code <= 0xFFEF:
        return 1.02  # CJK ideograph / full-width punctuation
    if ch in " ilI1.,:;!'|()[]":
        return 0.32
    if ch.isupper():
        return 0.64
    if ch.isdigit():
        return 0.56
    if ch in "mMwW%":
        return 0.80
    return 0.53


def measure_text_width_in(text: str, size_pt: float, tracking_pt: float = 0.0) -> float:
    """Estimate single-line rendered width in inches."""
    plain = strip_rich_markup(text)
    if not plain:
        return 0.0
    em_sum = sum(_char_width_em(ch) for ch in plain)
    width_pt = em_sum * size_pt + max(0, len(plain) - 1) * tracking_pt
    return width_pt / 72.0


def measure_text_lines(
    text: str,
    width_in: float,
    size_pt: float,
    line_spacing: float = 1.25,
    space_after_pt: float = 0.0,
    tracking_pt: float = 0.0,
    hanging_indent_in: float = 0.0,
) -> tuple[int, float, int]:
    """Estimate (total_lines, total_height_in, min_last_line_chars).

    Uses conservative 0.96 safety factor on width so wrapped text does not clip.
    """
    usable_in = max(0.3, width_in - hanging_indent_in) * 0.96
    paragraphs = text.split("\n")
    total_lines = 0
    min_last = 999
    for para in paragraphs:
        plain = strip_rich_markup(para).strip()
        if not plain:
            total_lines += 1
            continue
        cur_w = 0.0
        cur_chars = 0
        lines_in_p = 1
        for ch in plain:
            cw = (_char_width_em(ch) * size_pt + tracking_pt) / 72.0
            if cur_w + cw > usable_in and cur_chars > 0:
                lines_in_p += 1
                cur_w = cw
                cur_chars = 1
            else:
                cur_w += cw
                cur_chars += 1
        total_lines += lines_in_p
        if lines_in_p >= 2:
            min_last = min(min_last, cur_chars)
    height_pt = total_lines * size_pt * line_spacing + max(0, len(paragraphs) - 1) * space_after_pt
    # Conservative cushion prevents PowerPoint tight-box clipping & OVERFLOW_RISK
    return total_lines, (height_pt / 72.0) * 1.12 + 0.06, (0 if min_last == 999 else min_last)


def optical_center_y(
    content_height_in: float,
    top_bound_in: float = 1.5,
    bottom_bound_in: float = 6.8,
    upper_ratio: float = 0.42,
) -> float:
    """Place content inside vertical bounds at a 42:58 optical center."""
    free = max(0.0, (bottom_bound_in - top_bound_in) - content_height_in)
    return top_bound_in + free * upper_ratio


class VStack:
    """Simple vertical flow container that tracks cursor_y automatically."""

    def __init__(
        self,
        slide,
        left_in: float,
        width_in: float,
        start_y_in: float = MARGIN_TOP,
        gap_in: float = 0.16,
        style: dict | None = None,
    ):
        self.slide = slide
        self.left_in = left_in
        self.width_in = width_in
        self.y = start_y_in
        self.gap = gap_in
        self.style = style

    def spacer(self, height_in: float) -> "VStack":
        self.y += height_in
        return self

    def add_eyebrow(self, text: str, color_hex: str | None = None, size_pt: float = 11.0, gap_after: float = 0.08):
        if not self.style:
            raise ValueError("VStack requires style for add_eyebrow")
        h = size_pt * 1.35 / 72.0 + 0.03
        add_eyebrow(
            self.slide, text,
            Inches(self.left_in), Inches(self.y), Inches(self.width_in),
            style=self.style, color_hex=color_hex, size_pt=size_pt,
        )
        self.y += h + gap_after
        return self

    def add_text(
        self,
        text: str,
        size_pt: float = 20,
        color_hex: str | None = None,
        bold: bool = False,
        display: bool = False,
        line_spacing: float = 1.28,
        space_after_pt: float = 0,
        role: str = "body",
        gap_after: float | None = None,
    ):
        colors = self.style["colors"] if self.style else {"ink": "#111111"}
        fonts = self.style["fonts"] if self.style else {"latin": "Inter", "body": "思源黑体", "display": "思源黑体"}
        ea = fonts["display"] if display else fonts["body"]
        _, h, _ = measure_text_lines(text, self.width_in, size_pt, line_spacing, space_after_pt)
        add_text(
            self.slide, text,
            Inches(self.left_in), Inches(self.y), Inches(self.width_in), Inches(h),
            size_pt=size_pt, color_hex=color_hex or colors["ink"],
            latin=fonts["latin"], ea=ea, bold=bold,
            line_spacing=line_spacing, space_after_pt=space_after_pt, role=role,
        )
        self.y += h + (self.gap if gap_after is None else gap_after)
        return self

    def add_rich_text(
        self,
        markup: str,
        size_pt: float = 19,
        line_spacing: float = 1.35,
        space_after_pt: float = 10,
        hanging_indent_in: float = 0.0,
        role: str = "body",
        gap_after: float | None = None,
    ):
        if not self.style:
            raise ValueError("VStack requires style for add_rich_text")
        _, h, _ = measure_text_lines(
            markup, self.width_in, size_pt, line_spacing, space_after_pt,
            hanging_indent_in=hanging_indent_in,
        )
        add_rich_text(
            self.slide, markup,
            Inches(self.left_in), Inches(self.y), Inches(self.width_in), Inches(h),
            style=self.style, size_pt=size_pt, line_spacing=line_spacing,
            space_after_pt=space_after_pt, hanging_indent_in=hanging_indent_in, role=role,
        )
        self.y += h + (self.gap if gap_after is None else gap_after)
        return self

    def add_hairline(self, color_hex: str | None = None, width_pt: float = 0.75, gap_after: float | None = None):
        clr = color_hex or (self.style["colors"]["hairline"] if self.style else "#D8D8D4")
        add_hairline(self.slide, Inches(self.left_in), Inches(self.y), Inches(self.width_in), color_hex=clr, width_pt=width_pt)
        self.y += (width_pt / 72.0) + (self.gap if gap_after is None else gap_after)
        return self


# ---------------------------------------------------------------------------
# Background & basic primitives
# ---------------------------------------------------------------------------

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
    tracking_pt: float | None = None,
) -> None:
    """Apply both Latin (a:latin) and CJK (a:ea) font slots, style, and optional tracking."""
    run.font.name = latin
    run.font.bold = bold
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if color_hex is not None:
        run.font.color.rgb = hex_to_rgb(color_hex)
    rPr = run._r.get_or_add_rPr()
    _set_font_slots(rPr, latin, ea)
    if tracking_pt is not None:
        # OOXML spc is hundredths of a point
        rPr.set("spc", str(int(round(tracking_pt * 100))))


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
    tracking_pt: float | None = None,
    role: str | None = None,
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
        set_run_font(
            run, latin=latin, ea=ea, size_pt=size_pt,
            color_hex=color_hex, bold=bold, tracking_pt=tracking_pt,
        )
    set_role(box, role)
    return box


def add_eyebrow(
    slide,
    text: str,
    left,
    top,
    width,
    style: dict,
    color_hex: str | None = None,
    size_pt: float = 11.5,
    tracking_pt: float = 1.8,
    align=PP_ALIGN.LEFT,
):
    """Add an uppercase-tracked eyebrow kicker above a slide title or block."""
    colors = style["colors"]
    fonts = style["fonts"]
    h = Pt(size_pt * 1.4 + 2)
    return add_text(
        slide, text.upper(), left, top, width, h,
        size_pt=size_pt, color_hex=color_hex or colors["accent"],
        latin=fonts.get("latin", "Inter"), ea=fonts.get("body", "思源黑体"),
        bold=True, align=align, line_spacing=1.1,
        tracking_pt=tracking_pt, role="eyebrow",
    )


def add_rich_text(
    slide,
    markup: str,
    left,
    top,
    width,
    height,
    style: dict,
    size_pt: float = 19,
    color_hex: str | None = None,
    muted_hex: str | None = None,
    accent_hex: str | None = None,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.35,
    space_after_pt: float = 10,
    hanging_indent_in: float = 0.0,
    role: str = "body",
):
    """Render inline rich runs inside one native editable textbox.

    Supports:
    - **bold anchor** -> ink color, Bold
    - `metric`        -> JetBrains Mono (if installed), accent color, 1.06x size
    - *muted note*    -> muted color, Regular
    """
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")
    ea = fonts.get("body", "思源黑体")
    mono = fonts.get("mono") or "JetBrains Mono"
    base_clr = color_hex or colors["ink"]
    mut_clr = muted_hex or colors["muted"]
    acc_clr = accent_hex or colors["accent"]

    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = valign
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0

    for idx, para_text in enumerate(markup.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_after_pt:
            p.space_after = Pt(space_after_pt)
        pPr = p._p.get_or_add_pPr()
        if hanging_indent_in > 0:
            emu = int(round(hanging_indent_in * 914400))
            pPr.set("marL", str(emu))
            pPr.set("indent", str(-emu))
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
        _set_font_slots(defRPr, latin, ea)

        tokens = _INLINE_TOKEN_RE.split(para_text)
        for tok in tokens:
            if not tok:
                continue
            run = p.add_run()
            if tok.startswith("**") and tok.endswith("**"):
                run.text = tok[2:-2]
                set_run_font(run, latin=latin, ea=ea, size_pt=size_pt, color_hex=base_clr, bold=True)
            elif tok.startswith("`") and tok.endswith("`"):
                run.text = tok[1:-1]
                set_run_font(
                    run, latin=mono, ea=ea,
                    size_pt=round(size_pt * 1.06, 1),
                    color_hex=acc_clr, bold=True,
                )
            elif tok.startswith("*") and tok.endswith("*"):
                run.text = tok[1:-1]
                set_run_font(run, latin=latin, ea=ea, size_pt=size_pt, color_hex=mut_clr, bold=False)
            else:
                run.text = tok
                set_run_font(run, latin=latin, ea=ea, size_pt=size_pt, color_hex=base_clr, bold=False)

    set_role(box, role)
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
    role: str | None = None,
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
    set_role(shape, role)
    return shape


def add_hairline(
    slide,
    left,
    top,
    length,
    color_hex: str = "#D8D8D4",
    width_pt: float = 0.75,
    vertical: bool = False,
    role: str = "chrome",
):
    """Draw a crisp horizontal or vertical hairline using a shadowless rectangle."""
    thickness = Pt(width_pt)
    w, h = (thickness, length) if vertical else (length, thickness)
    return add_rect(slide, left, top, w, h, fill_hex=color_hex, role=role)


def fit_pill(
    slide,
    text: str,
    left_in: float,
    top_in: float,
    style: dict,
    bg_hex: str | None = None,
    text_hex: str | None = None,
    size_pt: float = 11.5,
    bold: bool = True,
    pad_x_in: float = 0.14,
    height_in: float = 0.30,
    role: str = "meta",
) -> float:
    """Draw a sharp tag/badge tightly sized to measured text width. Returns width_in."""
    colors = style["colors"]
    fonts = style["fonts"]
    tw = measure_text_width_in(text, size_pt, tracking_pt=0.4)
    w_in = max(0.48, tw + 2 * pad_x_in)
    fill = bg_hex or _blend_hex(colors["accent"], colors["bg"], 0.13)
    fg = text_hex or colors["accent"]
    add_rect(slide, Inches(left_in), Inches(top_in), Inches(w_in), Inches(height_in), fill_hex=fill, role=role)
    add_text(
        slide, text,
        Inches(left_in), Inches(top_in), Inches(w_in), Inches(height_in),
        size_pt=size_pt, color_hex=fg,
        latin=fonts.get("latin", "Inter"), ea=fonts.get("body", "思源黑体"),
        bold=bold, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.0, tracking_pt=0.4, role=role,
    )
    return w_in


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
    overlay = add_rect(slide, left, top, width, height, fill_hex=mask_hex, role="chrome")
    srgb = overlay.fill.fore_color._xFill.find(qn("a:srgbClr"))
    if srgb is not None:
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", str(int(round(max(0.0, min(1.0, mask_alpha)) * 100000))))
    return pic, overlay


# ---------------------------------------------------------------------------
# Deck chrome & 6 high-craft composite components
# ---------------------------------------------------------------------------

def add_slide_header(
    slide,
    title: str,
    style: dict,
    eyebrow: str | None = None,
    lead_in: str | None = None,
    section_tracker: Sequence[str] | None = None,
    active_section: int | None = None,
    title_pt: float = 36,
    divider: bool = True,
    variant: str = "classic",
) -> float:
    """Render header chrome with layout variants to prevent cross-deck sameness.

    variant:
      - "classic": eyebrow + title + top-right tracker + bottom hairline (default)
      - "minimal": generous whitespace, NO bottom hairline, lighter eyebrow
      - "accent_bar": 3.5pt vertical accent bar left of title, NO bottom hairline
    Returns exact body_top_in so callers never guess Y coordinates.
    """
    colors = style["colors"]
    fonts = style["fonts"]
    y = MARGIN_TOP

    if section_tracker:
        tx = SLIDE_W_IN - MARGIN_X
        for idx in range(len(section_tracker) - 1, -1, -1):
            label = section_tracker[idx]
            lw = measure_text_width_in(label, 10.5, tracking_pt=0.6) + 0.14
            tx -= lw
            is_active = (idx == active_section)
            add_text(
                slide, label,
                Inches(tx), Inches(y - 0.02), Inches(lw), Inches(0.26),
                size_pt=10.5, color_hex=colors["accent"] if is_active else colors["muted"],
                latin=fonts["latin"], ea=fonts["body"],
                bold=is_active, align=PP_ALIGN.RIGHT, tracking_pt=0.6, role="meta",
            )
            if idx > 0:
                tx -= 0.16
                add_text(
                    slide, "·",
                    Inches(tx), Inches(y - 0.02), Inches(0.16), Inches(0.26),
                    size_pt=10.5, color_hex=colors["muted"],
                    latin=fonts["latin"], ea=fonts["body"],
                    align=PP_ALIGN.CENTER, role="meta",
                )

    title_x = MARGIN_X + (0.24 if variant == "accent_bar" else 0.0)
    title_w = CONTENT_W - (0.24 if variant == "accent_bar" else 0.0) - (2.6 if section_tracker and not eyebrow else 0.0)
    block_start_y = y
    if eyebrow:
        add_eyebrow(
            slide, eyebrow, Inches(title_x), Inches(y), Inches(8.0), style=style,
            color_hex=colors["muted"] if variant == "minimal" else colors["accent"], size_pt=11.0,
        )
        y += 0.28

    _, th, _ = measure_text_lines(title, title_w, title_pt, line_spacing=1.15)
    add_text(
        slide, title,
        Inches(title_x), Inches(y), Inches(title_w), Inches(th),
        size_pt=title_pt, color_hex=colors["ink"],
        latin=fonts.get("latin_display", fonts["latin"]), ea=fonts["display"],
        bold=True, line_spacing=1.15, role="title",
    )
    y += th + 0.06

    if lead_in:
        _, lh, _ = measure_text_lines(lead_in, title_w - 0.8, 15.0, line_spacing=1.3)
        add_text(
            slide, lead_in,
            Inches(title_x), Inches(y), Inches(title_w - 0.8), Inches(lh),
            size_pt=15.0, color_hex=colors["muted"],
            latin=fonts["latin"], ea=fonts["body"],
            line_spacing=1.3, role="caption",
        )
        y += lh + 0.08

    if variant == "accent_bar":
        add_rect(
            slide, Inches(MARGIN_X), Inches(block_start_y + 0.04),
            Pt(3.5), Inches(max(0.55, y - block_start_y - 0.08)),
            fill_hex=colors["accent"], role="chrome",
        )
        y += 0.20
    elif variant == "minimal":
        y += 0.26
    elif divider:
        add_hairline(slide, Inches(MARGIN_X), Inches(y), Inches(CONTENT_W), color_hex=colors["hairline"], width_pt=0.75)
        y += 0.22
    else:
        y += 0.16
    return y


def add_chart_refline(
    slide,
    left_in: float,
    top_in: float,
    length_in: float,
    label: str,
    style: dict,
    vertical: bool = False,
    color_hex: str | None = None,
) -> None:
    """Draw a dashed target/average reference line with a compact annotation label."""
    colors = style["colors"]
    fonts = style["fonts"]
    clr = color_hex or colors["accent"]
    x2 = left_in if vertical else left_in + length_in
    y2 = top_in + length_in if vertical else top_in
    line = slide.shapes.add_connector(1, Inches(left_in), Inches(top_in), Inches(x2), Inches(y2))
    line.line.color.rgb = hex_to_rgb(clr)
    line.line.width = Pt(1.25)
    ln = line.line._get_or_add_ln()
    prst = etree.SubElement(ln, qn("a:prstDash"))
    prst.set("val", "dash")
    set_role(line, "annotation")

    lw = max(0.9, measure_text_width_in(label, 11.5) + 0.12)
    lx = left_in + 0.06 if vertical else x2 - lw
    ly = top_in - 0.02 if vertical else top_in - 0.25
    add_text(
        slide, label,
        Inches(lx), Inches(ly), Inches(lw), Inches(0.24),
        size_pt=11.5, color_hex=clr,
        latin=fonts["latin"], ea=fonts["body"],
        bold=True, align=PP_ALIGN.LEFT if vertical else PP_ALIGN.RIGHT,
        role="annotation",
    )


def add_chart_callout(
    slide,
    text: str,
    left_in: float,
    top_in: float,
    style: dict,
    width_in: float = 2.4,
    accent: bool = True,
) -> float:
    """Add a flat editorial callout badge next to a chart peak or inflection point."""
    colors = style["colors"]
    bar_clr = colors["accent"] if accent else colors["ink"]
    bg_clr = _blend_hex(bar_clr, colors["bg"], 0.08)
    _, th, _ = measure_text_lines(text, width_in - 0.22, 12.5, line_spacing=1.28)
    h_in = max(0.46, th + 0.14)
    add_rect(slide, Inches(left_in), Inches(top_in), Inches(width_in), Inches(h_in), fill_hex=bg_clr, role="annotation")
    add_rect(slide, Inches(left_in), Inches(top_in), Pt(2.5), Inches(h_in), fill_hex=bar_clr, role="annotation")
    add_rich_text(
        slide, text,
        Inches(left_in + 0.14), Inches(top_in + 0.06),
        Inches(width_in - 0.20), Inches(h_in - 0.10),
        style=style, size_pt=12.5, line_spacing=1.25, space_after_pt=2,
        valign=MSO_ANCHOR.MIDDLE, role="annotation",
    )
    return h_in


def add_big_number_block(
    slide,
    value: str,
    label: str,
    style: dict,
    left_in: float,
    top_in: float,
    width_in: float,
    delta: str | None = None,
    context_items: Sequence[str] | None = None,
    value_pt: float = 76,
) -> float:
    """Render a hero KPI block: huge mono metric + label + delta pill + attribution lines."""
    colors = style["colors"]
    fonts = style["fonts"]
    y = top_in
    mono = fonts.get("mono") or fonts["latin"]

    vh = value_pt * 1.08 / 72.0
    add_text(
        slide, value,
        Inches(left_in), Inches(y), Inches(width_in), Inches(vh),
        size_pt=value_pt, color_hex=colors["accent"],
        latin=mono, ea=fonts["display"], bold=True, line_spacing=1.0, role="hero",
    )
    y += vh + 0.04

    if delta:
        fit_pill(slide, delta, left_in, y, style=style, size_pt=11.5, height_in=0.28)
        y += 0.36

    _, lh, _ = measure_text_lines(label, width_in, 16.5, line_spacing=1.28)
    add_text(
        slide, label,
        Inches(left_in), Inches(y), Inches(width_in), Inches(lh),
        size_pt=16.5, color_hex=colors["ink"],
        latin=fonts["latin"], ea=fonts["body"], bold=True, line_spacing=1.28, role="caption",
    )
    y += lh + 0.12

    if context_items:
        add_hairline(slide, Inches(left_in), Inches(y), Inches(width_in), color_hex=colors["hairline"], width_pt=0.75)
        y += 0.12
        body = "\n".join(context_items)
        _, ch, _ = measure_text_lines(body, width_in, 14.5, line_spacing=1.35, space_after_pt=6)
        add_rich_text(
            slide, body,
            Inches(left_in), Inches(y), Inches(width_in), Inches(ch),
            style=style, size_pt=14.5, color_hex=colors["muted"],
            line_spacing=1.35, space_after_pt=6, role="caption",
        )
        y += ch
    return y - top_in


def add_quadrant_matrix(
    slide,
    x_labels: tuple[str, str],
    y_labels: tuple[str, str],
    quadrants: Sequence[tuple[str, str]],
    style: dict,
    left_in: float,
    top_in: float,
    width_in: float = 6.8,
    height_in: float = 4.4,
    highlight_idx: int = 1,
) -> None:
    """Draw a 2x2 strategic matrix (order: TL=0, TR=1, BL=2, BR=3) with 1 tinted highlight."""
    colors = style["colors"]
    fonts = style["fonts"]
    pad_l = 1.18
    pad_b = 0.44
    mw = width_in - pad_l
    mh = height_in - pad_b
    mx = left_in + pad_l
    my = top_in
    qw = mw / 2.0
    qh = mh / 2.0

    # Axis lines
    add_hairline(slide, Inches(mx), Inches(my + mh / 2), Inches(mw), color_hex=colors["ink"], width_pt=1.0)
    add_hairline(slide, Inches(mx + mw / 2), Inches(my), Inches(mh), color_hex=colors["ink"], width_pt=1.0, vertical=True)

    # Quadrant cells
    coords = [
        (mx, my),
        (mx + qw, my),
        (mx, my + qh),
        (mx + qw, my + qh),
    ]
    hi_fill = _blend_hex(colors["accent"], colors["bg"], 0.10)
    for idx, ((qx, qy), (q_title, q_desc)) in enumerate(zip(coords, quadrants)):
        is_hi = idx == highlight_idx
        inner_pad = 0.10
        cell_x = qx + inner_pad
        cell_y = qy + inner_pad
        cell_w = qw - 2 * inner_pad
        cell_h = qh - 2 * inner_pad
        if is_hi:
            add_rect(slide, Inches(cell_x), Inches(cell_y), Inches(cell_w), Inches(cell_h), fill_hex=hi_fill, role="chrome")
            add_rect(slide, Inches(cell_x), Inches(cell_y), Inches(cell_w), Pt(2.5), fill_hex=colors["accent"], role="chrome")
        add_text(
            slide, q_title,
            Inches(cell_x + 0.12), Inches(cell_y + 0.18), Inches(cell_w - 0.24), Inches(0.36),
            size_pt=17.5 if is_hi else 16.0,
            color_hex=colors["accent"] if is_hi else colors["ink"],
            latin=fonts["latin"], ea=fonts["display"], bold=True, role="caption",
        )
        add_text(
            slide, q_desc,
            Inches(cell_x + 0.12), Inches(cell_y + 0.58), Inches(cell_w - 0.24), Inches(cell_h - 0.72),
            size_pt=13.5, color_hex=colors["ink"] if is_hi else colors["muted"],
            latin=fonts["latin"], ea=fonts["body"], line_spacing=1.32, role="caption",
        )

    # Axis labels
    add_text(slide, x_labels[0], Inches(mx), Inches(my + mh + 0.08), Inches(qw), Inches(0.28),
             size_pt=12, color_hex=colors["muted"], latin=fonts["latin"], ea=fonts["body"], bold=True, role="meta")
    add_text(slide, x_labels[1], Inches(mx + qw), Inches(my + mh + 0.08), Inches(qw), Inches(0.28),
             size_pt=12, color_hex=colors["muted"], latin=fonts["latin"], ea=fonts["body"], bold=True,
             align=PP_ALIGN.RIGHT, role="meta")
    add_text(slide, y_labels[1], Inches(left_in), Inches(my + 0.1), Inches(pad_l - 0.12), Inches(0.5),
             size_pt=12, color_hex=colors["muted"], latin=fonts["latin"], ea=fonts["body"], bold=True,
             align=PP_ALIGN.RIGHT, role="meta")
    add_text(slide, y_labels[0], Inches(left_in), Inches(my + mh - 0.45), Inches(pad_l - 0.12), Inches(0.45),
             size_pt=12, color_hex=colors["muted"], latin=fonts["latin"], ea=fonts["body"], bold=True,
             align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.BOTTOM, role="meta")


def add_process_track(
    slide,
    steps: Sequence[tuple[str, str, str]],
    style: dict,
    left_in: float,
    top_in: float,
    width_in: float,
    active_idx: int | None = None,
) -> None:
    """Render horizontal milestone track: (phase_code, verb_title, deliverable_text)."""
    colors = style["colors"]
    fonts = style["fonts"]
    n = len(steps)
    if n == 0:
        return
    cols = split_columns([1] * n, left_in=left_in, total_width_in=width_in, gap_in=0.28)
    line_y = top_in + 0.22
    add_hairline(slide, Inches(left_in), Inches(line_y), Inches(width_in), color_hex=colors["hairline"], width_pt=1.25)

    for idx, ((cx, cw), (code, verb_title, desc)) in enumerate(zip(cols, steps)):
        is_hi = idx == active_idx
        dot_clr = colors["accent"] if is_hi else colors["ink"]
        # Node dot on track
        dot_sz = 0.16
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx), Inches(line_y - dot_sz / 2), Inches(dot_sz), Inches(dot_sz),
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = hex_to_rgb(dot_clr)
        dot.line.fill.background()
        dot.shadow.inherit = False
        set_role(dot, "chrome")

        # Phase code above track line (never crossed by horizontal baseline)
        add_eyebrow(
            slide, code, Inches(cx), Inches(line_y - 0.36), Inches(cw),
            style=style, color_hex=colors["accent"] if is_hi else colors["muted"], size_pt=11.0,
        )
        # Step verb title
        add_text(
            slide, verb_title,
            Inches(cx), Inches(line_y + 0.30), Inches(cw), Inches(0.42),
            size_pt=20.0, color_hex=colors["accent"] if is_hi else colors["ink"],
            latin=fonts["latin"], ea=fonts["display"], bold=True, role="caption",
        )
        # Description
        _, dh, _ = measure_text_lines(desc, cw, 15.0, line_spacing=1.35)
        add_rich_text(
            slide, desc,
            Inches(cx), Inches(line_y + 0.78), Inches(cw), Inches(dh),
            style=style, size_pt=15.0, color_hex=colors["muted"],
            line_spacing=1.35, space_after_pt=4, role="caption",
        )


def add_pull_quote(
    slide,
    quote: str,
    attribution: str,
    style: dict,
    left_in: float,
    top_in: float,
    width_in: float,
    quote_pt: float = 28,
) -> float:
    """Editorial pull-quote block with left 3pt accent bar and source attribution."""
    colors = style["colors"]
    fonts = style["fonts"]
    text_w = width_in - 0.32
    _, qh, _ = measure_text_lines(quote, text_w, quote_pt, line_spacing=1.35)
    total_h = qh + 0.44
    add_rect(slide, Inches(left_in), Inches(top_in), Pt(3.0), Inches(total_h), fill_hex=colors["accent"], role="chrome")
    add_text(
        slide, quote,
        Inches(left_in + 0.28), Inches(top_in + 0.02), Inches(text_w), Inches(qh),
        size_pt=quote_pt, color_hex=colors["ink"],
        latin=fonts["latin"], ea=fonts["display"], bold=True, line_spacing=1.35, role="body",
    )
    add_text(
        slide, attribution,
        Inches(left_in + 0.28), Inches(top_in + qh + 0.14), Inches(text_w), Inches(0.28),
        size_pt=13.0, color_hex=colors["muted"],
        latin=fonts["latin"], ea=fonts["body"], tracking_pt=0.4, role="caption",
    )
    return total_h


# ---------------------------------------------------------------------------
# Clean tables, annotated charts & footer
# ---------------------------------------------------------------------------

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
    header_pt: float = 15,
    body_pt: float = 14.5,
    col_ratios: Sequence[float] | None = None,
    highlight_col: int | None = None,
):
    """Add a clean hairline table: text left-aligned, numbers right-aligned."""
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")
    ea = fonts.get("body", "思源黑体")
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    hi_tint = _blend_hex(colors["accent"], colors["bg"], 0.06)

    gf = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    table = gf.table
    if col_ratios:
        total = sum(col_ratios)
        for i, r in enumerate(col_ratios):
            table.columns[i].width = int(width * r / total)

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = hex_to_rgb(hi_tint if c_idx == highlight_col else colors["surface"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.10)
        cell.margin_right = Inches(0.10)
        _set_cell_borders(cell, bottom_hex=colors["accent"] if c_idx == highlight_col else colors["ink"], bottom_pt=1.0)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = str(h_text)
        set_run_font(
            run, latin=latin, ea=ea, size_pt=header_pt,
            color_hex=colors["accent"] if c_idx == highlight_col else colors["ink"], bold=True,
        )

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            s_val = str(val)
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_rgb(hi_tint if c_idx == highlight_col else colors["bg"])
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.10)
            cell.margin_right = Inches(0.10)
            _set_cell_borders(cell, bottom_hex=colors["hairline"], bottom_pt=0.75)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if _looks_numeric(s_val) else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = s_val
            set_run_font(
                run, latin=latin, ea=ea, size_pt=body_pt,
                color_hex=colors["ink"], bold=(c_idx == highlight_col),
            )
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
    font_pt: float = 12.5,
    show_data_labels: bool = True,
    clean_axes: bool = True,
):
    """Add a flat consulting-grade native chart with one accented series and muted grid."""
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

    if clean_axes:
        try:
            va = chart.value_axis
            va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = hex_to_rgb(colors["hairline"])
            va.major_gridlines.format.line.width = Pt(0.5)
            va.format.line.fill.background()
            va.tick_labels.font.size = Pt(max(10, font_pt - 1.5))
            va.tick_labels.font.color.rgb = hex_to_rgb(colors["muted"])
        except Exception:
            pass
        try:
            ca = chart.category_axis
            ca.has_major_gridlines = False
            ca.format.line.color.rgb = hex_to_rgb(colors["hairline"])
            ca.format.line.width = Pt(0.75)
            ca.tick_labels.font.size = Pt(max(10.5, font_pt - 0.5))
            ca.tick_labels.font.color.rgb = hex_to_rgb(colors["ink"])
        except Exception:
            pass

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
            s.data_labels.font.size = Pt(max(11, font_pt - 0.5))
            s.data_labels.font.name = latin
            s.data_labels.font.bold = True
            s.data_labels.font.color.rgb = hex_to_rgb(colors["ink"])

    try:
        plot = chart.plots[0]
        if chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED:
            plot.gap_width = 95
        plot.has_data_labels = show_data_labels and len(series) == 1
    except Exception:
        pass

    return gf


def add_dark_section_slide(
    prs: Presentation,
    number: str,
    title: str,
    subtitle: str | None,
    style: dict,
    eyebrow: str | None = None,
):
    """Add a full-bleed dark contrast divider slide (no header chrome or breadcrumbs)."""
    c = style["colors"]
    f = style["fonts"]
    bg = c.get("dark_bg", "#1B1917")
    ink = c.get("dark_ink", "#F4F0E8")
    muted = c.get("dark_muted", "#A8A095")
    slide = add_blank_slide(prs, bg)

    # Oversized decorative serif number in top-right / left anchor
    add_text(
        slide, number,
        Inches(0.8), Inches(1.45), Inches(4.5), Inches(2.2),
        size_pt=128, color_hex=c["accent"],
        latin=f.get("latin_display", f["latin"]), ea=f["display"],
        bold=True, line_spacing=0.95, role="hero",
    )
    y = 3.65
    if eyebrow:
        add_eyebrow(slide, eyebrow, Inches(0.85), Inches(y), Inches(9.0), style=style, color_hex=muted, size_pt=11.5)
        y += 0.34
    _, th, _ = measure_text_lines(title, 10.6, 46, line_spacing=1.16)
    add_text(
        slide, title,
        Inches(0.85), Inches(y), Inches(10.6), Inches(th),
        size_pt=46, color_hex=ink,
        latin=f.get("latin_display", f["latin"]), ea=f["display"],
        bold=True, line_spacing=1.16, role="title",
    )
    y += th + 0.22
    add_hairline(slide, Inches(0.85), Inches(y), Inches(1.6), color_hex=c["accent"], width_pt=2.5)
    y += 0.26
    if subtitle:
        add_text(
            slide, subtitle,
            Inches(0.85), Inches(y), Inches(9.5), Inches(1.0),
            size_pt=20, color_hex=muted,
            latin=f["latin"], ea=f["body"], line_spacing=1.4, role="caption",
        )
    return slide


def add_editorial_split_bg(
    slide,
    style: dict,
    split_ratio: float = 0.42,
    dark_left: bool = True,
    use_dark: bool = False,
) -> float:
    """Paint a subtle two-tone split background (defaults to soft bg/surface, never harsh dark/light)."""
    c = style["colors"]
    tone = c.get("dark_bg", "#1B1917") if use_dark else c.get("surface", "#EAE2D4")
    split_x = SLIDE_W_IN * split_ratio
    if dark_left:
        add_rect(slide, Inches(0), Inches(0), Inches(split_x), Inches(SLIDE_H_IN), fill_hex=tone, role="chrome")
    else:
        add_rect(slide, Inches(split_x), Inches(0), Inches(SLIDE_W_IN - split_x), Inches(SLIDE_H_IN), fill_hex=tone, role="chrome")
    return split_x


def _crop_cover_image(
    img_path: str | Path,
    target_w_in: float,
    target_h_in: float,
    focus: tuple[float, float] = (0.5, 0.5),
    dpi: int = 180,
) -> Path:
    """Crop an image with object-fit: cover around focus (fx, fy) so it never stretches."""
    import tempfile
    from PIL import Image, ImageOps

    src = Path(img_path)
    im = Image.open(src)
    im = ImageOps.exif_transpose(im).convert("RGB")
    iw, ih = im.size
    target_ratio = target_w_in / max(0.01, target_h_in)
    src_ratio = iw / max(1, ih)

    fx = max(0.0, min(1.0, focus[0]))
    fy = max(0.0, min(1.0, focus[1]))

    if src_ratio > target_ratio:
        new_w = int(round(ih * target_ratio))
        left = int(round((iw - new_w) * fx))
        left = max(0, min(iw - new_w, left))
        crop_box = (left, 0, left + new_w, ih)
    else:
        new_h = int(round(iw / target_ratio))
        top = int(round((ih - new_h) * fy))
        top = max(0, min(ih - new_h, top))
        crop_box = (0, top, iw, top + new_h)

    cropped = im.crop(crop_box)
    max_w = max(400, int(round(target_w_in * dpi)))
    max_h = max(300, int(round(target_h_in * dpi)))
    if cropped.width > max_w or cropped.height > max_h:
        cropped = cropped.resize((max_w, max_h), Image.Resampling.LANCZOS)

    tmp = tempfile.NamedTemporaryFile(prefix="dk_crop_", suffix=".png", delete=False)
    tmp.close()
    out_path = Path(tmp.name)
    cropped.save(out_path, "PNG", optimize=True)
    return out_path


def _aspect_label(w_in: float, h_in: float) -> str:
    r = w_in / max(0.01, h_in)
    for label, val in (("16:9", 16 / 9), ("3:2", 1.5), ("4:3", 4 / 3), ("1:1", 1.0), ("4:5", 0.8), ("3:4", 0.75), ("2:3", 2 / 3)):
        if abs(r - val) < 0.09:
            return label
    return f"{r:.2f}:1"


def add_image_cover(
    slide,
    img_path: str | Path,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    focus: tuple[float, float] = (0.5, 0.5),
    caption: str | None = None,
    style: dict | None = None,
    dpi: int = 180,
):
    """Insert a real photo cropped via object-fit: cover (no distortion) with optional caption."""
    try:
        cropped_path = _crop_cover_image(img_path, width_in, height_in, focus=focus, dpi=dpi)
        pic = slide.shapes.add_picture(str(cropped_path), Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
        try:
            cropped_path.unlink(missing_ok=True)
        except Exception:
            pass
    except ImportError:
        pic = slide.shapes.add_picture(str(img_path), Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    set_role(pic, "media")
    if caption and style:
        c = style["colors"]
        f = style["fonts"]
        add_text(
            slide, caption,
            Inches(left_in), Inches(top_in + height_in + 0.08), Inches(width_in), Inches(0.28),
            size_pt=11.5, color_hex=c["muted"],
            latin=f["latin"], ea=f["body"], line_spacing=1.2, role="caption",
        )
    return pic


def add_image_placeholder(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    style: dict,
    hint: str = "真实摄影 / 产品截图占位",
    ratio_label: str | None = None,
):
    """Insert a clean, understated image placeholder slot with aspect ratio & photo guidance."""
    c = style["colors"]
    f = style["fonts"]
    add_rect(slide, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in), fill_hex=c["surface"], role="chrome")
    add_rect(slide, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in), line_hex=c["hairline"], line_pt=1.0, role="chrome")

    # Subtle minimalist corner ticks (editorial crop-mark feel)
    tick = 0.22
    for tx, ty, dx, dy in (
        (left_in + 0.14, top_in + 0.14, 1, 1),
        (left_in + width_in - 0.14, top_in + 0.14, -1, 1),
        (left_in + 0.14, top_in + height_in - 0.14, 1, -1),
        (left_in + width_in - 0.14, top_in + height_in - 0.14, -1, -1),
    ):
        hx = tx if dx > 0 else tx - tick
        vx = tx if dx > 0 else tx - (1.0 / 72.0)
        vy = ty if dy > 0 else ty - tick
        add_hairline(slide, Inches(hx), Inches(ty), Inches(tick), color_hex=c["muted"], width_pt=1.0, role="chrome")
        add_hairline(slide, Inches(vx), Inches(vy), Inches(tick), color_hex=c["muted"], width_pt=1.0, vertical=True, role="chrome")

    r_lbl = ratio_label or _aspect_label(width_in, height_in)
    mid_y = top_in + height_in * 0.42
    add_eyebrow(
        slide, f"IMAGE · {r_lbl}",
        Inches(left_in + 0.3), Inches(mid_y - 0.14), Inches(width_in - 0.6),
        style=style, color_hex=c["muted"], size_pt=11.0, align=PP_ALIGN.CENTER,
    )
    add_text(
        slide, hint,
        Inches(left_in + 0.4), Inches(mid_y + 0.16), Inches(width_in - 0.8), Inches(0.65),
        size_pt=13.0, color_hex=c["muted"],
        latin=f["latin"], ea=f["body"], align=PP_ALIGN.CENTER, line_spacing=1.35, role="meta",
    )


def add_photo_split(
    slide,
    title: str,
    body_markup: str,
    style: dict,
    img_path: str | Path | None = None,
    img_side: str = "left",
    img_ratio: float = 0.46,
    eyebrow: str | None = None,
    caption: str | None = None,
    img_hint: str = "建议放入真实摄影或场景截图（可一键替换）",
    focus: tuple[float, float] = (0.5, 0.5),
    top_in: float = 0.72,
    height_in: float = 5.65,
) -> None:
    """Same-tone editorial split: cropped real photo (or clean placeholder) + serif title + copy."""
    c = style["colors"]
    f = style["fonts"]
    gap = 0.60
    usable = CONTENT_W - gap
    img_w = usable * img_ratio
    txt_w = usable - img_w

    if img_side == "left":
        img_x = MARGIN_X
        txt_x = MARGIN_X + img_w + gap
    else:
        txt_x = MARGIN_X
        img_x = MARGIN_X + txt_w + gap

    if img_path and Path(img_path).exists():
        add_image_cover(slide, img_path, img_x, top_in, img_w, height_in, focus=focus, caption=caption, style=style)
    else:
        add_image_placeholder(slide, img_x, top_in, img_w, height_in, style=style, hint=img_hint)

    vs = VStack(slide, txt_x, txt_w, start_y_in=top_in + 0.35, gap_in=0.22, style=style)
    if eyebrow:
        vs.add_eyebrow(eyebrow, color_hex=c["accent"])
    vs.add_text(title, size_pt=38, bold=True, display=True, line_spacing=1.18, role="title")
    vs.add_hairline(color_hex=c["accent"], width_pt=2.0, gap_after=0.20)
    vs.add_rich_text(body_markup, size_pt=19, line_spacing=1.50, space_after_pt=12)


def add_soft_section_slide(
    prs: Presentation,
    number: str,
    title: str,
    subtitle: str | None,
    style: dict,
    eyebrow: str | None = None,
    img_path: str | Path | None = None,
    img_hint: str | None = "建议放入氛围摄影 / 章节主图（保持与主色协调）",
    focus: tuple[float, float] = (0.5, 0.5),
    variant: str = "split",
):
    """Unified light-tone section/quote divider with 3 distinct skeletons.

    variant:
      - "split": left number/title + right cropped photo/placeholder (default)
      - "centered": calm airy centered chapter title + accent rule
      - "bottom": top whitespace/wide banner + bottom-anchored number beside title
    """
    c = style["colors"]
    f = style["fonts"]
    slide = add_blank_slide(prs, c["bg"])

    if variant == "centered":
        add_rect(slide, Inches(0), Inches(0), Inches(SLIDE_W_IN), Inches(SLIDE_H_IN), fill_hex=c["surface"], role="chrome")
        add_text(
            slide, number,
            Inches(2.166), Inches(1.65), Inches(9.0), Inches(1.4),
            size_pt=84, color_hex=c["accent"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, align=PP_ALIGN.CENTER, line_spacing=0.95, role="hero",
        )
        if eyebrow:
            add_eyebrow(slide, eyebrow, Inches(2.166), Inches(3.1), Inches(9.0), style=style, color_hex=c["muted"], size_pt=11.5, align=PP_ALIGN.CENTER)
        _, th, _ = measure_text_lines(title, 9.6, 44, line_spacing=1.20)
        add_text(
            slide, title,
            Inches(1.866), Inches(3.52), Inches(9.6), Inches(th),
            size_pt=44, color_hex=c["ink"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, align=PP_ALIGN.CENTER, line_spacing=1.20, role="title",
        )
        y = 3.52 + th + 0.24
        add_hairline(slide, Inches(5.866), Inches(y), Inches(1.6), color_hex=c["accent"], width_pt=2.2)
        if subtitle:
            add_text(
                slide, subtitle,
                Inches(2.266), Inches(y + 0.28), Inches(8.8), Inches(0.9),
                size_pt=18.5, color_hex=c["muted"],
                latin=f["latin"], ea=f["body"], align=PP_ALIGN.CENTER, line_spacing=1.45, role="caption",
            )
        return slide

    if variant == "bottom":
        if img_path and Path(img_path).exists():
            add_image_cover(slide, img_path, MARGIN_X, 0.55, CONTENT_W, 3.65, focus=focus, style=style)
        else:
            add_rect(slide, Inches(0), Inches(0), Inches(SLIDE_W_IN), Inches(4.0), fill_hex=c["surface"], role="chrome")
            if img_hint:
                add_eyebrow(slide, "CHAPTER BANNER", Inches(MARGIN_X), Inches(1.75), Inches(CONTENT_W), style=style, color_hex=c["muted"], size_pt=11.0, align=PP_ALIGN.CENTER)
                add_text(slide, img_hint, Inches(2.5), Inches(2.12), Inches(8.333), Inches(0.6), size_pt=13.5, color_hex=c["muted"], latin=f["latin"], ea=f["body"], align=PP_ALIGN.CENTER, role="meta")
        add_hairline(slide, Inches(MARGIN_X), Inches(4.55), Inches(CONTENT_W), color_hex=c["accent"], width_pt=2.0)
        add_text(
            slide, number,
            Inches(MARGIN_X), Inches(4.82), Inches(2.4), Inches(1.8),
            size_pt=96, color_hex=c["accent"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, line_spacing=0.95, role="hero",
        )
        if eyebrow:
            add_eyebrow(slide, eyebrow, Inches(3.2), Inches(4.92), Inches(9.0), style=style, color_hex=c["muted"], size_pt=11.0)
        _, th, _ = measure_text_lines(title, 9.4, 38, line_spacing=1.18)
        add_text(
            slide, title,
            Inches(3.2), Inches(5.26), Inches(9.4), Inches(th),
            size_pt=38, color_hex=c["ink"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, line_spacing=1.18, role="title",
        )
        if subtitle:
            add_text(
                slide, subtitle,
                Inches(3.2), Inches(5.26 + th + 0.14), Inches(9.4), Inches(0.8),
                size_pt=18, color_hex=c["muted"],
                latin=f["latin"], ea=f["body"], line_spacing=1.4, role="caption",
            )
        return slide

    # Default "split" variant
    if img_path and Path(img_path).exists():
        add_image_cover(slide, img_path, 8.2, 0.0, 5.133, 7.5, focus=focus, style=style)
        txt_w = 6.9
    elif img_hint:
        add_image_placeholder(slide, 8.35, 0.85, 4.38, 5.8, style=style, hint=img_hint)
        txt_w = 7.1
    else:
        add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_hex=c["surface"], role="chrome")
        txt_w = 9.8

    add_text(
        slide, number,
        Inches(0.8), Inches(1.45), Inches(4.5), Inches(1.9),
        size_pt=112, color_hex=c["accent"],
        latin=f.get("latin_display", f["latin"]), ea=f["display"],
        bold=True, line_spacing=0.95, role="hero",
    )
    y = 3.35
    if eyebrow:
        add_eyebrow(slide, eyebrow, Inches(0.85), Inches(y), Inches(txt_w), style=style, color_hex=c["muted"], size_pt=11.5)
        y += 0.34
    _, th, _ = measure_text_lines(title, txt_w, 40, line_spacing=1.20)
    add_text(
        slide, title,
        Inches(0.85), Inches(y), Inches(txt_w), Inches(th),
        size_pt=40, color_hex=c["ink"],
        latin=f.get("latin_display", f["latin"]), ea=f["display"],
        bold=True, line_spacing=1.20, role="title",
    )
    y += th + 0.22
    add_hairline(slide, Inches(0.85), Inches(y), Inches(1.6), color_hex=c["accent"], width_pt=2.0)
    y += 0.24
    if subtitle:
        add_text(
            slide, subtitle,
            Inches(0.85), Inches(y), Inches(txt_w), Inches(1.0),
            size_pt=18.5, color_hex=c["muted"],
            latin=f["latin"], ea=f["body"], line_spacing=1.45, role="caption",
        )
    return slide


def add_columns_band(
    slide,
    items: Sequence[tuple[str, str, str]],
    style: dict,
    left_in: float = MARGIN_X,
    top_in: float = 2.0,
    width_in: float = CONTENT_W,
    gap_in: float = 0.42,
    accent_top: bool = True,
    surface_bg: bool = False,
) -> None:
    """Render 2-4 horizontal editorial columns: (kicker/num, heading, body_markup).

    Breaks the monotony of repeating vertical 01/02/03 hairline lists.
    """
    c = style["colors"]
    f = style["fonts"]
    n = len(items)
    if n == 0:
        return
    cols = split_columns([1] * n, left_in=left_in, total_width_in=width_in, gap_in=gap_in)
    for idx, ((cx, cw), (kicker, heading, body)) in enumerate(zip(cols, items)):
        y = top_in
        inner_x = cx
        inner_w = cw
        if surface_bg:
            _, bh, _ = measure_text_lines(body, cw - 0.44, 18.0, line_spacing=1.42)
            box_h = max(2.6, 1.35 + bh + 0.35)
            add_rect(slide, Inches(cx), Inches(y), Inches(cw), Inches(box_h), fill_hex=c["surface"], role="chrome")
            inner_x = cx + 0.22
            inner_w = cw - 0.44
        if accent_top:
            bar_clr = c["accent"] if idx == 0 else c["hairline"]
            add_hairline(slide, Inches(cx), Inches(y), Inches(cw), color_hex=bar_clr, width_pt=2.5 if idx == 0 else 1.25)
            y += 0.26
        elif surface_bg:
            y += 0.24
        add_text(
            slide, kicker,
            Inches(inner_x), Inches(y), Inches(inner_w), Inches(0.62),
            size_pt=36, color_hex=c["accent"] if idx == 0 else c["muted"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, line_spacing=1.0, role="hero",
        )
        y += 0.68
        _, hh, _ = measure_text_lines(heading, inner_w, 22, line_spacing=1.2)
        add_text(
            slide, heading,
            Inches(inner_x), Inches(y), Inches(inner_w), Inches(hh),
            size_pt=22, color_hex=c["ink"],
            latin=f.get("latin_display", f["latin"]), ea=f["display"],
            bold=True, line_spacing=1.2, role="caption",
        )
        y += hh + 0.14
        _, bh, _ = measure_text_lines(body, inner_w, 18.0, line_spacing=1.45)
        add_rich_text(
            slide, body,
            Inches(inner_x), Inches(y), Inches(inner_w), Inches(bh),
            style=style, size_pt=18.0, line_spacing=1.45, space_after_pt=6, role="body",
        )


def add_source_footer(
    slide,
    text: str,
    style: dict,
    page_no: int | None = None,
    divider: bool = False,
):
    """Add unified 11pt source line (left) and optional page number (right)."""
    colors = style["colors"]
    fonts = style["fonts"]
    latin = fonts.get("latin", "Inter")
    ea = fonts.get("body", "思源黑体")
    y_in = SLIDE_H_IN - MARGIN_BOTTOM - 0.14
    if divider:
        add_hairline(
            slide, Inches(MARGIN_X), Inches(y_in - 0.08), Inches(CONTENT_W),
            color_hex=colors["hairline"], width_pt=0.5, role="chrome",
        )
    add_text(
        slide, text,
        Inches(MARGIN_X), Inches(y_in), Inches(CONTENT_W - 1.0), Inches(0.28),
        size_pt=11, color_hex=colors["muted"], latin=latin, ea=ea,
        line_spacing=1.1, role="footer",
    )
    if page_no is not None:
        add_text(
            slide, f"{page_no:02d}",
            Inches(MARGIN_X + CONTENT_W - 0.8), Inches(y_in), Inches(0.8), Inches(0.28),
            size_pt=11, color_hex=colors["muted"], latin=latin, ea=ea,
            align=PP_ALIGN.RIGHT, line_spacing=1.1, role="footer",
        )
