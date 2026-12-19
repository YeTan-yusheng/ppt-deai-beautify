#!/usr/bin/env python3
"""Zero-dependency PPTX audit for ppt-deai-beautify.

Parses OOXML directly with the Python standard library. No pip install needed.

Usage:
  python audit_deck.py deck.pptx
  python audit_deck.py deck.pptx --md audit.md --json audit.json
  python audit_deck.py deck.pptx --strict-notes
"""

import argparse
import json
import math
import re
import statistics
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]
REL = "{%s}" % NS["rel"]

EMU_IN = 914400
EMU_PT = 12700
DEFAULT_CX = 12192000
DEFAULT_CY = 6858000

SHAPE_TAGS = {P + "sp", P + "pic", P + "graphicFrame", P + "grpSp", P + "cxnSp"}

ALLOWED_FONTS = {
    "思源黑体", "source han sans sc", "noto sans sc",
    "思源宋体", "source han serif sc", "noto serif sc",
    "stzhongsong", "stsong", "stkaiti", "simsun", "youshebiaotihei",
    "阿里巴巴普惠体", "阿里巴巴普惠体 3.0", "alibaba puhuiti",
    "alibaba puhuiti 3.0", "misans", "misans vf", "oppo sans",
    "harmonyos sans sc", "harmonyos sans", "霞鹜文楷", "lxgw wenkai",
    "得意黑", "smiley sans",
    "inter", "roboto", "open sans", "ibm plex sans",
    "bahnschrift", "segoe ui", "segoe ui variable display",
    "georgia", "garamond", "palatino linotype", "baskerville old face",
    "playfair display", "montserrat",
    "jetbrains mono", "cascadia mono", "consolas",
}

MONO_FONTS = {"jetbrains mono", "cascadia mono", "consolas", "source code pro"}

FORBIDDEN_FONTS = {
    "微软雅黑", "microsoft yahei", "苹方", "pingfang sc", "helvetica",
}

OFFICE_BLUES = {"4472C4", "2F5597", "5B9BD5", "1F4E79", "9DC3E6"}

AI_PHRASES = [
    "赋能", "抓手", "闭环", "生态位", "深度融合", "全面提升", "持续赋能",
    "协同增效", "数字化转型", "全方位", "多维度", "打造", "助力", "护航",
    "焕新", "新篇章", "新征程", "引领未来", "共创辉煌", "降本增效",
    "提质增效", "底层逻辑", "顶层设计", "组合拳", "护城河", "方法论",
    "势能", "心智", "破圈", "出圈", "链路", "沉淀", "复用", "对齐",
    "拉通", "串联", "反哺", "迭代", "颗粒度",
]

PLACEHOLDER_P0_RE = re.compile(
    r"(Lorem|Ipsum|点击添加|单击此处|在此输入|待补充|T[O]DO|TBD)",
    re.IGNORECASE,
)
VERSION_RE = re.compile(r"(\bv\d+(?:\.\d+)+\b|BETA|测试版|内测版|XXX)", re.IGNORECASE)
CJK_RE = re.compile(r"[\u4e00-\u9fff]")

CATEGORY_MAX = {
    "typography": 20,
    "color": 20,
    "layout": 20,
    "copy": 20,
    "rhythm": 10,
    "consistency": 10,
}
CATEGORY_LABELS = {
    "typography": "字体与排版",
    "color": "配色",
    "layout": "版式",
    "copy": "文案",
    "rhythm": "节奏",
    "consistency": "一致性",
}
SEVERITY_WEIGHT = {"P0": 6, "P1": 3, "P2": 1}

BG_CODES = {
    "BG_GRADIENT", "BG_IMAGE", "BG_PATTERN", "BG_DECOR",
    "BG_TRANSPARENT", "BG_EFFECT", "BG_TEMPLATE_GRADIENT",
    "BG_TEMPLATE_IMAGE", "BG_TEMPLATE_PATTERN", "BG_INCONSISTENT",
}


class AuditError(Exception):
    pass


def read_xml(zf, name):
    try:
        with zf.open(name) as f:
            return ET.fromstring(f.read())
    except KeyError:
        return None
    except ET.ParseError as exc:
        raise AuditError("XML 解析失败: %s (%s)" % (name, exc))


def hex_norm(value):
    if not value:
        return None
    value = value.strip().lstrip("#").upper()
    if re.fullmatch(r"[0-9A-F]{6}", value):
        return value
    return None


def text_of(elem):
    return "".join((t.text or "") for t in elem.iter(A + "t"))


def paragraph_texts(elem):
    return ["".join((t.text or "") for t in p.iter(A + "t")) for p in elem.iter(A + "p")]


def count_cjk(text):
    return len(CJK_RE.findall(text))


def font_key(name):
    key = (name or "").strip().lower()
    key = re.sub(r"\s+", "", key)
    key = re.sub(r"(sc|cn|tc)$", "", key)
    key = re.sub(r"[0-9.]+$", "", key)
    key = re.sub(r"vf$", "", key)
    return key


ALLOWED_FONT_KEYS = {font_key(item) for item in ALLOWED_FONTS}
MONO_FONT_KEYS = {font_key(item) for item in MONO_FONTS}
FORBIDDEN_FONT_KEYS = {font_key(item) for item in FORBIDDEN_FONTS}


def is_footer_placeholder(elem):
    ph = elem.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
    return ph is not None and ph.get("type") in ("sldNum", "ftr", "dt")


def shape_xfrm(elem):
    if elem.tag == P + "graphicFrame":
        xfrm = elem.find(P + "xfrm")
    elif elem.tag == P + "grpSp":
        xfrm = elem.find(P + "grpSpPr/" + A + "xfrm")
    else:
        xfrm = elem.find(P + "spPr/" + A + "xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(A + "off")
    ext = xfrm.find(A + "ext")
    if off is None or ext is None:
        return None
    try:
        return (int(off.get("x")), int(off.get("y")),
                int(ext.get("cx")), int(ext.get("cy")))
    except (TypeError, ValueError):
        return None


def iter_shapes(container):
    for child in list(container):
        if child.tag == P + "grpSp":
            yield from iter_shapes(child)
        elif child.tag in SHAPE_TAGS:
            yield child


def run_records(elem):
    records = []
    for run in elem.iter(A + "r"):
        t = run.find(A + "t")
        if t is None:
            continue
        text = t.text or ""
        rpr = run.find(A + "rPr")
        size = None
        latin = None
        ea = None
        color = None
        if rpr is not None:
            if rpr.get("sz"):
                try:
                    size = int(rpr.get("sz")) / 100.0
                except ValueError:
                    pass
            latin_el = rpr.find(A + "latin")
            if latin_el is not None:
                latin = latin_el.get("typeface")
            ea_el = rpr.find(A + "ea")
            if ea_el is not None:
                ea = ea_el.get("typeface")
            fill = rpr.find(A + "solidFill")
            if fill is not None:
                srgb = fill.find(A + "srgbClr")
                if srgb is not None:
                    color = hex_norm(srgb.get("val"))
        records.append({
            "text": text,
            "size": size,
            "latin": latin,
            "ea": ea,
            "color": color,
        })
    return records


def collect_fonts(elem):
    fonts = set()
    for tag in (A + "latin", A + "ea"):
        for node in elem.iter(tag):
            face = node.get("typeface")
            if face and not face.startswith("+"):
                fonts.add(face.strip())
    return fonts


def is_chart_frame(elem):
    if elem.tag != P + "graphicFrame":
        return False
    data = elem.find(".//" + A + "graphicData")
    return data is not None and "/chart" in (data.get("uri") or "")


def get_presentation(zf):
    root = read_xml(zf, "ppt/presentation.xml")
    if root is None:
        raise AuditError("缺少 ppt/presentation.xml，可能不是有效的 PPTX")

    sld_sz = root.find(P + "sldSz")
    cx = DEFAULT_CX
    cy = DEFAULT_CY
    if sld_sz is not None:
        try:
            cx = int(sld_sz.get("cx", DEFAULT_CX) or DEFAULT_CX)
            cy = int(sld_sz.get("cy", DEFAULT_CY) or DEFAULT_CY)
        except ValueError:
            pass

    rels = read_xml(zf, "ppt/_rels/presentation.xml.rels")
    relmap = {}
    if rels is not None:
        for rel in rels.findall(REL + "Relationship"):
            relmap[rel.get("Id")] = rel.get("Target", "")

    slides = []
    lst = root.find(P + "sldIdLst")
    if lst is not None:
        for sid in lst.findall(P + "sldId"):
            target = relmap.get(sid.get(R + "id"), "")
            if not target:
                continue
            target = target.replace("\\", "/")
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("ppt/"):
                target = "ppt/" + target
            slides.append(target)

    if not slides:
        slides = sorted(
            [n for n in zf.namelist()
             if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
            key=lambda n: int(re.search(r"slide(\d+)\.xml", n).group(1)),
        )
    return cx, cy, slides


def get_notes(zf):
    notes = {}
    for name in zf.namelist():
        if not re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", name):
            continue
        root = read_xml(zf, name)
        if root is None:
            continue
        texts = []
        for node in root.iter(A + "t"):
            value = (node.text or "").strip()
            if value and not re.fullmatch(r"\d+", value):
                texts.append(value)
        if not texts:
            continue
        slide_no = None
        rel_name = "ppt/notesSlides/_rels/" + name.rsplit("/", 1)[-1] + ".rels"
        rels = read_xml(zf, rel_name)
        if rels is not None:
            for rel in rels.findall(REL + "Relationship"):
                match = re.search(r"slide(\d+)\.xml", rel.get("Target", ""))
                if match:
                    slide_no = int(match.group(1))
                    break
        notes[slide_no] = " ".join(texts)[:300]
    return notes


def parse_background(root):
    info = {"type": "inherit", "color": None, "alpha": None}
    bg = root.find(P + "cSld/" + P + "bg")
    if bg is None:
        return info
    bg_pr = bg.find(P + "bgPr")
    if bg_pr is not None:
        if bg_pr.find(A + "gradFill") is not None:
            info["type"] = "gradient"
        elif bg_pr.find(A + "blipFill") is not None:
            info["type"] = "image"
        elif bg_pr.find(A + "pattFill") is not None:
            info["type"] = "pattern"
        elif bg_pr.find(A + "solidFill") is not None:
            info["type"] = "solid"
            solid = bg_pr.find(A + "solidFill")
            srgb = solid.find(A + "srgbClr")
            if srgb is not None:
                info["color"] = hex_norm(srgb.get("val"))
            alpha = solid.find(A + "alpha")
            if alpha is not None:
                try:
                    info["alpha"] = int(alpha.get("val")) / 1000
                except ValueError:
                    pass
        elif bg_pr.find(A + "noFill") is not None:
            info["type"] = "none"
    if bg.find(P + "bgRef") is not None:
        info["type"] = "ref"
        ref = bg.find(P + "bgRef")
        srgb = ref.find(A + "srgbClr")
        if srgb is not None:
            info["color"] = hex_norm(srgb.get("val"))
    return info


def scan_template_backgrounds(zf):
    result = {
        "gradient": 0,
        "image": 0,
        "pattern": 0,
        "ref": 0,
        "solid_colors": set(),
        "theme_gradient": False,
    }

    theme_fills = []
    for name in zf.namelist():
        if not re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
            continue
        root = read_xml(zf, name)
        if root is None:
            continue
        lst = root.find(".//" + A + "bgFillStyleLst")
        if lst is not None:
            theme_fills = list(lst)
            break

    def classify(fill):
        if fill is None:
            return ("none", None)
        if fill.tag == A + "gradFill":
            return ("gradient", None)
        if fill.tag == A + "blipFill":
            return ("image", None)
        if fill.tag == A + "pattFill":
            return ("pattern", None)
        if fill.tag == A + "solidFill":
            srgb = fill.find(A + "srgbClr")
            return ("solid", hex_norm(srgb.get("val")) if srgb is not None else None)
        return ("ref", None)

    def consume(kind, color):
        if kind == "gradient":
            result["gradient"] += 1
            result["theme_gradient"] = True
        elif kind == "image":
            result["image"] += 1
        elif kind == "pattern":
            result["pattern"] += 1
        elif kind == "solid" and color:
            result["solid_colors"].add(color)
        elif kind == "ref":
            result["ref"] += 1

    for name in zf.namelist():
        if not re.fullmatch(r"ppt/(slideMasters|slideLayouts)/[^/]+\.xml", name):
            continue
        root = read_xml(zf, name)
        if root is None:
            continue
        bg = root.find(P + "cSld/" + P + "bg")
        if bg is None:
            continue
        bg_pr = bg.find(P + "bgPr")
        if bg_pr is not None:
            fill = None
            for tag in ("gradFill", "blipFill", "pattFill", "solidFill", "noFill"):
                node = bg_pr.find(A + tag)
                if node is not None:
                    fill = node
                    break
            consume(*classify(fill))
        ref = bg.find(P + "bgRef")
        if ref is not None:
            inline = None
            for tag in ("gradFill", "blipFill", "pattFill", "solidFill"):
                node = ref.find(A + tag)
                if node is not None:
                    inline = node
                    break
            if inline is not None:
                consume(*classify(inline))
            else:
                try:
                    idx = int(ref.get("idx"))
                except (TypeError, ValueError):
                    idx = None
                if idx is not None and 1001 <= idx < 1001 + len(theme_fills):
                    consume(*classify(theme_fills[idx - 1001]))
                else:
                    consume("ref", None)
    return result


EXEMPT_BODY_ROLES = {"eyebrow", "caption", "annotation", "meta", "footer", "hero", "chrome"}


def get_shape_role(elem):
    c_nv_pr = elem.find(".//" + P + "cNvPr")
    if c_nv_pr is None:
        return None
    descr = c_nv_pr.get("descr") or ""
    if descr.startswith("role:"):
        return descr[5:].strip().lower()
    return None


def get_title(top_shapes):
    for elem in top_shapes:
        if elem.tag != P + "sp":
            continue
        if get_shape_role(elem) == "title":
            text = text_of(elem).strip()
            sizes = [r["size"] for r in run_records(elem) if r["size"]]
            if text:
                return text, (max(sizes) if sizes else None), shape_xfrm(elem), elem

    for elem in top_shapes:
        if elem.tag != P + "sp":
            continue
        ph = elem.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
        if ph is not None and ph.get("type") in ("title", "ctrTitle"):
            text = text_of(elem).strip()
            sizes = [r["size"] for r in run_records(elem) if r["size"]]
            return text, (max(sizes) if sizes else None), shape_xfrm(elem), elem

    best = ("", None, None, None)
    for elem in top_shapes:
        if elem.tag != P + "sp":
            continue
        if get_shape_role(elem) in ("eyebrow", "meta", "footer", "hero", "chrome"):
            continue
        text = text_of(elem).strip()
        if not text:
            continue
        xfrm = shape_xfrm(elem)
        if xfrm is not None and xfrm[1] <= int(1.5 * EMU_IN):
            sizes = [r["size"] for r in run_records(elem) if r["size"]]
            if sizes and (best[1] is None or max(sizes) > best[1]):
                best = (text, max(sizes), xfrm, elem)
    return best


def estimate_overflow(paras, max_size, width_emu, height_emu):
    if not paras or not max_size or width_emu <= 0 or height_emu <= 0:
        return None
    width_pt = width_emu / EMU_PT
    height_pt = height_emu / EMU_PT
    total_lines = 0
    for para in paras:
        compact = re.sub(r"\s+", "", para)
        if not compact:
            total_lines += 1
            continue
        cjk = count_cjk(compact)
        latin = len(compact) - cjk
        avg = max_size * ((cjk + latin * 0.55) / len(compact))
        chars_per_line = max(1, int(width_pt / max(avg, 1)))
        total_lines += max(1, math.ceil(len(compact) / chars_per_line))
    needed = total_lines * max_size * 1.25 + max(0, len(paras) - 1) * max_size * 0.3
    if needed > height_pt * 1.08:
        return round(needed / height_pt, 2)
    return None


def add_finding(findings, severity, category, code, slide, message):
    findings.append({
        "severity": severity,
        "category": category,
        "code": code,
        "slide": slide,
        "message": message,
    })


def analyze_slide(zf, name, order, slide_no, cx, cy, min_body,
                  notes_map, findings):
    root = read_xml(zf, name)
    if root is None:
        return None
    sp_tree = root.find(P + "cSld/" + P + "spTree")
    if sp_tree is None:
        return None

    bg_info = parse_background(root)
    top_shapes = [child for child in list(sp_tree) if child.tag in SHAPE_TAGS]
    all_shapes = list(iter_shapes(sp_tree))

    title, title_size, title_xfrm, title_elem = get_title(top_shapes)
    paragraphs = []
    slide_text_parts = []
    for elem in all_shapes:
        paragraphs.extend(paragraph_texts(elem))
        slide_text_parts.append(text_of(elem))
    slide_text = "\n".join(slide_text_parts)
    chars = len(re.sub(r"\s+", "", slide_text))
    cjk_chars = count_cjk(slide_text)

    pictures = sum(1 for elem in all_shapes if elem.tag == P + "pic")
    charts = sum(1 for elem in all_shapes if is_chart_frame(elem))
    tables = sum(1 for elem in all_shapes if elem.find(".//" + A + "tbl") is not None)

    rounded = 0
    shadows = 0
    gradients = 0
    bg_decor = 0
    bg_geom_decor = 0
    bg_transparent = 0
    bg_effects = 0
    bg_layers = 0
    fill_colors = set()
    text_colors = set()
    fonts = set()
    body_sizes = []
    unknown_sizes = 0
    total_runs = 0

    for elem in all_shapes:
        prst = elem.find(P + "spPr/" + A + "prstGeom")
        if prst is not None and prst.get("prst") in (
                "roundRect", "round2SameRect", "round1Rect"):
            rounded += 1
        if elem.find(".//" + A + "outerShdw") is not None:
            shadows += 1
        if elem.find(".//" + A + "gradFill") is not None:
            gradients += 1
        fill = elem.find(P + "spPr/" + A + "solidFill/" + A + "srgbClr")
        if fill is not None:
            value = hex_norm(fill.get("val"))
            if value:
                fill_colors.add(value)
        fonts.update(collect_fonts(elem))

        if elem.tag != P + "pic" and not text_of(elem).strip():
            bg_xfrm = shape_xfrm(elem)
            if bg_xfrm and cx and cy:
                area = (bg_xfrm[2] * bg_xfrm[3]) / (cx * cy)
                grad_bg = elem.find(".//" + A + "gradFill") is not None
                patt_bg = elem.find(".//" + A + "pattFill") is not None
                soft_bg = elem.find(".//" + A + "softEdge") is not None
                glow_bg = elem.find(".//" + A + "glow") is not None
                blur_bg = elem.find(".//" + A + "blur") is not None
                refl_bg = elem.find(".//" + A + "reflection") is not None
                alpha_bg = False
                solid_bg = elem.find(P + "spPr/" + A + "solidFill")
                if solid_bg is not None:
                    alpha_el = solid_bg.find(".//" + A + "alpha")
                    if alpha_el is not None:
                        try:
                            alpha_bg = int(alpha_el.get("val")) < 100000
                        except ValueError:
                            pass
                geom = prst.get("prst") if prst is not None else ""
                ai_geom = (geom in ("ellipse", "oval", "arc", "cloud", "wave")
                           or elem.find(".//" + A + "custGeom") is not None)
                if area >= 0.8:
                    bg_layers += 1
                if area >= 0.12 and (grad_bg or patt_bg or alpha_bg
                                     or soft_bg or glow_bg or blur_bg or refl_bg):
                    bg_decor += 1
                if (area >= 0.4 and ai_geom
                        and not (grad_bg or patt_bg or alpha_bg
                                 or soft_bg or glow_bg or blur_bg or refl_bg)):
                    bg_geom_decor += 1
                if alpha_bg and area >= 0.2:
                    bg_transparent += 1
                if soft_bg or glow_bg or blur_bg or refl_bg:
                    bg_effects += 1

        xfrm = shape_xfrm(elem)
        role = get_shape_role(elem)
        is_footer = is_footer_placeholder(elem) or role == "footer"
        is_table = elem.find(".//" + A + "tbl") is not None
        is_exempt_role = role in EXEMPT_BODY_ROLES
        at_bottom = xfrm is not None and xfrm[1] + xfrm[3] > cy - int(0.9 * EMU_IN)
        elem_text_stripped = text_of(elem).strip()
        is_kicker_heuristic = (
            role is None and xfrm is not None and xfrm[1] < int(0.9 * EMU_IN)
            and 0 < len(elem_text_stripped) <= 20 and elem is not title_elem
        )
        for rec in run_records(elem):
            total_runs += 1
            if rec["color"]:
                text_colors.add(rec["color"])
            if rec["size"]:
                if (elem is not title_elem and not is_footer
                        and not is_table and not is_exempt_role
                        and not is_kicker_heuristic and not at_bottom):
                    if len(rec["text"].strip()) >= 4:
                        body_sizes.append(rec["size"])
            else:
                unknown_sizes += 1

    body_min = min(body_sizes) if body_sizes else None
    body_p75 = None
    if body_sizes:
        ordered = sorted(body_sizes)
        body_p75 = ordered[int(0.75 * (len(ordered) - 1))]

    if bg_info["type"] == "gradient":
        add_finding(findings, "P0", "color", "BG_GRADIENT", order,
                    "幻灯片背景是渐变，改成纯色平背景")
    elif bg_info["type"] == "image":
        add_finding(findings, "P1", "color", "BG_IMAGE", order,
                    "幻灯片背景是图片；只允许真实照片并加遮罩")
    elif bg_info["type"] == "pattern":
        add_finding(findings, "P0", "color", "BG_PATTERN", order,
                    "幻灯片背景是图案/纹理，删除")
    elif bg_info["type"] == "ref":
        add_finding(findings, "P2", "color", "BG_REF", order,
                    "背景来自主题样式，需渲染确认是否为渐变")
    if bg_info.get("alpha") is not None and bg_info["alpha"] < 100:
        add_finding(findings, "P2", "color", "BG_ALPHA", order,
                    "背景色带透明度，建议改不透明纯色")
    if bg_decor:
        add_finding(findings, "P1", "layout", "BG_DECOR", order,
                    "背景/装饰层含渐变、透明或柔边特效（%d 个）" % bg_decor)
    if bg_transparent:
        add_finding(findings, "P1", "layout", "BG_TRANSPARENT", order,
                    "大面积半透明背景层（%d 个）" % bg_transparent)
    if bg_effects:
        add_finding(findings, "P1", "layout", "BG_EFFECT", order,
                    "装饰层带发光/模糊/柔边/倒影（%d 个）" % bg_effects)
    if bg_layers > 1:
        add_finding(findings, "P2", "layout", "BG_LAYERS", order,
                    "多层全幅色块（%d 层），建议简化为一个背景" % bg_layers)
    if bg_geom_decor:
        add_finding(findings, "P2", "layout", "BG_GEOM", order,
                    "大尺寸几何装饰（%d 个），确认是否为海报式有意构图"
                    % bg_geom_decor)

    if title and title_size:
        if title_size < 24:
            add_finding(findings, "P0", "typography", "TITLE_FONT_SMALL", order,
                        "标题字号 %.1fpt，低于 24pt" % title_size)
        elif title_size < 28:
            add_finding(findings, "P1", "typography", "TITLE_FONT_SMALL", order,
                        "标题字号 %.1fpt，建议 32–44pt" % title_size)
        if body_p75 and title_size / body_p75 < 1.8:
            add_finding(findings, "P1", "typography", "TITLE_BODY_RATIO", order,
                        "标题/正文比 %.2f×，建议 ≥2×" % (title_size / body_p75))

    if body_min is not None:
        if body_min < 14:
            add_finding(findings, "P0", "typography", "BODY_FONT_SMALL", order,
                        "正文最小字号 %.1fpt，低于 14pt" % body_min)
        elif body_min < min_body:
            add_finding(findings, "P1", "typography", "BODY_FONT_SMALL", order,
                        "正文最小字号 %.1fpt，低于 %.0fpt" % (body_min, min_body))

    if len(text_colors) > 3:
        add_finding(findings, "P2", "color", "TEXT_COLOR_COUNT", order,
                    "本页文字颜色 %d 种，建议 ≤2 种" % len(text_colors))

    if rounded >= 3:
        add_finding(findings, "P1", "layout", "CARD_CLUSTER", order,
                    "本页圆角卡片 %d 个，疑似卡片堆叠" % rounded)

    if len(all_shapes) > 25:
        add_finding(findings, "P2", "layout", "SHAPE_DENSITY", order,
                    "本页形状 %d 个，信息过密" % len(all_shapes))

    content_bottoms = []
    for elem in top_shapes:
        role = get_shape_role(elem)
        if role in ("footer", "chrome") or is_footer_placeholder(elem):
            continue
        xfrm = shape_xfrm(elem)
        if xfrm is None:
            continue
        ex, ey, ew, eh = xfrm
        if eh > cy * 0.85 and ew > cx * 0.85:
            continue
        content_bottoms.append(ey + eh)
    if order > 1 and chars >= 80 and len(content_bottoms) >= 3 and cy:
        bottom_ratio = max(content_bottoms) / cy
        if bottom_ratio < 0.55:
            add_finding(findings, "P2", "layout", "VERTICAL_IMBALANCE", order,
                        "内容集中在上半页（底部 %.0f%%），建议用 VStack/optical_center 平衡重心"
                        % (bottom_ratio * 100))

    if cjk_chars > 600 or chars > 1200:
        add_finding(findings, "P1", "layout", "TEXT_DENSITY", order,
                    "本页 %d 汉字，建议删到 150 以内" % cjk_chars)
    elif cjk_chars > 400 or chars > 800:
        add_finding(findings, "P2", "layout", "TEXT_DENSITY", order,
                    "本页 %d 汉字，信息偏密" % cjk_chars)

    for elem in top_shapes:
        xfrm = shape_xfrm(elem)
        if xfrm is None:
            continue
        x, y, w, h = xfrm
        if x < 0 or y < 0 or x + w > cx + int(0.1 * EMU_IN) or y + h > cy + int(0.1 * EMU_IN):
            add_finding(findings, "P0", "layout", "OUT_OF_BOUNDS", order,
                        "元素越界: x=%d y=%d w=%d h=%d" % (x, y, w, h))
        elif x + w > cx + int(0.01 * EMU_IN) or y + h > cy + int(0.01 * EMU_IN):
            add_finding(findings, "P1", "layout", "OUT_OF_BOUNDS", order,
                        "元素轻微超出页面边缘")
        if elem.tag == P + "sp" and text_of(elem).strip():
            if w < cx * 0.9 and h < cy * 0.9:
                if (x < int(0.2 * EMU_IN) or y < int(0.15 * EMU_IN)
                        or x + w > cx - int(0.2 * EMU_IN)
                        or y + h > cy - int(0.15 * EMU_IN)):
                    add_finding(findings, "P2", "layout", "LOW_MARGIN", order,
                                "文字元素贴近页边，建议留 ≥0.2in")
        if elem.tag == P + "sp" and text_of(elem).strip():
            body_pr = elem.find(".//" + A + "bodyPr")
            if body_pr is not None:
                if body_pr.get("wrap") == "none":
                    continue
                if (body_pr.find(A + "normAutofit") is not None
                        or body_pr.find(A + "spAutoFit") is not None):
                    continue
            paras = [p for p in paragraph_texts(elem) if p.strip()]
            sizes = [r["size"] for r in run_records(elem) if r["size"]]
            ratio = estimate_overflow(paras, max(sizes) if sizes else None, w, h)
            if ratio:
                severity = "P1" if ratio > 1.1 else "P2"
                add_finding(findings, severity, "layout", "OVERFLOW_RISK", order,
                            "文字可能溢出文本框（预估 %.2f 倍高度）" % ratio)

    if PLACEHOLDER_P0_RE.search(slide_text):
        add_finding(findings, "P0", "copy", "PLACEHOLDER", order,
                    "存在模板占位文字")
    if VERSION_RE.search(slide_text):
        add_finding(findings, "P1", "copy", "VERSION_TAG", order,
                    "存在版本号/BETA/XXX 等标签")

    if not title and chars > 100:
        add_finding(findings, "P2", "copy", "TITLE_MISSING", order,
                    "内容页未检测到标题")
    if title and count_cjk(title) > 40:
        add_finding(findings, "P2", "copy", "TITLE_TOO_LONG", order,
                    "标题 %d 字，建议压缩到 24 字以内" % count_cjk(title))

    note_text = notes_map.get(slide_no)

    signature_parts = []
    for elem in top_shapes:
        xfrm = shape_xfrm(elem)
        if xfrm is None:
            continue
        x, y, w, h = xfrm
        signature_parts.append("%s:%d:%d:%d:%d" % (
            elem.tag.split("}")[-1],
            round(x / EMU_IN * 4), round(y / EMU_IN * 4),
            round(w / EMU_IN * 4), round(h / EMU_IN * 4),
        ))
    signature = "|".join(sorted(signature_parts))

    return {
        "order": order,
        "slide_no": slide_no,
        "text": slide_text,
        "title": title,
        "title_size": title_size,
        "title_x": title_xfrm[0] if title_xfrm else None,
        "title_y": title_xfrm[1] if title_xfrm else None,
        "chars": chars,
        "cjk_chars": cjk_chars,
        "shapes": len(all_shapes),
        "pictures": pictures,
        "charts": charts,
        "tables": tables,
        "rounded": rounded,
        "shadows": shadows,
        "gradients": gradients,
        "background": bg_info,
        "bg_decor": bg_decor,
        "bg_geom_decor": bg_geom_decor,
        "bg_transparent": bg_transparent,
        "bg_effects": bg_effects,
        "bg_layers": bg_layers,
        "fill_colors": sorted(fill_colors),
        "text_colors": sorted(text_colors),
        "fonts": sorted(fonts),
        "body_min": body_min,
        "body_p75": body_p75,
        "unknown_sizes": unknown_sizes,
        "total_runs": total_runs,
        "notes": bool(note_text),
        "signature": signature,
    }


def audit(args):
    path = Path(args.deck)
    if not path.exists():
        raise AuditError("文件不存在: %s" % path)
    if path.suffix.lower() != ".pptx":
        raise AuditError("只支持 .pptx 文件")

    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise AuditError("不是有效的 ZIP/PPTX: %s" % path)

    findings = []
    with zf:
        cx, cy, slides = get_presentation(zf)
        notes_map = get_notes(zf)
        template_bg = scan_template_backgrounds(zf)
        slide_order = {}
        metrics = []
        for index, name in enumerate(slides, start=1):
            match = re.search(r"slide(\d+)\.xml", name)
            slide_no = int(match.group(1)) if match else index
            slide_order[slide_no] = index
            item = analyze_slide(zf, name, index, slide_no, cx, cy,
                                 args.min_body, notes_map, findings)
            if item:
                metrics.append(item)

    ratio = (cx / cy) if cy else 0
    expected_ratio = 16 / 9
    if abs(ratio - expected_ratio) > 0.02:
        add_finding(findings, "P1", "layout", "SLIDE_RATIO", 0,
                    "画布比例 %.3f，不是 16:9" % ratio)
    elif abs(cx / EMU_IN - 13.333) > 0.1:
        add_finding(findings, "P2", "layout", "SLIDE_SIZE", 0,
                    "画布 %.3f×%.3f in，非标准 13.333×7.5；字号需按实际尺寸复核"
                    % (cx / EMU_IN, cy / EMU_IN))

    all_fonts = set()
    all_text_colors = set()
    all_fill_colors = set()
    total_gradients = 0
    total_shadows = 0
    total_notes = 0
    total_charts = 0
    total_pictures = 0
    total_unknown = 0
    total_runs = 0
    signatures = []
    titles = []
    title_xs = []
    title_ys = []
    density_bands = []

    for item in metrics:
        all_fonts.update(item["fonts"])
        all_text_colors.update(item["text_colors"])
        all_fill_colors.update(item["fill_colors"])
        total_gradients += item["gradients"]
        total_shadows += item["shadows"]
        total_notes += 1 if item["notes"] else 0
        total_charts += item["charts"]
        total_pictures += item["pictures"]
        total_unknown += item["unknown_sizes"]
        total_runs += item["total_runs"]
        signatures.append(item["signature"])
        if item["title"]:
            titles.append(item["title"])
        if item["title_x"] is not None and item["order"] > 1 and item["chars"] >= 65:
            title_xs.append(item["title_x"] / EMU_IN)
            title_ys.append(item["title_y"] / EMU_IN)
        if item["chars"] < 80:
            density_bands.append("low")
        elif item["chars"] <= 250:
            density_bands.append("mid")
        else:
            density_bands.append("high")

    if args.strict_notes:
        for slide_no, note_text in notes_map.items():
            if slide_no is None:
                add_finding(findings, "P0", "consistency", "NOTES_PRESENT", 0,
                            "检测到无法定位页码的演讲备注")
            elif slide_no in slide_order:
                add_finding(findings, "P0", "consistency", "NOTES_PRESENT",
                            slide_order[slide_no],
                            "存在演讲备注（%.40s）" % note_text)
            else:
                add_finding(findings, "P0", "consistency", "NOTES_PRESENT", 0,
                            "备注页对应的幻灯片不存在（slide%d）" % slide_no)

    if metrics:
        family_count = len([f for f in all_fonts if font_key(f) not in MONO_FONT_KEYS])
        if family_count > 3:
            add_finding(findings, "P1", "typography", "FONT_FAMILY_COUNT", 0,
                        "字体家族 %d 个，建议 ≤3（等宽除外）" % family_count)
        for font in sorted(all_fonts):
            key = font_key(font)
            if key in ALLOWED_FONT_KEYS or key in MONO_FONT_KEYS:
                continue
            if any(forbidden in key for forbidden in FORBIDDEN_FONT_KEYS):
                add_finding(findings, "P1", "typography", "FONT_NOT_ALLOWED", 0,
                            "字体不在安全池: %s" % font)
            else:
                add_finding(findings, "P1", "typography", "FONT_NOT_ALLOWED", 0,
                            "字体未登记在安全池: %s" % font)

        if total_runs and total_unknown / total_runs > 0.25:
            add_finding(findings, "P2", "typography", "FONT_SIZE_UNKNOWN", 0,
                        "约 %d%% 的文字字号继承自母版，自动审计无法覆盖"
                        % round(total_unknown * 100 / total_runs))

        if len(all_text_colors) > 4:
            add_finding(findings, "P1", "color", "TEXT_COLOR_COUNT", 0,
                        "全 deck 文字颜色 %d 种，建议 ≤4（含深色反转页）" % len(all_text_colors))

        pure_text = [c for c in all_text_colors if c in ("000000", "FFFFFF")]
        pure_fill = [c for c in all_fill_colors if c in ("000000", "FFFFFF")]
        if pure_text:
            add_finding(findings, "P1", "color", "PURE_BLACK_WHITE", 0,
                        "文字出现纯黑/纯白: %s"
                        % ", ".join("#" + c for c in sorted(pure_text)))
        if pure_fill:
            add_finding(findings, "P2", "color", "PURE_BLACK_WHITE", 0,
                        "填充出现纯黑/纯白: %s，建议改墨色/纸白"
                        % ", ".join("#" + c for c in sorted(pure_fill)))

        default_blue = sorted((all_text_colors | all_fill_colors) & OFFICE_BLUES)
        if default_blue:
            add_finding(findings, "P1", "color", "OFFICE_DEFAULT_BLUE", 0,
                        "出现 Office 默认蓝: %s" % ", ".join("#" + c for c in default_blue))

        if total_gradients:
            add_finding(findings, "P2", "color", "GRADIENT", 0,
                        "渐变形状 %d 个，建议改为纯色" % total_gradients)
        if total_shadows:
            add_finding(findings, "P2", "color", "SHADOW", 0,
                        "带阴影形状 %d 个，建议去掉" % total_shadows)

    if template_bg["gradient"] or template_bg["theme_gradient"]:
        add_finding(findings, "P0", "color", "BG_TEMPLATE_GRADIENT", 0,
                    "母版/版式或主题自带渐变背景，会应用到整份 PPT；改为纯色")
    if template_bg["image"]:
        add_finding(findings, "P1", "color", "BG_TEMPLATE_IMAGE", 0,
                    "母版/版式使用图片背景；只允许真实照片并加遮罩")
    if template_bg["pattern"]:
        add_finding(findings, "P0", "color", "BG_TEMPLATE_PATTERN", 0,
                    "母版/版式使用图案/纹理背景，删除")
    if template_bg["ref"]:
        add_finding(findings, "P2", "color", "BG_TEMPLATE_REF", 0,
                    "母版/版式背景引用主题样式，需渲染确认是否为渐变")
    pure_template = [c for c in template_bg["solid_colors"]
                     if c in ("000000", "FFFFFF")]
    if pure_template:
        add_finding(findings, "P2", "color", "BG_TEMPLATE_PURE", 0,
                    "母版/版式背景使用纯黑/纯白: %s"
                    % ", ".join("#" + c for c in sorted(pure_template)))

    bg_colors = {
        item["background"]["color"]
        for item in metrics
        if item["background"]["type"] == "solid" and item["background"]["color"]
    }
    if len(bg_colors) > 2:
        add_finding(findings, "P1", "color", "BG_INCONSISTENT", 0,
                    "显式背景色 %d 种，建议 ≤2 且按章节成组" % len(bg_colors))
    elif len(bg_colors) == 2:
        add_finding(findings, "P2", "color", "BG_TWO_TONE", 0,
                    "显式背景色 2 种，确认是否为成组的明暗章节")

    card_slides = sum(1 for item in metrics if item["rounded"] >= 3)
    if metrics and card_slides / len(metrics) > 0.6:
        add_finding(findings, "P1", "layout", "CARD_RATIO", 0,
                    "%.0f%% 的页面出现 3 个以上圆角卡片" % (card_slides * 100 / len(metrics)))
    elif metrics and card_slides / len(metrics) > 0.4:
        add_finding(findings, "P2", "layout", "CARD_RATIO", 0,
                    "%.0f%% 的页面出现 3 个以上圆角卡片"
                    % (card_slides * 100 / len(metrics)))

    if len(metrics) >= 3:
        counter = Counter(signatures)
        most_common_count = counter.most_common(1)[0][1]
        if most_common_count >= 3 and most_common_count / len(metrics) >= 0.4:
            add_finding(findings, "P1", "rhythm", "LAYOUT_REPEAT", 0,
                        "有 %d 页使用同一版式（%.0f%%），建议轮换页面原型"
                        % (most_common_count, most_common_count * 100 / len(metrics)))

    if len(density_bands) >= 4 and len(set(density_bands)) == 1:
        add_finding(findings, "P2", "rhythm", "DENSITY_UNIFORM", 0,
                    "全 deck 信息密度几乎一致，缺少呼吸点")

    if len(title_xs) >= 3:
        if statistics.pstdev(title_xs) > 0.3 or statistics.pstdev(title_ys) > 0.3:
            add_finding(findings, "P1", "consistency", "TITLE_POSITION", 0,
                        "标题位置波动较大，建议全篇统一")

    ai_counter = Counter()
    for item in metrics:
        page_text = (item["text"] or "") + " " + (item["title"] or "")
        for phrase in AI_PHRASES:
            count = page_text.count(phrase)
            if count:
                ai_counter[phrase] += count
    if sum(ai_counter.values()) >= 3:
        add_finding(findings, "P2", "copy", "AI_PHRASE", 0,
                    "全文 AI 高频词 %d 处: %s"
                    % (sum(ai_counter.values()),
                       "、".join(k for k, _ in ai_counter.most_common(5))))

    for item in metrics:
        item.pop("text", None)

    if args.template:
        ignore_codes = {
            "PLACEHOLDER", "VERSION_TAG", "AI_PHRASE", "TITLE_MISSING",
            "TITLE_TOO_LONG", "TEXT_DENSITY", "OVERFLOW_RISK",
            "NOTES_PRESENT", "LAYOUT_REPEAT", "DENSITY_UNIFORM",
        }
        findings = [item for item in findings if item["code"] not in ignore_codes]

    grouped = {}
    for finding in findings:
        key = (finding["category"], finding["code"])
        entry = grouped.setdefault(key, {"severity": finding["severity"], "count": 0})
        entry["count"] += 1
        if SEVERITY_WEIGHT[finding["severity"]] > SEVERITY_WEIGHT[entry["severity"]]:
            entry["severity"] = finding["severity"]

    deductions = defaultdict(float)
    for (category, _code), entry in grouped.items():
        deductions[category] += (
            SEVERITY_WEIGHT[entry["severity"]] * min(entry["count"], 3)
        )

    scores = {
        category: max(0, CATEGORY_MAX[category] - deductions.get(category, 0))
        for category in CATEGORY_MAX
    }
    total_score = int(round(sum(scores.values())))
    bg_issues = [item for item in findings if item["code"] in BG_CODES]
    background_gate = len(bg_issues) == 0
    if not background_gate:
        total_score = min(total_score, 79)
    p0 = sum(1 for item in findings if item["severity"] == "P0")
    passed = total_score >= 80 and p0 == 0
    grade = "A" if total_score >= 85 and passed else (
        "B" if total_score >= 80 and passed else (
            "C" if total_score >= 70 else "D"))

    return {
        "file": str(path),
        "mode": "template" if args.template else "audit",
        "slide_count": len(metrics),
        "canvas": {
            "width_in": round(cx / EMU_IN, 3),
            "height_in": round(cy / EMU_IN, 3),
            "ratio": round(ratio, 3),
        },
        "scores": scores,
        "total": total_score,
        "grade": grade,
        "passed": passed,
        "background_gate": background_gate,
        "background_issues": len(bg_issues),
        "p0": p0,
        "p1": sum(1 for item in findings if item["severity"] == "P1"),
        "p2": sum(1 for item in findings if item["severity"] == "P2"),
        "findings": findings,
        "titles": titles,
        "fonts": sorted(all_fonts),
        "text_colors": sorted(all_text_colors),
        "fill_colors": sorted(all_fill_colors),
        "notes_count": total_notes,
        "charts": total_charts,
        "pictures": total_pictures,
        "template_background": {
            "gradient": template_bg["gradient"],
            "image": template_bg["image"],
            "pattern": template_bg["pattern"],
            "ref": template_bg["ref"],
            "theme_gradient": template_bg["theme_gradient"],
            "solid_colors": sorted(template_bg["solid_colors"]),
        },
        "metrics": metrics,
    }


def build_markdown(result):
    lines = []
    is_template = result.get("mode") == "template"
    lines.append("# 模板体检报告" if is_template else "# PPT 审计报告")
    lines.append("")
    lines.append("- 文件: `%s`" % result["file"])
    if is_template:
        lines.append("- 说明: 模板体检模式，占位符/文案类问题已忽略；最终稿仍需完整审计。")
    lines.append("- 页数: %d" % result["slide_count"])
    lines.append("- 画布: %.3f × %.3f in（比例 %.3f）"
                 % (result["canvas"]["width_in"], result["canvas"]["height_in"],
                    result["canvas"]["ratio"]))
    lines.append("- 总分: **%d/100**（%s）— %s"
                 % (result["total"], result["grade"],
                    "通过" if result["passed"] else "未通过"))
    if is_template:
        lines.append("- 注: 这是模板设计体检分，不代表最终成品。")
    lines.append("- 问题: P0 %d / P1 %d / P2 %d"
                 % (result["p0"], result["p1"], result["p2"]))
    lines.append("- 背景闸门: %s（%d 项）"
                 % ("通过" if result["background_gate"] else "未通过",
                    result["background_issues"]))
    lines.append("")
    lines.append("## 分项得分")
    lines.append("")
    lines.append("| 维度 | 得分 |")
    lines.append("|---|---|")
    for key in ("typography", "color", "layout", "copy", "rhythm", "consistency"):
        lines.append("| %s | %d/%d |"
                     % (CATEGORY_LABELS[key], result["scores"][key], CATEGORY_MAX[key]))
    lines.append("")

    if result["metrics"]:
        lines.append("## 页面概览")
        lines.append("")
        lines.append("| 页 | 标题 | 汉字 | 形状 | 卡片 | 图表 | 备注 |")
        lines.append("|---|---|---|---|---|---|---|")
        for item in result["metrics"][:40]:
            title = (item["title"] or "—").replace("|", "／")
            if len(title) > 24:
                title = title[:24] + "…"
            lines.append("| %d | %s | %d | %d | %d | %d | %s |" % (
                item["order"], title, item["cjk_chars"], item["shapes"],
                item["rounded"], item["charts"], "有" if item["notes"] else "无"))
        if len(result["metrics"]) > 40:
            lines.append("| … | 其余 %d 页省略 | | | | | |"
                         % (len(result["metrics"]) - 40))
        lines.append("")

    lines.append("## 背景诊断")
    lines.append("")
    tb = result["template_background"]
    lines.append("- 母版/版式背景: 渐变 %d / 图片 %d / 图案 %d / 主题引用 %d；主题渐变: %s"
                 % (tb["gradient"], tb["image"], tb["pattern"], tb["ref"],
                    "是" if tb["theme_gradient"] else "否"))
    if result["metrics"]:
        lines.append("")
        lines.append("| 页 | 背景 | 色值 | 装饰层 | 透明层 | 特效 |")
        lines.append("|---|---|---|---|---|---|")
        for item in result["metrics"][:40]:
            bg = item["background"]
            color = "#" + bg["color"] if bg.get("color") else "—"
            lines.append("| %d | %s | %s | %d | %d | %d |" % (
                item["order"], bg["type"], color, item["bg_decor"],
                item["bg_transparent"], item["bg_effects"]))
        if len(result["metrics"]) > 40:
            lines.append("| … | 其余 %d 页省略 | | | | |"
                         % (len(result["metrics"]) - 40))
    lines.append("")

    for severity, label in (("P0", "P0 阻断项"), ("P1", "P1 优先项"), ("P2", "P2 打磨项")):
        items = [f for f in result["findings"] if f["severity"] == severity]
        lines.append("## %s（%d）" % (label, len(items)))
        lines.append("")
        if not items:
            lines.append("无。")
        else:
            for finding in items[:30]:
                page = "全局" if finding["slide"] == 0 else "第 %d 页" % finding["slide"]
                lines.append("- %s · %s · %s" % (page, finding["category"], finding["message"]))
            if len(items) > 30:
                lines.append("- … 另有 %d 条" % (len(items) - 30))
        lines.append("")

    lines.append("## 标题清单")
    lines.append("")
    if result["titles"]:
        for index, title in enumerate(result["titles"], start=1):
            lines.append("%d. %s" % (index, title))
    else:
        lines.append("未检测到标题占位符或标题文本。")
    lines.append("")

    lines.append("## 字体与颜色")
    lines.append("")
    lines.append("- 字体: %s" % ("、".join(result["fonts"]) or "未检测到显式字体"))
    lines.append("- 文本颜色: %s" % ("、".join("#" + c for c in result["text_colors"]) or "未检测到"))
    lines.append("- 填充颜色: %s" % ("、".join("#" + c for c in result["fill_colors"]) or "未检测到"))
    lines.append("- 备注: %d 页有备注（原稿备注默认保留；最终验收请加 --strict-notes）"
                 % result["notes_count"])
    lines.append("- 图表: %d 个；图片: %d 张" % (result["charts"], result["pictures"]))
    lines.append("")

    lines.append("## 需人工复核")
    lines.append("")
    lines.append("- 对比度（脚本无法可靠判断文字与背景关系）")
    lines.append("- 渲染后的溢出、碰撞、视觉平衡（Gate B）")
    lines.append("- 标题是否构成完整论证（Gate C）")
    lines.append("- 图片真实性与相关性")
    lines.append("")
    return "\n".join(lines)


def parse_args():
    parser = argparse.ArgumentParser(
        description="PPTX 去 AI 味审计（零依赖，标准库解析 OOXML）")
    parser.add_argument("deck", help=".pptx 文件路径")
    parser.add_argument("--md", help="输出 Markdown 报告路径")
    parser.add_argument("--json", dest="json_path", help="输出 JSON 报告路径")
    parser.add_argument("--min-body", type=float, default=18.0,
                        help="正文最小字号（pt，默认 18）")
    parser.add_argument("--strict-notes", action="store_true",
                        help="把任何备注都视为 P0")
    parser.add_argument("--template", action="store_true",
                        help="模板体检模式：忽略占位符/文案类问题，只检查设计")
    parser.add_argument("--compact", action="store_true",
                        help="精简 stdout 输出：按错误码聚合问题与页码，减少上下文消耗")
    parser.add_argument("--debug", action="store_true", help="显示异常堆栈")
    return parser.parse_args()


def print_compact(result):
    status = "PASS" if result["passed"] else "FAIL"
    bg = "PASS" if result["background_gate"] else f"FAIL({result['background_issues']})"
    mode = " [template]" if result.get("mode") == "template" else ""
    print(f"[audit]{mode} {result['file']} | {result['slide_count']}p | "
          f"{result['total']}/100 ({result['grade']}) {status} | "
          f"P0={result['p0']} P1={result['p1']} P2={result['p2']} | BG={bg}")
    print(f"[audit] fonts: {', '.join(result['fonts']) or 'none'} | "
          f"text_colors={len(result['text_colors'])} | charts={result['charts']} pics={result['pictures']}")
    groups = {}
    for f in result["findings"]:
        key = (f["severity"], f["code"])
        entry = groups.setdefault(key, {"slides": [], "sample": f["message"]})
        if f["slide"] == 0:
            if "global" not in entry["slides"]:
                entry["slides"].append("global")
        elif f["slide"] not in entry["slides"]:
            entry["slides"].append(f["slide"])
    order = {"P0": 0, "P1": 1, "P2": 2}
    for (sev, code), entry in sorted(groups.items(), key=lambda kv: (order[kv[0][0]], kv[0][1])):
        slides_str = ",".join(str(s) for s in entry["slides"][:12])
        if len(entry["slides"]) > 12:
            slides_str += f",+{len(entry['slides']) - 12}"
        print(f"  {sev} {code} [{slides_str}]: {entry['sample']}")


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass
    args = parse_args()
    try:
        result = audit(args)
    except AuditError as exc:
        print("[audit] 失败: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:  # noqa: BLE001
        if args.debug:
            raise
        print("[audit] 解析失败: %s（加 --debug 查看堆栈）" % exc, file=sys.stderr)
        return 2

    if args.md:
        Path(args.md).write_text(build_markdown(result), encoding="utf-8")
    if args.json_path:
        Path(args.json_path).write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.compact:
        print_compact(result)
        if args.md:
            print("[audit] Markdown: %s" % args.md)
        if args.json_path:
            print("[audit] JSON: %s" % args.json_path)
        return 0 if result["passed"] else 1

    print("[audit] %s" % result["file"])
    if result.get("mode") == "template":
        print("[audit] 模式: 模板体检（占位符/文案类问题已忽略）")
    print("[audit] 页数 %d | 总分 %d/100 (%s) | P0 %d / P1 %d / P2 %d"
          % (result["slide_count"], result["total"], result["grade"],
             result["p0"], result["p1"], result["p2"]))
    print("[audit] 字体: %s" % ("、".join(result["fonts"]) or "未检测到"))
    print("[audit] 背景闸门: %s（%d 项）"
          % ("通过" if result["background_gate"] else "未通过",
             result["background_issues"]))
    print("[audit] 结果: %s" % ("通过" if result["passed"] else "未通过"))
    for label in ("P0", "P1"):
        items = [f for f in result["findings"] if f["severity"] == label]
        for finding in items[:5]:
            page = "全局" if finding["slide"] == 0 else "第 %d 页" % finding["slide"]
            print("[audit] %s %s: %s" % (label, page, finding["message"]))
        if len(items) > 5:
            print("[audit] %s 另有 %d 条，见报告" % (label, len(items) - 5))
    if args.md:
        print("[audit] Markdown: %s" % args.md)
    if args.json_path:
        print("[audit] JSON: %s" % args.json_path)
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())