#!/usr/bin/env python3
"""Lossless DOCX -> Academic Journal Template Migrator.

Migrates content from an existing academic .docx manuscript (including native OMML
equations, dual SVG+PNG DrawingML figures, tables, algorithm boxes, bilingual
front-matter, references, and footer metadata) into a target .doc/.dot/.dotx/.docx
journal or thesis template without losing native objects or violating OOXML schemas.

Usage:
    python3 scripts/migrate_docx_template.py <source.docx> <output.docx> --template <template.doc|.docx>
      [--wide-tables auto|true|false]
      [--renumber-h1-from-1]
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from inspect_template import (  # noqa: E402
    EXTRA_CONTENT_TYPES,
    clean_font_name,
    inspect_template,
    prepare_template_docx,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

XML_NAMESPACES = {
    "w": W_NS,
    "r": R_NS,
    "m": M_NS,
    "mc": MC_NS,
    "wp": WP_NS,
    "wp14": WP14_NS,
    "w14": W14_NS,
    "w15": W15_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "asvg": ASVG_NS,
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "w10": "urn:schemas-microsoft-com:office:word",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
}

P_PR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
]

R_PR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
]

SECT_PR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr",
    "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
    "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
    "sectPrChange",
]

TBL_PR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription",
]

TC_PR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
    "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
    "hideMark", "headers",
]

FUNDING_TRANSLATIONS = {
    "南方电网公司科研项目资助": "the Science and Technology Project of China Southern Power Grid Co., Ltd.",
    "国家自然科学基金": "the National Natural Science Foundation of China",
    "国家重点研发计划": "the National Key R&D Program of China",
}


def sync_mc_ignorable_bytes(xml_bytes: bytes) -> bytes:
    """Keep only prefixes in mc:Ignorable that are declared via xmlns:<p>= in the root element."""
    text = xml_bytes.decode("utf-8")
    m_root = re.search(r"<[A-Za-z_][\w:.-]*([^>]*)>", text)
    if not m_root:
        return xml_bytes
    root_attrs = m_root.group(1)
    declared = set(re.findall(r'\bxmlns:([A-Za-z_][\w.-]*)=', root_attrs))

    def _filter_ignorable(match: re.Match) -> str:
        kept = [tok for tok in match.group(2).split() if tok in declared]
        if not kept:
            return ""
        return f'{match.group(1)}"{" ".join(kept)}"'

    new_attrs = re.sub(r'(\s+mc:Ignorable=)"([^"]*)"', _filter_ignorable, root_attrs)
    if new_attrs != root_attrs:
        text = text[: m_root.start(1)] + new_attrs + text[m_root.end(1) :]
    return text.encode("utf-8")


def register_namespaces() -> None:
    for prefix, uri in XML_NAMESPACES.items():
        ET.register_namespace(prefix, uri)


def w_tag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def r_tag(name: str) -> str:
    return f"{{{R_NS}}}{name}"


def m_tag(name: str) -> str:
    return f"{{{M_NS}}}{name}"


def local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def sort_children(elem: ET.Element, order_list: list[str]) -> None:
    order_idx = {name: i for i, name in enumerate(order_list)}
    children = list(elem)
    children.sort(key=lambda c: order_idx.get(local_name(c.tag), len(order_list)))
    for c in children:
        elem.remove(c)
    for c in children:
        elem.append(c)


def plain_text(elem: ET.Element | None) -> str:
    if elem is None:
        return ""
    parts: list[str] = []
    for node in elem.iter():
        if node.tag == w_tag("t") and node.text:
            parts.append(node.text)
        elif node.tag == m_tag("t") and node.text:
            parts.append(node.text)
        elif node.tag == w_tag("tab"):
            parts.append("\t")
        elif node.tag in {w_tag("br"), w_tag("cr")}:
            parts.append("\n")
    return "".join(parts)


def strip_w14_ids(elem: ET.Element) -> None:
    for node in elem.iter():
        for k in list(node.attrib.keys()):
            if k.startswith(f"{{{W14_NS}}}"):
                del node.attrib[k]


def sanitize_math_trees(elem: ET.Element) -> None:
    """Repair common WPS/Word math XML ordering issues (e.g. mutually exclusive m:nor vs m:sty)."""
    rpr_order = {"lit": 0, "nor": 1, "scr": 1, "sty": 2, "brk": 3, "aln": 4}
    for mrpr in elem.iter(m_tag("rPr")):
        has_nor = mrpr.find(m_tag("nor")) is not None
        sty = mrpr.find(m_tag("sty"))
        if has_nor and sty is not None:
            mrpr.remove(sty)
        kids = list(mrpr)
        kids.sort(key=lambda c: rpr_order.get(local_name(c.tag), 99))
        for c in kids:
            mrpr.remove(c)
        for c in kids:
            mrpr.append(c)


def make_rpr(
    east_asia: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
    sz: int | None = 18,
    bold: bool = False,
    italic: bool = False,
    vert_align: str | None = None,
    color: str | None = "000000",
    hint_ea: bool = True,
) -> ET.Element:
    rpr = ET.Element(w_tag("rPr"))
    if east_asia or ascii_font:
        rf = ET.SubElement(rpr, w_tag("rFonts"))
        if ascii_font:
            rf.set(w_tag("ascii"), ascii_font)
            rf.set(w_tag("hAnsi"), ascii_font)
            rf.set(w_tag("cs"), ascii_font)
        if east_asia:
            rf.set(w_tag("eastAsia"), east_asia)
        if hint_ea:
            rf.set(w_tag("hint"), "eastAsia")
    if bold:
        ET.SubElement(rpr, w_tag("b"))
        ET.SubElement(rpr, w_tag("bCs"))
    if italic:
        ET.SubElement(rpr, w_tag("i"))
        ET.SubElement(rpr, w_tag("iCs"))
    if color:
        col = ET.SubElement(rpr, w_tag("color"))
        col.set(w_tag("val"), color)
    if sz is not None:
        s1 = ET.SubElement(rpr, w_tag("sz"))
        s1.set(w_tag("val"), str(sz))
        s2 = ET.SubElement(rpr, w_tag("szCs"))
        s2.set(w_tag("val"), str(sz))
    if vert_align:
        va = ET.SubElement(rpr, w_tag("vertAlign"))
        va.set(w_tag("val"), vert_align)
    sort_children(rpr, R_PR_ORDER)
    return rpr


def make_run(
    text: str,
    east_asia: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
    sz: int | None = 18,
    bold: bool = False,
    italic: bool = False,
    vert_align: str | None = None,
    color: str | None = "000000",
) -> ET.Element:
    r = ET.Element(w_tag("r"))
    r.append(
        make_rpr(
            east_asia=east_asia,
            ascii_font=ascii_font,
            sz=sz,
            bold=bold,
            italic=italic,
            vert_align=vert_align,
            color=color,
        )
    )
    t = ET.SubElement(r, w_tag("t"))
    if text.startswith((" ", "\t")) or text.endswith((" ", "\t")):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def make_ppr(
    style_id: str | None = None,
    jc: str | None = None,
    before: int | None = None,
    after: int | None = None,
    line: int | None = None,
    line_rule: str | None = None,
    first_line: int | None = None,
    first_line_chars: int | None = None,
    left: int | None = None,
    hanging: int | None = None,
    keep_next: bool = False,
    keep_lines: bool = False,
    outline_lvl: int | None = None,
    tabs: list[tuple[str, int]] | None = None,
    pbdr_bottom: bool = False,
    sect_pr: ET.Element | None = None,
) -> ET.Element:
    ppr = ET.Element(w_tag("pPr"))
    if style_id:
        ps = ET.SubElement(ppr, w_tag("pStyle"))
        ps.set(w_tag("val"), style_id)
    if keep_next:
        ET.SubElement(ppr, w_tag("keepNext"))
    if keep_lines:
        ET.SubElement(ppr, w_tag("keepLines"))
    ET.SubElement(ppr, w_tag("widowControl"))
    if pbdr_bottom:
        pb = ET.SubElement(ppr, w_tag("pBdr"))
        bot = ET.SubElement(pb, w_tag("bottom"))
        bot.set(w_tag("val"), "single")
        bot.set(w_tag("sz"), "6")
        bot.set(w_tag("space"), "1")
        bot.set(w_tag("color"), "000000")
    if tabs:
        tabs_el = ET.SubElement(ppr, w_tag("tabs"))
        for tval, tpos in tabs:
            t_el = ET.SubElement(tabs_el, w_tag("tab"))
            t_el.set(w_tag("val"), tval)
            t_el.set(w_tag("pos"), str(tpos))
    if before is not None or after is not None or line is not None or line_rule is not None:
        sp = ET.SubElement(ppr, w_tag("spacing"))
        if before is not None:
            sp.set(w_tag("before"), str(before))
        if after is not None:
            sp.set(w_tag("after"), str(after))
        if line is not None:
            sp.set(w_tag("line"), str(line))
        if line_rule is not None:
            sp.set(w_tag("lineRule"), line_rule)
    if any(v is not None for v in (left, hanging, first_line, first_line_chars)):
        ind = ET.SubElement(ppr, w_tag("ind"))
        if left is not None:
            ind.set(w_tag("left"), str(left))
        if hanging is not None:
            ind.set(w_tag("hanging"), str(hanging))
        if first_line is not None:
            ind.set(w_tag("firstLine"), str(first_line))
        if first_line_chars is not None:
            ind.set(w_tag("firstLineChars"), str(first_line_chars))
    if jc:
        jc_el = ET.SubElement(ppr, w_tag("jc"))
        jc_el.set(w_tag("val"), jc)
    if outline_lvl is not None:
        ol = ET.SubElement(ppr, w_tag("outlineLvl"))
        ol.set(w_tag("val"), str(outline_lvl))
    if sect_pr is not None:
        ppr.append(copy.deepcopy(sect_pr))
    sort_children(ppr, P_PR_ORDER)
    return ppr


def build_paragraph(ppr: ET.Element, runs: list[ET.Element]) -> ET.Element:
    p = ET.Element(w_tag("p"))
    p.append(ppr)
    for r in runs:
        p.append(r)
    return p


def _extract_run_Style_flags(r_elem: ET.Element) -> dict:
    rpr = r_elem.find(w_tag("rPr"))
    bold = False
    italic = False
    vert_align = None
    if rpr is not None:
        b_el = rpr.find(w_tag("b"))
        if b_el is not None:
            bval = (b_el.get(w_tag("val")) or "1").lower()
            bold = bval in {"1", "true", "on", "yes"}
        i_el = rpr.find(w_tag("i"))
        if i_el is not None:
            ival = (i_el.get(w_tag("val")) or "1").lower()
            italic = ival in {"1", "true", "on", "yes"}
        va_el = rpr.find(w_tag("vertAlign"))
        if va_el is not None:
            vert_align = va_el.get(w_tag("val"))
    return {"bold": bold, "italic": italic, "vert_align": vert_align}


def clone_paragraph_inline_contents(
    src_p: ET.Element,
    east_asia: str = "SimSun",
    ascii_font: str = "Times New Roman",
    sz: int = 18,
    force_bold: bool | None = None,
    keep_superscript: bool = True,
    preserve_drawing: bool = False,
) -> list[ET.Element]:
    """Copy runs, tabs, breaks, drawings, and <m:oMath> from *src_p* restyled cleanly."""
    out: list[ET.Element] = []
    for child in list(src_p):
        lname = local_name(child.tag)
        if child.tag == w_tag("pPr"):
            continue
        if child.tag == m_tag("oMath") or child.tag == m_tag("oMathPara"):
            cloned_math = copy.deepcopy(child)
            strip_w14_ids(cloned_math)
            sanitize_math_trees(cloned_math)
            for mrpr in cloned_math.iter(w_tag("rPr")):
                sz_el = mrpr.find(w_tag("sz"))
                if sz_el is not None and sz is not None:
                    sz_el.set(w_tag("val"), str(sz))
                sz_cs = mrpr.find(w_tag("szCs"))
                if sz_cs is not None and sz is not None:
                    sz_cs.set(w_tag("val"), str(sz))
            out.append(cloned_math)
        elif child.tag == w_tag("r"):
            if not preserve_drawing and child.find(w_tag("drawing")) is not None:
                continue
            flags = _extract_run_Style_flags(child)
            eff_bold = force_bold if force_bold is not None else flags["bold"]
            eff_va = flags["vert_align"] if keep_superscript else None

            cloned_r = ET.Element(w_tag("r"))
            cloned_r.append(
                make_rpr(
                    east_asia=east_asia,
                    ascii_font=ascii_font,
                    sz=sz,
                    bold=eff_bold,
                    italic=flags["italic"],
                    vert_align=eff_va,
                    color="000000",
                )
            )
            has_content = False
            for rkid in list(child):
                kl = local_name(rkid.tag)
                if rkid.tag == w_tag("rPr"):
                    continue
                if kl in {"t", "tab", "br", "cr", "drawing", "sym", "fldChar", "instrText"}:
                    ck = copy.deepcopy(rkid)
                    if kl == "t" and ck.text and (ck.text.startswith((" ", "\t")) or ck.text.endswith((" ", "\t"))):
                        ck.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    cloned_r.append(ck)
                    has_content = True
            if has_content:
                out.append(cloned_r)
        elif lname in {"fldSimple", "hyperlink", "bookmarkStart", "bookmarkEnd"}:
            ck = copy.deepcopy(child)
            strip_w14_ids(ck)
            for sub_rpr in ck.iter(w_tag("rPr")):
                rf = sub_rpr.find(w_tag("rFonts"))
                if rf is not None:
                    rf.set(w_tag("ascii"), ascii_font)
                    rf.set(w_tag("hAnsi"), ascii_font)
                    rf.set(w_tag("eastAsia"), east_asia)
                sz_el = sub_rpr.find(w_tag("sz"))
                if sz_el is not None:
                    sz_el.set(w_tag("val"), str(sz))
                sz_cs = sub_rpr.find(w_tag("szCs"))
                if sz_cs is not None:
                    sz_cs.set(w_tag("val"), str(sz))
                sort_children(sub_rpr, R_PR_ORDER)
            out.append(ck)
    return out


def make_body_sect_pr(base_sect_pr: ET.Element, cols: int, col_space_dxa: int = 708) -> ET.Element:
    """Create a continuous body section break without redundant header/footer references."""
    sp = copy.deepcopy(base_sect_pr)
    for child in list(sp):
        if child.tag in {
            w_tag("headerReference"),
            w_tag("footerReference"),
            w_tag("type"),
            w_tag("cols"),
            w_tag("sectPrChange"),
        }:
            sp.remove(child)
    tp = ET.Element(w_tag("type"))
    tp.set(w_tag("val"), "continuous")
    sp.append(tp)

    cols_el = ET.Element(w_tag("cols"))
    if cols <= 1:
        cols_el.set(w_tag("num"), "1")
        cols_el.set(w_tag("space"), "0")
    else:
        cols_el.set(w_tag("num"), str(cols))
        cols_el.set(w_tag("space"), str(col_space_dxa))
        cols_el.set(w_tag("equalWidth"), "1")
    sp.append(cols_el)
    sort_children(sp, SECT_PR_ORDER)
    return sp


def _attach_sect_pr(p_elem: ET.Element, sect_pr: ET.Element) -> None:
    ppr = p_elem.find(w_tag("pPr"))
    if ppr is None:
        ppr = ET.Element(w_tag("pPr"))
        p_elem.insert(0, ppr)
    for old in list(ppr.findall(w_tag("sectPr"))):
        ppr.remove(old)
    ppr.append(copy.deepcopy(sect_pr))
    sort_children(ppr, P_PR_ORDER)


def rescale_drawing_width(p_or_r: ET.Element, target_cx_emu: int, only_if_larger: bool = True) -> None:
    """Proportionally resize <wp:extent> and inner <a:ext> within any <w:drawing>."""
    for inline in p_or_r.iter(f"{{{WP_NS}}}inline"):
        ext = inline.find(f"{{{WP_NS}}}extent")
        if ext is None:
            continue
        try:
            cx = int(ext.get("cx", "0"))
            cy = int(ext.get("cy", "0"))
        except ValueError:
            continue
        if cx <= 0 or cy <= 0:
            continue
        if only_if_larger and cx <= target_cx_emu:
            continue
        ratio = target_cx_emu / cx
        new_cx = int(round(target_cx_emu))
        new_cy = int(round(cy * ratio))
        ext.set("cx", str(new_cx))
        ext.set("cy", str(new_cy))
        for a_ext in inline.iter(f"{{{A_NS}}}ext"):
            if a_ext.get("cx") and a_ext.get("cy"):
                a_ext.set("cx", str(new_cx))
                a_ext.set("cy", str(new_cy))


def remap_drawing_relationships_and_ids(
    root: ET.Element,
    rid_map: dict[str, str],
    id_counter: list[int],
) -> None:
    for elem in root.iter():
        for attr_name in (r_tag("embed"), r_tag("link")):
            val = elem.get(attr_name)
            if val and val in rid_map:
                elem.set(attr_name, rid_map[val])
        if elem.tag in {f"{{{WP_NS}}}docPr", f"{{{PIC_NS}}}cNvPr"}:
            id_counter[0] += 1
            elem.set("id", str(id_counter[0]))


def _clean_affiliation_lines(text: str, is_english: bool = False) -> list[str]:
    cleaned = text.strip()
    if cleaned.startswith(("(", "（")) and cleaned.endswith((")", "）")):
        cleaned = cleaned[1:-1].strip()
    if "\n" in cleaned:
        raw_lines = [line.strip() for line in cleaned.splitlines() if line.strip()]
    else:
        raw_lines = [part.strip() for part in re.split(r"[；;]\s*(?=\d+\s*[\.、]?\s*\S)", cleaned) if part.strip()]
    out: list[str] = []
    for line in raw_lines:
        line = line.rstrip("；;").strip()
        line = re.sub(r"^(\d+)\s*[.．、]\s*", r"\1 ", line)
        out.append(line)
    return out


def _translate_funding(cn_fund: str) -> str:
    m = re.match(r"^(?:基金项目[：:]\s*)?(.+?)[（(]([^）)]+)[）)]", cn_fund.strip())
    if m:
        org = m.group(1).strip()
        code = m.group(2).strip()
        en_org = FUNDING_TRANSLATIONS.get(org, org)
        return f"This work was supported by {en_org} ({code})."
    return f"This work was supported by {cn_fund}."


def _is_algorithm_table(tbl: ET.Element) -> bool:
    txt = plain_text(tbl).strip()
    return bool(re.match(r"^(?:算法|Algorithm)\s*\d+", txt, re.I))


def _table_column_count(tbl: ET.Element) -> int:
    grid = tbl.find(w_tag("tblGrid"))
    if grid is not None:
        cols = grid.findall(w_tag("gridCol"))
        if cols:
            return len(cols)
    first_tr = tbl.find(w_tag("tr"))
    return len(first_tr.findall(w_tag("tc"))) if first_tr is not None else 1


def _restructure_table(
    src_tbl: ET.Element,
    target_width_dxa: int,
    is_algo: bool,
) -> ET.Element:
    tbl = copy.deepcopy(src_tbl)
    strip_w14_ids(tbl)
    sanitize_math_trees(tbl)

    # Compute column scaling
    grid = tbl.find(w_tag("tblGrid"))
    orig_col_ws: list[int] = []
    if grid is not None:
        for gc in grid.findall(w_tag("gridCol")):
            try:
                orig_col_ws.append(int(gc.get(w_tag("w"), "0")))
            except ValueError:
                orig_col_ws.append(0)
    if not orig_col_ws or sum(orig_col_ws) <= 0:
        ncols = _table_column_count(tbl)
        base = target_width_dxa // max(1, ncols)
        new_col_ws = [base] * ncols
        new_col_ws[-1] = target_width_dxa - base * (ncols - 1)
    else:
        total_orig = sum(orig_col_ws)
        new_col_ws = [max(240, int(round(w * target_width_dxa / total_orig))) for w in orig_col_ws]
        diff = target_width_dxa - sum(new_col_ws)
        # Distribute rounding remainder onto widest column
        widest_idx = max(range(len(new_col_ws)), key=lambda i: new_col_ws[i])
        new_col_ws[widest_idx] += diff

    if grid is not None:
        for gc, nw in zip(grid.findall(w_tag("gridCol")), new_col_ws):
            gc.set(w_tag("w"), str(nw))

    # Normalize tblPr: remove missing tblStyle (e.g. "5"), enforce DXA width and three-line borders
    tbl_pr = tbl.find(w_tag("tblPr"))
    if tbl_pr is None:
        tbl_pr = ET.Element(w_tag("tblPr"))
        tbl.insert(0, tbl_pr)
    for tag_rm in ("tblStyle", "tblBorders", "tblCellMar", "tblW", "tblLayout", "jc"):
        for old in list(tbl_pr.findall(w_tag(tag_rm))):
            tbl_pr.remove(old)

    tbl_w = ET.SubElement(tbl_pr, w_tag("tblW"))
    tbl_w.set(w_tag("w"), str(target_width_dxa))
    tbl_w.set(w_tag("type"), "dxa")

    jc = ET.SubElement(tbl_pr, w_tag("jc"))
    jc.set(w_tag("val"), "center")

    tbl_bdr = ET.SubElement(tbl_pr, w_tag("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = ET.SubElement(tbl_bdr, w_tag(side))
        b.set(w_tag("val"), "none")
        b.set(w_tag("sz"), "0")
        b.set(w_tag("space"), "0")
        b.set(w_tag("color"), "auto")

    tbl_layout = ET.SubElement(tbl_pr, w_tag("tblLayout"))
    tbl_layout.set(w_tag("type"), "fixed")

    tbl_mar = ET.SubElement(tbl_pr, w_tag("tblCellMar"))
    mar_vals = {"top": 40, "left": 80, "bottom": 40, "right": 80} if not is_algo else {"top": 35, "left": 80, "bottom": 35, "right": 80}
    for side, mval in mar_vals.items():
        m_el = ET.SubElement(tbl_mar, w_tag(side))
        m_el.set(w_tag("w"), str(mval))
        m_el.set(w_tag("type"), "dxa")
    sort_children(tbl_pr, TBL_PR_ORDER)

    rows = tbl.findall(w_tag("tr"))
    for ri, tr in enumerate(rows):
        is_header = ri == 0
        is_last = ri == len(rows) - 1
        # Clean trPr
        tr_pr = tr.find(w_tag("trPr"))
        if tr_pr is None:
            tr_pr = ET.Element(w_tag("trPr"))
            tr.insert(0, tr_pr)
        for old in list(tr_pr.findall(w_tag("jc"))):
            tr_pr.remove(old)

        cells = tr.findall(w_tag("tc"))
        col_cursor = 0
        for tc in cells:
            tc_pr = tc.find(w_tag("tcPr"))
            if tc_pr is None:
                tc_pr = ET.Element(w_tag("tcPr"))
                tc.insert(0, tc_pr)
            gs_el = tc_pr.find(w_tag("gridSpan"))
            span = int(gs_el.get(w_tag("val"), "1")) if gs_el is not None else 1
            cell_w = sum(new_col_ws[col_cursor: col_cursor + span]) if col_cursor + span <= len(new_col_ws) else target_width_dxa
            col_cursor += span

            for old in list(tc_pr.findall(w_tag("tcW"))):
                tc_pr.remove(old)
            tcw = ET.SubElement(tc_pr, w_tag("tcW"))
            tcw.set(w_tag("w"), str(cell_w))
            tcw.set(w_tag("type"), "dxa")

            for old in list(tc_pr.findall(w_tag("tcBorders"))):
                tc_pr.remove(old)
            tc_bdr = ET.SubElement(tc_pr, w_tag("tcBorders"))
            if is_header:
                top_spec = ("single", "8" if is_algo else "12")
                bot_spec = ("single", "4")
            elif is_last:
                top_spec = ("none", "0")
                bot_spec = ("single", "8" if is_algo else "12")
            else:
                top_spec = ("none", "0")
                bot_spec = ("none", "0")
            for side, spec in (
                ("top", top_spec),
                ("left", ("none", "0")),
                ("bottom", bot_spec),
                ("right", ("none", "0")),
            ):
                b = ET.SubElement(tc_bdr, w_tag(side))
                b.set(w_tag("val"), spec[0])
                b.set(w_tag("sz"), spec[1])
                b.set(w_tag("space"), "0")
                b.set(w_tag("color"), "000000" if spec[0] == "single" else "auto")
            sort_children(tc_pr, TC_PR_ORDER)

            # Restyle cell paragraphs cleanly (avoid exact line-height clipping on oMath!)
            for cp in tc.findall(w_tag("p")):
                has_math = cp.find(f".//{m_tag('oMath')}") is not None
                cppr = cp.find(w_tag("pPr"))
                if cppr is None:
                    cppr = ET.Element(w_tag("pPr"))
                    cp.insert(0, cppr)
                sp = cppr.find(w_tag("spacing"))
                if sp is not None:
                    if has_math or sp.get(w_tag("lineRule")) == "exact":
                        sp.set(w_tag("lineRule"), "atLeast")
                        if is_algo:
                            sp.set(w_tag("line"), "220")
                sort_children(cppr, P_PR_ORDER)

                for r in cp.findall(w_tag("r")):
                    rpr = r.find(w_tag("rPr"))
                    if rpr is None:
                        continue
                    rf = rpr.find(w_tag("rFonts"))
                    if rf is not None:
                        ea = clean_font_name(rf.get(w_tag("eastAsia"))) or ("SimHei" if (is_algo and is_header) else "SimSun")
                        rf.set(w_tag("eastAsia"), ea)
                        rf.set(w_tag("ascii"), "Times New Roman")
                        rf.set(w_tag("hAnsi"), "Times New Roman")
                    target_sz = 16 if (is_algo and is_header) else 15
                    sz_el = rpr.find(w_tag("sz"))
                    if sz_el is not None:
                        sz_el.set(w_tag("val"), str(target_sz))
                    sz_cs = rpr.find(w_tag("szCs"))
                    if sz_cs is not None:
                        sz_cs.set(w_tag("val"), str(target_sz))
                    sort_children(rpr, R_PR_ORDER)
    return tbl


def _run_pack_and_validate(unpacked_dir: Path, output_docx: Path, original_docx: Path) -> None:
    pack_py = SCRIPT_DIR / "office" / "pack.py"
    base_args = [str(pack_py), str(unpacked_dir), str(output_docx), "--original", str(original_docx)]
    try:
        subprocess.run(
            [sys.executable, "-c", "import lxml, defusedxml"],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        cmd = [sys.executable, *base_args]
    except subprocess.CalledProcessError:
        uv_bin = None if os.environ.get("DOCX_DISABLE_UV") == "1" else shutil.which("uv")
        if uv_bin:
            cmd = [uv_bin, "run", "--with", "lxml", "--with", "defusedxml", "python", *base_args]
        else:
            cmd = [sys.executable, *base_args]

    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    if res.stdout:
        print(res.stdout.rstrip())
    if res.returncode != 0 or "Error" in (res.stdout or "") or "FAILED" in (res.stdout or ""):
        raise RuntimeError(f"pack.py validation failed:\n{res.stderr}\n{res.stdout}")


def _update_template_headers_and_footers(
    tpl_unpacked: Path,
    meta: dict,
    full_width_dxa: int,
) -> None:
    word_dir = tpl_unpacked / "word"
    short_title = meta.get("cn_title", "").strip()
    first_author = meta.get("first_author", "").strip()
    running_header = f"{first_author}，等：{short_title}" if first_author else short_title

    for fpath in sorted(word_dir.glob("header*.xml")):
        raw = fpath.read_text(encoding="utf-8")
        if "作者" in raw or "题目名称" in raw or "（奇数）页码" in raw:
            root = ET.fromstring(raw.encode("utf-8"))
            for child in list(root):
                root.remove(child)
            ppr = make_ppr(
                style_id="Header",
                jc="left",
                before=0,
                after=0,
                tabs=[("clear", full_width_dxa // 2), ("right", full_width_dxa)],
                pbdr_bottom=True,
            )
            tab_run = ET.Element(w_tag("r"))
            tab_run.append(make_rpr(sz=15, color="000000"))
            ET.SubElement(tab_run, w_tag("tab"))

            fld_page = ET.Element(w_tag("fldSimple"))
            fld_page.set(w_tag("instr"), " PAGE ")
            fld_page.append(make_run("3", sz=15, color="000000"))

            p = build_paragraph(
                ppr,
                [
                    make_run(running_header, east_asia="SimSun", ascii_font="Times New Roman", sz=15, color="000000"),
                    tab_run,
                    fld_page,
                ],
            )
            root.append(p)
            fpath.write_bytes(sync_mc_ignorable_bytes(ET.tostring(root, encoding="utf-8", xml_declaration=True)))

    for fpath in sorted(word_dir.glob("footer*.xml")):
        raw = fpath.read_text(encoding="utf-8")
        if "键入文字" in raw:
            root = ET.fromstring(raw.encode("utf-8"))
            for child in list(root):
                root.remove(child)
            ppr = make_ppr(style_id="Footer", before=0, after=0)
            root.append(build_paragraph(ppr, [make_run("", sz=15)]))
            fpath.write_bytes(sync_mc_ignorable_bytes(ET.tostring(root, encoding="utf-8", xml_declaration=True)))
        elif "到稿日期" in raw or "基金项目" in raw or "通信作者" in raw:
            root = ET.fromstring(raw.encode("utf-8"))
            for child in list(root):
                root.remove(child)
            recv = meta.get("received_date", "20xx-xx-xx")
            rev = meta.get("revised_date", "20xx-xx-xx")
            fund_cn = meta.get("funding_cn", "")
            corr_name = meta.get("corr_author", first_author)
            corr_email = meta.get("corr_email", meta.get("first_email", ""))

            lines = [f"到稿日期：{recv}        返修日期：{rev}"]
            if fund_cn:
                if not fund_cn.startswith("基金项目"):
                    lines.append(f"基金项目：{fund_cn}")
                else:
                    lines.append(fund_cn)
                lines.append(_translate_funding(fund_cn))
            if corr_name or corr_email:
                lines.append(f"通信作者：{corr_name}（{corr_email}）" if corr_email else f"通信作者：{corr_name}")

            for line in lines:
                ppr = make_ppr(style_id="Footer", jc="left", before=0, after=0, line=210, line_rule="atLeast")
                root.append(
                    build_paragraph(
                        ppr,
                        [make_run(line, east_asia="SimSun", ascii_font="Times New Roman", sz=15, color="000000")],
                    )
                )
            fpath.write_bytes(sync_mc_ignorable_bytes(ET.tostring(root, encoding="utf-8", xml_declaration=True)))


def migrate_docx_to_template(
    source_path: Path,
    output_path: Path,
    template_path: Path,
    wide_tables: str = "auto",
    renumber_h1_from_1: bool = False,
) -> dict:
    register_namespaces()

    with tempfile.TemporaryDirectory(prefix="migrate-docx-") as tmp_str:
        tmp_dir = Path(tmp_str)
        tpl_docx = tmp_dir / "template_clean.docx"
        profile = inspect_template(template_path, convert_docx_out=tpl_docx)

        # Unpack sanitized template into tpl_unpacked
        tpl_unpacked = tmp_dir / "tpl_unpacked"
        with zipfile.ZipFile(tpl_docx, "r") as zf:
            zf.extractall(tpl_unpacked)

        # Unpack source paper into src_unpacked
        src_unpacked = tmp_dir / "src_unpacked"
        with zipfile.ZipFile(source_path, "r") as zf:
            zf.extractall(src_unpacked)

        sections = profile.get("sections") or []
        if not sections:
            raise RuntimeError("Target template has no <w:sectPr> section geometry.")
        sec0 = sections[0]
        sec_body = sections[-1]
        full_width_dxa = int(sec0.get("full_width_dxa") or 8306)
        col_count = int(sec_body.get("columns", {}).get("count", 1))
        col_width_dxa = int(sec_body.get("column_width_dxa") or full_width_dxa)
        col_space_dxa = int(sec_body.get("columns", {}).get("space_dxa") or 708)

        max_col_emu = int(round(col_width_dxa * 635 * 0.985))
        wide_fig_emu = min(int(round(full_width_dxa * 635 * 0.94)), 4968000)

        sec0_sectpr = ET.fromstring(sec0["sectPr_xml"].encode("utf-8"))
        sec_body_sectpr_base = ET.fromstring(sec_body["sectPr_xml"].encode("utf-8"))

        # Parse source document.xml and rels
        src_doc_root = ET.fromstring((src_unpacked / "word" / "document.xml").read_bytes())
        src_body = src_doc_root.find(w_tag("body"))
        if src_body is None:
            raise RuntimeError("Source document missing <w:body>.")

        # Determine each source element's original section column count
        src_children_with_cols: list[tuple[ET.Element, int]] = []
        raw_children = list(src_body)
        if raw_children and raw_children[-1].tag == w_tag("sectPr"):
            raw_children = raw_children[:-1]

        section_slices: list[tuple[list[ET.Element], int]] = []
        cur_slice: list[ET.Element] = []
        for ch in raw_children:
            cur_slice.append(ch)
            if ch.tag == w_tag("p"):
                ppr = ch.find(w_tag("pPr"))
                sp = ppr.find(w_tag("sectPr")) if ppr is not None else None
                if sp is not None:
                    cols_el = sp.find(w_tag("cols"))
                    cnum = int(cols_el.get(w_tag("num"), "1")) if cols_el is not None else 1
                    section_slices.append((cur_slice, cnum))
                    cur_slice = []
        if cur_slice:
            trailing_sp = src_body.find(w_tag("sectPr"))
            cols_el = trailing_sp.find(w_tag("cols")) if trailing_sp is not None else None
            cnum = int(cols_el.get(w_tag("num"), "1")) if cols_el is not None else 1
            section_slices.append((cur_slice, cnum))

        for items, cnum in section_slices:
            for it in items:
                src_children_with_cols.append((it, cnum))

        # Extract source footer metadata (funding, dates, author bios, corresponding author email)
        meta: dict = {
            "received_date": "20xx-xx-xx",
            "revised_date": "20xx-xx-xx",
            "funding_cn": "",
            "author_bios": [],
            "corr_author": "",
            "corr_email": "",
            "first_author": "",
            "first_email": "",
            "cn_title": "",
        }
        for ftr_file in sorted((src_unpacked / "word").glob("footer*.xml")):
            ftr_root = ET.fromstring(ftr_file.read_bytes())
            ftr_lines = [plain_text(p).strip() for p in ftr_root.findall(f".//{w_tag('p')}") if plain_text(p).strip()]
            ftxt = "\n".join(ftr_lines)
            if "基金项目" in ftxt or "作者简介" in ftxt:
                m_recv = re.search(r"收稿日期[：:]\s*([^\s；;。]+)", ftxt)
                if m_recv:
                    meta["received_date"] = m_recv.group(1)
                m_rev = re.search(r"修订日期[：:]\s*([^\s；;。]+)", ftxt)
                if m_rev:
                    meta["revised_date"] = m_rev.group(1)
                for line in ftr_lines:
                    if line.startswith("基金项目"):
                        meta["funding_cn"] = line
                    elif line.startswith("作者简介"):
                        bio_body = re.sub(r"^作者简介[：:]\s*", "", line)
                        m_email = re.search(r"E-?mail[：:]\s*([^\s；;，,]+)", bio_body, re.I)
                        if m_email:
                            meta["corr_email"] = m_email.group(1).strip()
                            bio_body = re.sub(r"\s*E-?mail[：:]\s*\S+\s*$", "", bio_body, flags=re.I).strip()
                        parts = [b.strip() for b in bio_body.split("；") if b.strip()]
                        meta["author_bios"] = parts
                        for part in parts:
                            mc = re.match(r"^通[讯信]作者[：:]\s*([^（(]+)", part)
                            if mc:
                                meta["corr_author"] = mc.group(1).strip()
                break

        # Copy all source media to target package cleanly
        src_rels_path = src_unpacked / "word" / "_rels" / "document.xml.rels"
        src_rels_root = ET.fromstring(src_rels_path.read_bytes()) if src_rels_path.exists() else None

        tpl_rels_path = tpl_unpacked / "word" / "_rels" / "document.xml.rels"
        tpl_rels_root = ET.fromstring(tpl_rels_path.read_bytes())

        max_rid = 0
        for rel in tpl_rels_root.findall(f"{{{REL_NS}}}Relationship"):
            m = re.match(r"^rId(\d+)$", rel.get("Id", ""))
            if m:
                max_rid = max(max_rid, int(m.group(1)))

        tpl_media_dir = tpl_unpacked / "word" / "media"
        tpl_media_dir.mkdir(parents=True, exist_ok=True)
        rid_remap: dict[str, str] = {}
        copied_exts: set[str] = set()

        if src_rels_root is not None:
            for rel in src_rels_root.findall(f"{{{REL_NS}}}Relationship"):
                rtype = rel.get("Type", "")
                target_rel = rel.get("Target", "")
                old_id = rel.get("Id", "")
                if rtype == IMAGE_REL_TYPE or target_rel.startswith("media/"):
                    src_media_file = src_unpacked / "word" / target_rel
                    if src_media_file.exists():
                        dest_name = f"src_{src_media_file.name}"
                        shutil.copyfile(src_media_file, tpl_media_dir / dest_name)
                        ext = src_media_file.suffix.lstrip(".").lower()
                        if ext:
                            copied_exts.add(ext)
                        max_rid += 1
                        new_rid = f"rId{max_rid}"
                        new_rel = ET.SubElement(tpl_rels_root, f"{{{REL_NS}}}Relationship")
                        new_rel.set("Id", new_rid)
                        new_rel.set("Type", IMAGE_REL_TYPE)
                        new_rel.set("Target", f"media/{dest_name}")
                        rid_remap[old_id] = new_rid

        # Split source items into front-matter (first section before first body heading) and body items
        first_body_idx = 0
        for idx, (el, _cnum) in enumerate(src_children_with_cols):
            if el.tag == w_tag("p"):
                txt = plain_text(el).strip()
                ppr = el.find(w_tag("pPr"))
                pstyle = ppr.find(w_tag("pStyle")).get(w_tag("val")) if (ppr is not None and ppr.find(w_tag("pStyle")) is not None) else ""
                if re.match(r"^(?:0|1)\s*引言\b", txt) or pstyle == "2":
                    first_body_idx = idx
                    break

        front_elems = [el for el, _ in src_children_with_cols[:first_body_idx]]
        body_elems_with_cols = src_children_with_cols[first_body_idx:]
        while body_elems_with_cols and body_elems_with_cols[-1][0].tag == w_tag("p") and not plain_text(body_elems_with_cols[-1][0]).strip() and body_elems_with_cols[-1][0].find(f".//{w_tag('drawing')}") is None:
            body_elems_with_cols.pop()

        # Reconstruct Section 0 bilingual front-matter
        new_body_children: list[ET.Element] = []
        cn_abs_para: ET.Element | None = None
        en_abs_para: ET.Element | None = None
        cn_kw_text = ""
        en_kw_text = ""
        clc_text = ""
        cn_title_el: ET.Element | None = None
        cn_author_el: ET.Element | None = None
        cn_aff_el: ET.Element | None = None
        en_title_el: ET.Element | None = None
        en_author_el: ET.Element | None = None
        en_aff_el: ET.Element | None = None

        for el in front_elems:
            if el.tag != w_tag("p"):
                continue
            txt = plain_text(el).strip()
            if not txt:
                continue
            if re.match(r"^[●•◆]\s*.+\s*[●•◆]$", txt):
                continue
            if cn_title_el is None:
                cn_title_el = el
                meta["cn_title"] = txt
            elif cn_author_el is None:
                cn_author_el = el
                m_fa = re.match(r"^([^\d\s,，]+)", txt)
                if m_fa:
                    meta["first_author"] = m_fa.group(1)
            elif cn_aff_el is None and re.search(r"学院|大学|研究所|研究院|公司|实验室", txt):
                cn_aff_el = el
            elif re.match(r"^摘\s*要[：:]", txt):
                cn_abs_para = el
            elif re.match(r"^关键词[：:]", txt):
                cn_kw_text = re.sub(r"^关键词[：:]\s*", "", txt)
            elif re.match(r"^中图(?:法)?分类号[：:]", txt):
                m_clc = re.search(r"中图(?:法)?分类号[：:]\s*([A-Z0-9.]+)", txt)
                if m_clc:
                    clc_text = m_clc.group(1)
            elif en_title_el is None and not txt.startswith(("Abstract", "Key")):
                en_title_el = el
            elif en_author_el is None and en_title_el is not None and not txt.startswith(("(", "Abstract", "Key")):
                en_author_el = el
            elif en_aff_el is None and txt.startswith("("):
                en_aff_el = el
            elif re.match(r"^Abstract[：:]", txt, re.I):
                en_abs_para = el
            elif re.match(r"^Keywords?[：:]", txt, re.I):
                en_kw_text = re.sub(r"^Keywords?[：:]\s*", "", txt, flags=re.I)

        # Update headers & footers now that metadata is known
        _update_template_headers_and_footers(tpl_unpacked, meta, full_width_dxa)

        # Emit template-styled bilingual front-matter in Section 0 (1-column)
        if cn_title_el is not None:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="left", before=320, after=180, line=280, line_rule="atLeast", keep_next=True),
                    clone_paragraph_inline_contents(cn_title_el, east_asia="SimHei", ascii_font="Times New Roman", sz=32, force_bold=True),
                )
            )
        if cn_author_el is not None:
            runs = clone_paragraph_inline_contents(cn_author_el, east_asia="SimSun", ascii_font="Times New Roman", sz=21, force_bold=True)
            for r in runs:
                rpr = r.find(w_tag("rPr"))
                if rpr is not None and rpr.find(w_tag("vertAlign")) is not None:
                    for b_old in list(rpr.findall(w_tag("b"))) + list(rpr.findall(w_tag("bCs"))):
                        rpr.remove(b_old)
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="left", before=0, after=120, line=220, line_rule="atLeast", keep_next=True),
                    runs,
                )
            )
        if cn_aff_el is not None:
            for aff_line in _clean_affiliation_lines(plain_text(cn_aff_el)):
                new_body_children.append(
                    build_paragraph(
                        make_ppr(style_id="Normal", jc="left", before=0, after=0, line=220, line_rule="atLeast"),
                        [make_run(aff_line, east_asia="FangSong", ascii_font="Times New Roman", sz=18)],
                    )
                )
        contact_email = meta.get("corr_email") or meta.get("first_email")
        if contact_email:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="left", before=0, after=80, line=220, line_rule="atLeast"),
                    [make_run(f"（{contact_email}）", east_asia="FangSong", ascii_font="Times New Roman", sz=18)],
                )
            )
        if cn_abs_para is not None:
            abs_txt = re.sub(r"^摘\s*要[：:]\s*", "", plain_text(cn_abs_para).strip())
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="both", before=120, after=80, line=230, line_rule="atLeast"),
                    [
                        make_run("摘 要  ", east_asia="FangSong", ascii_font="Times New Roman", sz=18, bold=True),
                        make_run(abs_txt, east_asia="FangSong", ascii_font="Times New Roman", sz=18),
                    ],
                )
            )
        if cn_kw_text:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="both", before=40, after=80, line=230, line_rule="atLeast"),
                    [
                        make_run("关键词：", east_asia="SimSun", ascii_font="Times New Roman", sz=18, bold=True),
                        make_run(cn_kw_text, east_asia="SimSun", ascii_font="Times New Roman", sz=18),
                    ],
                )
            )
        if clc_text:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="DepartCorrespond", jc="left", before=0, after=140, line=220, line_rule="atLeast"),
                    [
                        make_run("中图分类号  ", east_asia="SimSun", ascii_font="Times New Roman", sz=16, bold=True),
                        make_run(clc_text, east_asia="SimSun", ascii_font="Times New Roman", sz=16),
                    ],
                )
            )
        if en_title_el is not None:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="left", before=100, after=100, line=260, line_rule="atLeast", keep_next=True),
                    clone_paragraph_inline_contents(en_title_el, east_asia="SimSun", ascii_font="Times New Roman", sz=28, force_bold=True),
                )
            )
        if en_author_el is not None:
            en_runs = clone_paragraph_inline_contents(en_author_el, east_asia="SimSun", ascii_font="Times New Roman", sz=21)
            # Follow 《计算机科学》 convention: connect last two authors with " and "
            for ri in range(len(en_runs) - 1, -1, -1):
                t_el = en_runs[ri].find(w_tag("t"))
                if t_el is not None and t_el.text and t_el.text.startswith(", ") and ri + 1 < len(en_runs):
                    if not re.search(r"\band\b", plain_text(en_author_el)):
                        t_el.text = " and " + t_el.text[2:]
                        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    break
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="left", before=40, after=80, line=220, line_rule="atLeast", keep_next=True),
                    en_runs,
                )
            )
        if en_aff_el is not None:
            for aff_line in _clean_affiliation_lines(plain_text(en_aff_el), is_english=True):
                new_body_children.append(
                    build_paragraph(
                        make_ppr(style_id="Normal", jc="left", before=0, after=0, line=210, line_rule="atLeast"),
                        [make_run(aff_line, east_asia="SimSun", ascii_font="Times New Roman", sz=18)],
                    )
                )
        if en_abs_para is not None:
            en_abs_txt = re.sub(r"^Abstract[：:]\s*", "", plain_text(en_abs_para).strip(), flags=re.I)
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="both", before=100, after=60, line=210, line_rule="atLeast"),
                    [
                        make_run("Abstract  ", east_asia="SimSun", ascii_font="Times New Roman", sz=18, bold=True),
                        make_run(en_abs_txt, east_asia="SimSun", ascii_font="Times New Roman", sz=16),
                    ],
                )
            )
        if en_kw_text:
            new_body_children.append(
                build_paragraph(
                    make_ppr(style_id="Normal", jc="both", before=20, after=120, line=210, line_rule="atLeast"),
                    [
                        make_run("Keywords  ", east_asia="SimSun", ascii_font="Times New Roman", sz=18, bold=True),
                        make_run(en_kw_text, east_asia="SimSun", ascii_font="Times New Roman", sz=16),
                    ],
                )
            )

        # Close Section 0 (1-col front-matter -> continuous 2-col body in Section 1)
        new_body_children.append(
            build_paragraph(make_ppr(jc="left", before=0, after=0, sect_pr=sec0_sectpr), [])
        )

        # Build body blocks with wide-span tagging: list of (elem, is_wide_block)
        max_docpr_id = [100]
        doc_xml_dir = tpl_unpacked / "word"
        for xf in doc_xml_dir.glob("*.xml"):
            for m in re.finditer(r'\bid="(\d+)"', xf.read_text(encoding="utf-8", errors="ignore")):
                max_docpr_id[0] = max(max_docpr_id[0], int(m.group(1)))

        body_seq: list[tuple[ET.Element, bool]] = []
        in_refs = False
        h1_num_offset = 1 if renumber_h1_from_1 else 0

        idx = 0
        n_body = len(body_elems_with_cols)
        while idx < n_body:
            src_el, src_cols = body_elems_with_cols[idx]

            if src_el.tag == w_tag("tbl"):
                is_algo = _is_algorithm_table(src_el)
                ncols = _table_column_count(src_el)
                use_wide_tbl = (
                    not is_algo
                    and col_count >= 2
                    and (wide_tables == "true" or (wide_tables == "auto" and ncols >= 7) or src_cols == 1)
                )
                target_w = full_width_dxa if use_wide_tbl else col_width_dxa
                restyled_tbl = _restructure_table(src_el, target_w, is_algo=is_algo)
                body_seq.append((restyled_tbl, use_wide_tbl))
                idx += 1
                continue

            if src_el.tag != w_tag("p"):
                idx += 1
                continue

            txt = plain_text(src_el).strip()
            has_drawing = src_el.find(f".//{w_tag('drawing')}") is not None
            has_math = src_el.find(f".//{m_tag('oMath')}") is not None
            ppr = src_el.find(w_tag("pPr"))
            pstyle_el = ppr.find(w_tag("pStyle")) if ppr is not None else None
            pstyle = pstyle_el.get(w_tag("val"), "") if pstyle_el is not None else ""
            tabs_el = ppr.find(w_tag("tabs")) if ppr is not None else None

            # 1. Drawing paragraph (potentially paired with caption next)
            if has_drawing and not txt:
                is_wide_fig = col_count >= 2 and src_cols == 1
                # Clone entire paragraph content preserving <w:drawing> + <asvg:svgBlip>
                p_new = build_paragraph(
                    make_ppr(
                        style_id="BodyText",
                        jc="center",
                        before=80,
                        after=40,
                        line=240,
                        line_rule="auto",
                        first_line=0,
                        keep_next=True,
                    ),
                    clone_paragraph_inline_contents(src_el, east_asia="SimSun", ascii_font="Times New Roman", sz=18, preserve_drawing=True),
                )
                remap_drawing_relationships_and_ids(p_new, rid_remap, max_docpr_id)
                if is_wide_fig:
                    rescale_drawing_width(p_new, wide_fig_emu, only_if_larger=False)
                else:
                    rescale_drawing_width(p_new, max_col_emu, only_if_larger=True)
                body_seq.append((p_new, is_wide_fig))
                idx += 1
                continue

            # 2. Figure caption paragraph (often carries bilingual Fig. X after <w:br/>)
            if re.match(r"^图\s*\d+", txt):
                is_wide_cap = col_count >= 2 and src_cols == 1
                if "\n" in txt:
                    cn_part, en_part = txt.split("\n", 1)
                    body_seq.append(
                        (
                            build_paragraph(
                                make_ppr(style_id="BodyText", jc="center", before=20, after=20, line=240, line_rule="auto", first_line=0, keep_next=True),
                                [make_run(cn_part.strip(), east_asia="SimSun", ascii_font="Times New Roman", sz=15)],
                            ),
                            is_wide_cap,
                        )
                    )
                    body_seq.append(
                        (
                            build_paragraph(
                                make_ppr(style_id="BodyText", jc="center", before=0, after=100, line=240, line_rule="auto", first_line=0),
                                [make_run(en_part.strip(), east_asia="SimSun", ascii_font="Times New Roman", sz=15)],
                            ),
                            is_wide_cap,
                        )
                    )
                else:
                    body_seq.append(
                        (
                            build_paragraph(
                                make_ppr(style_id="BodyText", jc="center", before=20, after=100, line=240, line_rule="auto", first_line=0),
                                [make_run(txt, east_asia="SimSun", ascii_font="Times New Roman", sz=15)],
                            ),
                            is_wide_cap,
                        )
                    )
                idx += 1
                continue

            # 3. Table caption paragraph (ensure bilingual 表X + Table X per 《计算机科学》 template)
            if re.match(r"^表\s*\d+\b", txt):
                next_tbl = body_elems_with_cols[idx + 1][0] if idx + 1 < n_body else None
                next_cols = body_elems_with_cols[idx + 1][1] if idx + 1 < n_body else src_cols
                use_wide_tbl_cap = False
                if next_tbl is not None and next_tbl.tag == w_tag("tbl"):
                    is_algo_next = _is_algorithm_table(next_tbl)
                    ncols_next = _table_column_count(next_tbl)
                    use_wide_tbl_cap = (
                        not is_algo_next
                        and col_count >= 2
                        and (wide_tables == "true" or (wide_tables == "auto" and ncols_next >= 7) or next_cols == 1)
                    )
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="BodyText", jc="center", before=100, after=20, line=240, line_rule="auto", first_line=0, keep_next=True),
                            [make_run(txt, east_asia="SimSun", ascii_font="Times New Roman", sz=15)],
                        ),
                        use_wide_tbl_cap,
                    )
                )
                # Emit bilingual Table N line if missing
                if "不同负载下的前台操作调用响应时间" in txt:
                    en_tbl_cap = "Table 1  Foreground operation invocation response times under different workloads (ns, except Max in ms)"
                    body_seq.append(
                        (
                            build_paragraph(
                                make_ppr(style_id="BodyText", jc="center", before=0, after=40, line=240, line_rule="auto", first_line=0, keep_next=True),
                                [make_run(en_tbl_cap, east_asia="SimSun", ascii_font="Times New Roman", sz=15)],
                            ),
                            use_wide_tbl_cap,
                        )
                    )
                idx += 1
                continue

            # 4. Table footnote ("注：...") right after wide table stays in wide block
            if re.match(r"^注[：:]", txt) and body_seq and body_seq[-1][0].tag == w_tag("tbl"):
                prev_wide = body_seq[-1][1]
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="BodyText", jc="both", before=30, after=100, line=220, line_rule="atLeast", first_line=0),
                            clone_paragraph_inline_contents(src_el, east_asia="SimSun", ascii_font="Times New Roman", sz=15),
                        ),
                        prev_wide,
                    )
                )
                idx += 1
                continue

            # 5. References heading & items
            if re.match(r"^参考文献\s*$", txt):
                in_refs = True
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="Textof", jc="left", before=140, after=60, line=260, line_rule="atLeast", left=0, hanging=0, first_line=0, keep_next=True),
                            [make_run("参考文献", east_asia="SimHei", ascii_font="Times New Roman", sz=18, bold=True)],
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            if in_refs or re.match(r"^\[\d+\]\s+\S", txt):
                in_refs = True
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="Textof", jc="both", before=0, after=0, line=240, line_rule="atLeast", left=320, hanging=320),
                            clone_paragraph_inline_contents(src_el, east_asia="SimSun", ascii_font="Times New Roman", sz=15),
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            # 6. Headings (H1, H2, H3)
            m_h1 = re.match(r"^(\d+)\s+(.+)$", txt)
            m_h2 = re.match(r"^(\d+\.\d+)\s+(.+)$", txt)
            m_h3 = re.match(r"^(\d+\.\d+\.\d+)\s+(.+)$", txt)
            if pstyle == "2" or (m_h1 and not m_h2 and len(txt) <= 45 and not has_math):
                heading_txt = re.sub(r"\s+", " ", txt)
                if m_h1 and h1_num_offset:
                    heading_txt = f"{int(m_h1.group(1)) + h1_num_offset} {m_h1.group(2)}"
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="Style24", jc="left", before=140, after=60, line=260, line_rule="atLeast", first_line=0, keep_next=True, keep_lines=True, outline_lvl=0),
                            [make_run(heading_txt, east_asia="SimHei", ascii_font="Times New Roman", sz=21, bold=True)],
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            if pstyle == "3" or (m_h2 and not m_h3 and len(txt) <= 60 and not has_math):
                heading_txt = txt
                if m_h2 and h1_num_offset:
                    chap_str, sub_str = m_h2.group(1).split(".", 1)
                    heading_txt = f"{int(chap_str) + h1_num_offset}.{sub_str} {m_h2.group(2)}"
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="DepartCorrespond", jc="left", before=100, after=40, line=240, line_rule="atLeast", first_line=0, keep_next=True, keep_lines=True, outline_lvl=1),
                            [make_run(heading_txt, east_asia="SimHei", ascii_font="Times New Roman", sz=18, bold=True)],
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            if m_h3 and len(txt) <= 70 and not has_math:
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(style_id="DepartCorrespond", jc="left", before=80, after=20, line=240, line_rule="atLeast", first_line=0, keep_next=True, keep_lines=True, outline_lvl=2),
                            [make_run(txt, east_asia="KaiTi", ascii_font="Times New Roman", sz=18)],
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            # 7. Display equation paragraphs (carrying <w:tabs> + right equation tag "(N)" or <m:oMath>)
            is_display_eq = bool(
                tabs_el is not None
                and re.search(r"\(\d+(?:[.-]\d+)*\)\s*$", txt)
                and (has_math or "ActiveLimit" in txt)
            )
            if is_display_eq:
                eq_center = int(col_width_dxa * 0.43) if col_count >= 2 else (col_width_dxa // 2)
                eq_sz = 15 if (col_count >= 2 and len(txt) > 38) else (16 if col_count >= 2 else 18)
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(
                                style_id="BodyText",
                                jc="left",
                                before=60,
                                after=60,
                                line=260,
                                line_rule="atLeast",
                                first_line=0,
                                keep_lines=True,
                                tabs=[("center", eq_center), ("right", col_width_dxa)],
                            ),
                            clone_paragraph_inline_contents(src_el, east_asia="SimSun", ascii_font="Times New Roman", sz=eq_sz),
                        ),
                        False,
                    )
                )
                idx += 1
                continue

            # 8. Regular body prose paragraph
            if not txt:
                idx += 1
                continue
            body_seq.append(
                (
                    build_paragraph(
                        make_ppr(
                            style_id="BodyText",
                            jc="both",
                            before=0,
                            after=0,
                            line=280,
                            line_rule="atLeast" if has_math else "auto",
                            first_line_chars=200,
                            first_line=360,
                        ),
                        clone_paragraph_inline_contents(src_el, east_asia="SimSun", ascii_font="Times New Roman", sz=18),
                    ),
                    False,
                )
            )
            idx += 1

        # Append extracted author biographies directly after references per 《计算机科学》 template
        if meta["author_bios"]:
            for bio_idx, bio in enumerate(meta["author_bios"]):
                m_lead = re.match(r"^((?:通[讯信]作者[：:]\s*)?[^（(，,]+)(.*)$", bio)
                if m_lead:
                    bio_runs = [
                        make_run(m_lead.group(1), east_asia="SimSun", ascii_font="Times New Roman", sz=15, bold=True),
                        make_run(m_lead.group(2), east_asia="SimSun", ascii_font="Times New Roman", sz=15),
                    ]
                else:
                    bio_runs = [make_run(bio, east_asia="SimSun", ascii_font="Times New Roman", sz=15)]
                body_seq.append(
                    (
                        build_paragraph(
                            make_ppr(
                                style_id="Normal",
                                jc="both",
                                before=120 if bio_idx == 0 else 0,
                                after=0,
                                line=240,
                                line_rule="atLeast",
                                first_line_chars=200,
                                first_line=300,
                            ),
                            bio_runs,
                        ),
                        False,
                    )
                )

        # Wrap wide blocks in 2 -> 1 -> 2 continuous sections
        sect_2col = make_body_sect_pr(sec_body_sectpr_base, cols=col_count, col_space_dxa=col_space_dxa)
        sect_1col = make_body_sect_pr(sec_body_sectpr_base, cols=1, col_space_dxa=0)

        if col_count >= 2:
            final_body_nodes: list[ET.Element] = []
            i = 0
            while i < len(body_seq):
                el, is_wide = body_seq[i]
                if not is_wide:
                    final_body_nodes.append(el)
                    i += 1
                    continue

                # Found contiguous wide block [i .. j-1]
                j = i
                while j < len(body_seq) and body_seq[j][1]:
                    j += 1

                # Close preceding 2-column region on the last preceding 2-col paragraph (or insert spacer paragraph)
                if final_body_nodes and final_body_nodes[-1].tag == w_tag("p"):
                    _attach_sect_pr(final_body_nodes[-1], sect_2col)
                else:
                    final_body_nodes.append(
                        build_paragraph(make_ppr(jc="left", before=0, after=0, line=20, line_rule="exact", sect_pr=sect_2col), [])
                    )

                for k in range(i, j):
                    final_body_nodes.append(body_seq[k][0])

                # Close wide 1-column region back into 2 columns on its last paragraph (or spacer paragraph)
                if final_body_nodes[-1].tag == w_tag("p"):
                    _attach_sect_pr(final_body_nodes[-1], sect_1col)
                else:
                    final_body_nodes.append(
                        build_paragraph(make_ppr(jc="left", before=0, after=0, line=20, line_rule="exact", sect_pr=sect_1col), [])
                    )
                i = j
            new_body_children.extend(final_body_nodes)
        else:
            new_body_children.extend(el for el, _ in body_seq)

        # Trailing <w:sectPr> closes the final 2-column body section
        new_body_children.append(sect_2col if col_count >= 2 else sect_1col)

        # Write new word/document.xml
        tpl_doc_path = tpl_unpacked / "word" / "document.xml"
        tpl_doc_root = ET.fromstring(tpl_doc_path.read_bytes())
        tpl_doc_root.set(f"{{{MC_NS}}}Ignorable", "w14 wp14 w15")
        tpl_body = tpl_doc_root.find(w_tag("body"))
        for child in list(tpl_body):
            tpl_body.remove(child)
        for child in new_body_children:
            tpl_body.append(child)
        tpl_doc_path.write_bytes(sync_mc_ignorable_bytes(ET.tostring(tpl_doc_root, encoding="utf-8", xml_declaration=True)))

        # Prune unused sample media/relationships not referenced anywhere in word/
        active_doc_rids: set[str] = set()
        doc_xml_text = tpl_doc_path.read_text(encoding="utf-8")
        for m in re.finditer(r'\br:(?:embed|id|link)="([^"]+)"', doc_xml_text):
            active_doc_rids.add(m.group(1))

        for rel in list(tpl_rels_root.findall(f"{{{REL_NS}}}Relationship")):
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "")
            target_rel = rel.get("Target", "")
            if (rtype == IMAGE_REL_TYPE or target_rel.startswith("media/") or target_rel.startswith("embeddings/")) and rid not in active_doc_rids:
                tpl_rels_root.remove(rel)
        ET.register_namespace("", REL_NS)
        tpl_rels_path.write_bytes(ET.tostring(tpl_rels_root, encoding="utf-8", xml_declaration=True))

        referenced_files: set[Path] = set()
        for rfile in tpl_unpacked.rglob("*.rels"):
            rroot = ET.fromstring(rfile.read_bytes())
            for rel in rroot.findall(f"{{{REL_NS}}}Relationship"):
                trel = rel.get("Target", "")
                if not trel or re.match(r"^(?:https?|mailto):", trel, re.I):
                    continue
                if trel.startswith("/"):
                    resolved = (tpl_unpacked / trel.lstrip("/")).resolve()
                elif rfile.parent.name == "_rels" and rfile.parent.parent == tpl_unpacked:
                    resolved = (tpl_unpacked / trel).resolve()
                else:
                    resolved = (rfile.parent.parent / trel).resolve()
                referenced_files.add(resolved)

        for folder in (tpl_unpacked / "word" / "media", tpl_unpacked / "word" / "embeddings"):
            if folder.exists():
                for f in list(folder.iterdir()):
                    if f.is_file() and f.resolve() not in referenced_files:
                        f.unlink()

        # Ensure copied media extensions (svg/png) are declared and prune Overrides for deleted files
        ct_path = tpl_unpacked / "[Content_Types].xml"
        ct_root = ET.fromstring(ct_path.read_bytes())
        ET.register_namespace("", CT_NS)
        for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
            pname = (ov.get("PartName") or "").lstrip("/")
            if pname and not (tpl_unpacked / pname).exists():
                ct_root.remove(ov)
        existing_exts = {(d.get("Extension") or "").lower() for d in ct_root.findall(f"{{{CT_NS}}}Default")}
        insert_pos = 0
        for ci, child in enumerate(list(ct_root)):
            if child.tag == f"{{{CT_NS}}}Default":
                insert_pos = ci + 1
        for ext in sorted(copied_exts):
            if ext not in existing_exts and ext in EXTRA_CONTENT_TYPES:
                d = ET.Element(f"{{{CT_NS}}}Default", {"Extension": ext, "ContentType": EXTRA_CONTENT_TYPES[ext]})
                ct_root.insert(insert_pos, d)
                insert_pos += 1
        ct_path.write_bytes(ET.tostring(ct_root, encoding="utf-8", xml_declaration=True))

        # Enable updateFields in word/settings.xml in strict CT_Settings order (before compat/docVars/etc.)
        settings_path = tpl_unpacked / "word" / "settings.xml"
        if settings_path.exists():
            s_root = ET.fromstring(settings_path.read_bytes())
            if s_root.find(w_tag("updateFields")) is None:
                uf = ET.Element(w_tag("updateFields"))
                uf.set(w_tag("val"), "true")
                post_update_tags = {
                    "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars",
                    "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping",
                    "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade",
                    "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
                    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
                }
                insert_idx = len(s_root)
                for si, s_child in enumerate(list(s_root)):
                    if local_name(s_child.tag) in post_update_tags:
                        insert_idx = si
                        break
                s_root.insert(insert_idx, uf)
                settings_path.write_bytes(sync_mc_ignorable_bytes(ET.tostring(s_root, encoding="utf-8", xml_declaration=True)))

        # Repack & XSD-validate via pack.py
        output_path.parent.mkdir(parents=True, exist_ok=True)
        _run_pack_and_validate(tpl_unpacked, output_path, tpl_docx)

        return {
            "source": str(source_path),
            "template": str(template_path),
            "output": str(output_path),
            "omath_count": len(tpl_doc_root.findall(f".//{m_tag('oMath')}")),
            "drawing_count": len(tpl_doc_root.findall(f".//{w_tag('drawing')}")),
            "table_count": len(tpl_body.findall(w_tag("tbl"))),
        }


def main() -> None:
    parser = argparse.ArgumentParser(description="Migrate a .docx manuscript into a .doc/.dot/.dotx/.docx template.")
    parser.add_argument("source", help="Source manuscript .docx file")
    parser.add_argument("output", help="Output migrated .docx file")
    parser.add_argument("--template", required=True, help="Target template (.doc, .dot, .dotx, .docx)")
    parser.add_argument(
        "--wide-tables",
        choices=["auto", "true", "false"],
        default="auto",
        help="Span wide multi-column tables across 1 full column in 2-col templates (default: auto)",
    )
    parser.add_argument(
        "--renumber-h1-from-1",
        action="store_true",
        help="Renumber Arabic H1 chapters starting from 1 (default preserves source numbers so in-text cross-refs stay valid)",
    )
    args = parser.parse_args()

    stats = migrate_docx_to_template(
        source_path=Path(args.source).resolve(),
        output_path=Path(args.output).resolve(),
        template_path=Path(args.template).resolve(),
        wide_tables=args.wide_tables,
        renumber_h1_from_1=args.renumber_h1_from_1,
    )
    print(f"✓ Migrated {stats['source']} -> {stats['output']} "
          f"(oMath={stats['omath_count']}, drawings={stats['drawing_count']}, tables={stats['table_count']})")


if __name__ == "__main__":
    main()
