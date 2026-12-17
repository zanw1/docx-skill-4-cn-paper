"""Pure-stdlib DOCX Template Distiller.

Extracts a structured TemplateProfile JSON summary from a .docx file or an
unpacked DOCX directory using only Python standard library modules.

Usage:
    python3 scripts/inspect_template.py <template.docx_or_dir> [--json <out.json>] [--pretty]
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import html
import io
import json
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

try:
    from office.office_backend import BACKEND_CHOICES, convert_to_docx
except ImportError:
    from scripts.office.office_backend import BACKEND_CHOICES, convert_to_docx

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

OOXML_NAMESPACES = {
    "w": W_NS,
    "r": R_NS,
    "m": M_NS,
    "mc": MC_NS,
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
}

FONT_ALIASES = {
    "宋体": "SimSun",
    "新宋体": "NSimSun",
    "黑体": "SimHei",
    "楷体": "KaiTi",
    "楷体_gb2312": "KaiTi",
    "仿宋": "FangSong",
    "仿宋_gb2312": "FangSong",
    "微软雅黑": "Microsoft YaHei",
    "等线": "DengXian",
}

INSTRUCTIONAL_RED_COLORS = {"FF0000", "C00000", "FF0033", "EE0000"}

ROLES = (
    "title",
    "author",
    "abstract_heading",
    "abstract_body",
    "keywords",
    "h1",
    "h2",
    "h3",
    "body",
    "figure_caption",
    "table_caption",
    "reference",
)


def clean_font_name(name: str | None) -> str | None:
    """Normalize LibreOffice semicolon-joined or localized Chinese font names."""
    if not name:
        return name
    raw = name.strip()
    if ";" in raw:
        parts = [p.strip() for p in raw.split(";") if p.strip()]
        ascii_parts = [p for p in parts if p.isascii()]
        if ascii_parts:
            return ascii_parts[-1]
        raw = parts[-1] if parts else raw
    return FONT_ALIASES.get(raw.lower(), FONT_ALIASES.get(raw, raw))


def _is_cjk_font(name: str | None) -> bool:
    if not name:
        return False
    low = name.strip().lower()
    if low in {"simsun", "nsimsun", "simhei", "kaiti", "fangsong", "microsoft yahei", "dengxian", "stsong", "stheiti", "stkaiti", "stfangsong"}:
        return True
    return any("\u4e00" <= ch <= "\u9fff" for ch in name)


def _clean_rfonts_elem(rfonts: ET.Element | None, normalize_ascii: bool = False) -> None:
    if rfonts is None:
        return
    for attr_name in ("ascii", "hAnsi", "eastAsia", "cs"):
        key = _w(attr_name)
        val = rfonts.get(key)
        if val:
            cleaned = clean_font_name(val)
            if cleaned:
                rfonts.set(key, cleaned)
    if normalize_ascii:
        for attr_name in ("ascii", "hAnsi", "cs"):
            key = _w(attr_name)
            val = rfonts.get(key)
            if val and _is_cjk_font(val):
                rfonts.set(key, "Times New Roman")
        if rfonts.get(_w("ascii")) is None and _is_cjk_font(rfonts.get(_w("eastAsia"))):
            rfonts.set(_w("ascii"), "Times New Roman")
            rfonts.set(_w("hAnsi"), "Times New Roman")


def _sanitize_rpr_elem(
    rpr: ET.Element | None,
    normalize_ascii: bool = False,
    fallback_east_asia: str | None = None,
) -> ET.Element | None:
    if rpr is None:
        return None
    cloned = copy.deepcopy(rpr)
    rfonts = cloned.find(_w("rFonts"))
    _clean_rfonts_elem(rfonts, normalize_ascii=normalize_ascii)
    if rfonts is not None and fallback_east_asia and not rfonts.get(_w("eastAsia")):
        cleaned_fb = clean_font_name(fallback_east_asia)
        if cleaned_fb:
            rfonts.set(_w("eastAsia"), cleaned_fb)
    color_el = cloned.find(_w("color"))
    if color_el is not None:
        cval = (color_el.get(_w("val")) or "").strip().upper()
        if cval in INSTRUCTIONAL_RED_COLORS:
            cloned.remove(color_el)
    for bdr_el in list(cloned.findall(_w("bdr"))):
        cloned.remove(bdr_el)
    sz_el = cloned.find(_w("sz"))
    sz_cs_el = cloned.find(_w("szCs"))
    if sz_el is None and sz_cs_el is not None and sz_cs_el.get(_w("val")):
        new_sz = ET.Element(_w("sz"))
        new_sz.set(_w("val"), sz_cs_el.get(_w("val")))
        idx = list(cloned).index(sz_cs_el)
        cloned.insert(idx, new_sz)
    return cloned


def _is_instructional_run(r_elem: ET.Element) -> bool:
    rpr = r_elem.find(_w("rPr"))
    if rpr is None:
        return False
    color_el = rpr.find(_w("color"))
    if color_el is not None and (color_el.get(_w("val")) or "").strip().upper() in INSTRUCTIONAL_RED_COLORS:
        return True
    if rpr.find(_w("bdr")) is not None:
        return True
    return False


def _is_red_instruction_para(p_elem: ET.Element) -> bool:
    visible_runs = []
    for r in p_elem.findall(_w("r")):
        t = "".join(x.text or "" for x in r.findall(_w("t"))).strip()
        if t:
            visible_runs.append(r)
    if not visible_runs:
        return False
    return all(_is_instructional_run(r) for r in visible_runs)


EXTRA_CONTENT_TYPES = {
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "svg": "image/svg+xml",
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
}


def prepare_template_docx(
    target: Path,
    out_docx: Path | None = None,
    backend: str = "auto",
) -> tuple[Path, tempfile.TemporaryDirectory | None]:
    """Ensure *target* is a clean .docx file (auto-converting .doc/.dot/.dotx via Office backend if needed).

    Sanitizes LibreOffice semicolon font names, .dotx content-types, and missing media content-type
    declarations. If *out_docx* is provided, writes the normalized .docx archive there.
    """
    if target.is_dir():
        return target, None
    if not target.exists():
        raise FileNotFoundError(f"Template path does not exist: {target}")

    tmp_dir_obj = tempfile.TemporaryDirectory(prefix="inspect-tpl-")
    tmp_dir = Path(tmp_dir_obj.name)

    needs_soffice = target.suffix.lower() in {".doc", ".dot"} or not zipfile.is_zipfile(target)
    if needs_soffice:
        conv_docx = tmp_dir / "converted.docx"
        try:
            convert_to_docx(target, conv_docx, backend=backend, timeout=120)
        except Exception as e:
            tmp_dir_obj.cleanup()
            raise RuntimeError(f"Failed to convert {target} to .docx: {e}") from e
        src_docx = conv_docx
    else:
        src_docx = target

    # Inspect/sanitize parts inside src_docx when needed (from .doc, .dotx, or containing semicolon fonts)
    with zipfile.ZipFile(src_docx, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist() if not info.is_dir()}

    dirty = False
    for name, raw in list(entries.items()):
        if not name.endswith(".xml"):
            continue
        if name == "[Content_Types].xml":
            text = raw.decode("utf-8", errors="ignore")
            new_text = text.replace(
                "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            )
            # Declare any media extensions present in archive but missing in [Content_Types].xml
            media_exts = {
                Path(k).suffix.lstrip(".").lower()
                for k in entries
                if k.startswith("word/media/") and Path(k).suffix
            }
            if media_exts:
                try:
                    ct_root = ET.fromstring(new_text.encode("utf-8"))
                    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
                    ET.register_namespace("", ct_ns)
                    existing_exts = {
                        (el.get("Extension") or "").lower()
                        for el in ct_root.findall(f"{{{ct_ns}}}Default")
                    }
                    missing = [ext for ext in sorted(media_exts) if ext not in existing_exts and ext in EXTRA_CONTENT_TYPES]
                    if missing:
                        insert_pos = 0
                        for idx_child, child in enumerate(list(ct_root)):
                            if child.tag == f"{{{ct_ns}}}Default":
                                insert_pos = idx_child + 1
                        for ext in missing:
                            d_el = ET.Element(f"{{{ct_ns}}}Default", {"Extension": ext, "ContentType": EXTRA_CONTENT_TYPES[ext]})
                            ct_root.insert(insert_pos, d_el)
                            insert_pos += 1
                        new_text = ET.tostring(ct_root, encoding="unicode", xml_declaration=True)
                except ET.ParseError:
                    pass
            if new_text != text:
                entries[name] = new_text.encode("utf-8")
                dirty = True
            continue

        if name.startswith("word/") and (needs_soffice or b";" in raw):
            try:
                root = _parse_xml_bytes(raw)
                changed_xml = False
                for rf in root.iter(_w("rFonts")):
                    for attr_name in ("ascii", "hAnsi", "eastAsia", "cs"):
                        key = _w(attr_name)
                        val = rf.get(key)
                        if val:
                            cleaned = clean_font_name(val)
                            if cleaned != val:
                                rf.set(key, cleaned)
                                changed_xml = True
                if changed_xml:
                    entries[name] = _sync_mc_ignorable_bytes(
                        ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    )
                    dirty = True
            except ET.ParseError:
                pass

    final_docx = out_docx if out_docx is not None else (tmp_dir / "prepared.docx")
    if dirty or needs_soffice or out_docx is not None:
        final_docx.parent.mkdir(parents=True, exist_ok=True)
        if not dirty and src_docx != final_docx:
            shutil.copyfile(src_docx, final_docx)
        else:
            with zipfile.ZipFile(final_docx, "w", zipfile.ZIP_DEFLATED) as zout:
                for fname, payload in entries.items():
                    zout.writestr(fname, payload)
        if out_docx is not None:
            tmp_dir_obj.cleanup()
            return final_docx, None
        return final_docx, tmp_dir_obj

    tmp_dir_obj.cleanup()
    return src_docx, None


def _register_ooxml_namespaces(xml_bytes: bytes | None = None) -> None:
    """Register canonical OOXML prefixes so ET.tostring preserves w:/r:/m: prefixes."""
    seen_uris = set(OOXML_NAMESPACES.values())
    for prefix, uri in OOXML_NAMESPACES.items():
        ET.register_namespace(prefix, uri)

    if xml_bytes:
        try:
            for event, data in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
                prefix, uri = data
                if prefix and uri not in seen_uris:
                    ET.register_namespace(prefix, uri)
                    seen_uris.add(uri)
        except ET.ParseError:
            pass


def _parse_xml_bytes(xml_bytes: bytes) -> ET.Element:
    _register_ooxml_namespaces(xml_bytes)
    return ET.fromstring(xml_bytes)


def _sync_mc_ignorable_bytes(xml_bytes: bytes) -> bytes:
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


def _serialize_elem(elem: ET.Element | None) -> str | None:
    if elem is None:
        return None
    _register_ooxml_namespaces()
    return ET.tostring(elem, encoding="unicode")


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _r(tag: str) -> str:
    return f"{{{R_NS}}}{tag}"


def _m(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def _int_attr_opt(elem: ET.Element | None, attr: str) -> int | None:
    if elem is None:
        return None
    val = elem.get(attr)
    if val is None:
        return None
    try:
        return int(val)
    except ValueError:
        return None


def _int_attr(elem: ET.Element | None, attr: str, default: int) -> int:
    val = _int_attr_opt(elem, attr)
    return default if val is None else val


def _bool_attr(elem: ET.Element | None, attr: str, default: bool = False) -> bool:
    if elem is None:
        return default
    val = elem.get(attr)
    if val is None:
        return default
    return val.lower() in {"1", "true", "on", "yes"}


def _on_off_opt(parent: ET.Element | None, child_name: str) -> bool | None:
    if parent is None:
        return None
    child = parent.find(_w(child_name))
    if child is None:
        return None
    val = child.get(_w("val"))
    if val is None:
        return True
    return val.lower() in {"1", "true", "on", "yes"}


def _paragraph_text(p_elem: ET.Element) -> str:
    parts: list[str] = []
    for elem in p_elem.iter():
        if elem.tag == _w("t") and elem.text:
            parts.append(elem.text)
        elif elem.tag == _w("tab"):
            parts.append("\t")
        elif elem.tag in {_w("br"), _w("cr")}:
            parts.append("\n")
    return html.unescape("".join(parts))


def _paragraph_field_instrs(p_elem: ET.Element) -> list[str]:
    instrs: list[str] = []
    for fld in p_elem.findall(f".//{_w('fldSimple')}"):
        instr = fld.get(_w("instr"))
        if instr:
            instrs.append(instr.strip())
    for it in p_elem.findall(f".//{_w('instrText')}"):
        if it.text and it.text.strip():
            instrs.append(it.text.strip())
    return instrs


def _load_parts(target: Path) -> tuple[dict[str, object], dict[str, bytes]]:
    """Load archive parts from either a .docx file or an unpacked directory."""
    if target.is_file():
        data = target.read_bytes()
        sha256 = hashlib.sha256(data).hexdigest()
        parts_bytes: dict[str, bytes] = {}
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            for info in zf.infolist():
                if not info.is_dir():
                    parts_bytes[info.filename] = zf.read(info.filename)
        file_info = {
            "path": str(target),
            "sha256": sha256,
            "parts": sorted(parts_bytes.keys()),
        }
        return file_info, parts_bytes

    if target.is_dir():
        parts_bytes = {}
        for fpath in target.rglob("*"):
            if fpath.is_file():
                rel = str(fpath.relative_to(target)).replace("\\", "/")
                parts_bytes[rel] = fpath.read_bytes()
        file_info = {
            "path": str(target),
            "sha256": None,
            "parts": sorted(parts_bytes.keys()),
        }
        return file_info, parts_bytes

    raise FileNotFoundError(f"Template path does not exist: {target}")


def _parse_rels(rels_bytes: bytes | None) -> dict[str, str]:
    if not rels_bytes:
        return {}
    try:
        root = _parse_xml_bytes(rels_bytes)
    except ET.ParseError:
        return {}
    mapping: dict[str, str] = {}
    for rel in root.findall(f".//{{{REL_NS}}}Relationship"):
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target is not None:
            mapping[rid] = target
    return mapping


def _parse_sect_pr(sect_pr: ET.Element, index: int, rid_map: dict[str, str]) -> dict:
    type_el = sect_pr.find(_w("type"))
    sec_type = type_el.get(_w("val")) if type_el is not None else None
    if not sec_type:
        sec_type = "nextPage"

    pg_sz = sect_pr.find(_w("pgSz"))
    page_width = _int_attr(pg_sz, _w("w"), 11906)
    page_height = _int_attr(pg_sz, _w("h"), 16838)
    orient_raw = pg_sz.get(_w("orient")) if pg_sz is not None else None
    if orient_raw in {"portrait", "landscape"}:
        orientation = orient_raw
    else:
        orientation = "landscape" if page_width > page_height else "portrait"

    pg_mar = sect_pr.find(_w("pgMar"))
    margins_dxa = {
        "top": _int_attr(pg_mar, _w("top"), 1440),
        "right": _int_attr(pg_mar, _w("right"), 1440),
        "bottom": _int_attr(pg_mar, _w("bottom"), 1440),
        "left": _int_attr(pg_mar, _w("left"), 1440),
        "header": _int_attr(pg_mar, _w("header"), 720),
        "footer": _int_attr(pg_mar, _w("footer"), 720),
        "gutter": _int_attr(pg_mar, _w("gutter"), 0),
    }

    cols_el = sect_pr.find(_w("cols"))
    if cols_el is not None:
        count = max(1, _int_attr(cols_el, _w("num"), 1))
        space_dxa = _int_attr(cols_el, _w("space"), 720 if count > 1 else 0)
        equal_width = _bool_attr(cols_el, _w("equalWidth"), default=True)
        col_widths_dxa = []
        for col in cols_el.findall(_w("col")):
            w_val = _int_attr_opt(col, _w("w"))
            if w_val is not None:
                col_widths_dxa.append(w_val)
    else:
        count = 1
        space_dxa = 0
        equal_width = True
        col_widths_dxa = []

    full_width_dxa = (
        page_width - margins_dxa["left"] - margins_dxa["right"] - margins_dxa["gutter"]
    )
    if count <= 1:
        column_width_dxa = full_width_dxa
    elif equal_width or not col_widths_dxa:
        column_width_dxa = (full_width_dxa - (count - 1) * space_dxa) // count
    else:
        column_width_dxa = col_widths_dxa[0]

    headers = []
    for href in sect_pr.findall(_w("headerReference")):
        rid = href.get(_r("id")) or ""
        headers.append(
            {
                "type": href.get(_w("type")) or "default",
                "r_id": rid,
                "target": rid_map.get(rid, ""),
            }
        )

    footers = []
    for fref in sect_pr.findall(_w("footerReference")):
        rid = fref.get(_r("id")) or ""
        footers.append(
            {
                "type": fref.get(_w("type")) or "default",
                "r_id": rid,
                "target": rid_map.get(rid, ""),
            }
        )

    pg_num = sect_pr.find(_w("pgNumType"))
    page_num = {
        "fmt": pg_num.get(_w("fmt")) if pg_num is not None else None,
        "start": _int_attr_opt(pg_num, _w("start")),
    }

    return {
        "index": index,
        "type": sec_type,
        "page_width_dxa": page_width,
        "page_height_dxa": page_height,
        "orientation": orientation,
        "margins_dxa": margins_dxa,
        "columns": {
            "count": count,
            "space_dxa": space_dxa,
            "equal_width": equal_width,
            "col_widths_dxa": col_widths_dxa,
        },
        "full_width_dxa": full_width_dxa,
        "column_width_dxa": column_width_dxa,
        "headers": headers,
        "footers": footers,
        "page_num": page_num,
        "sectPr_xml": _serialize_elem(sect_pr),
    }


def _extract_sections(body: ET.Element | None, rid_map: dict[str, str]) -> list[dict]:
    if body is None:
        return []
    sect_prs: list[ET.Element] = []
    for p_elem in body.findall(f".//{_w('p')}"):
        ppr = p_elem.find(_w("pPr"))
        if ppr is not None:
            sp = ppr.find(_w("sectPr"))
            if sp is not None:
                sect_prs.append(sp)
    body_sp = body.find(_w("sectPr"))
    if body_sp is not None:
        sect_prs.append(body_sp)
    return [_parse_sect_pr(sp, idx, rid_map) for idx, sp in enumerate(sect_prs)]


def _extract_rpr_dict(rpr: ET.Element | None) -> dict:
    rfonts = rpr.find(_w("rFonts")) if rpr is not None else None
    sz = rpr.find(_w("sz")) if rpr is not None else None
    if sz is None and rpr is not None:
        sz = rpr.find(_w("szCs"))
    color = rpr.find(_w("color")) if rpr is not None else None
    return {
        "font_ascii": rfonts.get(_w("ascii")) if rfonts is not None else None,
        "font_east_asia": rfonts.get(_w("eastAsia")) if rfonts is not None else None,
        "font_h_ansi": rfonts.get(_w("hAnsi")) if rfonts is not None else None,
        "size_half_pt": _int_attr_opt(sz, _w("val")),
        "bold": _on_off_opt(rpr, "b"),
        "italic": _on_off_opt(rpr, "i"),
        "color": color.get(_w("val")) if color is not None else None,
    }


def _extract_ppr_dict(ppr: ET.Element | None) -> dict:
    jc = ppr.find(_w("jc")) if ppr is not None else None
    spacing = ppr.find(_w("spacing")) if ppr is not None else None
    ind = ppr.find(_w("ind")) if ppr is not None else None
    return {
        "jc": jc.get(_w("val")) if jc is not None else None,
        "spacing_before": _int_attr_opt(spacing, _w("before")),
        "spacing_after": _int_attr_opt(spacing, _w("after")),
        "spacing_line": _int_attr_opt(spacing, _w("line")),
        "spacing_line_rule": spacing.get(_w("lineRule")) if spacing is not None else None,
        "first_line": _int_attr_opt(ind, _w("firstLine")),
        "first_line_chars": _int_attr_opt(ind, _w("firstLineChars")),
        "keep_next": _on_off_opt(ppr, "keepNext"),
        "keep_lines": _on_off_opt(ppr, "keepLines"),
    }


def _parse_styles(styles_bytes: bytes | None) -> tuple[list[dict], dict[str, ET.Element], ET.Element | None, ET.Element | None]:
    """Parse word/styles.xml -> (style_dicts, raw_style_elem_by_id, default_pPr, default_rPr)."""
    if not styles_bytes:
        return [], {}, None, None
    try:
        root = _parse_xml_bytes(styles_bytes)
    except ET.ParseError:
        return [], {}, None, None

    default_ppr = root.find(f"{_w('docDefaults')}/{_w('pPrDefault')}/{_w('pPr')}")
    default_rpr = root.find(f"{_w('docDefaults')}/{_w('rPrDefault')}/{_w('rPr')}")

    styles: list[dict] = []
    raw_by_id: dict[str, ET.Element] = {}
    for st in root.findall(_w("style")):
        style_id = st.get(_w("styleId"))
        if not style_id:
            continue
        name_el = st.find(_w("name"))
        based_on_el = st.find(_w("basedOn"))
        ppr = st.find(_w("pPr"))
        rpr = st.find(_w("rPr"))
        outline_el = ppr.find(_w("outlineLvl")) if ppr is not None else None
        num_pr = ppr.find(_w("numPr")) if ppr is not None else None
        num_id_el = num_pr.find(_w("numId")) if num_pr is not None else None
        ilvl_el = num_pr.find(_w("ilvl")) if num_pr is not None else None

        num_id_val: int | str | None = None
        if num_id_el is not None:
            raw_num = num_id_el.get(_w("val"))
            if raw_num is not None:
                num_id_val = int(raw_num) if raw_num.isdigit() else raw_num

        style_info = {
            "style_id": style_id,
            "name": name_el.get(_w("val")) if name_el is not None else None,
            "type": st.get(_w("type")),
            "is_default": _bool_attr(st, _w("default"), default=False),
            "based_on": based_on_el.get(_w("val")) if based_on_el is not None else None,
            "outline_level": _int_attr_opt(outline_el, _w("val")),
            "num_id": num_id_val,
            "ilvl": _int_attr_opt(ilvl_el, _w("val")),
            "rPr": _extract_rpr_dict(rpr),
            "pPr": _extract_ppr_dict(ppr),
        }
        styles.append(style_info)
        raw_by_id[style_id] = st

    return styles, raw_by_id, default_ppr, default_rpr


def _strip_sectpr_and_serialize(ppr: ET.Element | None, normalize_ascii: bool = False) -> str | None:
    if ppr is None:
        return None
    cloned = copy.deepcopy(ppr)
    for sp in list(cloned.findall(_w("sectPr"))):
        cloned.remove(sp)
    rpr = cloned.find(_w("rPr"))
    if rpr is not None:
        san = _sanitize_rpr_elem(rpr, normalize_ascii=normalize_ascii)
        cloned.remove(rpr)
        if san is not None and (len(san) > 0 or san.attrib):
            cloned.append(san)
    if len(cloned) == 0 and not cloned.attrib:
        return None
    return _serialize_elem(cloned)


def _sample_para_rpr(p_elem: ET.Element, normalize_ascii: bool = False) -> ET.Element | None:
    for r_elem in p_elem.findall(_w("r")):
        t_el = r_elem.find(_w("t"))
        rpr = r_elem.find(_w("rPr"))
        if t_el is not None and (t_el.text or "").strip() and rpr is not None and not _is_instructional_run(r_elem):
            return _sanitize_rpr_elem(rpr, normalize_ascii=normalize_ascii)
    for r_elem in p_elem.findall(_w("r")):
        t_el = r_elem.find(_w("t"))
        rpr = r_elem.find(_w("rPr"))
        if t_el is not None and (t_el.text or "").strip() and rpr is not None:
            return _sanitize_rpr_elem(rpr, normalize_ascii=normalize_ascii)
    for r_elem in p_elem.findall(_w("r")):
        rpr = r_elem.find(_w("rPr"))
        if rpr is not None:
            return _sanitize_rpr_elem(rpr, normalize_ascii=normalize_ascii)
    ppr = p_elem.find(_w("pPr"))
    rpr = ppr.find(_w("rPr")) if ppr is not None else None
    return _sanitize_rpr_elem(rpr, normalize_ascii=normalize_ascii) if rpr is not None else None


def _rpr_differs_from_style(para_rpr: ET.Element | None, raw_st: ET.Element | None) -> bool:
    if para_rpr is None:
        return False
    p_dict = _extract_rpr_dict(para_rpr)
    st_dict = _extract_rpr_dict(raw_st.find(_w("rPr")) if raw_st is not None else None)
    for key in ("size_half_pt", "font_east_asia", "bold"):
        pv = p_dict.get(key)
        sv = st_dict.get(key)
        if pv is not None and pv != sv:
            return True
    return False


def _style_tokens(style: dict) -> tuple[str, str]:
    sid = (style.get("style_id") or "").strip().lower()
    name = (style.get("name") or "").strip().lower()
    return sid, name


def _match_styles_to_roles(styles: list[dict]) -> dict[str, tuple[dict, str]]:
    """Find best matching paragraph style for each role from word/styles.xml."""
    para_styles = [s for s in styles if s.get("type") in {None, "paragraph"}]
    # Deduplicate keeping later definition (Word override semantics)
    effective: dict[str, dict] = {}
    for s in para_styles:
        effective[s["style_id"]] = s
    candidates = list(effective.values())

    matched: dict[str, tuple[dict, str]] = {}

    def pick_by_patterns(patterns: list[str], exclude: tuple[str, ...] = ()) -> dict | None:
        for pat in patterns:
            for st in candidates:
                sid, name = _style_tokens(st)
                if any(ex in sid or ex in name for ex in exclude):
                    continue
                if sid == pat or name == pat:
                    return st
        for pat in patterns:
            for st in candidates:
                sid, name = _style_tokens(st)
                if any(ex in sid or ex in name for ex in exclude):
                    continue
                if pat in sid or pat in name:
                    return st
        return None

    # Outline levels first for headings (0->h1, 1->h2, 2->h3)
    for lvl, role in ((0, "h1"), (1, "h2"), (2, "h3")):
        lvl_matches = [s for s in candidates if s.get("outline_level") == lvl]
        if lvl_matches:
            # Prefer styles explicitly named heading/标题
            preferred = [
                s for s in lvl_matches
                if any(k in " ".join(_style_tokens(s)) for k in ("heading", "标题", "chap", "节"))
            ]
            chosen = preferred[0] if preferred else lvl_matches[0]
            matched[role] = (chosen, f"styles.xml outlineLvl={lvl} ({chosen['style_id']})")

    style_rules: dict[str, tuple[list[str], tuple[str, ...]]] = {
        "title": (["title", "论文标题", "中文标题", "大标题", "标题"], ("subtitle", "副标题", "标题 1", "标题1", "标题 2", "标题2", "标题 3", "标题3")),
        "author": (["author", "作者", "subtitle", "副标题"], ()),
        "abstract_heading": (["abstractheading", "abstract title", "abstracttitle", "摘要标题", "摘要头"], ()),
        "abstract_body": (["abstractbody", "abstract text", "abstracttext", "abstract", "摘要正文", "摘要"], ("heading", "title", "标题")),
        "keywords": (["keywords", "keyword", "关键词", "关键字"], ()),
        "h1": (["heading1", "heading 1", "标题 1", "标题1", "一级标题"], ("toc",)),
        "h2": (["heading2", "heading 2", "标题 2", "标题2", "二级标题"], ("toc",)),
        "h3": (["heading3", "heading 3", "标题 3", "标题3", "三级标题"], ("toc",)),
        "body": (["正文", "bodytext", "body text", "正文文本", "first paragraph", "firstparagraph", "normal"], ()),
        "figure_caption": (["figurecaption", "figure caption", "figcaption", "图题", "图注", "图标题", "caption", "题注"], ("table", "表")),
        "table_caption": (["tablecaption", "table caption", "tabcaption", "表题", "表注", "表标题", "caption", "题注"], ("figure", "图")),
        "reference": (["bibliography", "references", "reference", "参考文献", "ref"], ("footnote", "endnote", "comment")),
    }

    for role, (patterns, exclude) in style_rules.items():
        if role in matched:
            continue
        st = pick_by_patterns(patterns, exclude=exclude)
        if st is not None:
            matched[role] = (st, f"styles.xml style match ({st['style_id']})")

    # Default paragraph style fallback for body if not matched by name
    if "body" not in matched:
        defaults = [s for s in candidates if s.get("is_default")]
        if defaults:
            st = defaults[0]
            matched["body"] = (st, f"styles.xml default style ({st['style_id']})")

    return matched


def _analyze_paragraphs(
    body: ET.Element | None,
    styles: list[dict],
    raw_styles: dict[str, ET.Element],
    default_ppr: ET.Element | None,
    default_rpr: ET.Element | None,
    sections: list[dict] | None = None,
) -> tuple[dict[str, dict], dict[str, object], dict[str, object]]:
    """Scan document.xml paragraphs for role_map, detected_seq_ids, and furniture_and_slots."""
    style_roles = _match_styles_to_roles(styles)
    style_by_id = {s["style_id"]: s for s in styles}

    if body is None:
        role_map = {}
        for role, (st, note) in style_roles.items():
            raw_st = raw_styles.get(st["style_id"])
            role_map[role] = {
                "style_id": st["style_id"],
                "is_direct_formatted": False,
                "sample_pPr_xml": _strip_sectpr_and_serialize(raw_st.find(_w("pPr")) if raw_st is not None else None),
                "sample_rPr_xml": _serialize_elem(raw_st.find(_w("rPr")) if raw_st is not None else None),
                "source_note": note,
            }
        return (
            role_map,
            {"figure": [], "table": [], "equation": [], "other": [], "caption_format": "continuous"},
            {
                "has_cover_or_front_matter": False,
                "content_control_count": 0,
                "has_toc": False,
                "toc_paragraph_indices": [],
                "body_start_paragraph_index": 0,
                "total_paragraphs": 0,
            },
        )

    all_ps = body.findall(f".//{_w('p')}")
    total_paragraphs = len(all_ps)
    content_control_count = len(body.findall(f".//{_w('sdt')}"))

    # Identify TOC paragraphs via <w:sdt> or field instructions or TOC style
    sdt_toc_ps: set[ET.Element] = set()
    for sdt in body.findall(f".//{_w('sdt')}"):
        sdt_pr = sdt.find(_w("sdtPr"))
        is_toc_sdt = False
        if sdt_pr is not None:
            for elem in sdt_pr.iter():
                val = (elem.get(_w("val")) or "").lower()
                if "toc" in val or "table of contents" in val or "目录" in val:
                    is_toc_sdt = True
                    break
        if not is_toc_sdt:
            for p_in in sdt.findall(f".//{_w('p')}"):
                if any(re.search(r"\bTOC\b", ins, re.I) for ins in _paragraph_field_instrs(p_in)):
                    is_toc_sdt = True
                    break
        if is_toc_sdt:
            sdt_toc_ps.update(sdt.findall(f".//{_w('p')}"))

    # Identify paragraphs inside tables so they don't confuse heading/body detection
    table_ps: set[ET.Element] = set()
    for tbl in body.findall(f".//{_w('tbl')}"):
        table_ps.update(tbl.findall(f".//{_w('p')}"))

    sections = sections or []
    main_body_sec_idx = 0
    if len(sections) >= 2 and (sections[0].get("columns", {}).get("count", 1) == 1):
        for s_item in sections[1:]:
            if s_item.get("columns", {}).get("count", 1) >= 2:
                main_body_sec_idx = s_item.get("index", 1)
                break

    toc_indices: list[int] = []
    para_records: list[dict] = []
    cur_sec_idx = 0

    for idx, p in enumerate(all_ps):
        ppr = p.find(_w("pPr"))
        pstyle_el = ppr.find(_w("pStyle")) if ppr is not None else None
        pstyle = pstyle_el.get(_w("val")) if pstyle_el is not None else None
        outline_el = ppr.find(_w("outlineLvl")) if ppr is not None else None
        outline_lvl = _int_attr_opt(outline_el, _w("val"))
        if outline_lvl is None and pstyle and pstyle in style_by_id:
            outline_lvl = style_by_id[pstyle].get("outline_level")

        text = _paragraph_text(p).strip()
        instrs = _paragraph_field_instrs(p)

        is_toc = (
            p in sdt_toc_ps
            or (pstyle is not None and bool(re.match(r"^toc\s*\d*$", pstyle.strip(), re.I)))
            or any(re.search(r"\bTOC\b", ins, re.I) for ins in instrs)
            or text in {"目录", "目 录", "Table of Contents", "Contents"}
        )
        if is_toc:
            toc_indices.append(idx)

        para_records.append(
            {
                "index": idx,
                "section_index": cur_sec_idx,
                "elem": p,
                "pPr": ppr,
                "rPr": _sample_para_rpr(p),
                "pstyle": pstyle,
                "outline_lvl": outline_lvl,
                "text": text,
                "instrs": instrs,
                "is_toc": is_toc,
                "in_table": p in table_ps,
                "is_red_instr": _is_red_instruction_para(p),
            }
        )
        if ppr is not None and ppr.find(_w("sectPr")) is not None:
            cur_sec_idx += 1

    # Detect SEQ IDs and caption format
    seq_buckets: dict[str, list[str]] = {"figure": [], "table": [], "equation": [], "other": []}
    has_chapter_caption = False
    cap_num_re = re.compile(r"^(?:图|表|Figure|Fig\.?|Table)\s*\d+[-.]\d+", re.I)
    seq_re = re.compile(r"\bSEQ\s+([^\s\\]+)", re.I)

    for rec in para_records:
        for ins in rec["instrs"]:
            for m in seq_re.finditer(ins):
                ident = m.group(1).strip('"\'')
                low = ident.lower()
                if any(k in low for k in ("fig", "图")):
                    bucket = "figure"
                elif any(k in low for k in ("tab", "表")):
                    bucket = "table"
                elif any(k in low for k in ("eq", "formula", "公式")):
                    bucket = "equation"
                else:
                    bucket = "other"
                if ident not in seq_buckets[bucket]:
                    seq_buckets[bucket].append(ident)

        txt = rec["text"]
        if txt and cap_num_re.match(txt):
            has_chapter_caption = True

    detected_seq_ids = {
        **seq_buckets,
        "caption_format": "chapter" if has_chapter_caption else "continuous",
    }

    # Scan sample paragraphs in document.xml for role evidence
    para_samples: dict[str, tuple[dict, str]] = {}

    def record_para_sample(role: str, rec: dict, note: str) -> None:
        if role not in para_samples:
            para_samples[role] = (rec, note)

    # Known style IDs mapped by styles.xml for fast cross-reference
    role_to_style_id = {r: st["style_id"] for r, (st, _) in style_roles.items()}

    # First locate structural landmarks: abstract, keywords, references heading
    abstract_heading_idx: int | None = None
    references_heading_idx: int | None = None
    content_marker_idx: int | None = None
    first_h1_idx: int | None = None

    for rec in para_records:
        txt = rec["text"]
        if "{{CONTENT}}" in txt and content_marker_idx is None:
            content_marker_idx = rec["index"]
        if rec["is_toc"] or rec["in_table"] or not txt:
            continue

        ps = rec["pstyle"]
        ol = rec["outline_lvl"]

        # Exact style matches from document.xml (never sample front-matter Normal as body,
        # and never treat BodyText/Textof before references_heading as reference sample)
        for rname, expected_sid in role_to_style_id.items():
            if ps and ps == expected_sid:
                if rname == "body" and (
                    rec["section_index"] < main_body_sec_idx
                    or expected_sid.lower() == "normal"
                    or rec["is_red_instr"]
                ):
                    continue
                if rname == "reference" and references_heading_idx is None:
                    continue
                record_para_sample(rname, rec, f"document.xml pStyle={ps} (para {rec['index']})")

        # Text & outline heuristics
        if re.match(r"^(?:摘\s*要|Abstract)\s*$", txt, re.I):
            abstract_heading_idx = rec["index"]
            record_para_sample("abstract_heading", rec, f"document.xml text='摘要/Abstract' (para {rec['index']})")
        elif re.match(r"^(?:摘\s*要|Abstract)\b(?:\s*[：:]|\s+\S)", txt, re.I):
            record_para_sample("abstract_body", rec, f"document.xml inline abstract prefix (para {rec['index']})")
        elif re.match(r"^(?:关键词|关键字|Key\s*words?)\s*(?:[：:]|\s+\S)", txt, re.I):
            record_para_sample("keywords", rec, f"document.xml keywords prefix (para {rec['index']})")
        elif re.match(r"^(?:参考文献|References?|Bibliography)\s*$", txt, re.I):
            references_heading_idx = rec["index"]
        elif re.match(r"^(?:表|Table)\s*\d+(?:[.-]\d+)*(?:\s+\S|$)", txt, re.I) and len(txt) <= 100 and not rec["is_red_instr"]:
            record_para_sample("table_caption", rec, f"document.xml table caption prefix (para {rec['index']})")
        elif re.match(r"^(?:图|Figure|Fig\.?)\s*\d+(?:[.-]\d+)*(?:\s+\S|$)", txt, re.I) and len(txt) <= 100 and not rec["is_red_instr"]:
            record_para_sample("figure_caption", rec, f"document.xml figure caption prefix (para {rec['index']})")
        elif re.match(r"^\[\d+\]\s*\S", txt):
            record_para_sample("reference", rec, f"document.xml reference item (para {rec['index']})")
        elif references_heading_idx is not None and rec["index"] > references_heading_idx and len(txt) > 10 and not rec["is_red_instr"]:
            record_para_sample("reference", rec, f"document.xml post-references entry (para {rec['index']})")

        # Headings by outlineLvl or Chinese/numeric/instructional patterns
        is_non_body_heading = bool(
            re.match(r"^(?:摘\s*要|Abstract|目录|目\s*录|致\s*谢|参考文献|References?)\s*$", txt, re.I)
        )
        is_caption_or_ref = bool(
            re.match(r"^(?:表|Table|图|Figure|Fig\.?|算法|Algorithm|[\[\(【])\s*\d*", txt, re.I)
        )
        if not is_non_body_heading and not is_caption_or_ref and not rec["is_red_instr"]:
            if ol == 0 or (ps and ps == role_to_style_id.get("h1")) or (
                len(txt) <= 45 and re.match(r"^(?:一级标题|第[一二三四五六七八九十百\d]+[章节篇]|(?:[一二三四五六七八九十]+)[、.]\s*\S|\d+\s+(?:引言|相关工作|结论|结束语)\b)", txt)
            ):
                if first_h1_idx is None:
                    first_h1_idx = rec["index"]
                record_para_sample("h1", rec, f"document.xml h1 pattern/outline (para {rec['index']})")
            elif ol == 1 or (ps and ps == role_to_style_id.get("h2")) or (
                len(txt) <= 60 and re.match(r"^(?:二级标题|\d+\.\d+(?!\.\d)\s+\S)", txt)
            ):
                record_para_sample("h2", rec, f"document.xml h2 pattern/outline (para {rec['index']})")
            elif ol == 2 or (ps and ps == role_to_style_id.get("h3")) or (
                len(txt) <= 70 and re.match(r"^(?:三级标题|\d+\.\d+\.\d+\s+\S)", txt)
            ):
                record_para_sample("h3", rec, f"document.xml h3 pattern/outline (para {rec['index']})")

    # Abstract body right after abstract heading
    if abstract_heading_idx is not None and "abstract_body" not in para_samples:
        for rec in para_records[abstract_heading_idx + 1:]:
            txt = rec["text"]
            if not txt or rec["is_toc"] or rec["in_table"]:
                continue
            if re.match(r"^(?:关键词|关键字|Key\s*words?)\s*[：:]", txt, re.I):
                break
            if rec["outline_lvl"] is not None or (rec["pstyle"] and rec["pstyle"] == role_to_style_id.get("h1")):
                break
            record_para_sample("abstract_body", rec, f"document.xml paragraph after abstract heading (para {rec['index']})")
            break

    # Title / author heuristics from front-matter non-empty paragraphs before abstract/TOC/h1
    front_limit = min(
        [x for x in (abstract_heading_idx, first_h1_idx, toc_indices[0] if toc_indices else None, 15) if x is not None]
    )
    front_paras = [
        rec for rec in para_records[:front_limit]
        if rec["text"] and not rec["is_toc"] and not rec["in_table"]
        and not re.match(r"^(?:摘\s*要|Abstract|关键词|关键字|Key\s*words?)", rec["text"], re.I)
    ]
    if "title" not in para_samples and front_paras:
        # Look for centered or large-font paragraph first, else first front paragraph
        scored = []
        for pos, rec in enumerate(front_paras):
            rpr_info = _extract_rpr_dict(rec["rPr"])
            ppr_info = _extract_ppr_dict(rec["pPr"])
            sz = rpr_info.get("size_half_pt") or 0
            jc = ppr_info.get("jc")
            score = sz + (10 if jc == "center" else 0) - pos * 2
            scored.append((score, pos, rec))
        scored.sort(key=lambda t: (-t[0], t[1]))
        title_rec = scored[0][2]
        record_para_sample("title", title_rec, f"document.xml front-matter title heuristic (para {title_rec['index']})")

    if "author" not in para_samples and "title" in para_samples:
        title_idx = para_samples["title"][0]["index"]
        for rec in front_paras:
            if rec["index"] > title_idx and len(rec["text"]) <= 60:
                record_para_sample("author", rec, f"document.xml paragraph after title (para {rec['index']})")
                break

    # Body sample paragraph heuristic (search in main body section, never red instructions)
    if "body" not in para_samples:
        first_in_body_sec = next(
            (r["index"] for r in para_records if r["section_index"] >= main_body_sec_idx),
            0,
        )
        start_search = max(
            (first_h1_idx + 1) if first_h1_idx is not None else 0,
            first_in_body_sec,
        )
        sampled_indices = {rec["index"] for rec, _ in para_samples.values()}
        for rec in para_records[start_search:]:
            txt = rec["text"]
            if not txt or rec["is_toc"] or rec["in_table"] or rec["is_red_instr"]:
                continue
            if rec["index"] in sampled_indices:
                continue
            ps = rec["pstyle"]
            if rec["outline_lvl"] is not None:
                continue
            if ps and ps in {role_to_style_id.get(k) for k in ("title", "author", "h1", "h2", "h3", "figure_caption", "table_caption", "reference")}:
                continue
            if len(txt) >= 20 or (ps and ps.lower() != "normal" and ps == role_to_style_id.get("body")):
                record_para_sample("body", rec, f"document.xml body sample (para {rec['index']})")
                break

    # Assemble final role_map combining styles.xml + document.xml samples
    prose_roles = {"body", "reference", "abstract_body", "keywords", "figure_caption", "table_caption"}
    role_map: dict[str, dict] = {}
    for role in ROLES:
        st_match = style_roles.get(role)
        p_match = para_samples.get(role)
        norm_ascii = role in prose_roles

        if st_match is None and p_match is None:
            if role == "body" and (default_ppr is not None or default_rpr is not None):
                role_map[role] = {
                    "style_id": None,
                    "is_direct_formatted": True,
                    "sample_pPr_xml": _strip_sectpr_and_serialize(default_ppr, normalize_ascii=True),
                    "sample_rPr_xml": _serialize_elem(_sanitize_rpr_elem(default_rpr, normalize_ascii=True)),
                    "source_note": "styles.xml docDefaults",
                }
            continue

        if st_match is not None and p_match is not None:
            st, st_note = st_match
            rec, p_note = p_match
            raw_st = raw_styles.get(st["style_id"])
            uses_style = rec["pstyle"] == st["style_id"]
            ppr_xml = _strip_sectpr_and_serialize(rec["pPr"], normalize_ascii=norm_ascii)
            style_ppr_xml = _strip_sectpr_and_serialize(raw_st.find(_w("pPr")) if raw_st is not None else None, normalize_ascii=norm_ascii)
            if uses_style and (ppr_xml is None or (rec["pPr"] is not None and len(rec["pPr"]) <= 1 and rec["pPr"].find(_w("pStyle")) is not None)):
                ppr_xml = style_ppr_xml or ppr_xml
            elif ppr_xml is None:
                ppr_xml = style_ppr_xml
            sanitized_para_rpr = _sanitize_rpr_elem(rec["rPr"], normalize_ascii=norm_ascii, fallback_east_asia="SimSun" if norm_ascii else None)
            sanitized_style_rpr = _sanitize_rpr_elem(raw_st.find(_w("rPr")) if raw_st is not None else None, normalize_ascii=norm_ascii, fallback_east_asia="SimSun" if norm_ascii else None)
            rpr_xml = _serialize_elem(sanitized_para_rpr) or _serialize_elem(sanitized_style_rpr)
            effective_sid = st["style_id"] if uses_style else rec["pstyle"]
            direct_override = (not uses_style) or _rpr_differs_from_style(sanitized_para_rpr, raw_st)
            role_map[role] = {
                "style_id": effective_sid,
                "is_direct_formatted": direct_override,
                "sample_pPr_xml": ppr_xml,
                "sample_rPr_xml": rpr_xml,
                "source_note": f"{st_note}; {p_note}",
            }
        elif st_match is not None:
            st, st_note = st_match
            raw_st = raw_styles.get(st["style_id"])
            role_map[role] = {
                "style_id": st["style_id"],
                "is_direct_formatted": False,
                "sample_pPr_xml": _strip_sectpr_and_serialize(raw_st.find(_w("pPr")) if raw_st is not None else None, normalize_ascii=norm_ascii),
                "sample_rPr_xml": _serialize_elem(_sanitize_rpr_elem(raw_st.find(_w("rPr")) if raw_st is not None else None, normalize_ascii=norm_ascii)),
                "source_note": st_note,
            }
        else:
            assert p_match is not None
            rec, p_note = p_match
            ps = rec["pstyle"]
            ppr_xml = _strip_sectpr_and_serialize(rec["pPr"], normalize_ascii=norm_ascii)
            rpr_xml = _serialize_elem(_sanitize_rpr_elem(rec["rPr"], normalize_ascii=norm_ascii, fallback_east_asia="SimSun" if norm_ascii else None))
            if role in {"body", "abstract_body"}:
                if ppr_xml is None:
                    ppr_xml = _strip_sectpr_and_serialize(default_ppr, normalize_ascii=True)
                if rpr_xml is None:
                    rpr_xml = _serialize_elem(_sanitize_rpr_elem(default_rpr, normalize_ascii=True))
            role_map[role] = {
                "style_id": ps,
                "is_direct_formatted": (ps is None) or (rpr_xml is not None),
                "sample_pPr_xml": ppr_xml,
                "sample_rPr_xml": rpr_xml,
                "source_note": p_note,
            }

    # Compute furniture_and_slots
    has_front_matter = bool(
        toc_indices
        or abstract_heading_idx is not None
        or "abstract_body" in para_samples
        or "keywords" in para_samples
        or "title" in para_samples
    )

    if content_marker_idx is not None:
        body_start = content_marker_idx
    elif first_h1_idx is not None and has_front_matter:
        body_start = first_h1_idx
    elif toc_indices:
        # First non-empty paragraph after TOC
        last_toc = max(toc_indices)
        body_start = last_toc + 1
        for rec in para_records[last_toc + 1:]:
            if rec["text"]:
                body_start = rec["index"]
                break
    else:
        body_start = 0

    sect_count = len(body.findall(f".//{_w('sectPr')}"))
    has_cover_or_front_matter = bool(
        sect_count > 1
        or toc_indices
        or body_start > 0
        or abstract_heading_idx is not None
        or "keywords" in para_samples
    )

    furniture_and_slots = {
        "has_cover_or_front_matter": has_cover_or_front_matter,
        "content_control_count": content_control_count,
        "has_toc": len(toc_indices) > 0,
        "toc_paragraph_indices": toc_indices,
        "body_start_paragraph_index": body_start,
        "total_paragraphs": total_paragraphs,
    }

    return role_map, detected_seq_ids, furniture_and_slots


def _is_formula_table(tbl: ET.Element) -> bool:
    rows = tbl.findall(_w("tr"))
    if not rows:
        return False
    has_math = (
        tbl.find(f".//{_m('oMath')}") is not None
        or tbl.find(f".//{_m('oMathPara')}") is not None
    )
    if not has_math:
        return False

    has_visible_border = False
    for b in tbl.findall(f".//{_w('tcBorders')}/*"):
        val = (b.get(_w("val")) or "").lower()
        if val and val not in {"none", "nil"}:
            has_visible_border = True
            break
    if not has_visible_border:
        for b in tbl.findall(f"{_w('tblPr')}/{_w('tblBorders')}/*"):
            val = (b.get(_w("val")) or "").lower()
            if val and val not in {"none", "nil"}:
                has_visible_border = True
                break
    if not has_visible_border:
        return True

    if len(rows) == 1:
        cells = rows[0].findall(_w("tc"))
        if len(cells) == 3:
            last_txt = "".join(_paragraph_text(p) for p in cells[-1].findall(_w("p"))).strip()
            if re.match(r"^\(\d+(?:[.-]\d+)*\)$", last_txt):
                return True
    return False


def _border_sz(border_el: ET.Element | None) -> int | None:
    if border_el is None:
        return None
    val = (border_el.get(_w("val")) or "").lower()
    if val in {"none", "nil"}:
        return None
    return _int_attr_opt(border_el, _w("sz"))


def _detect_table_style(body: ET.Element | None) -> dict | None:
    if body is None:
        return None
    for tbl in body.findall(f".//{_w('tbl')}"):
        if _is_formula_table(tbl):
            continue
        rows = tbl.findall(_w("tr"))
        if not rows:
            continue

        tbl_borders = tbl.find(f"{_w('tblPr')}/{_w('tblBorders')}")
        first_cell_borders = rows[0].find(f"{_w('tc')}/{_w('tcPr')}/{_w('tcBorders')}")
        last_cell_borders = rows[-1].find(f"{_w('tc')}/{_w('tcPr')}/{_w('tcBorders')}")

        top_sz = _border_sz(first_cell_borders.find(_w("top")) if first_cell_borders is not None else None)
        if top_sz is None and tbl_borders is not None:
            top_sz = _border_sz(tbl_borders.find(_w("top")))

        header_bottom_sz = _border_sz(first_cell_borders.find(_w("bottom")) if first_cell_borders is not None else None)
        if header_bottom_sz is None and len(rows) > 1 and tbl_borders is not None:
            header_bottom_sz = _border_sz(tbl_borders.find(_w("insideH")))

        bottom_sz = _border_sz(last_cell_borders.find(_w("bottom")) if last_cell_borders is not None else None)
        if bottom_sz is None and tbl_borders is not None:
            bottom_sz = _border_sz(tbl_borders.find(_w("bottom")))

        font_ascii = None
        font_east_asia = None
        size_half_pt = None
        for rpr in tbl.findall(f".//{_w('rPr')}"):
            info = _extract_rpr_dict(rpr)
            if font_ascii is None and info["font_ascii"] is not None:
                font_ascii = info["font_ascii"]
            if font_east_asia is None and info["font_east_asia"] is not None:
                font_east_asia = info["font_east_asia"]
            if size_half_pt is None and info["size_half_pt"] is not None:
                size_half_pt = info["size_half_pt"]
            if font_ascii and font_east_asia and size_half_pt is not None:
                break

        return {
            "top_sz": top_sz,
            "header_bottom_sz": header_bottom_sz,
            "bottom_sz": bottom_sz,
            "font_ascii": font_ascii,
            "font_east_asia": font_east_asia,
            "size_half_pt": size_half_pt,
        }
    return None


def inspect_template(
    target: str | Path,
    convert_docx_out: str | Path | None = None,
    backend: str = "auto",
) -> dict:
    """Extract a TemplateProfile dictionary from a .doc/.dot/.dotx/.docx file or unpacked directory."""
    orig_path = Path(target)
    out_docx_path = Path(convert_docx_out) if convert_docx_out else None
    prepared_path, tmp_cleanup = prepare_template_docx(orig_path, out_docx=out_docx_path, backend=backend)
    try:
        file_info, parts_bytes = _load_parts(prepared_path)
        file_info["path"] = str(orig_path)

        doc_bytes = parts_bytes.get("word/document.xml")
        if doc_bytes is None:
            raise ValueError(f"word/document.xml not found in {orig_path}")

        doc_root = _parse_xml_bytes(doc_bytes)
        body = doc_root.find(_w("body"))

        rid_map = _parse_rels(parts_bytes.get("word/_rels/document.xml.rels"))
        sections = _extract_sections(body, rid_map)

        styles, raw_styles, default_ppr, default_rpr = _parse_styles(
            parts_bytes.get("word/styles.xml")
        )
        role_map, detected_seq_ids, furniture_and_slots = _analyze_paragraphs(
            body, styles, raw_styles, default_ppr, default_rpr, sections=sections
        )
        detected_table_style = _detect_table_style(body)

        return {
            "file_info": file_info,
            "sections": sections,
            "styles": styles,
            "role_map": role_map,
            "detected_seq_ids": detected_seq_ids,
            "detected_table_style": detected_table_style,
            "furniture_and_slots": furniture_and_slots,
        }
    finally:
        if tmp_cleanup is not None:
            tmp_cleanup.cleanup()


def resolve_target_section(
    unpacked_dir: str | Path,
    anchor: str | None = None,
    profile: dict | None = None,
) -> dict | None:
    """Return the section dict containing *anchor* (or the last section if no anchor)."""
    prof = profile if profile is not None else inspect_template(unpacked_dir)
    sections = prof.get("sections") or []
    if not sections:
        return None
    if not anchor:
        return sections[-1]

    doc_xml = Path(unpacked_dir) / "word" / "document.xml"
    if not doc_xml.exists():
        return sections[-1]

    doc_bytes = doc_xml.read_bytes()
    doc_root = _parse_xml_bytes(doc_bytes)
    body = doc_root.find(_w("body"))
    if body is None:
        return sections[-1]

    anchor_unescaped = html.unescape(anchor)
    sec_idx = 0
    for p_elem in body.findall(f".//{_w('p')}"):
        plain = _paragraph_text(p_elem)
        if anchor in plain or anchor_unescaped in plain:
            return sections[min(sec_idx, len(sections) - 1)]
        ppr = p_elem.find(_w("pPr"))
        if ppr is not None and ppr.find(_w("sectPr")) is not None:
            sec_idx += 1

    return sections[-1]


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Inspect a .docx template or unpacked DOCX directory and emit TemplateProfile JSON."
    )
    parser.add_argument("target", help="Path to .docx file or unpacked DOCX directory")
    parser.add_argument(
        "--json",
        dest="json_out",
        default="-",
        help="Output JSON path (default or '-' writes to stdout)",
    )
    parser.add_argument(
        "--convert-docx",
        dest="convert_docx",
        default=None,
        help="Optional path to write the normalized/converted .docx package (for .doc/.dot/.dotx templates)",
    )
    parser.add_argument(
        "--pretty",
        action="store_true",
        help="Pretty-print JSON with 2-space indentation",
    )
    parser.add_argument(
        "--backend",
        choices=BACKEND_CHOICES,
        default="auto",
        help="Office backend for legacy .doc/.dot conversion (default: auto)",
    )
    args = parser.parse_args()

    try:
        profile = inspect_template(
            args.target,
            convert_docx_out=args.convert_docx,
            backend=args.backend,
        )
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    payload = json.dumps(
        profile,
        ensure_ascii=False,
        indent=2 if args.pretty else None,
    )

    if not args.json_out or args.json_out == "-":
        print(payload)
    else:
        out_path = Path(args.json_out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(payload + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
