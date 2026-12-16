"""Insert a 三线表 (three-line table) block into an unpacked DOCX document.

Generates correct OOXML for a Chinese academic three-line table and optionally
inserts it after a paragraph that contains a given anchor string.

Layout:
  - Thick top border (1.5 pt, w:sz="12")
  - Thin border below header row (0.75 pt, w:sz="6")
  - Thick bottom border on last row (1.5 pt, w:sz="12")
  - All other cell borders: NONE
  - Table caption goes ABOVE the table, no first-line indent

Usage:
    # Insert after paragraph containing anchor text (auto-detects section width & caption style):
    python3 scripts/table.py unpacked/ "1-1" "符号说明" \\
        --headers "符号,说明" \\
        --rows '[["S","状态空间"],["A","动作空间"]]' \\
        --anchor "以下是符号说明"

    # Print XML snippet only (no file modification):
    python3 scripts/table.py --caption "表 1-1 示例" \\
        --headers '["列1","列2","列3"]' \\
        --rows '[["a","b","c"],["d","e","f"]]'

    # Custom column widths (DXA) and per-column alignment:
    python3 scripts/table.py unpacked/ "2-1" "参数说明" \\
        --headers "参数,取值,说明" \\
        --rows '[["lr","0.001","学习率"]]' \\
        --widths "1800,1500,5770" --aligns "left,center,left"
"""

import argparse
import html
import json
import re
import sys
from pathlib import Path

try:
    from inspect_template import inspect_template, resolve_target_section
except ImportError:
    from scripts.inspect_template import inspect_template, resolve_target_section

# ── Layout constants (A4, 2.5 cm margins) ────────────────────────────────────
CONTENT_WIDTH = 9070   # 11906 - 2×1418 DXA

WORD_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

_THICK_BORDER = 'w:val="single" w:sz="12" w:space="0" w:color="000000"'
_THIN_BORDER  = 'w:val="single" w:sz="6" w:space="0" w:color="000000"'
_NO_BORDER    = 'w:val="none" w:sz="0" w:space="0" w:color="auto"'

VALID_ALIGNS = {"left", "center", "right"}


# ── XML builders ─────────────────────────────────────────────────────────────

def _escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _cell_borders(top: str, bottom: str) -> str:
    return (
        f"<w:tcBorders>"
        f"<w:top {top}/>"
        f"<w:left {_NO_BORDER}/>"
        f"<w:bottom {bottom}/>"
        f"<w:right {_NO_BORDER}/>"
        f"</w:tcBorders>"
    )


def _cell(
    text: str,
    width: int,
    top: str,
    bottom: str,
    bold: bool = False,
    align: str = "center",
) -> str:
    rpr = "<w:rPr><w:b/><w:bCs/></w:rPr>" if bold else ""
    return (
        f"<w:tc>"
        f"  <w:tcPr>"
        f'    <w:tcW w:w="{width}" w:type="dxa"/>'
        f"    {_cell_borders(top, bottom)}"
        f'    <w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>'
        f'    <w:vAlign w:val="center"/>'
        f"  </w:tcPr>"
        f"  <w:p>"
        f"    <w:pPr>"
        f'      <w:spacing w:line="240" w:lineRule="auto"/>'
        f'      <w:ind w:firstLine="0"/>'
        f'      <w:jc w:val="{align}"/>'
        f"    </w:pPr>"
        f"    <w:r>"
        f"      {rpr}"
        f'      <w:t xml:space="preserve">{_escape(text)}</w:t>'
        f"    </w:r>"
        f"  </w:p>"
        f"</w:tc>"
    )


def _no_border_xml() -> str:
    nb = (
        f"<w:top {_NO_BORDER}/><w:left {_NO_BORDER}/>"
        f"<w:bottom {_NO_BORDER}/><w:right {_NO_BORDER}/>"
        f"<w:insideH {_NO_BORDER}/><w:insideV {_NO_BORDER}/>"
    )
    return f"<w:tblBorders>{nb}</w:tblBorders>"


def build_caption_xml(caption: str, caption_style: str | None = None) -> str:
    """Return XML for the table caption paragraph (no first-line indent, CT_PPrBase order)."""
    pstyle_xml = f'<w:pStyle w:val="{_escape(caption_style)}"/>' if caption_style else ""
    return (
        f"<w:p {WORD_NS}>"
        f"  <w:pPr>"
        f"    {pstyle_xml}"
        f"    <w:keepNext/>"
        f"    <w:keepLines/>"
        f'    <w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/>'
        f'    <w:ind w:firstLine="0"/>'
        f'    <w:jc w:val="center"/>'
        f"  </w:pPr>"
        f"  <w:r>"
        f"    <w:rPr><w:b/><w:bCs/></w:rPr>"
        f'    <w:t xml:space="preserve">{_escape(caption)}</w:t>'
        f"  </w:r>"
        f"</w:p>"
    )


def build_table_xml(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[int] | None = None,
    total_width: int = CONTENT_WIDTH,
    aligns: list[str] | None = None,
) -> str:
    """Return XML for a 三线表.

    Parameters
    ----------
    headers     : column header strings
    rows        : list of data rows (each a list of cell strings)
    col_widths  : DXA widths; auto-equal across total_width if None
    total_width : target total width in DXA (default 9070)
    aligns      : optional per-column alignments ('left'|'center'|'right')
    """
    n = len(headers)
    if n == 0:
        raise ValueError("headers must not be empty")

    if col_widths is None:
        w = total_width // n
        col_widths = [w] * n
        col_widths[-1] = total_width - w * (n - 1)

    if len(col_widths) != n:
        raise ValueError(f"col_widths has {len(col_widths)} entries but headers has {n}")

    tbl_w = sum(col_widths)
    if tbl_w != total_width:
        print(
            f"[table] Warning: col_widths sum {tbl_w} ≠ total_width {total_width}",
            file=sys.stderr,
        )

    if aligns is None:
        col_aligns = ["center"] * n
    else:
        if len(aligns) != n:
            raise ValueError(f"aligns has {len(aligns)} entries but headers has {n}")
        col_aligns = []
        for a in aligns:
            norm = a.strip().lower()
            if norm not in VALID_ALIGNS:
                raise ValueError(f"Invalid column alignment '{a}'; expected one of {sorted(VALID_ALIGNS)}")
            col_aligns.append(norm)

    # Grid
    grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)

    # Header row: thick top, thin bottom, repeat header + cantSplit
    header_cells = "".join(
        _cell(str(h), col_widths[i], _THICK_BORDER, _THIN_BORDER, bold=True, align=col_aligns[i])
        for i, h in enumerate(headers)
    )
    header_row = (
        f"<w:tr>"
        f"  <w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>"
        f"  {header_cells}"
        f"</w:tr>"
    )

    # Body rows
    body_rows = []
    for ri, row in enumerate(rows):
        is_last = ri == len(rows) - 1
        bottom = _THICK_BORDER if is_last else _NO_BORDER
        cells = "".join(
            _cell(
                str(row[i]) if i < len(row) else "",
                col_widths[i],
                _NO_BORDER,
                bottom,
                align=col_aligns[i],
            )
            for i in range(n)
        )
        body_rows.append(f"<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells}</w:tr>")

    all_rows = header_row + "".join(body_rows)

    return (
        f"<w:tbl {WORD_NS}>"
        f"  <w:tblPr>"
        f'    <w:tblW w:w="{tbl_w}" w:type="dxa"/>'
        f"    {_no_border_xml()}"
        f"    <w:tblCellMar>"
        f'      <w:top w:w="80" w:type="dxa"/>'
        f'      <w:left w:w="120" w:type="dxa"/>'
        f'      <w:bottom w:w="80" w:type="dxa"/>'
        f'      <w:right w:w="120" w:type="dxa"/>'
        f"    </w:tblCellMar>"
        f"  </w:tblPr>"
        f"  <w:tblGrid>{grid_cols}</w:tblGrid>"
        f"  {all_rows}"
        f"</w:tbl>"
    )


# ── document.xml insertion ────────────────────────────────────────────────────

def insert_after_anchor(
    doc_xml_path: Path, anchor: str, caption_xml: str, table_xml: str
) -> bool:
    """Insert caption + table after the first paragraph whose plain text
    contains *anchor*. Returns True on success."""
    content = doc_xml_path.read_text(encoding="utf-8")
    para_re = re.compile(r"(<w:p\b[^>]*>(?:(?!<w:p\b).)*?</w:p>)", re.DOTALL)

    anchor_decoded = html.unescape(anchor)
    match_end = None
    for m in para_re.finditer(content):
        plain = html.unescape(re.sub(r"<[^>]+>", "", m.group(0)))
        if anchor in plain or anchor_decoded in plain:
            match_end = m.end()
            break

    if match_end is None:
        return False

    insert = "\n" + caption_xml + "\n" + table_xml
    new_content = content[:match_end] + insert + content[match_end:]
    doc_xml_path.write_text(new_content, encoding="utf-8")
    return True


def _parse_headers(raw_headers: str) -> list[str]:
    stripped = raw_headers.strip()
    if stripped.startswith("["):
        parsed = json.loads(stripped)
        if not isinstance(parsed, list):
            raise ValueError("--headers JSON must be an array")
        return [str(h) for h in parsed]
    return [h.strip() for h in raw_headers.split(",")]


# ── CLI ───────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Insert a 三线表 into an unpacked DOCX document."
    )
    # Positional (insertion mode)
    parser.add_argument(
        "unpacked_dir",
        nargs="?",
        help="Unpacked DOCX directory (omit for snippet output)",
    )
    parser.add_argument(
        "table_id",
        nargs="?",
        help='Table ID suffix for caption, e.g. "1-1" → "表 1-1 <title>"',
    )
    parser.add_argument(
        "title",
        nargs="?",
        help='Caption title text, e.g. "符号说明"',
    )

    # Named
    parser.add_argument(
        "--caption",
        help="Full caption string (overrides table_id + title combination)",
    )
    parser.add_argument(
        "--headers",
        required=True,
        help='Column headers as JSON array or comma-separated string, e.g. "符号,说明,备注"',
    )
    parser.add_argument(
        "--rows",
        required=True,
        help='JSON array of rows, e.g. \'[["S","状态空间"],["A","动作空间"]]\'',
    )
    parser.add_argument(
        "--widths",
        help="Comma-separated DXA column widths",
    )
    parser.add_argument(
        "--total-width",
        type=int,
        default=None,
        help=f"Total table width in DXA (auto-detected from section if unpacked_dir given, else {CONTENT_WIDTH})",
    )
    parser.add_argument(
        "--span",
        choices=["col", "full"],
        default="col",
        help="Target width span when auto-detecting from template section (default: col)",
    )
    parser.add_argument(
        "--caption-style",
        default=None,
        help="Override caption w:pStyle value (default: detected from template if available)",
    )
    parser.add_argument(
        "--aligns",
        default=None,
        help="Comma-separated per-column alignments (left|center|right)",
    )
    parser.add_argument(
        "--anchor",
        help="Insert after the paragraph containing this text",
    )
    args = parser.parse_args()

    # Resolve caption
    if args.caption:
        caption = args.caption
    elif args.table_id and args.title:
        caption = f"表 {args.table_id} {args.title}"
    elif args.table_id:
        caption = f"表 {args.table_id}"
    else:
        caption = "表"

    try:
        headers = _parse_headers(args.headers)
    except (json.JSONDecodeError, ValueError) as e:
        print(f"Error: invalid --headers: {e}", file=sys.stderr)
        sys.exit(1)

    try:
        rows = json.loads(args.rows)
    except json.JSONDecodeError as e:
        print(f"Error: --rows is not valid JSON: {e}", file=sys.stderr)
        sys.exit(1)

    col_widths = None
    if args.widths:
        try:
            col_widths = [int(w.strip()) for w in args.widths.split(",")]
        except ValueError:
            print("Error: --widths must be comma-separated integers", file=sys.stderr)
            sys.exit(1)

    aligns = None
    if args.aligns:
        aligns = [a.strip() for a in args.aligns.split(",")]

    # Resolve dynamic total_width and caption_style when unpacked_dir is given
    total_width = args.total_width
    caption_style = args.caption_style

    if args.unpacked_dir:
        unpacked = Path(args.unpacked_dir)
        doc_xml = unpacked / "word" / "document.xml"
        if not doc_xml.exists():
            print(f"Error: {doc_xml} not found.", file=sys.stderr)
            sys.exit(1)

        if total_width is None or caption_style is None:
            try:
                profile = inspect_template(unpacked)
            except Exception as e:
                print(f"[table] Warning: inspect_template failed ({e}); using defaults", file=sys.stderr)
                profile = {}

            if total_width is None:
                sec = resolve_target_section(unpacked, anchor=args.anchor, profile=profile)
                if sec:
                    total_width = sec["full_width_dxa"] if args.span == "full" else sec["column_width_dxa"]
                else:
                    total_width = CONTENT_WIDTH

            if caption_style is None:
                caption_style = (profile.get("role_map", {}).get("table_caption") or {}).get("style_id")
    else:
        if total_width is None:
            total_width = CONTENT_WIDTH

    try:
        caption_xml = build_caption_xml(caption, caption_style=caption_style)
        table_xml = build_table_xml(
            headers,
            rows,
            col_widths=col_widths,
            total_width=total_width,
            aligns=aligns,
        )
    except ValueError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    # Snippet-only mode
    if not args.unpacked_dir:
        print(caption_xml)
        print(table_xml)
        return

    if not args.anchor:
        print(caption_xml)
        print(table_xml)
        print(
            "\n[table] No --anchor given; snippet printed above.\n"
            "        Paste into word/document.xml at the desired location.",
            file=sys.stderr,
        )
        return

    print(
        f'[table] Inserting "{caption}" after paragraph containing: "{args.anchor}"',
        file=sys.stderr,
    )
    ok = insert_after_anchor(doc_xml, args.anchor, caption_xml, table_xml)
    if ok:
        print(f"[table] ✓ Inserted table into {doc_xml}", file=sys.stderr)
    else:
        print(
            f'[table] ✗ Anchor text not found: "{args.anchor}"\n'
            "         Snippet printed below — paste manually.",
            file=sys.stderr,
        )
        print(caption_xml)
        print(table_xml)
        sys.exit(1)


if __name__ == "__main__":
    main()
