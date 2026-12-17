"""Insert a numbered formula block into an unpacked DOCX document.

Creates a 3-column borderless table for each block formula:
  [ side gap | formula (centered, OMML) | (n) right-aligned ]

LaTeX is converted to OMML via pandoc (must be installed and on PATH).
Requires: pandoc >= 2.0

Usage:
    # Insert after the paragraph that contains <anchor text> (auto-detects section width):
    python3 scripts/formula.py unpacked/ "Q_n(x,a) = r + \\gamma \\max" 1 --anchor "由此可得"

    # Output XML snippet to stdout only (no file modification):
    python3 scripts/formula.py --latex "E=mc^2" --number 2

    # Batch convert a JSON array of LaTeX strings in a single pandoc call:
    python3 scripts/formula.py --batch-json formulas.json

    # Read LaTeX from stdin:
    echo "E=mc^2" | python3 scripts/formula.py unpacked/ - 3 --anchor "其中"
"""

import argparse
import html
import io
import json
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

try:
    from inspect_template import inspect_template, resolve_target_section
except ImportError:
    from scripts.inspect_template import inspect_template, resolve_target_section

# ── Layout constants (A4, 2.5 cm margins) ────────────────────────────────────
CONTENT_WIDTH = 9070   # DXA  (11906 - 2×1418)
GAP_WIDTH     = 567    # DXA  (1 cm)
NUM_WIDTH     = 567    # DXA  (1 cm)
FORMULA_WIDTH = CONTENT_WIDTH - GAP_WIDTH - NUM_WIDTH   # 7936 DXA

# Word / OOXML namespaces
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _register_math_namespaces(xml_bytes: bytes | None = None) -> None:
    ET.register_namespace("m", MATH_NS)
    ET.register_namespace("w", WORD_NS)
    if xml_bytes:
        seen = {MATH_NS, WORD_NS}
        try:
            for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
                if prefix and uri not in seen:
                    ET.register_namespace(prefix, uri)
                    seen.add(uri)
        except ET.ParseError:
            pass


def _serialize_omath(omath_elem: ET.Element) -> str:
    _register_math_namespaces()
    fragment = ET.tostring(omath_elem, encoding="unicode")
    if not fragment.startswith("<m:oMath"):
        fragment = re.sub(r"^<oMath", "<m:oMath", fragment)
        fragment = re.sub(r"</oMath>$", "</m:oMath>", fragment)
    if "xmlns:m=" not in fragment:
        fragment = fragment.replace("<m:oMath", f'<m:oMath xmlns:m="{MATH_NS}"', 1)
    return fragment


# ── LaTeX → OMML conversion ──────────────────────────────────────────────────

def latex_to_omml(latex: str) -> str:
    """Convert a LaTeX math string to an OMML <m:oMath> XML fragment.

    Uses pandoc: write a minimal .docx containing ``$$<latex>$$``, unzip it,
    and extract the first <m:oMath> element from document.xml.

    Raises RuntimeError if pandoc is not available or conversion fails.
    """
    markdown_src = f"$$\n{latex}\n$$\n"

    with tempfile.TemporaryDirectory() as tmp:
        md_path = Path(tmp) / "eq.md"
        docx_path = Path(tmp) / "eq.docx"
        md_path.write_text(markdown_src, encoding="utf-8")

        try:
            result = subprocess.run(
                ["pandoc", str(md_path), "-o", str(docx_path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
        except FileNotFoundError as e:
            raise RuntimeError(
                "pandoc executable not found on PATH.\n"
                "Make sure pandoc is installed: https://pandoc.org/installing.html"
            ) from e

        if result.returncode != 0:
            raise RuntimeError(
                f"pandoc failed:\n{result.stderr}\n"
                "Make sure pandoc is installed: https://pandoc.org/installing.html"
            )

        with zipfile.ZipFile(docx_path) as zf:
            doc_bytes = zf.read("word/document.xml")

    omml = _extract_first_omath(doc_bytes.decode("utf-8"))
    if not omml:
        raise RuntimeError(
            "Could not extract <m:oMath> from pandoc output.\n"
            "Verify that pandoc supports math conversion on this system."
        )
    return omml


def batch_latex_to_omml(latex_list: list[str]) -> list[str]:
    """Convert a list of LaTeX math strings to OMML <m:oMath> fragments in one pandoc call."""
    if not latex_list:
        return []

    md_chunks: list[str] = []
    for idx, latex in enumerate(latex_list):
        md_chunks.append(
            f"DOCXFORMULASTART{idx}\n\n$$\n{latex}\n$$\n\nDOCXFORMULAEND{idx}\n"
        )
    combined_md = "\n".join(md_chunks)

    with tempfile.TemporaryDirectory() as tmp:
        md_path = Path(tmp) / "batch.md"
        docx_path = Path(tmp) / "batch.docx"
        md_path.write_text(combined_md, encoding="utf-8")

        try:
            result = subprocess.run(
                ["pandoc", str(md_path), "-o", str(docx_path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
        except FileNotFoundError as e:
            raise RuntimeError(
                "pandoc executable not found on PATH.\n"
                "Make sure pandoc is installed: https://pandoc.org/installing.html"
            ) from e

        if result.returncode != 0:
            raise RuntimeError(
                f"pandoc failed:\n{result.stderr}\n"
                "Make sure pandoc is installed: https://pandoc.org/installing.html"
            )

        with zipfile.ZipFile(docx_path) as zf:
            doc_bytes = zf.read("word/document.xml")

    _register_math_namespaces(doc_bytes)
    root = ET.fromstring(doc_bytes)
    body = root.find(f"{{{WORD_NS}}}body")
    if body is None:
        raise RuntimeError("Invalid pandoc output: missing w:body")

    start_re = re.compile(r"^DOCXFORMULASTART(\d+)$")
    end_re = re.compile(r"^DOCXFORMULAEND(\d+)$")

    captured: dict[int, list[str]] = {}
    current_idx: int | None = None

    for p_elem in body.findall(f"{{{WORD_NS}}}p"):
        plain = "".join(t.text or "" for t in p_elem.findall(f".//{{{WORD_NS}}}t")).strip()
        m_start = start_re.match(plain)
        if m_start:
            current_idx = int(m_start.group(1))
            captured[current_idx] = []
            continue

        m_end = end_re.match(plain)
        if m_end:
            current_idx = None
            continue

        if current_idx is not None:
            for omath in p_elem.findall(f".//{{{MATH_NS}}}oMath"):
                captured[current_idx].append(_serialize_omath(omath))

    results: list[str] = []
    for idx, latex in enumerate(latex_list):
        frags = captured.get(idx)
        if not frags:
            raise RuntimeError(
                f"Could not extract <m:oMath> for batch index {idx}: {latex!r}"
            )
        results.append("".join(frags))
    return results


def _extract_first_omath(xml_text: str) -> str | None:
    """Return the first <m:oMath>…</m:oMath> block as a string, or None."""
    try:
        xml_bytes = xml_text.encode("utf-8")
        _register_math_namespaces(xml_bytes)
        root = ET.fromstring(xml_bytes)
        omath = root.find(f".//{{{MATH_NS}}}oMath")
        if omath is not None:
            return _serialize_omath(omath)
    except ET.ParseError:
        pass

    pattern = re.compile(r"<(?:m:)?oMath\b[^>]*>.*?</(?:m:)?oMath>", re.DOTALL)
    m = pattern.search(xml_text)
    if not m:
        return None
    fragment = m.group(0)
    if not fragment.startswith("<m:oMath"):
        fragment = re.sub(r"^<oMath", "<m:oMath", fragment)
        fragment = re.sub(r"</oMath>$", "</m:oMath>", fragment)
    if "xmlns:m=" not in fragment:
        fragment = fragment.replace("<m:oMath", f'<m:oMath xmlns:m="{MATH_NS}"', 1)
    return fragment


# ── Table XML builder ─────────────────────────────────────────────────────────

_NO_BORDER = (
    '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
)


def _escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def compute_formula_widths(total_width: int) -> tuple[int, int]:
    """Return (side_w, formula_w) keeping side columns balanced and centered."""
    side_w = min(992, max(567, round(total_width * 0.11)))
    formula_w = total_width - 2 * side_w
    return side_w, formula_w


def build_formula_table(
    omml: str,
    number: int | str,
    total_width: int = CONTENT_WIDTH,
    use_seq: bool = False,
) -> str:
    """Return the XML string for a 3-column formula table row."""
    side_w, formula_w = compute_formula_widths(total_width)
    num_escaped = _escape(str(number))

    if use_seq:
        num_runs = (
            '<w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>(</w:t></w:r>'
            '<w:fldSimple w:instr="SEQ equation \\* ARABIC">'
            '<w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr>'
            f"<w:t>{num_escaped}</w:t>"
            "</w:r></w:fldSimple>"
            '<w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>)</w:t></w:r>'
        )
    else:
        num_runs = (
            "<w:r>"
            '<w:rPr><w:vertAlign w:val="baseline"/></w:rPr>'
            f'<w:t xml:space="preserve">({num_escaped})</w:t>'
            "</w:r>"
        )

    return f"""\
<w:tbl
  xmlns:w="{WORD_NS}"
  xmlns:m="{MATH_NS}">
  <w:tblPr>
    <w:tblStyle w:val="TableNormal"/>
    <w:tblW w:w="{total_width}" w:type="dxa"/>
    <w:tblBorders>{_NO_BORDER}</w:tblBorders>
    <w:tblCellMar>
      <w:top w:w="0" w:type="dxa"/>
      <w:left w:w="0" w:type="dxa"/>
      <w:bottom w:w="0" w:type="dxa"/>
      <w:right w:w="0" w:type="dxa"/>
    </w:tblCellMar>
    <w:tblLook w:val="0000"/>
  </w:tblPr>
  <w:tblGrid>
    <w:gridCol w:w="{side_w}"/>
    <w:gridCol w:w="{formula_w}"/>
    <w:gridCol w:w="{side_w}"/>
  </w:tblGrid>
  <w:tr>
    <w:trPr><w:cantSplit/></w:trPr>
    <!-- Column 1: left balancing gap -->
    <w:tc>
      <w:tcPr>
        <w:tcW w:w="{side_w}" w:type="dxa"/>
        <w:tcBorders>{_NO_BORDER}</w:tcBorders>
        <w:vAlign w:val="center"/>
      </w:tcPr>
      <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/></w:pPr></w:p>
    </w:tc>
    <!-- Column 2: formula, centered -->
    <w:tc>
      <w:tcPr>
        <w:tcW w:w="{formula_w}" w:type="dxa"/>
        <w:tcBorders>{_NO_BORDER}</w:tcBorders>
        <w:vAlign w:val="center"/>
      </w:tcPr>
      <w:p>
        <w:pPr>
          <w:spacing w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/>
          <w:jc w:val="center"/>
        </w:pPr>
        {omml}
      </w:p>
    </w:tc>
    <!-- Column 3: equation number, right-aligned -->
    <w:tc>
      <w:tcPr>
        <w:tcW w:w="{side_w}" w:type="dxa"/>
        <w:tcBorders>{_NO_BORDER}</w:tcBorders>
        <w:vAlign w:val="center"/>
      </w:tcPr>
      <w:p>
        <w:pPr>
          <w:spacing w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/>
          <w:jc w:val="right"/>
        </w:pPr>
        {num_runs}
      </w:p>
    </w:tc>
  </w:tr>
</w:tbl>"""


# ── document.xml insertion ────────────────────────────────────────────────────

def insert_after_anchor(doc_xml_path: Path, anchor: str, table_xml: str) -> bool:
    """Insert table_xml after the first <w:p> whose text contains anchor.

    Returns True on success, False if anchor not found.
    """
    content = doc_xml_path.read_text(encoding="utf-8")

    para_pattern = re.compile(r"(<w:p\b[^>]*>(?:(?!<w:p\b).)*?</w:p>)", re.DOTALL)
    anchor_decoded = html.unescape(anchor)
    match_end = None
    for m in para_pattern.finditer(content):
        plain = html.unescape(re.sub(r"<[^>]+>", "", m.group(0)))
        if anchor in plain or anchor_decoded in plain:
            match_end = m.end()
            break

    if match_end is None:
        return False

    new_content = content[:match_end] + "\n" + table_xml + content[match_end:]
    doc_xml_path.write_text(new_content, encoding="utf-8")
    return True


# ── CLI ───────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Insert a numbered formula block into an unpacked DOCX."
    )
    parser.add_argument(
        "unpacked_dir",
        nargs="?",
        help="Path to the unpacked DOCX directory (omit for snippet-only output)",
    )
    parser.add_argument(
        "latex_positional",
        nargs="?",
        metavar="LATEX",
        help="LaTeX formula string, or '-' to read from stdin",
    )
    parser.add_argument(
        "number_positional",
        nargs="?",
        type=str,
        metavar="NUMBER",
        help="Equation number (e.g. 1, 2, A.1)",
    )
    parser.add_argument("--latex", help="LaTeX formula string (alternative to positional)")
    parser.add_argument("--number", dest="number_opt", help="Equation number (alternative to positional)")
    parser.add_argument(
        "--anchor",
        help="Insert the formula table after the paragraph containing this text",
    )
    parser.add_argument(
        "--total-width",
        type=int,
        default=None,
        help=f"Total formula table width in DXA (auto-detected from section if unpacked_dir given, else {CONTENT_WIDTH})",
    )
    parser.add_argument(
        "--span",
        choices=["col", "full"],
        default="col",
        help="Target width span when auto-detecting from template section (default: col)",
    )
    parser.add_argument(
        "--seq",
        action="store_true",
        help="Emit Word SEQ equation field inside parentheses",
    )
    parser.add_argument(
        "--batch-json",
        dest="batch_json",
        help="Path to JSON array of LaTeX strings (or '-' for stdin) to convert in a single pandoc call",
    )
    args = parser.parse_args()

    # Batch conversion mode
    if args.batch_json:
        try:
            raw_json = sys.stdin.read() if args.batch_json == "-" else Path(args.batch_json).read_text(encoding="utf-8")
            latex_list = json.loads(raw_json)
            if not isinstance(latex_list, list) or not all(isinstance(x, str) for x in latex_list):
                raise ValueError("JSON input must be an array of LaTeX strings")
        except Exception as e:
            print(f"Error reading --batch-json input: {e}", file=sys.stderr)
            sys.exit(1)

        try:
            omml_list = batch_latex_to_omml(latex_list)
        except RuntimeError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)

        print(json.dumps(omml_list, ensure_ascii=False))
        return

    # Single-formula mode
    latex = args.latex or args.latex_positional
    number = args.number_opt or args.number_positional

    if not latex:
        parser.error("LaTeX formula is required (positional or --latex), or pass --batch-json.")
    if not number:
        parser.error("Equation number is required (positional or --number), or pass --batch-json.")

    if latex == "-":
        latex = sys.stdin.read().strip()

    total_width = args.total_width
    if args.unpacked_dir:
        unpacked = Path(args.unpacked_dir)
        doc_xml = unpacked / "word" / "document.xml"
        if not doc_xml.exists():
            print(f"Error: {doc_xml} not found.", file=sys.stderr)
            sys.exit(1)
        if total_width is None:
            try:
                sec = resolve_target_section(unpacked, anchor=args.anchor)
                if sec:
                    total_width = sec["full_width_dxa"] if args.span == "full" else sec["column_width_dxa"]
                else:
                    total_width = CONTENT_WIDTH
            except Exception as e:
                print(f"[formula] Warning: inspect_template failed ({e}); using {CONTENT_WIDTH}", file=sys.stderr)
                total_width = CONTENT_WIDTH
    else:
        if total_width is None:
            total_width = CONTENT_WIDTH

    print("[formula] Converting LaTeX to OMML via pandoc…", file=sys.stderr)
    try:
        omml = latex_to_omml(latex)
    except RuntimeError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    table_xml = build_formula_table(
        omml, number, total_width=total_width, use_seq=args.seq
    )

    if not args.unpacked_dir:
        print(table_xml)
        return

    if not args.anchor:
        print(table_xml)
        print(
            "\n[formula] No --anchor given; snippet printed above.\n"
            "          Paste it into word/document.xml at the desired location.",
            file=sys.stderr,
        )
        return

    print(f'[formula] Inserting after paragraph containing: "{args.anchor}"', file=sys.stderr)
    success = insert_after_anchor(doc_xml, args.anchor, table_xml)
    if success:
        print(f"[formula] ✓ Inserted formula ({number}) into {doc_xml}", file=sys.stderr)
    else:
        print(
            f'[formula] ✗ Anchor text not found: "{args.anchor}"\n'
            "          Snippet printed below — paste manually.",
            file=sys.stderr,
        )
        print(table_xml)
        sys.exit(1)


if __name__ == "__main__":
    main()
