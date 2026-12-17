# Surgical OOXML Editing, Tracked Changes & Comments

Use this workflow when editing an existing `.docx` in place (reviewing, adding tracked changes/comments, inserting tables/formulas into a template without altering global styles).

---

## 1. Three-Step OOXML Workflow

### Step 1: Unpack

```bash
uv run --with defusedxml python3 "$SKILL_DIR/scripts/office/unpack.py" document.docx unpacked/
# Or with system Python:
python3 "$SKILL_DIR/scripts/office/unpack.py" document.docx unpacked/
```

`unpack.py` extracts the archive, pretty-prints XML, merges identical adjacent runs (`--merge-runs false` to disable), simplifies adjacent redlines from the same author (`--simplify-redlines false` to disable), and encodes smart quotes as XML entities (`&#x201C;` etc.).

### Step 2: Edit XML / Insert Tables, Formulas & Comments

Edit files under `unpacked/word/` directly (or via helper scripts below):

- **Tables (三线表)** via [`scripts/table.py`](../scripts/table.py)
- **Formulas (OMML)** via [`scripts/formula.py`](../scripts/formula.py)
- **Comments** via [`scripts/comment.py`](../scripts/comment.py)
- **Direct XML edits** on `unpacked/word/document.xml` (tracked changes, text edits, comment markers)

### Step 3: Validate & Pack

```bash
# Structural XSD + redline check
uv run --with lxml --with defusedxml python3 "$SKILL_DIR/scripts/office/validate.py" \
  unpacked/ --original document.docx --author "<AuthorName>"

# Repack (runs schema + redline validation with auto-repair before zipping)
uv run --with lxml --with defusedxml python3 "$SKILL_DIR/scripts/office/pack.py" \
  unpacked/ output.docx --original document.docx
```

To produce a clean copy with all tracked changes accepted (requires LibreOffice):

```bash
python3 "$SKILL_DIR/scripts/accept_changes.py" reviewed.docx clean.docx
```

> **Note**: [`scripts/office/office_backend.py`](../scripts/office/office_backend.py) and [`scripts/office/soffice.py`](../scripts/office/soffice.py) handle Windows Word/WPS COM fallback as well as LibreOffice across Windows, macOS, and sandboxed Linux environments. For plain Python environments without `uv`, install [`requirements.txt`](../requirements.txt) (`pip install -r requirements.txt`).

---

## 2. Adaptive `table.py` & `formula.py` Helpers

Both helpers adapt widths to the target document's inspected section geometry (`--total-width` / `--span`) rather than forcing `9070 DXA`.

### Three-Line Table (`scripts/table.py`)

```bash
# Insert after paragraph containing anchor text (JSON headers & per-column aligns):
python3 "$SKILL_DIR/scripts/table.py" unpacked/ "1-1" "符号说明" \
  --headers '["符号","取值","说明"]' \
  --rows '[["S","Discrete","状态空间"],["A","4","动作空间"]]' \
  --aligns "center,center,left" \
  --total-width 9070 --span full \
  --caption-style "TableCaption" \
  --anchor "以下是符号说明"

# Double-column section width (or explicit --total-width 4355):
python3 "$SKILL_DIR/scripts/table.py" unpacked/ "2-1" "参数" \
  --headers "参数,取值" --rows '[["lr","0.001"]]' \
  --span col --total-width 4355 --anchor "实验设置"
```

- Supported options: `--total-width`, `--span` (`full` | `col`), `--widths` (DXA list summing to total width), `--caption`, `--caption-style` (pass real `w:styleId` from `inspect_template.py`), `--aligns`, `--headers` (comma-separated or JSON array), `--rows` (JSON 2D array), `--anchor`.
- Border rules enforced: header top `1.5pt` (`w:sz="12"`), header bottom `0.75pt` (`w:sz="6"`), last-row bottom `1.5pt` (`w:sz="12"`), all side and interior borders `none`; `w:tblHeader` on header row; `w:shd w:val="clear"`.

### Block Formula (`scripts/formula.py`)

```bash
# Insert 3-column borderless OMML equation table after anchor:
python3 "$SKILL_DIR/scripts/formula.py" unpacked/ \
  "Q_n(x, a) = (1 - \\alpha_n) Q_{n-1}(x, a) + \\alpha_n r_n" 1 \
  --anchor "由此可得" --total-width 9070 --span full

# Use Word SEQ numbering or batch-insert multiple equations:
python3 "$SKILL_DIR/scripts/formula.py" unpacked/ --seq equation --batch-json equations.json
```

- Supported options: `--total-width`, `--span` (`full` | `col`), `--seq` (emit/use Word `SEQ` field numbering), `--batch-json` (batch equation insertion), `--latex`, `--number`, `--anchor`.
- Generates a 3-column borderless table (`[spacer | centered <m:oMath> | (n) right-aligned]`) with `w:vAlign w:val="center"`.

---

## 3. Strict OOXML Schema Element Ordering (`wml.xsd`)

XSD validation fails immediately if child elements inside `<w:pPr>` or `<w:tcPr>` appear out of schema sequence.

### `<w:pPr>` Child Order (`CT_PPrBase` + `CT_PPr`)

Insert children in this exact order (omit unused tags):

`pStyle` → `keepNext` → `keepLines` → `pageBreakBefore` → `framePr` → `widowControl` → `numPr` → `suppressLineNumbers` → `pBdr` → `shd` → `tabs` → `spacing` → `ind` → `contextualSpacing` → `jc` → `outlineLvl` → `rPr` → `sectPr` → `pPrChange`

Critical sequence to memorize:
`pStyle -> keepNext -> keepLines -> numPr -> spacing -> ind -> jc -> rPr -> sectPr`

### `<w:tcPr>` Child Order (`CT_TcPrBase` + `CT_TcPr`)

Insert children in this exact order:

`cnfStyle` → `tcW` → `gridSpan` → `hMerge` → `vMerge` → `tcBorders` → `shd` → `noWrap` → `tcMar` → `textDirection` → `tcFitText` → `vAlign` → `hideMark` → `headers` → `tcPrChange`

Critical sequence to memorize:
`tcW -> tcBorders -> shd -> tcMar -> vAlign`

### Other Schema Constraints

- **Whitespace**: Any `<w:t>` (or `<w:delText>`) with leading or trailing whitespace **must** carry `xml:space="preserve"`.
- **Hex IDs & RSIDs**: `w14:paraId` must be 8-digit hex `< 0x80000000`; `w16cid:durableId` must be `< 0x7FFFFFFF` (decimal in `numbering.xml`, hex elsewhere); RSIDs must be 8-digit hex (`00AB1234`).
- **Smart Quote Entities**: Use XML entities in edited/inserted text:
  - `&#x2018;` (‘) · `&#x2019;` (’) · `&#x201C;` (“) · `&#x201D;` (”)
  - Remember `unpack.py` converts typographic quotes to entities — search `document.xml` using `&#x201C;` / `&#x201D;`, not raw `“` / `”`.

---

## 4. Author Identity & Tracked Changes (Redlining)

### `--author` Guidance

- Do **not** blindly assume `"Claude"` is the desired reviewer/author name in every workflow. When the user specifies an author or reviewer identity (e.g., `"Reviewer"`, `"Wang"`, or `"AI Review"`), set `w:author` consistently across `<w:ins>`, `<w:del>`, and `comment.py --author "..." --initials "..."`.
- **Important (`RedliningValidator` behavior)**: `scripts/office/validate.py` and `pack.py` default to `--author "Claude"`. If you record tracked changes under a non-`"Claude"` author, explicitly run:
  ```bash
  python3 "$SKILL_DIR/scripts/office/validate.py" unpacked/ --original document.docx --author "<YourAuthor>"
  ```
  so `RedliningValidator` validates your tracked changes against the original text instead of skipping them.

### Tracked-Change Patterns

- **Replace whole `<w:r>` blocks** as siblings (`<w:del>...</w:del><w:ins>...</w:ins>`). Never nest `<w:ins>`/`<w:del>` inside `<w:r>`, and preserve the original run's `<w:rPr>` formatting inside both.
- **Inside `<w:del>`**: Use `<w:delText>` instead of `<w:t>`, and `<w:delInstrText>` instead of `<w:instrText>`.

```xml
<!-- Minimal edit: change "30 days" to "60 days" -->
<w:r><w:t xml:space="preserve">The term is </w:t></w:r>
<w:del w:id="1" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">
  <w:r><w:delText>30</w:delText></w:r>
</w:del>
<w:ins w:id="2" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">
  <w:r><w:t>60</w:t></w:r>
</w:ins>
<w:r><w:t xml:space="preserve"> days.</w:t></w:r>
```

- **Deleting an entire paragraph/list item**: Add `<w:del .../>` inside `<w:pPr><w:rPr>` so accepting changes merges the paragraph rather than leaving an empty bullet/line:

```xml
<w:p>
  <w:pPr>
    <w:numPr>...</w:numPr>
    <w:rPr><w:del w:id="1" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"/></w:rPr>
  </w:pPr>
  <w:del w:id="2" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">
    <w:r><w:delText>Deleted paragraph...</w:delText></w:r>
  </w:del>
</w:p>
```

- **Rejecting another author's insertion**: Nest `<w:del>` inside their `<w:ins>` (do not delete their `<w:ins>` element).
- **Restoring another author's deletion**: Add a new `<w:ins>` immediately after their `<w:del>` (do not modify their `<w:del>` element).

---

## 5. Comments (`scripts/comment.py`)

Run `comment.py` to populate `comments.xml`, `commentsExtended.xml`, `commentsIds.xml`, `commentsExtensible.xml`, relationships, and `[Content_Types].xml` (input text must be XML-escaped, e.g., `&amp;`, `&#x2019;`):

```bash
python3 "$SKILL_DIR/scripts/comment.py" unpacked/ 0 "建议补充实验误差分析" --author "Reviewer" --initials "R"
python3 "$SKILL_DIR/scripts/comment.py" unpacked/ 1 "已补充至第 3.4 节" --parent 0 --author "Author" --initials "A"
```

Then place `<w:commentRangeStart>`, `<w:commentRangeEnd>`, and the `<w:commentReference>` run as **direct children of `<w:p>`** (never inside `<w:r>`):

```xml
<w:commentRangeStart w:id="0"/>
  <w:commentRangeStart w:id="1"/>
  <w:r><w:t>target text</w:t></w:r>
  <w:commentRangeEnd w:id="1"/>
<w:commentRangeEnd w:id="0"/>
<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>
<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r>
```

---

## 6. Images in Raw OOXML & Common Pitfalls

- **Adding an image manually**:
  1. Copy file into `unpacked/word/media/`.
  2. Register `<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/..."/>` in `word/_rels/document.xml.rels`.
  3. Ensure `<Default Extension="png" ContentType="image/png"/>` exists in `[Content_Types].xml`.
  4. Reference `r:embed="rIdN"` inside `<w:drawing><wp:inline><wp:extent cx="..." cy="..."/>...</wp:inline></w:drawing>` (`914400 EMU = 1 inch`, `9525 EMU = 1 px at 96 DPI`).
- **Common pitfalls**:
  - **Never regenerate `word/styles.xml`** when editing a template — doing so destroys template styles.
  - **Always copy `<w:pStyle w:val="..."/>`** (using real `styleId` from `inspect_template.py`) onto inserted paragraphs.
  - **Clean up unused sample media** if you delete sample image paragraphs from a template.
