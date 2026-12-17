---
name: docx-editor-cn
description: >-
  Create, format, convert, and edit Chinese academic Word documents (.docx) while strictly following user-provided .docx/.dotx templates, sample papers, or formatting specs (中文学术论文、毕业设计、课程论文、期刊投稿、数学建模). Supports zero-token Markdown + LaTeX math (native Word OMML) + three-line tables (三线表) + GB/T 7714 citations to .docx conversion, surgical OOXML editing, tracked changes, comments, double-column full-width figures, and visual layout QA. Do NOT use for PDFs, spreadsheets, or Google Docs.
license: MIT
compatibility: Requires Node.js (docx, temml, mathml2omml, unified, remark-*, image-size) and Python 3 (optional uv/lxml for strict XSD validation; LibreOffice + pdftoppm for visual page QA).
---

# Chinese Academic Word Documents (`docx-editor-cn`)

Template-first toolkit for creating, converting, and surgically editing `.docx` documents (中文学术论文、毕业设计、课程论文、期刊投稿、数学建模).

---

## 1. Path Resolution & Dependencies

Resolve `SKILL_DIR` to the directory containing this `SKILL.md` (for example `/Users/wu/.agents/skills/docx-editor-cn`), or follow relative links (`./scripts/...`, `./references/...`) from `SKILL_DIR`.

Before running Node scripts (`md2docx.mjs`, `new_doc.js`, `omml.js`), verify local dependencies once:

```bash
test -d "$SKILL_DIR/node_modules" || npm install --prefix "$SKILL_DIR"
```

- **NEVER** recommend or run `npm install -g docx` — dependencies are self-contained in [package.json](./package.json).
- **Python tooling**: Standard library handles XML fallback when `defusedxml`/`lxml` are absent, and [`requirements.txt`](./requirements.txt) declares the full validation stack (`defusedxml`, `lxml`). Install once with `pip install -r "$SKILL_DIR/requirements.txt"` (or use `uv run --with lxml --with defusedxml python ...` — note Windows systems typically use `python` or `py -3` rather than `python3`).
- **Visual QA & Legacy `.doc`**: [`office_backend.py`](./scripts/office/office_backend.py) automatically selects **Microsoft Word COM → WPS COM → LibreOffice** on Windows and **LibreOffice** (`soffice.py`) on macOS/Linux (override with `--backend auto|word|wps|libreoffice`). [`render_docx.py`](./scripts/render_docx.py) renders PDF pages to PNG via Poppler `pdftoppm` or falls back automatically to pure-Python `pypdfium2` + `Pillow` (`--pdf-renderer auto|pdftoppm|pypdfium2`).
  - Note: in PowerShell on Windows, inspect `$env:TEMP` instead of `/tmp` when choosing temporary output paths.

---

## 2. Three-Tier Template Priority Workflow

**Core Principle**: Never force hardcoded defaults onto a user who already provided a template or formatting rules. Follow this priority order strictly:

### Priority 1 — User Provides `.docx` / `.dotx` Template or Sample Paper

The user's file is the **sole formatting authority**. Preserve its styles, margins, headers, footers, covers, and numbering.

1. **Introspect first** with [inspect_template.py](./scripts/inspect_template.py):
   ```bash
   python3 "$SKILL_DIR/scripts/inspect_template.py" <template.docx> --json /tmp/template_profile.json
   ```
   Check the JSON profile before writing or editing anything:
   - `sections[*].full_width_dxa` / `column_width_dxa` — exact available widths for tables, formulas, and images.
   - `styles` & `role_map` — real XML `w:styleId` values (Chinese Word UI names like `标题 1` or `题注` often map to IDs like `"1"` or `"a3"`).
   - Direct-formatted prototypes (`sample_pPr_xml` / `sample_rPr_xml`) — present when the template leaves paragraphs as `Normal` and applies fonts/spacing inline.
   - `detected_seq_ids`, `detected_table_style`, and `furniture_and_slots` (covers, TOC, headers/footers, `{{CONTENT}}` slots).
2. **Choose the right execution mode**:
   - **Full Markdown conversion into template** (`.doc`/`.dot`/`.dotx` auto-converted transparently):
     ```bash
     node "$SKILL_DIR/scripts/md2docx.mjs" <input.md> <output.docx> --template <template.docx_or_doc>
     ```
   - **Existing `.docx` manuscript → journal template migration** (preserves native OMML equations, SVG/PNG figures, tables, bilingual metadata, and `2 → 1 → 2` wide spans):
     ```bash
     python3 "$SKILL_DIR/scripts/migrate_docx_template.py" <source.docx> <output.docx> --template <template.docx_or_doc>
     ```
   - **Slot / section injection** (preserving cover pages, declarations, TOC, or back-matter):
     use `--anchor "<text>"` or `--replace-between "<start>" "<end>"` on `md2docx.mjs`.
   - **Surgical edits on an existing paper** (revisions, redlines, comments, inserting one table or equation):
     unpack via `unpack.py`, edit XML / run `table.py` or `formula.py` with inspected `--total-width` and `--caption-style`, then repack via `pack.py`.

### Priority 2 — User Provides Written or PDF Formatting Spec (No `.docx`)

1. Build a declarative `template_config.json` encoding the user's exact rules (page size, margins, fonts, half-point sizes — **五号 = `10.5pt / size: 21`**, line spacing, alignment, numbering mode):
   ```json
   {
     "page": { "size": "A4", "margin": { "top": 1418, "right": 1418, "bottom": 1418, "left": 1418 } },
     "fonts": {
       "body": { "eastAsia": "SimSun", "ascii": "Times New Roman", "hAnsi": "Times New Roman" },
       "heading": { "eastAsia": "SimHei", "ascii": "Times New Roman", "hAnsi": "Times New Roman" }
     },
     "sizes": { "h1": 32, "h2": 28, "h3": 24, "body": 24, "caption": 21 },
     "spacing": { "body": { "line": 400, "lineRule": "exact" } },
     "alignment": { "h1": "center", "h2": "left", "body": "both" },
     "numbering": { "h1Format": "chinese", "mode": "chapter" }
   }
   ```
2. Generate from Markdown or custom Node script:
   ```bash
   node "$SKILL_DIR/scripts/md2docx.mjs" <input.md> <output.docx> --config <spec.json>
   ```
   Or import `createDocBuilder(config)` from [new_doc.js](./scripts/new_doc.js) for complex programmatic layouts (multi-section front/back matter, custom headers, `columnSection()`).

### Priority 3 — No Template or Spec Provided

1. Ask the user briefly if they have a school/journal `.docx` template or written formatting guidelines.
2. Only if none exist, fall back to built-in Chinese academic defaults via `md2docx.mjs` (or `new_doc.js`):
   - **Page**: A4 (`11906 × 16838 DXA`), `2.5cm` (`1418 DXA`) margins, content width `9070 DXA`, centered page numbers in footer.
   - **Fonts & Sizes**: Body SimSun `12pt` (小四, `size: 24`), `2`-char indent (`480 DXA`); H1 SimHei `16pt` (三号, centered); H2 SimHei `14pt` (四号); H3 SimHei `12pt` (小四); Captions SimSun bold; English/numbers `Times New Roman` (or `Cambria Math` for equations).
   - **Academic Elements**: 三线表 (`1.5pt` / `0.75pt` / `1.5pt`), 3-column borderless OMML equations, GB/T 7714 citations & references.
   ```bash
   node "$SKILL_DIR/scripts/md2docx.mjs" <input.md> <output.docx>
   ```

---

## 3. Quick Reference & Deep Guides

| Task / Scenario | Command or Entry Point | Detailed Reference |
|---|---|---|
| Inspect `.doc`/`.dotx`/`.docx` template, slots, DOCX migration, media cleanup | `inspect_template.py` / `md2docx.mjs` / `migrate_docx_template.py` | [template-workflow.md](./references/template-workflow.md) |
| Priority 2 JSON spec, Chinese font sizes (`pt`/half-pt), `createDocBuilder()` API, GB/T 7714 | `md2docx.mjs --config` / `new_doc.js` | [parametric-config-and-api.md](./references/parametric-config-and-api.md) |
| Double-column papers, `2 → 1 → 2` continuous sections, wide figures, `columnSection()` | `md2docx.mjs --wide-figures` / `new_doc.js` | [double-column-and-layouts.md](./references/double-column-and-layouts.md) |
| Surgical XML edits, 三线表, OMML formulas, redlines, comments, `wml.xsd` rules | `unpack.py` / `table.py` / `formula.py` / `comment.py` / `pack.py` | [ooxml-editing-and-redlines.md](./references/ooxml-editing-and-redlines.md) |

---

## 4. Core Command Workflows

### Markdown → `.docx` AST Pipeline ([md2docx.mjs](./scripts/md2docx.mjs))

Zero-token-overhead conversion of Markdown headings, paragraphs, inline (`$...$`) and block (`$$...$$`) LaTeX math (native Word OMML via `temml` + `mathml2omml` in [omml.js](./scripts/omml.js)), GFM pipe tables → 三线表, embedded images + captions, and GB/T 7714 citations:

```bash
node "$SKILL_DIR/scripts/md2docx.mjs" <input.md> <output.docx> \
  [--template <user.docx>] \
  [--config <spec.json>] \
  [--anchor <text>] \
  [--replace-between <start> <end>] \
  [--toc auto|true|false] \
  [--numbering auto|chapter|continuous] \
  [--wide-figures]
```

**Quick Size & Width Reference** (for `--config`, `table.py`, `formula.py`, and `new_doc.js`):

| Metric | Standard Value | Notes |
|---|---|---|
| A4 Page (`2.5cm` margins) | `11906 × 16838 DXA` (`margin: 1418`) | Full content width = `9070 DXA` (`1 cm ≈ 567 DXA`) |
| Equal 2-column (`18pt` gap) | `col_space: 360 DXA` | Single column width = `4355 DXA` |
| Chinese font sizes (`size = pt × 2`) | 三号 `16pt/32` · 四号 `14pt/28` · 小四 `12pt/24` | **五号 = `10.5pt/21`** (never `11pt`) · 小五 `9pt/18` |
| 2-char first-line indent | `480 DXA` (小四 `12pt`) / `420 DXA` (五号 `10.5pt`) | Override to `firstLine: 0` on headings, captions, tables |

### Reading Content & Converting Legacy `.doc`

```bash
# Convert legacy .doc → .docx before inspecting or editing
python3 "$SKILL_DIR/scripts/office/soffice.py" --headless --convert-to docx legacy.doc

# Extract text (including tracked changes) for quick inspection
pandoc --track-changes=all document.docx -o review.md

# Unpack raw OOXML for surgical inspection or editing
python3 "$SKILL_DIR/scripts/office/unpack.py" document.docx unpacked/
```

### Adaptive Surgical OOXML Editing (`unpacked/`)

```bash
# 1. Insert a 三线表 matching inspected width and template caption styleId
python3 "$SKILL_DIR/scripts/table.py" unpacked/ "1-1" "符号说明" \
  --headers '["符号","说明"]' \
  --rows '[["S","状态空间"],["A","动作空间"]]' \
  --aligns "center,left" \
  --total-width 9070 --span full \
  --caption-style "TableCaption" \
  --anchor "以下是符号说明"

# 2. Insert a 3-column borderless OMML equation block
python3 "$SKILL_DIR/scripts/formula.py" unpacked/ \
  "Q_n(x,a) = r + \\gamma \\max_{a'} Q_{n-1}" 1 \
  --total-width 9070 --span full --anchor "由此可得"

# 3. Add review comment (then place commentRangeStart/End siblings in document.xml)
python3 "$SKILL_DIR/scripts/comment.py" unpacked/ 0 "补充参数说明" --author "Reviewer" --initials "R"

# 4. Repack with auto-repair & schema validation
uv run --with lxml --with defusedxml python3 "$SKILL_DIR/scripts/office/pack.py" \
  unpacked/ output.docx --original document.docx

# Optional: accept all tracked changes into a clean final copy
python3 "$SKILL_DIR/scripts/accept_changes.py" output.docx clean.docx
```

### Programmatic Generation (`createDocBuilder`)

When building complex custom layouts directly in Node.js (multi-section front/back matter, custom headers, or mixed `2 → 1 → 2` wide figures):

```javascript
const { createDocBuilder } = require('./scripts/new_doc');
const b = createDocBuilder(userConfig); // merges userConfig over academic defaults
// Helpers: b.h1(), b.h1Chinese(), b.h2(), b.h3(), b.body(), b.bodyMulti(),
// b.figCaption(), b.tableCaption(), b.threeLineTable(), b.formula(),
// b.columnSection(children, 1|2), b.ref(), b.blank(), b.pageBreak()
```

- Use `h1Chinese('一、引言')` for Chinese chapter headings or `h1('引言')` for Arabic chapter headings; both increment `_chapter` so `h2`/`h3` and `figCaption`/`tableCaption` reset automatically per chapter.
- For double-column wide figures, pass `format: 'continuous'` and `label: 'Fig.'` to `figCaption()`, and wrap `[imageParagraph, caption]` inside `columnSection(..., 1)` between two `columnSection(..., 2)` blocks.

---

## 5. Non-Negotiable Technical Guardrails

- **Widths in DXA, never percentages**: Set table and cell widths via `WidthType.DXA` (`columnWidths` sum = cell widths sum = inspected `column_width_dxa` or `full_width_dxa`). Double-column tables/formulas must fit the single column unless placed in a `1`-column continuous section.
- **Chinese font sizes**: **五号 = `10.5pt` (`size: 21`)**, **小四 = `12pt` (`size: 24`)**, **四号 = `14pt` (`size: 28`)**, **三号 = `16pt` (`size: 32`)**. Always use `font: { ascii, eastAsia, hAnsi }` object form; prefer `Times New Roman` for prose `ascii`/`hAnsi` and `Cambria Math` for equation runs.
- **Heading & caption numbering**: Never use `LevelFormat.CHINESE_COUNTING` in multi-level heading configs (causes `二.4` in H2). Use per-chapter `LevelFormat.DECIMAL` (`sections_cN`) or `h1Chinese()` + `SEQ` fields; never bake manual `图 1-1` prefixes when `SEQ` fields are active.
- **三线表 & Formula tables**: Three-line tables allow only `1.5pt` top, `0.75pt` header-bottom, and `1.5pt` last-row bottom borders (`NONE` everywhere else, `ShadingType.CLEAR`). Formula tables use 3 borderless columns (`insideHorizontal`/`insideVertical` `NONE`) with `VerticalAlign.CENTER`.
- **Citations (GB/T 7714)**: Superscript `[1]`, `[1-3]`, `[1, 3]`, `[4]15-17`, **except** grammatical references like `文献[1]` / `见[2]` which stay baseline.
- **Structural & OOXML invariants**:
  - Wrap `PageBreak` inside a `Paragraph`; never use `\n` inside `TextRun` or Unicode bullet chars (`•`).
  - `ImageRun` requires `type` and all three `altText` fields (`title`, `description`, `name`).
  - Never overwrite `word/styles.xml` when editing a template; always apply real `<w:pStyle w:val="..."/>` IDs.
  - Respect `wml.xsd` child order (`<w:pPr>`: `pStyle → keepNext → keepLines → numPr → spacing → ind → jc → rPr → sectPr`; `<w:tcPr>`: `tcW → tcBorders → shd → tcMar → vAlign`).
  - Use `<w:delText>` / `<w:delInstrText>` inside `<w:del>`, XML smart-quote entities (`&#x201C;` / `&#x201D;`), and keep `validate.py --author` aligned with `w:author` when using a non-`"Claude"` author.

---

## 6. Mandatory Pre-Delivery QA Gate

Never deliver a generated or edited `.docx` without passing both checks:

1. **Structural & Schema Validation**:
   ```bash
   # Plain Python (after `pip install -r "$SKILL_DIR/requirements.txt"`) or via `uv`:
   uv run --with lxml --with defusedxml python "$SKILL_DIR/scripts/office/validate.py" output.docx

   # For --template / migration outputs or tracked-change checks, pass --original so
   # pre-existing template styles.xml/settings.xml quirks (e.g. from Word 2010) do not cause false failures:
   uv run --with lxml --with defusedxml python "$SKILL_DIR/scripts/office/validate.py" \
     output.docx --original template.docx --author "<AuthorName>"
   ```
   Confirm exit code `0` (`All validations PASSED!`). If `uv` is unavailable, run `python "$SKILL_DIR/scripts/office/validate.py" ...` (or `python3` on macOS/Linux).
   - *If validation fails*: check `<w:pPr>`/`<w:tcPr>` element order, missing `xml:space="preserve"` on `<w:t>`, dangling `r:embed` media links after template edits, or `--author` mismatch in `RedliningValidator`.
   - *Word Save & Field-Update Trade-off*: Microsoft Word (especially Word 2010) re-serializes `styles.xml`/`settings.xml` on Save and can reintroduce strict ISO/IEC 29500-4 XSD element-order issues. Keep Python/OOXML edits and `validate.py` **last**. For PDF visual QA via Windows COM, `render_docx.py` updates fields/TOCs in memory, exports PDF, and closes **without saving** the `.docx`. If your delivered `.docx` contains a TOC or `SEQ`/`REF`/`PAGEREF` fields, either leave `<w:updateFields w:val="true"/>` for Word to refresh on open (note: Word prompts the reader and non-Word previewers may show unpopulated TOCs) or update and save in Word and validate against the pre-save copy via `--original`.

2. **Visual Page Render & Inspection**:
   ```bash
   python3 "$SKILL_DIR/scripts/render_docx.py" output.docx --output-dir /tmp/docx_qa_pages
   # Windows PowerShell (uses local Word/WPS COM -> LibreOffice + pdftoppm -> pypdfium2 automatically):
   # python "$SKILL_DIR\scripts/render_docx.py" output.docx --output-dir "$env:TEMP\docx_qa_pages"
   ```
   Read the rendered PNG pages (`read_file` on `/tmp/docx_qa_pages/*.png` or `$env:TEMP\docx_qa_pages\*.png`) to verify:
   - Complex equations (`\sum`, `\frac`, `cases`, matrices) render cleanly in native OMML without garbled glyphs or clipped heights.
   - Three-line tables have crisp top/header/bottom rules, aligned columns, and no stray interior lines.
   - Double-column sections, wide figures, captions (staying with their figure/table), headers, footers, and page numbers match the template or spec without unintended page breaks.
   - **Renderer Parity Boundary**: Automated LibreOffice rendering is an initial visual pre-check (catching broken OMML, borders, missing images, and coarse errors) and **cannot fully substitute for target Microsoft Word / WPS verification** on East Asian `docGrid`, `2 → 1 → 2` continuous column breaks, figure/table page splits, orphan headings, table squeezing, or exact page counts. Whenever LibreOffice was used (or when targeting a specific Word/WPS client), confirm final pagination and export the submission PDF in the target Word/WPS version (on Windows with Word/WPS installed, `render_docx.py` already defaults to native Word/WPS COM).
   - *If visual QA reveals layout issues*: check `keepNext`/`keepLines` on image + caption paragraphs, avoid `EXACT` line spacing on image/math paragraphs, and replace accidental `PageBreak` / `nextPage` breaks with `SectionType.CONTINUOUS`.
   - Clean up temporary directories (`/tmp/docx_qa_pages`, `unpacked/`, `/tmp/template_profile.json`) before finishing.
