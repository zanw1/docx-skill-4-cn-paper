# Template-First Workflow (`inspect_template.py` & Cloning)

When the user supplies a `.docx` or `.dotx` template or a formatted sample paper (**Priority 1**), **that file is the sole formatting authority**. Never replace its `word/styles.xml`, override its margins/headers/footers with hardcoded defaults, or invent style IDs from memory.

---

## 1. Step 1 — Inspect the Template

Run [`inspect_template.py`](../scripts/inspect_template.py) to extract the template's real XML structure into a JSON profile before generating or inserting any content:

```bash
python3 "$SKILL_DIR/scripts/inspect_template.py" <template.docx> --json /tmp/template_profile.json
```

> **`.doc` / `.dot` / `.dotx` templates**: Legacy binary `.doc`/`.dot` templates are transparently converted to normalized `.docx` via [`office_backend.py`](../scripts/office/office_backend.py) (Microsoft Word COM → WPS COM → LibreOffice on Windows; LibreOffice via [`soffice.py`](../scripts/office/soffice.py) on macOS/Linux — override with `--backend auto|word|wps|libreoffice`), semicolon-joined font names (e.g. `宋体;SimSun`) are cleaned automatically, and `.dotx` template content types (`wordprocessingml.template.main+xml`) are rewritten to `.docx` main document types. Pass `--convert-docx <out.docx>` to save the converted package.

### JSON Output Schema

| Top-level key | Contents | Why it matters |
|---|---|---|
| `sections` | Array of section geometries: `page_width_dxa`, `page_height_dxa`, `margins` (`top/right/bottom/left/header/footer`), `col_count`, `col_space`, `equal_width`, `column_width_dxa`, `full_width_dxa`, `type`, `headers`, `footers`, `pgNumType` | Determines exact table widths (`column_width_dxa` vs `full_width_dxa`), formula table widths, and double-column layouts |
| `styles` | Parsed entries from `word/styles.xml`: `styleId`, localized `name`, `type` (`paragraph`/`character`/`table`/`numbering`), `basedOn`, `next`, `fonts` (`ascii`/`hAnsi`/`eastAsia`), `size_half_pt`, `alignment`, `spacing`, `indent`, `outlineLvl`, `numPr` | Reveals the **actual `w:styleId`** required in `<w:pStyle w:val="..."/>` |
| `role_map` | Best-effort mapping from semantic roles (`title`, `abstract_heading`, `abstract_body`, `keywords`, `h1`, `h2`, `h3`, `body`, `figure_caption`, `table_caption`, `reference`, `toc_heading`, etc.) to `styleId` and/or direct-formatting prototypes | Feeds both `md2docx.mjs --template` and manual OOXML edits |
| `detected_seq_ids` | Observed `SEQ` field identifiers (e.g., `图`, `表`, `figure_c1`, `figure`, `equation`), label prefixes, chapter-prefix vs continuous pattern | Ensures new captions/equations share the template's existing sequence counters |
| `detected_table_style` | Observed `w:tblStyle` ID, border configuration, cell margins, and three-line vs gridded border pattern | Preserves template table conventions when inserting tables |
| `furniture_and_slots` | Detected front/back matter (cover page, declaration, TOC field, headers/footers), placeholder tokens (`{{CONTENT}}`, `{{TITLE}}`), and body anchor paragraphs | Identifies where new content should be anchored or which sample range to replace |

---

## 2. Why Chinese Word Style IDs Differ from UI Names

In Microsoft Word and WPS Office (Chinese locale), the style gallery displays localized UI names such as `标题 1`, `标题 2`, `正文`, `题注`, or `参考文献`. Inside `word/styles.xml`, however, `w:style/@w:styleId` is often **not** `"Heading1"` or `"Normal"`:

- WPS / Chinese Word templates commonly use numeric or short generated IDs such as `w:styleId="1"` (for `heading 1` / `标题 1`), `w:styleId="2"`, `w:styleId="a"` (`Normal`), `w:styleId="a3"` (`caption`), or `w:styleId="af0"`.
- Setting `<w:pStyle w:val="Heading1"/>` when `styles.xml` defines `w:styleId="1"` causes Word to ignore the style and fall back silently to the document default!

**Rule**: Always read `styles` and `role_map` from `inspect_template.py` and emit the exact `styleId` string.

---

## 3. Direct-Formatted "Pseudo-Templates"

Many university and journal `.docx` templates are **pseudo-templates**: every paragraph uses the base `Normal` style (`w:styleId="Normal"` or `"a"`), and all visual styling (font family, half-point size, bolding, centering, line spacing, first-line indent) is written directly inside each paragraph's `<w:pPr>` and `<w:rPr>` rather than in named styles.

`inspect_template.py` detects pseudo-templates by scanning representative body paragraphs and extracting:

- `sample_pPr_xml`: cloned `<w:pPr>` block (alignment, spacing, indent, outline level, numbering)
- `sample_rPr_xml`: cloned `<w:rPr>` block (font slots `w:rFonts`, `w:sz`, `w:szCs`, bold, color)

When generating or inserting paragraphs into a pseudo-template:

1. `md2docx.mjs --template <template.docx>` automatically applies `sample_pPr_xml` / `sample_rPr_xml` prototypes per role when named styles are absent or overridden by direct formatting.
2. When editing XML manually after [`unpack.py`](../scripts/office/unpack.py), copy the exact `<w:pPr>` and `<w:rPr>` from an adjacent paragraph of the same role (e.g., an existing `1.1` heading or body paragraph) instead of guessing attributes.

---

## 4. Generating & Injecting Content (`md2docx.mjs`)

[`md2docx.mjs`](../scripts/md2docx.mjs) converts Markdown + LaTeX math + GFM tables + citations directly into native OOXML inside the inspected template without loading large JS boilerplate into agent context:

```bash
# Convert Markdown into a copy of the user's template (auto-detecting styles/slots)
node "$SKILL_DIR/scripts/md2docx.mjs" paper.md output.docx --template user_template.docx

# Insert converted Markdown immediately after a specific anchor paragraph
node "$SKILL_DIR/scripts/md2docx.mjs" section.md output.docx \
  --template user_template.docx \
  --anchor "正文开始"

# Replace sample body content between two marker paragraphs (preserving cover/TOC & back-matter)
node "$SKILL_DIR/scripts/md2docx.mjs" paper.md output.docx \
  --template user_template.docx \
  --replace-between "1 引言" "致谢"
```

### Template Injection Modes

- **Slot / Placeholder (`{{CONTENT}}`)**: If `furniture_and_slots` detects a placeholder paragraph such as `{{CONTENT}}`, pass `--anchor "{{CONTENT}}"` (or replace that marker paragraph directly) so cover pages, headers, footers, and declarations remain untouched.
- **Anchored Insertion (`--anchor "<text>"`)**: Inserts converted paragraphs/tables immediately after the first paragraph whose plain text contains `<text>`. Ideal for appending a chapter, inserting a section, or populating a form shell.
- **Range Replacement (`--replace-between "<start>" "<end>"`)**: Replaces the sample body block between `<start>` and `<end>` while preserving front-matter (cover, declaration, abstract shell, TOC) and back-matter (acknowledgments, appendices). Section break paragraphs carrying `<w:sectPr>` are respected so front-matter Roman page numbering vs main-body Arabic page numbering stays intact.
- **Optional Flags**:
  - `--toc auto|true|false` — keep existing template TOC field (`auto`), insert a new TOC (`true`), or omit (`false`).
  - `--numbering auto|chapter|continuous` — follow template numbering (`auto`), per-chapter `1.1` / `图 1-1` (`chapter`), or continuous `Fig. 1` (`continuous`).
  - `--wide-figures` — wrap wide images + captions in `2 → 1 → 2` continuous sections in double-column templates.

> **Smart-quote search note**: `unpack.py` converts typographic quotes (`“`, `”`, `‘`, `’`) into XML entities (`&#x201C;`, `&#x201D;`, `&#x2018;`, `&#x2019;`). When searching unpacked `document.xml` directly, search for the entity form rather than raw Unicode quotes.

---

## 5. Lossless `.docx` → Journal Template Migration (`migrate_docx_template.py`)

When migrating an already-written academic `.docx` manuscript (containing native Word `<m:oMath>` equations, dual SVG+PNG `<w:drawing>` figures, algorithm boxes, or multi-column tables) into another journal's `.doc`/`.dotx`/`.docx` template, use [`migrate_docx_template.py`](../scripts/migrate_docx_template.py):

```bash
python3 "$SKILL_DIR/scripts/migrate_docx_template.py" <source.docx> <output.docx> \
  --template <journal_template.doc_or_docx> [--wide-tables auto|true|false]
```

It preserves all native `<m:oMath>` equations and SVG/PNG figures, remaps relationships cleanly, updates template running headers and first-page funding/corresponding-author footers, and rescales figures/tables/formula tabs to the inspected single-column or `2 → 1 → 2` full-page widths before packing and validating via [`pack.py`](../scripts/office/pack.py).

---

## 6. Template Hygiene & Relationship Pruning

When replacing sample content inside a user's template:

1. **Prune orphaned sample media**: If the template contained sample figures (`<w:drawing>` / `<v:imagedata>`) in deleted sample paragraphs, remove unreferenced `<Relationship>` entries from `word/_rels/document.xml.rels` and delete unused files from `word/media/` so the output archive is clean and bloat-free.
2. **Never prune shared/furniture relationships**: Keep all `header*.xml`, `footer*.xml`, `styles.xml`, `numbering.xml`, `footnotes.xml`, `endnotes.xml`, `settings.xml`, `fontTable.xml`, and `theme/theme1.xml` relationships intact.
3. **Validate relationship IDs**: After any template modification, run [`validate.py`](../scripts/office/validate.py) to confirm zero dangling `r:embed` / `r:id` references and full XSD compliance.
