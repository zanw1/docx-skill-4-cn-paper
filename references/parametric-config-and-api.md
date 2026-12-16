# Parametric Configuration (`template_config.json`) & Builder API

Use this reference for **Priority 2** (the user specifies formatting rules in text or PDF without a `.docx` file) and **Priority 3** (built-in Chinese academic defaults when no template or rules exist).

---

## 1. Declarative `template_config.json` Schema (Priority 2)

When the user provides written requirements (e.g., "A4, 2.5cm margins, 正文小四宋体/Times New Roman, 固定行距20磅, 一级标题三号黑体居中, 连续图编号"), translate them into a JSON spec and run:

```bash
node "$SKILL_DIR/scripts/md2docx.mjs" paper.md output.docx --config template_config.json
```

Or load the same config in Node.js via `createDocBuilder(userConfig)` from [`scripts/new_doc.js`](../scripts/new_doc.js).

### Example `template_config.json`

```json
{
  "page": {
    "size": "A4",
    "widthDxa": 11906,
    "heightDxa": 16838,
    "margin": { "top": 1418, "right": 1418, "bottom": 1418, "left": 1418 },
    "columns": { "count": 1, "space": 360 }
  },
  "fonts": {
    "body":    { "eastAsia": "SimSun", "ascii": "Times New Roman", "hAnsi": "Times New Roman" },
    "heading": { "eastAsia": "SimHei", "ascii": "Times New Roman", "hAnsi": "Times New Roman" },
    "caption": { "eastAsia": "SimSun", "ascii": "Times New Roman", "hAnsi": "Times New Roman" },
    "math":    { "ascii": "Cambria Math", "hAnsi": "Cambria Math" }
  },
  "sizes": {
    "title": 36,
    "h1": 32,
    "h2": 28,
    "h3": 24,
    "body": 24,
    "caption": 21,
    "reference": 21
  },
  "spacing": {
    "body": { "line": 400, "lineRule": "exact", "before": 0, "after": 0 },
    "h1":   { "line": 288, "lineRule": "auto", "before": 240, "after": 120 },
    "h2":   { "line": 360, "lineRule": "auto", "before": 120, "after": 60 },
    "h3":   { "line": 264, "lineRule": "auto", "before": 60,  "after": 60 }
  },
  "alignment": {
    "h1": "center",
    "h2": "left",
    "h3": "left",
    "body": "both",
    "caption": "center"
  },
  "indent": {
    "bodyFirstLine": 480
  },
  "numbering": {
    "h1Format": "chinese",
    "mode": "chapter",
    "figureLabel": "图",
    "tableLabel": "表",
    "chapterCount": 6
  },
  "citations": {
    "style": "superscript"
  },
  "toc": {
    "enabled": false,
    "headingStyleRange": "1-3"
  },
  "footer": {
    "pageNumbers": true,
    "alignment": "center"
  }
}
```

### Unit Conversion Cheatsheet

- **DXA (twips)**: `1 inch = 1440 DXA`, `1 pt = 20 DXA`, `1 cm ≈ 567 DXA`.
  - A4 portrait: `11906 × 16838 DXA` (`210 mm × 297 mm`). With `2.5 cm` (`1418 DXA`) margins, content width = `9070 DXA`.
  - US Letter: `12240 × 15840 DXA` (`8.5 × 11 in`).
  - First-line 2-character Chinese indent: `2 × font_pt × 20 DXA` → `480 DXA` for 小四 (`12pt`), `420 DXA` for 五号 (`10.5pt`).
- **Half-points (`size` in `docx-js` / `w:sz`)**: `size = pt × 2`.
- **Line spacing (`lineRule`)**:
  - `auto`: multiples of 240 (`240` = 1.0x, `288` = 1.2x, `300` = 1.25x, `360` = 1.5x, `480` = 2.0x).
  - `exact`: fixed height in DXA (`400` = fixed `20 pt`, `440` = fixed `22 pt`). Avoid `exact` on paragraphs containing tall inline fractions or embedded images (use `auto` on image/formula paragraphs so they are never clipped).

---

## 2. Chinese Font-Size Mapping Table (初号 – 八号)

**CRITICAL**: Standard Chinese **五号 is `10.5 pt` (`size: 21`)**, **not** `11 pt` (`size: 22`). Use `size: 22` only when a spec explicitly states `11 pt`.

| Chinese Name (字号) | Points (`pt`) | `docx-js` `size` / `w:sz` (half-pt) | 2-Char Indent (DXA) | Typical Academic Usage |
|---|---|---|---|---|
| **初号** | `42 pt` | `84` | `1680` | Cover / banner titles |
| **小初** | `36 pt` | `72` | `1440` | Major cover titles |
| **一号** | `26 pt` | `52` | `1040` | Thesis cover title |
| **小一** | `24 pt` | `48` | `960` | Sub-cover titles |
| **二号** | `22 pt` | `44` | `880` | Paper main title (common) |
| **小二** | `18 pt` | `36` | `720` | Paper main title / major chapter title |
| **三号** | `16 pt` | `32` | `640` | Heading 1 (一级标题) |
| **小三** | `15 pt` | `30` | `600` | Heading 1 (some journals) |
| **四号** | `14 pt` | `28` | `560` | Heading 2 (二级标题) |
| **小四** | `12 pt` | `24` | `480` | Body prose (正文) / Heading 3 |
| **五号** | `10.5 pt` | `21` | `420` | Captions, table cells, references, double-column body |
| **小五** | `9 pt` | `18` | `360` | Headers, footers, footnotes, table notes |
| **六号** | `7.5 pt` | `15` | `300` | Fine print / annotations |
| **小六** | `6.5 pt` | `13` | `260` | Micro labels |
| **七号** | `5.5 pt` | `11` | `220` | Sub-labels |
| **八号** | `5 pt` | `10` | `200` | Minimal indices |

---

## 3. `Times New Roman` vs `Cambria Math` Prose Metric Note

- **Mixed font rule**: Always pass `font: { ascii, hAnsi, eastAsia }` as an object in `docx-js` (never a bare string like `"SimHei"`, which leaves `eastAsia` falling back to Normal/SimSun).
- **Prose spacing & line metrics**: `Cambria Math` has taller typographic ascent/descent metrics than `Times New Roman`. When `Cambria Math` is used as the `ascii`/`hAnsi` font in Chinese body prose (`SimSun` + single/1.25x `AUTO` line spacing), mixed English/numeric lines expand vertically and may look looser or cause inconsistent line heights compared with pure-Chinese lines.
- **Recommended split**:
  - Use **`Times New Roman`** for `ascii`/`hAnsi` in prose, headings, captions, tables, and references when following Chinese university/journal specs ("中文宋体/黑体，英文及数字 Times New Roman").
  - Reserve **`Cambria Math`** for OMML equation runs (`<m:oMath>`) or when a template explicitly specifies Cambria Math for English text.

---

## 4. Programmatic Builder API (`scripts/new_doc.js`)

For custom programmatic generation beyond Markdown, [`scripts/new_doc.js`](../scripts/new_doc.js) provides `createDocBuilder(userConfig)` (which merges `userConfig` over Chinese academic defaults):

```javascript
const { createDocBuilder } = require('./scripts/new_doc');

const b = createDocBuilder({
  sizes: { body: 24, caption: 21 },
  fonts: { body: { eastAsia: 'SimSun', ascii: 'Times New Roman', hAnsi: 'Times New Roman' } },
  numbering: { mode: 'chapter', chapterCount: 4 },
});
```

### Builder Helper Methods

| Helper | Purpose & Behavior |
|---|---|
| `h1(text)` | Numbered Heading 1 (`1`, `2`, `3` ...); increments internal `_chapter` counter |
| `h1Chinese(text)` | Chinese numeral Heading 1 (e.g., `h1Chinese('一、引言')`); increments `_chapter` so H2/H3 and captions reset per chapter |
| `h2(text)` | Auto-numbered Heading 2 (`1.1`, `2.1`) via per-chapter `sections_c{N}` (`LevelFormat.DECIMAL` — never `CHINESE_COUNTING`, which renders `二.4`) |
| `h3(text)` | Auto-numbered Heading 3 (`1.1.1`, `2.1.1`) |
| `body(text)` | Body paragraph; auto-detects inline math (`$...$`, Unicode Greek/subscripts) → native OMML via `temml` + `omml.js` / `mathml-to-docx`, and formats `[n]` citations |
| `bodyMulti(runs)` | Body paragraph from an explicit array of `TextRun`, `Math`, or `ExternalHyperlink` children |
| `figCaption(text, opts)` | Centered caption below figure; default `{ format: 'chapter', label: '图' }` emits `图 章-序`; `{ format: 'continuous', label: 'Fig.' }` emits continuous `SEQ figure` (`Fig. 1`, `Fig. 2`) |
| `tableCaption(text, opts)` | Centered caption above table (`表 章-序`, `indent: { firstLine: 0 }`) |
| `threeLineTable(headers, rows, colWidths, opts)` | 三线表 (1.5pt top, 0.75pt header-bottom, 1.5pt last-row bottom, `NONE` elsewhere; `WidthType.DXA`, `ShadingType.CLEAR`) |
| `formula(latex, number, opts)` | 3-column borderless formula table (`[gap | centered OMML | (n) right-aligned]`, `VerticalAlign.CENTER`) |
| `columnSection(children, columnCount, opts)` | Continuous section (`columnCount`: `1` or `2`, `columnSpace`: DXA, optional `headers`/`footers`) for `2 → 1 → 2` wide figures |
| `ref(text)` | GB/T 7714 reference list entry (`references` numbering, hanging indent) |
| `blank()` | Empty spacer paragraph |
| `pageBreak()` | `Paragraph` wrapping `new PageBreak()` |
| `stripH1Number(text)` / `stripH2Number(text)` / `stripCaptionNumber(text)` | Strip manual numbering prefixes (`一、`, `1.1 `, `图 3-1 `) from Markdown strings |

### `md2docx.mjs` CLI Flags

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

---

## 5. GB/T 7714-2025 / 7714-2015 Citation & Reference Rules

### In-Text Citations (顺序编码制)

- **Superscript citations**:
  - Single source: `算法最早由 Watkins 提出[1]。` → `[1]` formatted with `superScript: true`.
  - Contiguous range: `已有大量研究[1-3]` (or `[1–3]`).
  - Multiple discrete sources: `多种方法对比[1, 3]` or `[1][2]`.
  - Page-specific monograph citation: `具体证明见专著[4]15-17。` (`[4]` and page locator formatted per GB/T 7714).
- **Non-superscript exception (CRITICAL)**: When the citation bracket functions grammatically as a noun or part of a clause (e.g., **`文献[1]指出`**, **`参考文献[2]给出`**, **`详见[3]`**, **`基于[4]的方法`**), keep `[n]` at **baseline** (`superScript: false`) rather than raising it to superscript.

### Reference List Templates (`参考文献`)

Use `"references"` auto-numbering (`[1]`, `[2]`, hanging indent `480 DXA`) and match GB/T 7714-2025 / 7714-2015 punctuation (periods and half-width commas/colons):

| Document Type | Code | Standard Format |
|---|---|---|
| Journal Article (期刊论文) | `[J]` | `作者. 题名[J]. 刊名, 出版年, 卷(期): 起止页码. DOI(可选).` |
| Monograph (专著) | `[M]` | `作者. 书名[M]. 版本(第1版不注). 出版地: 出版者, 出版年: 引文页码.` |
| Dissertation (学位论文) | `[D]` | `作者. 题名[D]. 保存地: 保存单位, 年份.` |
| Conference Paper (会议论文) | `[C]` | `作者. 题名[C]//编者. 会议录名. 出版地: 出版者, 出版年: 起止页码.` |
| Standard (标准) | `[S]` | `主要责任者. 标准名称: 标准号[S]. 出版地: 出版者, 出版年.` |
| Patent (专利) | `[P]` | `专利申请者. 专利题名: 专利号[P]. 公告日期或公开日期.` |
| Online Resource (电子资源) | `[EB/OL]` | `主要责任者. 题名[EB/OL]. (更新或修改日期)[引用日期]. 获取和访问路径.` |
