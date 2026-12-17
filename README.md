# 📄 docx-editor-cn (v2.0)

<p align="center">
  <img src="https://img.shields.io/badge/Platform-Node.js%20%2B%20Python-339933?style=flat-square&logo=node.js" alt="Node.js + Python">
  <img src="https://img.shields.io/badge/Architecture-Template--First%20v2.0-orange?style=flat-square" alt="Template-First v2.0">
  <img src="https://img.shields.io/badge/Language-中文学术-red?style=flat-square" alt="中文学术">
  <img src="https://img.shields.io/badge/Format-DOCX%20%2F%20OOXML-2B579A?style=flat-square" alt="DOCX">
  <img src="https://img.shields.io/badge/License-MIT-blue?style=flat-square" alt="MIT">
</p>

<p align="center">
  <strong>🎓 Template-First 中文学术 Word 文档排版与编辑 Skill</strong><br>
  支持模板自省克隆 · 零 Token 消耗 Markdown + LaTeX → 原生 OMML 一键转换 · 手术级 OOXML 修订与视觉 QA<br>
  适用场景：中文课程论文 · 毕业设计论文 · 期刊/会议双栏投稿 · 数学建模竞赛论文
</p>

---

## ✨ v2.0 核心特性

<table>
<tr>
<td width="50%">

### 🧬 Template-First 三级优先级
- **Priority 1**：用户提供 `.docx` / `.dotx` 模板或样刊时，[`inspect_template.py`](./scripts/inspect_template.py) 先自省真实 `w:styleId`、直接格式原型、栏宽与 `SEQ` 字段，模板作为**唯一排版权威**
- **Priority 2**：提供文字/PDF 格式说明时，通过 `template_config.json` 或 `createDocBuilder(config)` 参数化生成
- **Priority 3**：未提供任何模板或规范时，自动启用内置中国高校学术论文默认规范

</td>
<td width="50%">

### ⚡ 一键 AST 转换流水线
- [`md2docx.mjs`](./scripts/md2docx.mjs) 基于 `unified` + `remark-parse` + `remark-gfm` + `remark-math` 直接将 Markdown 转为 `.docx`
- 无需在对话中反复编写冗长的临时转换脚本，**零额外 Token 开销**
- 支持 `--template`、`--config`、`--anchor`、`--replace-between`、`--toc`、`--numbering`、`--wide-figures`

</td>
</tr>
<tr>
<td width="50%">

### ➗ 原生 OMML 公式与三线表
- [`omml.js`](./scripts/omml.js) 通过 `temml` + `mathml2omml` 生成 Word 原生 `<m:oMath>`（支持 `\sum`、`\frac`、`cases`、矩阵等）
- **三线表**（1.5pt 顶/底线 + 0.75pt 栏目线，全 DXA 栏宽自适应）
- 支持双栏论文中的 `2 → 1 → 2` 连续分节通栏图片与图题（`Fig. 1` / `图 1-1`）

</td>
<td width="50%">

### 🔍 手术级 OOXML 编辑与双保险 QA
- 继承自 [anthropics/skills](https://github.com/anthropics/skills) `docx` 的 [`scripts/office/`](./scripts/office/) 底层工具链（解包、打包、XSD 校验、修订校验）
- [`table.py`](./scripts/table.py) / [`formula.py`](./scripts/formula.py) 自适应栏宽与模板题注样式，支持修订跟踪与批注
- [`render_docx.py`](./scripts/render_docx.py) 自动调度 Windows 原生 **Word / WPS COM** 或 **LibreOffice** + **Poppler / `pypdfium2`** 输出逐页 PNG，完成交付前视觉排版初筛与自检

</td>
</tr>
</table>

---

## 🚀 安装方式

将仓库直接安装到 AI Agent 的全局或项目级 `skills` 目录，并在 Skill 根目录安装 Node 依赖（切勿使用 `npm install -g docx`）：

```bash
# 方式 1：使用 skills CLI（推荐）
npx skills add <owner>/docx-editor-cn

# 方式 2：直接克隆到 Antigravity / Codex / Claude Code 的 skills 目录
git clone https://github.com/<owner>/docx-editor-cn.git ~/.agents/skills/docx-editor-cn
# 或项目级目录：.claude/skills/docx-editor-cn

# 安装本地 Node.js 依赖
npm install --prefix ~/.agents/skills/docx-editor-cn
```

---

## 🔄 工作流概览

### 工作流 1：Template-First Markdown → DOCX（推荐）

```
                   ┌─── Priority 1: --template user.docx (inspect_template.py 自省真实样式/栏宽)
                   │
Markdown + LaTeX ──┼─── Priority 2: --config spec.json (按文字/PDF规范生成参数配置)
  (md2docx.mjs)    │
                   └─── Priority 3: 内置默认中文学术规范 (A4, 2.5cm, 宋体/黑体/TNR, 三线表)
                                             │
                                             ▼
                    validate.py (XSD 结构校验) ─► render_docx.py (逐页渲染视觉 QA)
```

常用命令行示例：

```bash
# 1. 先自省用户模板（查看真实 styleId、栏宽 DXA 与占位槽位）
python3 scripts/inspect_template.py user_template.docx --json profile.json

# 2. 按模板一键转换 Markdown 为 .docx（保留封面、页眉页脚与既有样式）
node scripts/md2docx.mjs paper.md output.docx --template user_template.docx

# 3. 仅替换模板正文区间（保留封面、目录与致谢/附录）
node scripts/md2docx.mjs paper.md output.docx \
  --template user_template.docx --replace-between "1 引言" "致谢"

# 4. 使用自定义 JSON 格式规范，或双栏通栏图片模式
node scripts/md2docx.mjs paper.md output.docx --config spec.json --wide-figures
```

### 工作流 2：编辑现有 Word 文档（解包 → 编辑 → 校验打包）

```bash
# 1. 解包 XML（自动格式化、合并同格式 Run、转义弯引号）
python3 scripts/office/unpack.py input.docx unpacked/

# 2. 按模板实际宽度插入三线表 / 原生 OMML 公式 / 批注
python3 scripts/table.py unpacked/ "1-1" "符号说明" \
  --headers '["符号","说明"]' --rows '[["S","状态空间"],["A","动作空间"]]' \
  --aligns "center,left" --total-width 9070 --anchor "以下是符号说明"

python3 scripts/formula.py unpacked/ "E = mc^2" 1 --total-width 9070 --anchor "公式如下"
python3 scripts/comment.py unpacked/ 0 "请核对实验参数" --author "Reviewer" --initials "R"

# 3. XSD 校验并重新打包
uv run --with lxml --with defusedxml python3 scripts/office/pack.py \
  unpacked/ output.docx --original input.docx
```

---

## 📐 默认格式规范（Priority 3 兜底参考）

仅当用户**未提供** `.docx` 模板或书面排版要求时，Skill 才使用以下默认中文学术排版配置（详见 [parametric-config-and-api.md](./references/parametric-config-and-api.md)）：

### 页面与排版参数

| 项目 | 默认规格 | 说明 |
|:---|:---|:---|
| 纸张尺寸 | A4 (`11906 × 16838 DXA`) | `210 mm × 297 mm` |
| 页边距 | 上下左右各 `2.5 cm` (`1418 DXA`) | 正文可用宽度 `9070 DXA`（双栏间距 `360 DXA` 时单栏 `4355 DXA`） |
| 正文段落 | 首行缩进 2 字符 (`480 DXA`) | 单倍/1.5 倍/固定 20pt 行距可配 |
| 页脚 | 居中页码 | `PageNumber.CURRENT` |

### 字体与字号规范

| 元素 | 中文字体 | 西文/数字推荐 | 字号（精准映射） |
|:---|:---|:---|:---|
| 正文 | 宋体 (`SimSun`) | `Times New Roman` | **小四 `12pt` (`size: 24`)** |
| 一级标题 | 黑体 (`SimHei`) | `Times New Roman` | **三号 `16pt` (`size: 32`)**，居中加粗 |
| 二级标题 | 黑体 (`SimHei`) | `Times New Roman` | **四号 `14pt` (`size: 28`)**，左对齐加粗 |
| 三级标题 | 黑体 (`SimHei`) | `Times New Roman` | **小四 `12pt` (`size: 24`)**，左对齐加粗 |
| 图表标题 | 宋体 (`SimSun`) | `Times New Roman` | **五号 `10.5pt` (`size: 21`)**，居中加粗（若规范明确要求 `11pt` 则用 `size: 22`） |
| 行内/块级公式 | — | `Cambria Math`（OMML） | Word 原生 `<m:oMath>` |

> **关于 `Times New Roman` 与 `Cambria Math` 的说明**：`Cambria Math` 的字形上下度量（ascent/descent）比 `Times New Roman` 更大，若用于中英文混排正文可能导致单倍行距略显松散或行高不一致。推荐正文与标题西文部分优先使用 **`Times New Roman`**，而将 **`Cambria Math`** 专用于 OMML 公式对象（或按目标模板设置）。

### 引用与参考文献（GB/T 7714-2025 / 7714-2015）

- 常规顺序编码引用使用上标格式：`[1]`、`[1-3]`、`[1, 3]`、`[4]15-17`。
- **非上标例外**：当引用作为句子主语/宾语成分出现时（如 `文献[1]指出`、`见[2]`），保持基线正常字号，不设为上标。
- 参考文献列表采用 `"references"` 自动编号 `[1]` 与悬挂缩进，覆盖 `[J]`、`[M]`、`[D]`、`[C]`、`[S]`、`[P]`、`[EB/OL]` 等标准著录格式。

---

## 🛠️ 编程式 API（`scripts/new_doc.js`）

除一键运行 `md2docx.mjs` 外，也可在 Node.js 中引入 [`scripts/new_doc.js`](./scripts/new_doc.js) 的 `createDocBuilder(userConfig)` 进行细粒度版式控制：

```javascript
const { createDocBuilder } = require('./scripts/new_doc');

const b = createDocBuilder({
  sizes: { body: 24, caption: 21 }, // 小四正文 12pt, 五号图表题 10.5pt
  numbering: { mode: 'chapter', chapterCount: 4 },
});

// 章节标题（H1 支持中文数字章节或阿拉伯数字章节，自动推进章节计数）
b.h1Chinese('一、引言');  // 中文数字章节标题（同时重置 H2/H3 与图表题章号）
b.h1('相关工作');         // 阿拉伯数字一级标题
b.h2('研究背景');         // 自动编号 → 1.1 研究背景（或 2.1）
b.h3('核心问题');         // 自动编号 → 1.1.1 核心问题

// 正文（自动识别 $...$ / Unicode 公式与 [n] 引用）
b.body('Q-learning 算法由 Watkins 提出[1]，更新步长为 $\\alpha_n$。');

// 块级公式（无边框三列表格：左留白 | 居中 OMML | 右对齐编号）
b.formula('E = mc^2', 1);

// 三线表与图表题注
b.tableCaption('符号说明');
b.threeLineTable(['符号', '说明'], [['α', '学习率'], ['γ', '折扣因子']], [1800, 7270]);
b.figCaption('系统架构'); // 或 b.figCaption('Architecture', { format: 'continuous', label: 'Fig.' })

// 双栏连续分节（2 → 1 → 2 通栏图）
b.columnSection([/* children */], 2);

// 参考文献与排版辅助
b.ref('Watkins C J C H, Dayan P. Q-learning[J]. Machine Learning, 1992, 8(3): 279-292.');
b.blank();
b.pageBreak();
```

更多细节请参阅 [`references/`](./references/) 下的专题文档：
- [template-workflow.md](./references/template-workflow.md) — Priority 1 模板自省、伪模板克隆、锚点/区间替换与媒体关系清理
- [parametric-config-and-api.md](./references/parametric-config-and-api.md) — Priority 2 JSON Schema、完整中文字号对照表、`createDocBuilder()` API 与 GB/T 7714
- [double-column-and-layouts.md](./references/double-column-and-layouts.md) — 双栏论文 `2 → 1 → 2` 连续分节通栏图片、OOXML `<w:sectPr>` 规范与验证清单
- [ooxml-editing-and-redlines.md](./references/ooxml-editing-and-redlines.md) — 解包/打包、自适应 `table.py`/`formula.py`、`wml.xsd` 元素顺序、修订跟踪与批注

---

## 🧩 案例展示

示例源文档位于 [`example/markdown论文/测试论文.md`](./example/markdown论文/测试论文.md)，生成结果见 [`example/markdown论文/测试论文.docx`](./example/markdown论文/测试论文.docx)（Microsoft Office LTSC Word 2021 实测渲染）：

- 标题层级与摘要、正文段落
<img src="./example/figure/Snipaste_2026-03-02_23-26-44.png" alt="标题层级示例" width="496" height="537">
<img src="./example/figure/Snipaste_2026-03-02_23-27-46.png" alt="正文段落示例" width="574" height="394">

- 居中公式与编号
<img src="./example/figure/Snipaste_2026-03-02_23-28-55.png" alt="居中公式示例" width="491" height="64">

- 三线表与图表标题
<img src="./example/figure/Snipaste_2026-03-02_23-29-17.png" alt="三线表示例" width="512" height="500">
<img src="./example/figure/Snipaste_2026-03-02_23-29-53.png" alt="图表标题示例" width="539" height="374">

- 上标引用与参考文献列表
<img src="./example/figure/Snipaste_2026-03-02_23-30-13.png" alt="上标引用示例" width="522" height="299">
<img src="./example/figure/Snipaste_2026-03-02_23-30-34.png" alt="参考文献列表示例" width="509" height="217">

---

## 📁 文件结构

```text
docx-editor-cn/
├── SKILL.md                             ← Agent Skill 主入口（Template-First v2.0 指令）
├── README.md                            ← 项目说明文档
├── LICENSE.txt                          ← MIT 许可证
├── package.json                         ← Node.js 依赖清单与 `npm test` 冒烟测试入口
├── requirements.txt                     ← Python 依赖清单（`defusedxml` / `lxml`）
├── tests/
│   └── smoke.mjs                        ← 跨平台 AST / 模板注入 / OOXML 校验冒烟测试
├── references/                          ← 渐进式披露专题参考文档
│   ├── template-workflow.md             ← 模板自省、伪模板与槽位替换
│   ├── parametric-config-and-api.md     ← JSON 配置、中文字号表与 Builder API
│   ├── double-column-and-layouts.md     ← 双栏通栏图与连续分节 OOXML 规则
│   └── ooxml-editing-and-redlines.md    ← 手术级 XML 编辑、修订与批注
├── scripts/
│   ├── inspect_template.py              ← 模板结构与样式自省（JSON 输出）
│   ├── md2docx.mjs                      ← 零 Token Markdown → DOCX 一键转换 CLI
│   ├── omml.js                          ← temml + mathml2omml 原生公式转换器
│   ├── new_doc.js                       ← createDocBuilder() 参数化文档构建器
│   ├── render_docx.py                   ← DOCX → PDF → PNG 视觉 QA 渲染脚本（Word/WPS COM / LibreOffice + Poppler / pypdfium2）
│   ├── formula.py                       ← 自适应栏宽/SEQ 批量公式 XML 插入
│   ├── table.py                         ← 自适应栏宽/对齐三线表 XML 插入
│   ├── comment.py                       ← 批注与嵌套回复 XML 工具
│   ├── accept_changes.py                ← 批量接受修订（Word/WPS COM / LibreOffice）
│   ├── mathml-to-docx.js                ← 兼容层 MathML → docx-js 转换器
│   ├── templates/                       ← 批注与人员 XML 模板
│   └── office/                          ← 源自 anthropics/skills 的 OOXML 底层引擎
│       ├── unpack.py                    ← DOCX 解包与弯引号转义
│       ├── pack.py                      ← 自动修复与 XSD 校验打包
│       ├── validate.py                  ← 独立 XSD 与修订一致性校验
│       ├── office_backend.py            ← 跨平台 Office 后端路由（Windows COM / LibreOffice）
│       ├── soffice.py                   ← macOS / Linux / Windows LibreOffice 封装
│       ├── helpers/                     ← Run 合并与 Redline 简化
│       ├── schemas/                     ← ISO/IEC 29500-4 & MS OOXML XSD
│       └── validators/                  ← DOCXSchemaValidator / RedliningValidator
└── example/
    ├── figure/                          ← Word 实际渲染截图
    └── markdown论文/                    ← 测试论文 Markdown 与 DOCX 示例
```

---

## 📦 依赖项

- **必需 — Node.js（>= 18）**：通过 [`package.json`](./package.json) 本地安装 `docx`、`temml`、`mathml2omml`、`unified`、`remark-parse`、`remark-gfm`、`remark-math`、`image-size`、`fast-xml-parser`：
  ```bash
  npm install
  ```
- **Python 3.10+**：基础 XML 读写在无第三方包时可自动降级至标准库；若需完整的 `defusedxml` 安全解析与严格 OOXML XSD 校验，请安装 [`requirements.txt`](./requirements.txt) 或使用 `uv`：
  ```bash
  # 普通 Python 环境（Windows / macOS / Linux 通用）
  pip install -r requirements.txt

  # 或使用 uv 免预装直接运行严格 XSD 校验
  uv run --with lxml --with defusedxml python scripts/office/validate.py output.docx
  ```
- **视觉 QA / `.doc` 转换 / 接受修订（跨平台方案）**：
  - **Windows（本机已安装 Microsoft Word 或 WPS Office）**：[`office_backend.py`](./scripts/office/office_backend.py) 自动通过无依赖 PowerShell 调用 Word / WPS COM 接口完成 `.doc → .docx`、更新字段后内存导出 PDF（不改写原 `.docx` OOXML 结构）及接受修订；PDF 转 PNG 若无 Poppler，只需安装纯 Python 依赖 `pip install pypdfium2 pillow`（或安装 Poppler：`winget install --id oschwartz10612.Poppler -e`）。
  - **Windows（未安装 Office）/ macOS / Linux**：
    - LibreOffice（`soffice`）：macOS `brew install --cask libreoffice` · Ubuntu `sudo apt-get install -y libreoffice` · Windows `winget install TheDocumentFoundation.LibreOffice`
    - Poppler（`pdftoppm`）：macOS `brew install poppler` · Ubuntu `sudo apt-get install -y poppler-utils` · Windows `winget install --id oschwartz10612.Poppler -e`（或用 `pip install pypdfium2 pillow` 替代）
  - **Pandoc（可选）**：仅在使用 `scripts/formula.py` 对既有 `unpacked/` 目录进行外科手术式插入公式时依赖 `pandoc` CLI（默认 `md2docx.mjs` 与 `omml.js` 管线完全内置本地 `temml` + `mathml2omml`，无需安装 Pandoc）。
  - > **渲染验收提示**：LibreOffice 的排版度量（中文文档网格 `docGrid`、双栏 `2 → 1 → 2` 连续分节、公式行高及字体替代）与目标 Microsoft Word / WPS 存在差异；LibreOffice PNG 仅用于自动化初筛，最终提交前请务必在目标 Word / WPS（或直接使用 Windows Word/WPS COM 渲染结果）中复核并导出终稿 PDF。
- **自动化冒烟测试**：
  ```bash
  npm test
  ```

---

## 🙏 致谢

- 底层 OOXML 解包、打包、XSD 校验与修订校验框架（[`scripts/office/`](./scripts/office/)）源自 [anthropics/skills](https://github.com/anthropics/skills) 的 `docx` skill。

---

## 📄 许可证

MIT License — 详见 [LICENSE.txt](./LICENSE.txt)

---

## 🚩 Roadmap / Todo

- [x] 支持多级标题自动编号与跨章重置（`buildNumberingConfig` + `h1Chinese` / `h1`）
- [x] 原生 Word OMML 公式渲染（`temml` + `mathml2omml`，全面覆盖 `\sum`、`\frac`、`cases` 与矩阵）
- [x] Template-First 架构：`inspect_template.py` 自省真实样式/栏宽与直接格式原型克隆
- [x] 零 Token 一键 AST 转换流水线（`md2docx.mjs`：`--template` / `--config` / `--anchor` / `--replace-between`）
- [x] 双栏论文连续分节通栏图片与图题（`2 → 1 → 2` + `SEQ figure`）
- [x] 交付前双重 QA 门禁（`validate.py` XSD 校验 + `render_docx.py` 逐页视觉核查）
- [ ] 支持更多高校/期刊预设配置包（如常见中文核心期刊、研究生学位论文参考 `config` 样例库）
