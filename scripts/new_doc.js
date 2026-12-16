/**
 * new_doc.js — Parametric Chinese Academic Paper Builder (GB/T 7714 + University/Journal Standards)
 *
 * Features:
 *   - Parametric configuration via DEFAULT_CONFIG, PRESETS ('course' | 'thesis' | 'cumcm'), and createDocBuilder(userConfig)
 *   - Unified inline parser (parseInlineRuns / tokenizeInline): **bold**, *italic*, _italic_, `code`, [text](url),
 *     GB/T 7714 superscript citations [1] / [1-3] / [1, 2] (excluding 文献[1] and arr[0]),
 *     raw $...$ LaTeX -> native Word OMML via omml.js, and safe Unicode math fallback
 *   - Numbered H1 (Arabic decimal or Chinese numerals), H2/H3 per-chapter or continuous auto-numbering
 *   - Dynamic buildNumberingConfig computed after document children are constructed (unlimited chapters)
 *   - Figure/Table captions via Word SEQ fields with automatic chapter-0 fallback to continuous numbering
 *   - Three-line tables (三线表) with explicit NONE borders, cantSplit rows, custom alignments/widths, and bold math headers
 *   - Block equations with automatic \tag{...} extraction or SEQ equation fields in a symmetric 3-column borderless table
 *   - features: { updateFields: true } enabled on generated Documents
 *
 * Usage:
 *   const { createDocBuilder } = require('./scripts/new_doc');
 *   const b = createDocBuilder('thesis');
 *   // Or run directly: node scripts/new_doc.js
 */

'use strict';

const fs = require('fs');
const path = require('path');

const {
  Document, Packer,
  Paragraph, TextRun, Math: DocxMath, MathRun,
  Table, TableRow, TableCell,
  Header, Footer,
  PageNumber, AlignmentType, LineRuleType, HeadingLevel,
  LevelFormat, LevelSuffix, BorderStyle, WidthType, ShadingType, VerticalAlign,
  TableOfContents, PageBreak, ImageRun, SequentialIdentifier, SimpleField, SectionType,
} = require('docx');

const { imageSize } = require('image-size');
const { extractEquationTag, latexToDocxMath } = require('./omml');

// ─────────────────────────────────────────────────────────────────────────────
// Border presets
// ─────────────────────────────────────────────────────────────────────────────

const THICK = { style: BorderStyle.SINGLE, size: 12, color: '000000' }; // 1.5 pt
const THIN  = { style: BorderStyle.SINGLE, size: 6,  color: '000000' }; // 0.75 pt
const NONE  = { style: BorderStyle.NONE,   size: 0,  color: 'FFFFFF' };
const NO_CELL_BORDERS = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const NO_TABLE_BORDERS = {
  top: NONE, bottom: NONE, left: NONE, right: NONE,
  insideHorizontal: NONE, insideVertical: NONE,
};

// ─────────────────────────────────────────────────────────────────────────────
// Parametric Configuration & Presets
// ─────────────────────────────────────────────────────────────────────────────

const DEFAULT_CONFIG = {
  page: {
    width: 11906,   // A4 width in DXA
    height: 16838,  // A4 height in DXA
    margins: { top: 1418, right: 1418, bottom: 1418, left: 1418 }, // 2.5 cm
  },
  fonts: {
    bodyChinese: 'SimSun',
    bodyAscii: 'Cambria Math',
    headingChinese: 'SimHei',
    headingAscii: 'Cambria Math',
    codeAscii: 'Consolas',
    codeChinese: 'SimSun',
  },
  sizes: {
    title: 36,      // 18pt (小二)
    h1: 32,         // 16pt (三号)
    h2: 28,         // 14pt (四号)
    h3: 24,         // 12pt (小四)
    body: 24,       // 12pt (小四)
    caption: 22,    // 11pt
    reference: 24,  // 12pt
    tableCell: 24,  // 12pt (override to 21 for 五号)
    code: 20,       // 10pt
  },
  spacing: {
    bodyLine: 240,
    bodyLineRule: LineRuleType.AUTO,
    bodyFirstLine: 480, // 2 characters at 12pt
    h1Before: 0,
    h1After: 0,
    h1Line: 288,
    h2Before: 0,
    h2After: 0,
    h2Line: 360,
    h3Before: 0,
    h3After: 0,
    h3Line: 264,
  },
  alignment: {
    body: AlignmentType.BOTH,
    h1: AlignmentType.CENTER,
  },
  numberingMode: 'chapter',     // 'chapter' | 'continuous'
  h1Style: 'chinese',           // 'chinese' | 'decimal'
  equationNumbering: 'auto',    // 'auto' | 'chapter' | 'continuous'
  unicodeMath: true,
  updateFields: true,
  macros: {},
};

const PRESETS = {
  course: {},
  thesis: {
    fonts: {
      bodyAscii: 'Times New Roman',
      headingAscii: 'Times New Roman',
    },
    sizes: {
      title: 44,      // 二号 22pt
      h1: 32,         // 三号 16pt
      h2: 28,         // 四号 14pt
      h3: 24,         // 小四 12pt
      body: 24,       // 小四 12pt
      caption: 21,    // 五号 10.5pt
      reference: 21,  // 五号 10.5pt
      tableCell: 21,  // 五号 10.5pt
    },
    spacing: {
      bodyLine: 360,  // 1.5x line spacing
      bodyLineRule: LineRuleType.AUTO,
      bodyFirstLine: 480,
      h1Before: 240,
      h1After: 120,
      h1Line: 360,
      h2Before: 180,
      h2After: 60,
      h2Line: 360,
      h3Before: 120,
      h3After: 60,
      h3Line: 360,
    },
    numberingMode: 'chapter',
    h1Style: 'decimal',
    equationNumbering: 'chapter',
  },
  cumcm: {
    fonts: {
      bodyAscii: 'Times New Roman',
      headingAscii: 'Times New Roman',
    },
    sizes: {
      title: 36,
      h1: 30,         // 小三 15pt
      h2: 26,
      h3: 24,
      body: 24,       // 小四 12pt
      caption: 21,    // 五号 10.5pt
      reference: 21,
      tableCell: 21,
    },
    spacing: {
      bodyLine: 300,  // 1.25x line spacing
      bodyLineRule: LineRuleType.AUTO,
      bodyFirstLine: 480,
      h1Before: 180,
      h1After: 120,
      h1Line: 300,
    },
    numberingMode: 'continuous',
    h1Style: 'chinese',
    equationNumbering: 'continuous',
  },
};

function isPlainObject(v) {
  return Boolean(v) && typeof v === 'object' && !Array.isArray(v);
}

function deepMerge(base, override) {
  const out = { ...base };
  if (!isPlainObject(override)) return out;
  for (const [k, v] of Object.entries(override)) {
    if (isPlainObject(v) && isPlainObject(out[k])) {
      out[k] = deepMerge(out[k], v);
    } else if (v !== undefined) {
      out[k] = v;
    }
  }
  return out;
}

function normalizeAlignmentValue(val, fallback) {
  if (!val) return fallback;
  const s = String(val).toLowerCase();
  if (s === 'both' || s === 'justify') return AlignmentType.BOTH;
  if (s === 'left') return AlignmentType.LEFT;
  if (s === 'center') return AlignmentType.CENTER;
  if (s === 'right') return AlignmentType.RIGHT;
  return val;
}

function resolveConfig(userConfig) {
  let presetName = null;
  let overrideObj = {};
  if (typeof userConfig === 'string') {
    presetName = userConfig;
  } else if (isPlainObject(userConfig)) {
    presetName = userConfig.preset || null;
    overrideObj = userConfig;
  }
  let merged = deepMerge(DEFAULT_CONFIG, {});
  if (presetName && PRESETS[presetName]) {
    merged = deepMerge(merged, PRESETS[presetName]);
  }
  merged = deepMerge(merged, overrideObj);
  merged.alignment = {
    body: normalizeAlignmentValue(merged.alignment?.body, AlignmentType.BOTH),
    h1: normalizeAlignmentValue(merged.alignment?.h1, AlignmentType.CENTER),
  };
  return merged;
}

// ─────────────────────────────────────────────────────────────────────────────
// Unicode Math Conversion & Detection Helpers
// ─────────────────────────────────────────────────────────────────────────────

const UNICODE_TO_LATEX = {
  // Greek letters
  'α': '\\alpha', 'β': '\\beta', 'γ': '\\gamma', 'δ': '\\delta', 'ε': '\\varepsilon',
  'ζ': '\\zeta', 'η': '\\eta', 'θ': '\\theta', 'ι': '\\iota', 'κ': '\\kappa',
  'λ': '\\lambda', 'μ': '\\mu', 'ν': '\\nu', 'ξ': '\\xi', 'π': '\\pi',
  'ρ': '\\rho', 'σ': '\\sigma', 'τ': '\\tau', 'υ': '\\upsilon', 'φ': '\\phi',
  'χ': '\\chi', 'ψ': '\\psi', 'ω': '\\omega',
  'Γ': '\\Gamma', 'Δ': '\\Delta', 'Θ': '\\Theta', 'Λ': '\\Lambda', 'Ξ': '\\Xi',
  'Π': '\\Pi', 'Σ': '\\Sigma', 'Φ': '\\Phi', 'Ψ': '\\Psi', 'Ω': '\\Omega',
  // Subscript digits
  '₀': '_0', '₁': '_1', '₂': '_2', '₃': '_3', '₄': '_4',
  '₅': '_5', '₆': '_6', '₇': '_7', '₈': '_8', '₉': '_9',
  // Subscript Latin letters
  'ₐ': '_a', 'ₑ': '_e', 'ₕ': '_h', 'ᵢ': '_i', 'ⱼ': '_j', 'ₖ': '_k',
  'ₗ': '_l', 'ₘ': '_m', 'ₙ': '_n', 'ₒ': '_o', 'ₚ': '_p',
  'ᵣ': '_r', 'ₛ': '_s', 'ₜ': '_t', 'ᵤ': '_u', 'ᵥ': '_v',
  'ₓ': '_x', 'ᵧ': '_y', 'ᵦ': '\\beta',
  // Superscript
  '⁰': '^0', '¹': '^1', '²': '^2', '³': '^3', '⁴': '^4',
  '⁵': '^5', '⁶': '^6', '⁷': '^7', '⁸': '^8', '⁹': '^9',
  'ⁿ': '^n', 'ⁱ': '^i',
  // Special math operators (NOTE: '*' is NOT here; '·' and '…' are excluded!)
  '∞': '\\infty', '∑': '\\sum', '∏': '\\prod', '∫': '\\int',
  '≤': '\\leq', '≥': '\\geq', '≠': '\\neq', '≈': '\\approx',
  '→': '\\to', '←': '\\leftarrow', '↔': '\\leftrightarrow',
  '∈': '\\in', '∉': '\\notin', '⊂': '\\subset', '⊃': '\\supset',
  '∀': '\\forall', '∃': '\\exists', '∧': '\\land', '∨': '\\lor',
  '×': '\\times', '÷': '\\div', '±': '\\pm', '∓': '\\mp',
  '⋯': '\\cdots',
  '′': "'", '″': "''",
  '⟨': '\\langle ', '⟩': ' \\rangle',
};

const GREEK_CHARS    = 'αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΦΨΩ';
const SUB_SUP_CHARS  = '₀₁₂₃₄₅₆₇₈₉ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓᵧᵦ⁰¹²³⁴⁵⁶⁷⁸⁹ⁿⁱ';
// NOTE: '·' (U+00B7) and '…' (U+2026) deliberately excluded so 蒙特·卡洛 and …… stay normal TextRuns
const MATH_OPS       = '∞∑∏∫≤≥≠≈→←↔∈∉⊂⊃∀∃∧∨×÷±∓⋯′″⟨⟩';

const GREEK_CLASS    = new RegExp(`[${GREEK_CHARS}]`);
const SUB_SUP_CLASS  = new RegExp(`[${SUB_SUP_CHARS}]`);
const MATH_OPS_CLASS = new RegExp(`[${MATH_OPS}]`);

const CITATION_RE_ANCHORED = /^\[(\d+(?:[-–]\d+)?(?:,\s*\d+(?:[-–]\d+)?)*)\](\d+(?:[-–]\d+)?)?/;
const CITATION_DETECT_RE   = /(?<!文献|[A-Za-z0-9_])\[(\d+(?:[-–]\d+)?(?:,\s*\d+(?:[-–]\d+)?)*)\](\d+(?:[-–]\d+)?)?/;

/**
 * Convert Unicode math fallback snippet (never raw $...$!) to LaTeX format.
 * @param {string} text
 * @returns {string}
 */
function unicodeToLatex(text) {
  let result = String(text).replace(/([A-Za-z])\u0304/g, '\\bar{$1}');
  // Only convert standalone starred symbol like Q* or π* -> Q^{*}
  result = result.replace(new RegExp(`([A-Za-z${GREEK_CHARS}])\\*(?![A-Za-z0-9_])`, 'g'), '$1^{*}');
  // Normalize bare ^ and _ to braced form: n^i -> n^{i}, x_n -> x_{n}
  result = result.replace(/(\^|_)(?!\{)([A-Za-z0-9]+)/g, '$1{$2}');
  for (const [unicode, latex] of Object.entries(UNICODE_TO_LATEX)) {
    result = result.split(unicode).join(latex);
  }
  return result;
}

/**
 * Find full extent of a [_^]{...} expression with nested brace counting.
 * @param {string} text
 * @param {number} pos - Index of ^ or _
 * @returns {{ start: number, end: number }|null}
 */
function findBracedExtent(text, pos) {
  let start = pos - 1;
  while (start >= 0 && /[A-Za-z0-9]/.test(text[start])) start--;
  start++;
  const braceOpen = pos + 1;
  if (braceOpen >= text.length || text[braceOpen] !== '{') return null;
  let depth = 1;
  let i = braceOpen + 1;
  while (i < text.length && depth > 0) {
    if (text[i] === '{') depth++;
    else if (text[i] === '}') depth--;
    i++;
  }
  if (depth !== 0) return null;
  return { start, end: i };
}

function scanBalancedBraces(text, openBracePos) {
  if (openBracePos >= text.length || text[openBracePos] !== '{') return -1;
  let depth = 1;
  let i = openBracePos + 1;
  while (i < text.length && depth > 0) {
    if (text[i] === '\\' && i + 1 < text.length) {
      i += 2;
      continue;
    }
    if (text[i] === '{') depth++;
    else if (text[i] === '}') depth--;
    i++;
  }
  return depth === 0 ? i : -1;
}

function containsMath(text) {
  const s = String(text ?? '');
  if (GREEK_CLASS.test(s)) return true;
  if (SUB_SUP_CLASS.test(s)) return true;
  if (MATH_OPS_CLASS.test(s)) return true;
  if (new RegExp(`(?<![A-Za-z0-9_*])[A-Za-z${GREEK_CHARS}]\\*(?![A-Za-z0-9_*])`).test(s)) return true;
  if (/\$[^$\n]+\$/.test(s)) return true;
  if (/[_^]\{[^}]+\}/.test(s)) return true;
  if (/(?<![A-Za-z0-9_])[A-Za-z]\d*[_^][A-Za-z0-9]{1,2}(?![A-Za-z0-9_])/.test(s)) return true;
  if (/\\[a-zA-Z]+/.test(s)) return true;
  if (/[A-Za-z]\u0304/.test(s)) return true;
  return false;
}

function containsCitation(text) {
  return CITATION_DETECT_RE.test(String(text ?? ''));
}

// ─────────────────────────────────────────────────────────────────────────────
// Unified Inline Tokenizer & Docx Run Builder
// ─────────────────────────────────────────────────────────────────────────────

const UNICODE_MATH_RE = new RegExp(
  `^(?:` +
  `(\\\\[a-zA-Z]+)` +
  `|([A-Za-z${GREEK_CHARS}]+\\d*[_^]\\{)` +
  `|((?<![A-Za-z0-9_])[A-Za-z${GREEK_CHARS}]\\d*[_^][A-Za-z0-9]{1,2}(?![A-Za-z0-9_])(?:\\s*\\([^)]+\\))?)` +
  `|([${GREEK_CHARS}][${SUB_SUP_CHARS}]*\\*?(?:\\s*\\([^)]+\\))?)` +
  `|([A-Za-z]+[${SUB_SUP_CHARS}]+\\*?(?:\\s*\\([^)]+\\))?)` +
  `|((?<![A-Za-z0-9_*])[A-Za-z${GREEK_CHARS}]\\*(?![A-Za-z0-9_*]))` +
  `|([A-Za-z]\\u0304)` +
  `|([${MATH_OPS}])` +
  `)`
);

/**
 * Tokenize inline academic text into structured text/math tokens.
 * Handles:
 *   - `code`, **bold**, ***bold italic***, *italic*, _italic_, [text](url)
 *   - GB/T 7714 citations [1], [1-3], [1, 2], [1]25 (skipping 文献[1], arr[0])
 *   - Explicit $...$ LaTeX passed RAW without unicodeToLatex()
 *   - Optional Unicode math fallback (opts.unicodeMath !== false)
 *
 * @param {string} text
 * @param {{ unicodeMath?: boolean }} [opts]
 * @param {{ bold?: boolean, italic?: boolean }} [styleState]
 * @returns {Array<{ type: 'text'|'math', text?: string, latex?: string, raw?: string, bold?: boolean, italic?: boolean, code?: boolean, superScript?: boolean }>}
 */
function tokenizeInline(text, opts = {}, styleState = {}) {
  const str = String(text ?? '');
  if (!str) return [];

  const unicodeMath = opts.unicodeMath !== false;
  const tokens = [];
  let plainBuf = '';

  const flushPlain = () => {
    if (!plainBuf) return;
    tokens.push({
      type: 'text',
      text: plainBuf,
      bold: Boolean(styleState.bold),
      italic: Boolean(styleState.italic),
      code: false,
      superScript: false,
    });
    plainBuf = '';
  };

  let i = 0;
  while (i < str.length) {
    const ch = str[i];

    // 1. Escaped markdown/math punctuation: \$, \*, \`
    if (ch === '\\' && i + 1 < str.length && '$*`\\'.includes(str[i + 1])) {
      plainBuf += str[i + 1];
      i += 2;
      continue;
    }

    // 2. Inline `code`
    if (ch === '`') {
      const end = str.indexOf('`', i + 1);
      if (end !== -1 && !str.slice(i + 1, end).includes('\n')) {
        flushPlain();
        tokens.push({
          type: 'text',
          text: str.slice(i + 1, end),
          bold: Boolean(styleState.bold),
          italic: Boolean(styleState.italic),
          code: true,
          superScript: false,
        });
        i = end + 1;
        continue;
      }
    }

    // 3. Explicit inline math $...$ (passed raw without unicodeToLatex)
    if (ch === '$' && str[i + 1] !== '$') {
      let j = i + 1;
      let found = -1;
      while (j < str.length) {
        if (str[j] === '\\' && j + 1 < str.length) {
          j += 2;
          continue;
        }
        if (str[j] === '\n') break;
        if (str[j] === '$') {
          found = j;
          break;
        }
        j++;
      }
      if (found > i + 1) {
        const rawLatex = str.slice(i + 1, found);
        flushPlain();
        tokens.push({ type: 'math', latex: rawLatex, raw: rawLatex });
        i = found + 1;
        continue;
      }
    }

    // 4. ***bold italic*** and **bold**
    if (ch === '*' && str[i + 1] === '*') {
      if (str[i + 2] === '*') {
        const end = str.indexOf('***', i + 3);
        if (end > i + 3 && !str.slice(i + 3, end).includes('\n')) {
          flushPlain();
          tokens.push(
            ...tokenizeInline(str.slice(i + 3, end), opts, { ...styleState, bold: true, italic: true })
          );
          i = end + 3;
          continue;
        }
      }
      const end = str.indexOf('**', i + 2);
      if (end > i + 2 && !str.slice(i + 2, end).includes('\n')) {
        flushPlain();
        tokens.push(
          ...tokenizeInline(str.slice(i + 2, end), opts, { ...styleState, bold: true })
        );
        i = end + 2;
        continue;
      }
    }

    // 5. *italic* (only when not preceded by letter/math char like Q* and not followed by whitespace)
    if (
      ch === '*' &&
      str[i + 1] !== '*' &&
      i + 1 < str.length &&
      !/\s/.test(str[i + 1]) &&
      (i === 0 || !new RegExp(`[A-Za-z0-9_${GREEK_CHARS}*]`).test(str[i - 1]))
    ) {
      let j = i + 1;
      let end = -1;
      while (j < str.length) {
        if (str[j] === '\n') break;
        if (str[j] === '\\' && j + 1 < str.length) {
          j += 2;
          continue;
        }
        if (str[j] === '*' && str[j + 1] !== '*' && !/\s/.test(str[j - 1])) {
          end = j;
          break;
        }
        j++;
      }
      if (end > i + 1) {
        flushPlain();
        tokens.push(
          ...tokenizeInline(str.slice(i + 1, end), opts, { ...styleState, italic: true })
        );
        i = end + 1;
        continue;
      }
    }

    // 6. _italic_ (CommonMark boundary: not preceded/followed by [A-Za-z0-9_], not _{...})
    if (
      ch === '_' &&
      str[i + 1] !== '_' &&
      i + 1 < str.length &&
      !/[\s{]/.test(str[i + 1]) &&
      (i === 0 || !/[A-Za-z0-9_]/.test(str[i - 1]))
    ) {
      let j = i + 1;
      let end = -1;
      while (j < str.length) {
        if (str[j] === '\n') break;
        if (str[j] === '_' && str[j + 1] !== '_' && !/\s/.test(str[j - 1]) && (j + 1 >= str.length || !/[A-Za-z0-9_]/.test(str[j + 1]))) {
          end = j;
          break;
        }
        j++;
      }
      if (end > i + 1) {
        flushPlain();
        tokens.push(
          ...tokenizeInline(str.slice(i + 1, end), opts, { ...styleState, italic: true })
        );
        i = end + 1;
        continue;
      }
    }

    // 7. Markdown link [text](url) -> styled text runs (preserving inline formatting inside label)
    if (ch === '[') {
      const linkMatch = str.slice(i).match(/^\[([^\]\n]+)\]\(([^)\s\n]+)\)/);
      if (linkMatch) {
        flushPlain();
        tokens.push(...tokenizeInline(linkMatch[1], opts, styleState));
        i += linkMatch[0].length;
        continue;
      }

      // 8. GB/T 7714 superscript citation (skip 文献[1] and identifier[0])
      const prev2 = i >= 2 ? str.slice(i - 2, i) : '';
      const prev1 = i >= 1 ? str[i - 1] : '';
      if (prev2 !== '文献' && !/[A-Za-z0-9_]/.test(prev1)) {
        const citeMatch = str.slice(i).match(CITATION_RE_ANCHORED);
        if (citeMatch) {
          flushPlain();
          tokens.push({
            type: 'text',
            text: citeMatch[0],
            bold: Boolean(styleState.bold),
            italic: Boolean(styleState.italic),
            code: false,
            superScript: true,
          });
          i += citeMatch[0].length;
          continue;
        }
      }
    }

    // 9. Optional Unicode math fallback outside $...$
    if (unicodeMath) {
      const sub = str.slice(i);
      const prev1 = i >= 1 ? str[i - 1] : '';

      // (a) Backslash LaTeX command outside $...$, including 1-2 braced args
      if (ch === '\\') {
        const cmdMatch = sub.match(/^\\[a-zA-Z]+/);
        if (cmdMatch) {
          let endPos = i + cmdMatch[0].length;
          for (let argIdx = 0; argIdx < 2; argIdx++) {
            let ws = endPos;
            while (ws < str.length && (str[ws] === ' ' || str[ws] === '\t')) ws++;
            if (ws < str.length && str[ws] === '{') {
              const afterBrace = scanBalancedBraces(str, ws);
              if (afterBrace !== -1) {
                endPos = afterBrace;
                continue;
              }
            }
            break;
          }
          const raw = str.slice(i, endPos);
          flushPlain();
          tokens.push({ type: 'math', latex: unicodeToLatex(raw), raw });
          i = endPos;
          continue;
        }
      }

      // (b) Braced subscript/superscript like Q_{n-1} or V^{\pi} with balanced braces
      const bracedStart = sub.match(new RegExp(`^[A-Za-z${GREEK_CHARS}]+\\d*[_^]\\{`));
      if (bracedStart && !/[A-Za-z0-9_]/.test(prev1)) {
        const braceIdx = i + bracedStart[0].length - 1;
        const afterBrace = scanBalancedBraces(str, braceIdx);
        if (afterBrace !== -1) {
          const raw = str.slice(i, afterBrace);
          flushPlain();
          tokens.push({ type: 'math', latex: unicodeToLatex(raw), raw });
          i = afterBrace;
          continue;
        }
      }

      // (c) Other Unicode math tokens (bare Q_n, Greek, Unicode sub/sup, standalone Q*, combining macron, MATH_OPS)
      const mm = sub.match(UNICODE_MATH_RE);
      if (mm) {
        // Ensure bare sub/sup and standalone letter* don't start mid-identifier
        const isBareOrStar = Boolean(mm[3] || mm[6]);
        if (!isBareOrStar || !/[A-Za-z0-9_]/.test(prev1)) {
          const raw = mm[0];
          // Avoid double-matching braced start handled above
          if (!mm[2]) {
            flushPlain();
            tokens.push({ type: 'math', latex: unicodeToLatex(raw), raw });
            i += raw.length;
            continue;
          }
        }
      }
    }

    plainBuf += ch;
    i++;
  }

  flushPlain();

  // Merge adjacent plain text runs with identical flags
  const merged = [];
  for (const tok of tokens) {
    const prev = merged[merged.length - 1];
    if (
      tok.type === 'text' &&
      prev &&
      prev.type === 'text' &&
      prev.bold === tok.bold &&
      prev.italic === tok.italic &&
      prev.code === tok.code &&
      prev.superScript === tok.superScript
    ) {
      prev.text += tok.text;
    } else {
      merged.push(tok);
    }
  }
  return merged;
}

/**
 * Parse inline text into an array of docx TextRun and OMML <m:oMath> components.
 * Passes runStyle directly into every TextRun (preserving bold table headers, sizes, fonts).
 *
 * @param {string} text
 * @param {object} [runStyle]
 * @param {{ unicodeMath?: boolean, macros?: object, codeFont?: object }} [opts]
 * @returns {Array}
 */
function parseInlineRuns(text, runStyle = {}, opts = {}) {
  const tokens = tokenizeInline(text, opts);
  if (tokens.length === 0) {
    return [new TextRun({ text: String(text ?? ''), ...runStyle })];
  }

  const codeFont = opts.codeFont || { ascii: 'Consolas', hAnsi: 'Consolas', eastAsia: 'SimSun' };
  const runs = [];

  for (const tok of tokens) {
    if (tok.type === 'math') {
      runs.push(latexToDocxMath(tok.latex, { displayMode: false, macros: opts.macros }));
      continue;
    }

    const props = { ...runStyle, text: tok.text };
    if (tok.bold) props.bold = true;
    if (tok.italic) props.italics = true;
    if (tok.superScript) props.superScript = true;
    if (tok.code) {
      props.font = codeFont;
    }
    runs.push(new TextRun(props));
  }

  return runs;
}

// ─────────────────────────────────────────────────────────────────────────────
// Styles & Numbering Builders
// ─────────────────────────────────────────────────────────────────────────────

function buildStyles(config = DEFAULT_CONFIG) {
  const f = config.fonts;
  const s = config.sizes;
  const sp = config.spacing;
  const al = config.alignment;

  const bodyFont = { ascii: f.bodyAscii, hAnsi: f.bodyAscii, eastAsia: f.bodyChinese };
  const headFont = { ascii: f.headingAscii, hAnsi: f.headingAscii, eastAsia: f.headingChinese };

  return {
    default: {
      document: {
        run: {
          font: bodyFont,
          size: s.body,
        },
        paragraph: {
          alignment: al.body,
          spacing: { line: sp.bodyLine, lineRule: sp.bodyLineRule },
          indent: { firstLine: sp.bodyFirstLine },
        },
      },
      heading1: {
        run: { font: headFont, size: s.h1, bold: true, color: '000000' },
        paragraph: {
          alignment: al.h1,
          indent: { firstLine: 0 },
          spacing: { before: sp.h1Before, after: sp.h1After, line: sp.h1Line, lineRule: LineRuleType.AUTO },
          keepNext: true,
          keepLines: true,
          outlineLevel: 0,
        },
      },
      heading2: {
        run: { font: headFont, size: s.h2, bold: true, color: '000000' },
        paragraph: {
          alignment: AlignmentType.LEFT,
          indent: { firstLine: 0 },
          spacing: { before: sp.h2Before, after: sp.h2After, line: sp.h2Line, lineRule: LineRuleType.AUTO },
          keepNext: true,
          keepLines: true,
          outlineLevel: 1,
        },
      },
      heading3: {
        run: { font: headFont, size: s.h3, bold: true, color: '000000' },
        paragraph: {
          alignment: AlignmentType.LEFT,
          indent: { firstLine: 0 },
          spacing: { before: sp.h3Before, after: sp.h3After, line: sp.h3Line, lineRule: LineRuleType.AUTO },
          keepNext: true,
          keepLines: true,
          outlineLevel: 2,
        },
      },
    },
    paragraphStyles: [
      {
        id: 'FigureCaption',
        name: 'Figure Caption',
        basedOn: 'Normal',
        run: { font: bodyFont, size: s.caption, bold: true },
        paragraph: {
          alignment: AlignmentType.CENTER,
          indent: { firstLine: 0 },
          spacing: { before: 120, after: 60, line: 240, lineRule: LineRuleType.AUTO },
          keepLines: true,
        },
      },
      {
        id: 'TableCaption',
        name: 'Table Caption',
        basedOn: 'Normal',
        run: { font: bodyFont, size: s.caption, bold: true },
        paragraph: {
          alignment: AlignmentType.CENTER,
          indent: { firstLine: 0 },
          spacing: { before: 120, after: 60, line: 240, lineRule: LineRuleType.AUTO },
          keepNext: true,
          keepLines: true,
        },
      },
      {
        id: 'Reference',
        name: 'Reference',
        basedOn: 'Normal',
        run: { font: bodyFont, size: s.reference },
        paragraph: {
          alignment: AlignmentType.BOTH,
          spacing: { line: 240, lineRule: LineRuleType.AUTO },
          indent: { left: 480, hanging: 480, firstLine: 0 },
        },
      },
    ],
  };
}

const STYLES = buildStyles(DEFAULT_CONFIG);

/**
 * Build numbering config dynamically based on chapter count.
 * Includes references, bullets, numbers, h1_decimal, sections_continuous, and sections_c1..sections_cN.
 * @param {number} chapterCount
 * @returns {object}
 */
function buildNumberingConfig(chapterCount = 1) {
  const count = Math.max(Number(chapterCount) || 1, 1);
  const configs = [
    {
      reference: 'references',
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '[%1]',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 480, hanging: 480 } } },
        },
      ],
    },
    {
      reference: 'bullets',
      levels: [
        {
          level: 0,
          format: LevelFormat.BULLET,
          text: '•',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        },
      ],
    },
    {
      reference: 'numbers',
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1.',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        },
      ],
    },
    {
      reference: 'h1_decimal',
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1',
          suffix: LevelSuffix.SPACE,
          alignment: AlignmentType.LEFT,
        },
      ],
    },
    {
      reference: 'sections_continuous',
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1',
          suffix: LevelSuffix.SPACE,
          alignment: AlignmentType.LEFT,
        },
        {
          level: 1,
          format: LevelFormat.DECIMAL,
          text: '%1.%2',
          suffix: LevelSuffix.SPACE,
          alignment: AlignmentType.LEFT,
        },
      ],
    },
  ];

  for (let c = 1; c <= count; c++) {
    configs.push({
      reference: `sections_c${c}`,
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: `${c}.%1`,
          suffix: LevelSuffix.SPACE,
          alignment: AlignmentType.LEFT,
        },
        {
          level: 1,
          format: LevelFormat.DECIMAL,
          text: `${c}.%1.%2`,
          suffix: LevelSuffix.SPACE,
          alignment: AlignmentType.LEFT,
        },
      ],
    });
  }

  return { config: configs };
}

// ─────────────────────────────────────────────────────────────────────────────
// Stripping Helpers
// ─────────────────────────────────────────────────────────────────────────────

function stripH1Number(text) {
  return String(text ?? '').replace(/^(?:[一二三四五六七八九十百]+)[、．.]\s*|^\d+[、．.\s]\s*/, '');
}

function stripH2Number(text) {
  return String(text ?? '').replace(/^\d+(?:\.\d+)+\s+/, '');
}

function stripCaptionNumber(text) {
  return String(text ?? '').replace(/^(?:图|表|Figure|Fig\.|Table)\s*\d*(?:[-–—.]\d+)*\s*/i, '');
}

// ─────────────────────────────────────────────────────────────────────────────
// Parametric Document Builder Factory
// ─────────────────────────────────────────────────────────────────────────────

function createDocBuilder(userConfig = {}) {
  const config = resolveConfig(userConfig);
  const PAGE_W = config.page.width;
  const PAGE_H = config.page.height;
  const MARGINS = config.page.margins;
  const CONTENT_W = PAGE_W - MARGINS.left - MARGINS.right;
  const styles = buildStyles(config);

  const inlineOpts = {
    unicodeMath: config.unicodeMath,
    macros: config.macros,
    codeFont: {
      ascii: config.fonts.codeAscii,
      hAnsi: config.fonts.codeAscii,
      eastAsia: config.fonts.codeChinese,
    },
  };

  let _chapter = 0;
  let _continuousFigure = 0;
  let _continuousTable = 0;
  let _continuousEq = 0;
  let _chapterFigure = 0;
  let _chapterTable = 0;
  let _chapterEq = 0;

  function resetCounters() {
    _chapter = 0;
    _continuousFigure = 0;
    _continuousTable = 0;
    _continuousEq = 0;
    _chapterFigure = 0;
    _chapterTable = 0;
    _chapterEq = 0;
  }

  function getChapterCount() {
    return _chapter;
  }

  function title(text) {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 240 },
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {
        bold: true,
        size: config.sizes.title,
        font: { ascii: config.fonts.headingAscii, hAnsi: config.fonts.headingAscii, eastAsia: config.fonts.headingChinese },
      }, inlineOpts),
    });
  }

  function author(text) {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 180 },
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, { size: config.sizes.body }, inlineOpts),
    });
  }

  function abstractTitle(text = '摘要') {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: { firstLine: 0 },
      spacing: { before: 120, after: 120 },
      children: [new TextRun({ text, bold: true })],
    });
  }

  function keywords(label = '关键词：', items = '') {
    return new Paragraph({
      indent: { firstLine: 0 },
      children: [
        new TextRun({ text: label, bold: true }),
        ...parseInlineRuns(items, {}, inlineOpts),
      ],
    });
  }

  function body(text, opts = {}) {
    return new Paragraph({
      alignment: opts.alignment || config.alignment.body,
      indent: opts.indent !== undefined ? opts.indent : undefined,
      children: parseInlineRuns(text, opts.runStyle || {}, inlineOpts),
    });
  }

  function bodyMulti(runs, opts = {}) {
    return new Paragraph({
      alignment: opts.alignment || config.alignment.body,
      indent: opts.indent !== undefined ? opts.indent : undefined,
      children: runs,
    });
  }

  function bullet(text, opts = {}) {
    return new Paragraph({
      numbering: { reference: 'bullets', level: opts.level || 0 },
      children: parseInlineRuns(text, opts.runStyle || {}, inlineOpts),
    });
  }

  function numberedItem(text, opts = {}) {
    return new Paragraph({
      numbering: { reference: 'numbers', level: opts.level || 0 },
      children: parseInlineRuns(text, opts.runStyle || {}, inlineOpts),
    });
  }

  /** H1 — Arabic decimal numbered heading (e.g., 1 研究背景) */
  function h1(text) {
    _chapter++;
    _chapterFigure = 0;
    _chapterTable = 0;
    _chapterEq = 0;
    return new Paragraph({
      heading: HeadingLevel.HEADING_1,
      numbering: { reference: 'h1_decimal', level: 0 },
      alignment: AlignmentType.LEFT,
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {}, inlineOpts),
    });
  }

  /** H1 — Chinese numeral in text (e.g., 一、引言) */
  function h1Chinese(text) {
    _chapter++;
    _chapterFigure = 0;
    _chapterTable = 0;
    _chapterEq = 0;
    return new Paragraph({
      heading: HeadingLevel.HEADING_1,
      alignment: config.alignment.h1,
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {}, inlineOpts),
    });
  }

  /** H1 — Unnumbered heading (e.g., 参考文献, 附录) without advancing chapter counter */
  function h1Plain(text) {
    return new Paragraph({
      heading: HeadingLevel.HEADING_1,
      alignment: config.alignment.h1,
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {}, inlineOpts),
    });
  }

  /** H2 — Section heading (resets per chapter or runs continuous; guards _chapter === 0) */
  function h2(text) {
    if (_chapter === 0) _chapter = 1;
    const reference = config.numberingMode === 'continuous'
      ? 'sections_continuous'
      : `sections_c${_chapter}`;
    return new Paragraph({
      heading: HeadingLevel.HEADING_2,
      numbering: { reference, level: 0 },
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {}, inlineOpts),
    });
  }

  /** H3 — Subsection heading (guards _chapter === 0) */
  function h3(text) {
    if (_chapter === 0) _chapter = 1;
    const reference = config.numberingMode === 'continuous'
      ? 'sections_continuous'
      : `sections_c${_chapter}`;
    return new Paragraph({
      heading: HeadingLevel.HEADING_3,
      numbering: { reference, level: 1 },
      indent: { firstLine: 0 },
      children: parseInlineRuns(text, {}, inlineOpts),
    });
  }

  /**
   * Figure caption paragraph with Word SEQ field.
   * Auto-falls back to continuous if config.numberingMode === 'continuous' or _chapter === 0.
   */
  function figCaption(text, { format, label = '图' } = {}) {
    let resolvedFormat = format || config.numberingMode || 'chapter';
    if (!['chapter', 'continuous'].includes(resolvedFormat)) {
      throw new Error('Figure caption format must be chapter or continuous');
    }
    if (resolvedFormat === 'chapter' && _chapter === 0) {
      resolvedFormat = 'continuous';
    }
    const prefix = resolvedFormat === 'chapter' ? `${label} ${_chapter}-` : `${label} `;
    const sequence = resolvedFormat === 'chapter'
      ? new SimpleField(`SEQ figure_c${_chapter} \\* ARABIC`, String(++_chapterFigure))
      : new SimpleField('SEQ figure \\* ARABIC', String(++_continuousFigure));
    return new Paragraph({
      style: 'FigureCaption',
      keepLines: true,
      keepNext: false,
      children: [
        new TextRun(prefix),
        sequence,
        new TextRun(' '),
        ...parseInlineRuns(text, {}, inlineOpts),
      ],
    });
  }

  /**
   * Table caption paragraph with Word SEQ field.
   * Auto-falls back to continuous if config.numberingMode === 'continuous' or _chapter === 0.
   */
  function tableCaption(text, { format, label = '表' } = {}) {
    let resolvedFormat = format || config.numberingMode || 'chapter';
    if (!['chapter', 'continuous'].includes(resolvedFormat)) {
      throw new Error('Table caption format must be chapter or continuous');
    }
    if (resolvedFormat === 'chapter' && _chapter === 0) {
      resolvedFormat = 'continuous';
    }
    const prefix = resolvedFormat === 'chapter' ? `${label} ${_chapter}-` : `${label} `;
    const sequence = resolvedFormat === 'chapter'
      ? new SimpleField(`SEQ table_c${_chapter} \\* ARABIC`, String(++_chapterTable))
      : new SimpleField('SEQ table \\* ARABIC', String(++_continuousTable));
    return new Paragraph({
      style: 'TableCaption',
      keepLines: true,
      keepNext: true,
      children: [
        new TextRun(prefix),
        sequence,
        new TextRun(' '),
        ...parseInlineRuns(text, {}, inlineOpts),
      ],
    });
  }

  /**
   * Embed an image scaled cleanly to maxWidthDxa (with optional caption below).
   * Returns an array of Paragraph(s).
   */
  function figure(imgPath, captionText = null, opts = {}) {
    const buf = fs.readFileSync(imgPath);
    const dim = imageSize(buf);
    const maxDxa = opts.maxWidthDxa || CONTENT_W;
    const maxPx = maxDxa / 15; // 1440 DXA = 96 px
    let wPx = dim.width || 600;
    let hPx = dim.height || 400;
    if (wPx > maxPx) {
      const ratio = maxPx / wPx;
      wPx = Math.round(maxPx);
      hPx = Math.round(hPx * ratio);
    }
    let imgType = (dim.type || path.extname(imgPath).slice(1)).toLowerCase();
    if (imgType === 'jpeg') imgType = 'jpg';

    const imgPara = new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: { firstLine: 0 },
      spacing: { before: 120, after: 60, line: 240, lineRule: LineRuleType.AUTO },
      keepNext: Boolean(captionText),
      children: [
        new ImageRun({
          data: buf,
          transformation: { width: wPx, height: hPx },
          type: imgType,
        }),
      ],
    });

    if (captionText) {
      return [imgPara, figCaption(captionText, opts)];
    }
    return [imgPara];
  }

  /**
   * Three-line academic table (三线表).
   * @param {string[]} headers
   * @param {Array<Array<string>>} rows
   * @param {number[]} [colWidths]
   * @param {{ tableWidth?: number, colAligns?: Array<'left'|'center'|'right'>|string, cellSize?: number, cellFont?: object }} [options]
   */
  function threeLineTable(headers, rows, colWidths, options = {}) {
    const n = headers.length;
    const tableWidth = options.tableWidth || CONTENT_W;

    if (!colWidths) {
      const w = Math.floor(tableWidth / n);
      colWidths = Array(n).fill(w);
      colWidths[n - 1] = tableWidth - w * (n - 1);
    }
    if (colWidths.length !== n) {
      throw new Error('colWidths length must match headers length');
    }

    const alignForCol = (idx) => {
      const raw = Array.isArray(options.colAligns) ? options.colAligns[idx] : options.colAligns;
      return normalizeAlignmentValue(raw, AlignmentType.CENTER);
    };

    const baseRunStyle = {};
    if (options.cellSize || config.sizes.tableCell !== config.sizes.body) {
      baseRunStyle.size = options.cellSize || config.sizes.tableCell;
    }
    if (options.cellFont) baseRunStyle.font = options.cellFont;

    const cellOf = (text, w, borders, align, bold = false) => {
      const cellRunStyle = bold ? { ...baseRunStyle, bold: true } : { ...baseRunStyle };
      const cellChildren = parseInlineRuns(String(text ?? ''), cellRunStyle, inlineOpts);
      return new TableCell({
        width: { size: w, type: WidthType.DXA },
        borders,
        shading: { fill: 'FFFFFF', type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        verticalAlign: VerticalAlign.CENTER,
        children: [
          new Paragraph({
            alignment: align,
            indent: { firstLine: 0 },
            spacing: { line: 240, lineRule: LineRuleType.AUTO },
            children: cellChildren,
          }),
        ],
      });
    };

    const headerRow = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: headers.map((h, i) =>
        cellOf(h, colWidths[i], { top: THICK, bottom: THIN, left: NONE, right: NONE }, alignForCol(i), true)
      ),
    });

    const bodyRows = rows.map((row, ri) => {
      const isLast = ri === rows.length - 1;
      return new TableRow({
        cantSplit: true,
        children: headers.map((_, i) =>
          cellOf(
            i < row.length ? row[i] : '',
            colWidths[i],
            { top: NONE, bottom: isLast ? THICK : NONE, left: NONE, right: NONE },
            alignForCol(i),
            false
          )
        ),
      });
    });

    return new Table({
      width: { size: tableWidth, type: WidthType.DXA },
      columnWidths: colWidths,
      borders: NO_TABLE_BORDERS,
      rows: [headerRow, ...bodyRows],
    });
  }

  /**
   * Block formula layout using symmetric 3-column borderless table.
   * Extracts \tag{...} automatically when number is omitted or 'auto'.
   * Supports number === 'auto' using SimpleField('SEQ equation \* ARABIC').
   * @param {string} latex
   * @param {number|string} [number]
   * @param {{ tableWidth?: number, macros?: object, unnumbered?: boolean }} [options]
   * @returns {Table}
   */
  function formula(latex, number, options = {}) {
    const tableWidth = options.tableWidth || CONTENT_W;
    const sideW = Math.min(992, Math.max(567, Math.round(tableWidth * 0.11)));
    const centerW = tableWidth - 2 * sideW;

    const { cleanLatex, tag } = extractEquationTag(latex);
    let resolvedNumber = number;
    if (resolvedNumber === undefined || resolvedNumber === null) {
      resolvedNumber = tag !== null ? tag : 'auto';
    } else if (resolvedNumber === 'auto' && tag !== null) {
      resolvedNumber = tag;
    }

    const leftCell = new TableCell({
      width: { size: sideW, type: WidthType.DXA },
      borders: NO_CELL_BORDERS,
      shading: { fill: 'FFFFFF', type: ShadingType.CLEAR },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ indent: { firstLine: 0 }, children: [] })],
    });

    const mathObj = latexToDocxMath(cleanLatex, {
      displayMode: true,
      macros: options.macros || config.macros,
    });

    const formulaCell = new TableCell({
      width: { size: centerW, type: WidthType.DXA },
      borders: NO_CELL_BORDERS,
      shading: { fill: 'FFFFFF', type: ShadingType.CLEAR },
      verticalAlign: VerticalAlign.CENTER,
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          indent: { firstLine: 0 },
          children: [mathObj],
        }),
      ],
    });

    let numChildren = [];
    if (!options.unnumbered && resolvedNumber !== false && resolvedNumber !== '') {
      if (resolvedNumber === 'auto') {
        if (config.equationNumbering === 'chapter' && _chapter > 0) {
          numChildren = [
            new TextRun(`(${_chapter}-`),
            new SimpleField(`SEQ equation_c${_chapter} \\* ARABIC`, String(++_chapterEq)),
            new TextRun(')'),
          ];
        } else {
          numChildren = [
            new TextRun('('),
            new SimpleField('SEQ equation \\* ARABIC', String(++_continuousEq)),
            new TextRun(')'),
          ];
        }
      } else {
        const s = String(resolvedNumber);
        if (/^\d+$/.test(s.trim())) {
          _continuousEq = Math.max(_continuousEq, Number(s.trim()));
        }
        const formatted = /^\(.*\)$/.test(s) ? s : `(${s})`;
        numChildren = [new TextRun(formatted)];
      }
    }

    const numberCell = new TableCell({
      width: { size: sideW, type: WidthType.DXA },
      borders: NO_CELL_BORDERS,
      shading: { fill: 'FFFFFF', type: ShadingType.CLEAR },
      verticalAlign: VerticalAlign.CENTER,
      children: [
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          indent: { firstLine: 0 },
          children: numChildren,
        }),
      ],
    });

    return new Table({
      width: { size: tableWidth, type: WidthType.DXA },
      columnWidths: [sideW, centerW, sideW],
      borders: NO_TABLE_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [leftCell, formulaCell, numberCell],
        }),
      ],
    });
  }

  /** Code block split into separate <w:p> paragraphs (never emits \n inside <w:t>) */
  function codeBlock(code, lang = '') {
    const lines = String(code ?? '').replace(/\r\n/g, '\n').split('\n');
    const codeFont = inlineOpts.codeFont;
    return lines.map((line, idx) =>
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { left: 360, firstLine: 0 },
        shading: { fill: 'F6F8FA', type: ShadingType.CLEAR },
        spacing: {
          before: idx === 0 ? 80 : 0,
          after: idx === lines.length - 1 ? 80 : 0,
          line: 240,
          lineRule: LineRuleType.AUTO,
        },
        keepLines: true,
        children: [new TextRun({ text: line.length ? line : ' ', font: codeFont, size: config.sizes.code })],
      })
    );
  }

  /** Reference entry (GB/T 7714-2015) */
  function ref(text, opts = {}) {
    const numbered = opts.numbered !== false;
    return new Paragraph({
      style: 'Reference',
      ...(numbered ? { numbering: { reference: 'references', level: 0 } } : {}),
      children: parseInlineRuns(text, opts.runStyle || {}, { ...inlineOpts, unicodeMath: opts.unicodeMath ?? false }),
    });
  }

  function blank() {
    return new Paragraph({ indent: { firstLine: 0 }, children: [] });
  }

  function pageBreak() {
    return new Paragraph({ indent: { firstLine: 0 }, children: [new PageBreak()] });
  }

  function toc(label = '目录') {
    return new TableOfContents(label, { hyperlink: true, headingStyleRange: '1-3' });
  }

  function columnSection(children, columnCount = 2, { columnSpace = 360, headers, footers } = {}) {
    if (!Array.isArray(children)) throw new TypeError('Section children must be an array');
    if (![1, 2].includes(columnCount)) throw new RangeError('Column count must be 1 or 2');
    if (!Number.isInteger(columnSpace) || columnSpace < 0 || columnSpace >= CONTENT_W) {
      throw new RangeError('Column spacing must be an integer from 0 to CONTENT_W - 1');
    }
    return {
      properties: {
        type: SectionType.CONTINUOUS,
        page: {
          size: { width: PAGE_W, height: PAGE_H },
          margin: MARGINS,
        },
        column: { count: columnCount, space: columnSpace, equalWidth: true },
      },
      headers,
      footers,
      children,
    };
  }

  /**
   * Build final Document after all children are created, computing dynamic numbering for _chapter count.
   */
  function buildDocument(childrenOrSections, docOptions = {}) {
    const numbering = buildNumberingConfig(Math.max(_chapter, 1));
    const defaultFooter = new Footer({
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          indent: { firstLine: 0 },
          children: [new TextRun({ children: [PageNumber.CURRENT] })],
        }),
      ],
    });

    let sections;
    if (docOptions.sections) {
      sections = docOptions.sections;
    } else if (Array.isArray(childrenOrSections) && childrenOrSections.length > 0 && childrenOrSections[0] && Array.isArray(childrenOrSections[0].children) && childrenOrSections[0].properties) {
      sections = childrenOrSections;
    } else {
      sections = [
        {
          properties: {
            page: {
              size: { width: PAGE_W, height: PAGE_H },
              margin: MARGINS,
            },
          },
          ...(docOptions.headers ? { headers: docOptions.headers } : {}),
          footers: docOptions.footers || { default: defaultFooter },
          children: childrenOrSections,
        },
      ];
    }

    return new Document({
      styles,
      numbering,
      features: { updateFields: config.updateFields !== false },
      sections,
    });
  }

  async function toBuffer(childrenOrSections, docOptions = {}) {
    const doc = buildDocument(childrenOrSections, docOptions);
    return Packer.toBuffer(doc);
  }

  return {
    config,
    PAGE_W,
    PAGE_H,
    MARGINS,
    CONTENT_W,
    STYLES: styles,
    resetCounters,
    getChapterCount,
    title,
    author,
    abstractTitle,
    keywords,
    body,
    bodyMulti,
    bullet,
    numberedItem,
    h1,
    h1Chinese,
    h1Plain,
    h2,
    h3,
    figCaption,
    tableCaption,
    figure,
    threeLineTable,
    formula,
    codeBlock,
    ref,
    blank,
    pageBreak,
    toc,
    columnSection,
    parseInlineRuns: (t, runStyle = {}, o = {}) => parseInlineRuns(t, runStyle, { ...inlineOpts, ...o }),
    tokenizeInline: (t, o = {}) => tokenizeInline(t, { ...inlineOpts, ...o }),
    buildNumberingConfig: (n) => buildNumberingConfig(n ?? Math.max(_chapter, 1)),
    buildDocument,
    toBuffer,
  };
}

// Default instance exports for backward compatibility
const _defaultBuilder = createDocBuilder();

module.exports = {
  createDocBuilder,
  DEFAULT_CONFIG,
  PRESETS,
  STYLES,
  buildStyles,
  buildNumberingConfig,
  tokenizeInline,
  parseInlineRuns,
  containsMath,
  containsCitation,
  unicodeToLatex,
  stripH1Number,
  stripH2Number,
  stripCaptionNumber,
  // Convenience top-level aliases
  THICK,
  THIN,
  NONE,
  PAGE_W: DEFAULT_CONFIG.page.width,
  PAGE_H: DEFAULT_CONFIG.page.height,
  MARGIN: DEFAULT_CONFIG.page.margins.left,
  CONTENT_W: _defaultBuilder.CONTENT_W,
  title: _defaultBuilder.title,
  author: _defaultBuilder.author,
  abstractTitle: _defaultBuilder.abstractTitle,
  keywords: _defaultBuilder.keywords,
  body: _defaultBuilder.body,
  bodyMulti: _defaultBuilder.bodyMulti,
  bullet: _defaultBuilder.bullet,
  numberedItem: _defaultBuilder.numberedItem,
  h1: _defaultBuilder.h1,
  h1Chinese: _defaultBuilder.h1Chinese,
  h1Plain: _defaultBuilder.h1Plain,
  h2: _defaultBuilder.h2,
  h3: _defaultBuilder.h3,
  figCaption: _defaultBuilder.figCaption,
  tableCaption: _defaultBuilder.tableCaption,
  figure: _defaultBuilder.figure,
  threeLineTable: _defaultBuilder.threeLineTable,
  formula: _defaultBuilder.formula,
  codeBlock: _defaultBuilder.codeBlock,
  ref: _defaultBuilder.ref,
  blank: _defaultBuilder.blank,
  pageBreak: _defaultBuilder.pageBreak,
  toc: _defaultBuilder.toc,
  columnSection: _defaultBuilder.columnSection,
};

// ─────────────────────────────────────────────────────────────────────────────
// Standalone CLI demo when invoked directly: node scripts/new_doc.js
// ─────────────────────────────────────────────────────────────────────────────

if (require.main === module) {
  const b = createDocBuilder();
  const CONTENT = [
    b.title('论文标题'),
    b.abstractTitle('摘要'),
    b.body('本文研究了强化学习中的Q-learning算法，分析了其收敛性和应用场景。'),
    b.keywords('关键词：', '强化学习；Q-learning；马尔可夫决策过程'),
    b.pageBreak(),
    b.h1Chinese('一、引言'),
    b.blank(),
    b.body('强化学习（Reinforcement Learning）是机器学习的一个重要分支。'),
    b.h2('研究背景'),
    b.blank(),
    b.body('近年来，深度强化学习取得了显著进展。[1][2]'),
    b.h3('研究现状'),
    b.blank(),
    b.body('目前已有多种经典算法被提出并验证，例如最优策略 $Q^*(s,a)$ 与蒙特·卡洛采样。'),
    b.blank(),
    b.body('Q-Learning 更新规则如下:'),
    b.blank(),
    b.formula('Q_n(x, a) = (1 - \\alpha_n) Q_{n-1}(x, a) + \\alpha_n [r_n + \\gamma V_{n-1}(y_n)]', 1),
    b.blank(),
    b.tableCaption('符号说明'),
    b.threeLineTable(
      ['符号 $S$', '说明'],
      [
        ['$S$', '状态空间，表示所有可能状态的集合'],
        ['$A$', '动作空间，表示所有可执行动作的集合'],
        ['Qₙ(x,a)', 'Q值函数，第n次迭代时状态x下动作a的价值'],
      ],
      [1800, 7270]
    ),
    b.blank(),
    b.h1Chinese('二、方法'),
    b.blank(),
    b.body('本文提出一种改进的 Q-learning 算法。'),
    b.pageBreak(),
    b.h1Plain('参考文献'),
    b.blank(),
    b.ref('Watkins C J C H, Dayan P. Q-learning[J]. Machine learning, 1992, 8(3): 279-292.'),
    b.ref('Sutton R S, Barto A G. Reinforcement Learning: An Introduction[M]. 2nd ed. Cambridge: MIT Press, 2018.'),
  ];

  const outPath = path.resolve(process.env.OUTPUT_PATH || 'output.docx');
  b.toBuffer(CONTENT)
    .then((buf) => {
      fs.writeFileSync(outPath, buf);
      console.log(`✓  Written: ${outPath}`);
    })
    .catch((err) => {
      console.error('Error building document:', err.message);
      process.exit(1);
    });
}
