#!/usr/bin/env node
/**
 * md2docx.mjs — AST-Driven Academic Markdown -> DOCX Converter
 *
 * Priority 1: --template <user.docx>   Clone template package, preserve front-matter/styles/sectPr,
 *                                      inject wml.xsd-compliant OOXML + OMML + DrawingML + cleanup media,
 *                                      and repack/validate via scripts/office/pack.py.
 * Priority 2: --config <spec.json>     Build via parametric createDocBuilder(spec).
 * Priority 3: Default fallback         Build via createDocBuilder() with GB/T 7714 defaults.
 *
 * Usage:
 *   node scripts/md2docx.mjs <input.md> <output.docx>
 *     [--template <user.docx>]
 *     [--config <spec.json>]
 *     [--anchor <text>]
 *     [--replace-between <start_text> <end_text>]
 *     [--toc auto|true|false]
 *     [--numbering auto|chapter|continuous]
 *     [--wide-figures]
 */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

import { unified } from 'unified';
import remarkParse from 'remark-parse';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';

const require = createRequire(import.meta.url);
const { XMLParser, XMLBuilder } = require('fast-xml-parser');
const { imageSize } = require('image-size');
const { extractEquationTag, latexToOmmlString } = require('./omml.js');
const {
  createDocBuilder,
  tokenizeInline,
  stripH1Number,
  stripH2Number,
  stripCaptionNumber,
} = require('./new_doc.js');

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const SKILL_ROOT = path.resolve(__dirname, '..');

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

const MEDIA_MIME_TYPES = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  tif: 'image/tiff',
  svg: 'image/svg+xml',
  wmf: 'image/x-wmf',
  emf: 'image/x-emf',
};

const xmlParser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  processEntities: false,
  allowBooleanAttributes: true,
});

const xmlBuilder = new XMLBuilder({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  processEntities: false,
  suppressBooleanAttributes: false,
});

// ─────────────────────────────────────────────────────────────────────────────
// CLI Argument Parsing
// ─────────────────────────────────────────────────────────────────────────────

function printHelp() {
  console.log(`Usage:
  node scripts/md2docx.mjs <input.md> <output.docx>
    [--template <user.docx>]
    [--config <spec.json>]
    [--anchor <text>]
    [--replace-between <start_text> <end_text>]
    [--toc auto|true|false]
    [--numbering auto|chapter|continuous]
    [--wide-figures]`);
}

function parseCliArgs(argv) {
  const opts = {
    input: null,
    output: null,
    template: null,
    config: null,
    anchor: null,
    replaceBetween: null,
    toc: 'auto',
    numbering: 'auto',
    wideFigures: false,
    help: false,
  };
  const positionals = [];

  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '-h' || a === '--help') {
      opts.help = true;
    } else if (a === '--template') {
      opts.template = argv[++i];
    } else if (a === '--config') {
      opts.config = argv[++i];
    } else if (a === '--anchor') {
      opts.anchor = argv[++i];
    } else if (a === '--replace-between') {
      const startText = argv[++i];
      const endText = argv[++i];
      if (!startText || !endText) {
        throw new Error('--replace-between requires two arguments: <start_text> <end_text>');
      }
      opts.replaceBetween = [startText, endText];
    } else if (a === '--toc') {
      const nxt = argv[i + 1];
      if (nxt && !nxt.startsWith('--') && ['auto', 'true', 'false'].includes(nxt.toLowerCase())) {
        opts.toc = nxt.toLowerCase();
        i++;
      } else {
        opts.toc = 'true';
      }
    } else if (a === '--numbering') {
      const val = (argv[++i] || '').toLowerCase();
      if (!['auto', 'chapter', 'continuous'].includes(val)) {
        throw new Error(`Invalid --numbering value "${val}". Expected auto|chapter|continuous.`);
      }
      opts.numbering = val;
    } else if (a === '--wide-figures') {
      opts.wideFigures = true;
    } else if (a.startsWith('-')) {
      throw new Error(`Unknown flag: ${a}`);
    } else {
      positionals.push(a);
    }
  }

  opts.input = positionals[0] || null;
  opts.output = positionals[1] || null;
  return opts;
}

// ─────────────────────────────────────────────────────────────────────────────
// Python Runner Detection (cross-platform python3/python/py vs uv run)
// ─────────────────────────────────────────────────────────────────────────────

let _cachedBasePython = null;
function getBasePythonCommand() {
  if (_cachedBasePython) return _cachedBasePython;
  const candidates = process.platform === 'win32'
    ? [
        { cmd: 'python', prefixArgs: [] },
        { cmd: 'py', prefixArgs: ['-3'] },
        { cmd: 'python3', prefixArgs: [] },
      ]
    : [
        { cmd: 'python3', prefixArgs: [] },
        { cmd: 'python', prefixArgs: [] },
      ];

  for (const cand of candidates) {
    try {
      execFileSync(
        cand.cmd,
        [...cand.prefixArgs, '-c', 'import sys; assert sys.version_info[0] == 3'],
        { stdio: 'ignore' }
      );
      _cachedBasePython = cand;
      return _cachedBasePython;
    } catch {
      // Try next candidate (rejects missing binaries, Python 2, and Windows Store alias stubs)
    }
  }
  throw new Error(
    'Python 3 executable not found on PATH. Install Python 3.10+ (or ensure python/py/python3 is on PATH).'
  );
}

let _cachedPythonRunner = null;
function getPythonRunner() {
  if (_cachedPythonRunner) return _cachedPythonRunner;
  const base = getBasePythonCommand();
  try {
    execFileSync(base.cmd, [...base.prefixArgs, '-c', 'import lxml, defusedxml'], {
      stdio: 'ignore',
    });
    _cachedPythonRunner = base;
    return _cachedPythonRunner;
  } catch {
    if (process.env.DOCX_DISABLE_UV !== '1') {
      try {
        execFileSync('uv', ['--version'], { stdio: 'ignore' });
        _cachedPythonRunner = {
          cmd: 'uv',
          prefixArgs: ['run', '--with', 'lxml', '--with', 'defusedxml', 'python'],
        };
        return _cachedPythonRunner;
      } catch {
        // uv not available; fall back to base Python (uses stdlib xml fallbacks)
      }
    }
    _cachedPythonRunner = base;
    return _cachedPythonRunner;
  }
}

function runPythonScript(scriptRelPath, args, { needLxml = true } = {}) {
  const scriptPath = path.join(SKILL_ROOT, scriptRelPath);
  const runner = needLxml ? getPythonRunner() : getBasePythonCommand();
  return execFileSync(runner.cmd, [...runner.prefixArgs, scriptPath, ...args], {
    encoding: 'utf8',
    maxBuffer: 50 * 1024 * 1024,
    env: {
      ...process.env,
      PYTHONUTF8: '1',
      PYTHONIOENCODING: 'utf-8',
    },
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// Step A: Academic Markdown AST Normalization
// ─────────────────────────────────────────────────────────────────────────────

function mdastPhrasingToInlineText(node) {
  if (!node) return '';
  if (Array.isArray(node)) return node.map(mdastPhrasingToInlineText).join('');
  switch (node.type) {
    case 'text':
      return node.value || '';
    case 'inlineMath':
      return `$${node.value || ''}$`;
    case 'inlineCode':
      return `\`${node.value || ''}\``;
    case 'strong':
      return `**${mdastPhrasingToInlineText(node.children)}**`;
    case 'emphasis':
      return `*${mdastPhrasingToInlineText(node.children)}*`;
    case 'delete':
      return mdastPhrasingToInlineText(node.children);
    case 'link':
      return `[${mdastPhrasingToInlineText(node.children)}](${node.url || ''})`;
    case 'break':
      return ' ';
    case 'image':
      return node.alt ? `![${node.alt}](${node.url})` : '';
    case 'html':
      return String(node.value || '').replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, '');
    default:
      return node.children ? mdastPhrasingToInlineText(node.children) : (node.value || '');
  }
}

function decodeBasicHtmlEntities(s) {
  return String(s ?? '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function htmlCellToInlineText(innerHtml) {
  // Protect $...$ raw math before normalizing HTML tags inside <td>/<th>
  const mathTokens = [];
  const masked = String(innerHtml ?? '').replace(/\$([^$\n]+)\$/g, (_, m) => {
    const idx = mathTokens.length;
    mathTokens.push(`$${m}$`);
    return `\uE000MATH${idx}\uE001`;
  });

  let txt = masked
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<(?:b|strong)\b[^>]*>([\s\S]*?)<\/(?:b|strong)>/gi, '**$1**')
    .replace(/<(?:i|em)\b[^>]*>([\s\S]*?)<\/(?:i|em)>/gi, '*$1*')
    .replace(/<code\b[^>]*>([\s\S]*?)<\/code>/gi, '`$1`')
    .replace(/<[^>]+>/g, '');

  txt = decodeBasicHtmlEntities(txt).replace(/\s+/g, ' ').trim();
  return txt.replace(/\uE000MATH(\d+)\uE001/g, (_, idx) => mathTokens[Number(idx)]);
}

/**
 * Parse raw HTML <table>...</table> (MinerU/Mathpix OCR tables) into { headers, rows }.
 * Safe even when math inside <td> contains unescaped < or > (e.g. $r < R$).
 */
function parseHtmlTableBlock(htmlStr) {
  const s = String(htmlStr ?? '').trim();
  if (!/<table\b/i.test(s)) return null;

  const trMatches = [...s.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)];
  if (trMatches.length === 0) return null;

  const parsedRows = [];
  let hasExplicitTh = false;

  for (const trMatch of trMatches) {
    const trBody = trMatch[1];
    const cellMatches = [...trBody.matchAll(/<(t[dh])\b[^>]*>([\s\S]*?)<\/\1>/gi)];
    if (cellMatches.length === 0) continue;
    if (cellMatches.some((c) => c[1].toLowerCase() === 'th')) hasExplicitTh = true;
    parsedRows.push(cellMatches.map((c) => htmlCellToInlineText(c[2])));
  }

  if (parsedRows.length === 0) return null;
  const colCount = Math.max(...parsedRows.map((r) => r.length));
  const padded = parsedRows.map((r) => {
    const row = r.slice();
    while (row.length < colCount) row.push('');
    return row;
  });

  if (padded.length === 1 && !hasExplicitTh) {
    return { headers: padded[0], rows: [] };
  }
  return { headers: padded[0], rows: padded.slice(1) };
}

const TOC_HEADING_RE = /^(?:目\s*录|Contents|Table\s+of\s+Contents)\s*[:：]?\s*$/i;
const TOC_LINE_RE = /(?:\s+\.?\.?\s*\d+\s*$)|^(?:[一二三四五六七八九十]+、|\d+(?:\.\d+)*\s+|参考文献|附录)/;
const ABSTRACT_HEADING_RE = /^(?:摘\s*要|Abstract)\s*[:：]?\s*$/i;
const KEYWORDS_PARA_RE = /^(?:关键词|Key\s*words?)\s*[:：]\s*(.*)$/i;
const REF_HEADING_RE = /^(?:参考文献|References?|致\s*谢|Acknowledgments?|附\s*录.*)$/i;
const CHINESE_H1_RE = /^(?:[一二三四五六七八九十百]+)[、．.]/;
const DECIMAL_H1_RE = /^\d+(?:[、．.]\s*|\s+)/;
const TABLE_CAPTION_RE = /^(?:表|Table)\s*\d*(?:[-–—.]\d+)*(?:\s+|$)/i;
const FIG_CAPTION_RE = /^(?:图|Figure|Fig\.)\s*\d*(?:[-–—.]\d+)*(?:\s+|$)/i;

function isSingleImageParagraph(node) {
  if (!node || node.type !== 'paragraph' || !Array.isArray(node.children)) return null;
  const meaningful = node.children.filter(
    (c) => !(c.type === 'text' && !(c.value || '').trim())
  );
  if (meaningful.length === 1 && meaningful[0].type === 'image') {
    return meaningful[0];
  }
  return null;
}

function isBlankFilenameAlt(alt) {
  if (!alt) return true;
  const trimmed = alt.replace(/\[wide\]/gi, '').trim();
  if (!trimmed) return true;
  return /^\d+(?:\.[a-z]{2,5})?$/i.test(trimmed);
}

/**
 * Parse academic Markdown into normalized structural blocks.
 */
function parseAcademicMarkdown(mdText, mdFilePath, cliOpts = {}) {
  const tree = unified()
    .use(remarkParse)
    .use(remarkGfm)
    .use(remarkMath)
    .parse(mdText);

  const rawNodes = tree.children || [];
  const sourceLines = mdText.split(/\r?\n/);
  const baseDir = path.dirname(path.resolve(mdFilePath));

  // Determine heading depth shift:
  // If there is exactly one depth=1 non-TOC heading and depth>=2 headings exist,
  // treat depth=1 as Document Title and depth=2 as H1.
  const nonTocH1s = rawNodes.filter(
    (n) => n.type === 'heading' && n.depth === 1 && !TOC_HEADING_RE.test(mdastPhrasingToInlineText(n.children).trim())
  );
  const hasDepth2 = rawNodes.some((n) => n.type === 'heading' && n.depth === 2);
  let headingShift = 0;
  if (nonTocH1s.length === 1 && hasDepth2) {
    const onlyH1Text = mdastPhrasingToInlineText(nonTocH1s[0].children).trim();
    if (!CHINESE_H1_RE.test(onlyH1Text) && !DECIMAL_H1_RE.test(onlyH1Text) && !REF_HEADING_RE.test(onlyH1Text)) {
      headingShift = 1;
    }
  }

  const blocks = [];
  let sawManualToc = false;
  let tocInsertIndex = -1;
  let inAbstract = false;
  let inReferences = false;
  let justSawTitle = false;

  for (let i = 0; i < rawNodes.length; i++) {
    const node = rawNodes[i];

    // 1. Strip manual TOC section (## 目录 + static TOC paragraphs)
    if (node.type === 'heading') {
      const hText = mdastPhrasingToInlineText(node.children).trim();
      if (TOC_HEADING_RE.test(hText)) {
        sawManualToc = true;
        while (i + 1 < rawNodes.length) {
          const nxt = rawNodes[i + 1];
          if (nxt.type === 'heading' || nxt.type === 'thematicBreak') break;
          if (nxt.type === 'list') {
            i++;
            continue;
          }
          if (nxt.type === 'paragraph') {
            const pTxt = mdastPhrasingToInlineText(nxt.children).trim();
            if (!pTxt || TOC_LINE_RE.test(pTxt) || /\d+\s*$/.test(pTxt)) {
              i++;
              continue;
            }
          }
          break;
        }
        continue;
      }
    }

    // 2. Document Title (depth 1 when headingShift === 1)
    if (node.type === 'heading' && headingShift === 1 && node.depth === 1) {
      const titleText = mdastPhrasingToInlineText(node.children).trim();
      blocks.push({ type: 'title', text: titleText });
      justSawTitle = true;
      inAbstract = false;
      inReferences = false;
      continue;
    }

    // 3. Author heuristic right after # Title (e.g. ## xxx(name))
    if (justSawTitle && node.type === 'heading' && node.depth === 2) {
      const cand = mdastPhrasingToInlineText(node.children).trim();
      if (
        cand.length <= 80 &&
        !ABSTRACT_HEADING_RE.test(cand) &&
        !CHINESE_H1_RE.test(cand) &&
        !DECIMAL_H1_RE.test(cand) &&
        !REF_HEADING_RE.test(cand)
      ) {
        blocks.push({ type: 'author', text: cand });
        justSawTitle = false;
        continue;
      }
    }
    justSawTitle = false;

    // 4. Headings (shifted to logical level 1, 2, 3)
    if (node.type === 'heading') {
      const rawText = mdastPhrasingToInlineText(node.children).trim();
      const level = Math.max(1, node.depth - headingShift);

      if (level === 1 && ABSTRACT_HEADING_RE.test(rawText)) {
        blocks.push({ type: 'abstract_heading', text: rawText.replace(/[:：]\s*$/, '') || '摘要' });
        inAbstract = true;
        inReferences = false;
        continue;
      }

      if (level === 1 && REF_HEADING_RE.test(rawText)) {
        inAbstract = false;
        inReferences = /^参考文献|References?/i.test(rawText);
        // Optional pageBreak before References if previous block wasn't pageBreak
        if (blocks.length > 0 && blocks[blocks.length - 1].type !== 'pageBreak') {
          blocks.push({ type: 'pageBreak' });
        }
        blocks.push({ type: 'h1_plain', text: rawText, rawText });
        continue;
      }

      inAbstract = false;
      inReferences = false;

      if (level === 1) {
        if (CHINESE_H1_RE.test(rawText)) {
          blocks.push({ type: 'h1_chinese', text: rawText, rawText });
        } else {
          blocks.push({ type: 'h1', text: stripH1Number(rawText), rawText });
        }
      } else if (level === 2) {
        blocks.push({ type: 'h2', text: stripH2Number(rawText), rawText });
      } else {
        blocks.push({ type: 'h3', text: stripH2Number(rawText), rawText });
      }
      continue;
    }

    // 5. Keywords inside/ending Abstract
    if (node.type === 'paragraph') {
      const pTxt = mdastPhrasingToInlineText(node.children).trim();
      if (!pTxt) continue;

      const kwMatch = pTxt.match(KEYWORDS_PARA_RE);
      if (kwMatch && (inAbstract || blocks.some((b) => b.type === 'abstract_heading'))) {
        inAbstract = false;
        blocks.push({
          type: 'keywords',
          label: pTxt.slice(0, pTxt.length - kwMatch[1].length),
          items: kwMatch[1].trim(),
        });
        blocks.push({ type: 'pageBreak' });
        tocInsertIndex = blocks.length;
        continue;
      }

      if (inAbstract) {
        blocks.push({ type: 'abstract_body', text: pTxt });
        continue;
      }

      // 6. References paragraph entries
      if (inReferences) {
        const stripped = pTxt.replace(/^\[\d+\]\s*/, '');
        blocks.push({ type: 'reference', text: stripped, rawText: pTxt });
        continue;
      }

      // 7. Image paragraph + optional caption lookahead
      const imgNode = isSingleImageParagraph(node);
      if (imgNode) {
        const rawAlt = imgNode.alt || '';
        const wide = Boolean(cliOpts.wideFigures || /\[wide\]/i.test(rawAlt));
        let caption = null;
        let rawCaption = null;

        const nxt = rawNodes[i + 1];
        if (nxt && nxt.type === 'paragraph') {
          const nxtTxt = mdastPhrasingToInlineText(nxt.children).trim();
          if (FIG_CAPTION_RE.test(nxtTxt)) {
            rawCaption = nxtTxt;
            caption = stripCaptionNumber(nxtTxt);
            i++; // consume caption paragraph
          }
        }
        if (caption === null && !isBlankFilenameAlt(rawAlt)) {
          caption = rawAlt.replace(/\[wide\]/gi, '').trim();
        }

        const resolvedImg = path.resolve(baseDir, decodeURIComponent(imgNode.url || ''));
        blocks.push({
          type: 'figure',
          path: resolvedImg,
          rawUrl: imgNode.url || '',
          caption,
          rawCaption,
          wide,
        });
        continue;
      }

      // 8. Table caption lookahead when followed by GFM table or HTML <table>
      const nxt = rawNodes[i + 1];
      const nextIsTable =
        nxt &&
        (nxt.type === 'table' || (nxt.type === 'html' && /<table\b/i.test(nxt.value || '')));
      if (nextIsTable && TABLE_CAPTION_RE.test(pTxt)) {
        blocks.push({
          type: 'table_caption',
          text: stripCaptionNumber(pTxt),
          rawText: pTxt,
        });
        continue;
      }

      // Normal body paragraph
      blocks.push({ type: 'body', text: pTxt });
      continue;
    }

    // 9. Block math $$...$$
    if (node.type === 'math') {
      const { cleanLatex, tag } = extractEquationTag(node.value || '');
      blocks.push({ type: 'formula', latex: cleanLatex, tag });
      continue;
    }

    // 10. GFM Markdown table
    if (node.type === 'table') {
      const rows = (node.children || []).map((tr) =>
        (tr.children || []).map((td) => mdastPhrasingToInlineText(td.children).trim())
      );
      if (rows.length > 0) {
        blocks.push({
          type: 'table',
          headers: rows[0],
          rows: rows.slice(1),
          aligns: node.align || [],
        });
      }
      continue;
    }

    // 11. HTML block (MinerU/Mathpix <table>...</table>)
    if (node.type === 'html') {
      const parsedTbl = parseHtmlTableBlock(node.value);
      if (parsedTbl) {
        blocks.push({
          type: 'table',
          headers: parsedTbl.headers,
          rows: parsedTbl.rows,
          aligns: [],
        });
      }
      continue;
    }

    // 12. Lists
    if (node.type === 'list') {
      const flattenList = (listNode, depth = 0) => {
        for (const item of listNode.children || []) {
          const itemChildren = item.children || [];
          const textParts = [];
          for (const ch of itemChildren) {
            if (ch.type === 'list') {
              if (textParts.length > 0) {
                const txt = textParts.join(' ').trim();
                if (inReferences && depth === 0) {
                  blocks.push({ type: 'reference', text: txt.replace(/^\[\d+\]\s*/, ''), rawText: txt });
                } else {
                  blocks.push({ type: 'list_item', ordered: Boolean(listNode.ordered), text: txt, level: depth });
                }
                textParts.length = 0;
              }
              flattenList(ch, depth + 1);
            } else {
              textParts.push(mdastPhrasingToInlineText(ch.children || ch).trim());
            }
          }
          if (textParts.length > 0) {
            const txt = textParts.join(' ').trim();
            if (txt) {
              if (inReferences && depth === 0) {
                blocks.push({ type: 'reference', text: txt.replace(/^\[\d+\]\s*/, ''), rawText: txt });
              } else {
                blocks.push({ type: 'list_item', ordered: Boolean(listNode.ordered), text: txt, level: depth });
              }
            }
          }
        }
      };
      flattenList(node, 0);
      continue;
    }

    // 13. Code blocks (distinguish indented MinerU pseudocode with $...$ from real code blocks)
    if (node.type === 'code') {
      const startLine = node.position?.start?.line ? sourceLines[node.position.start.line - 1] || '' : '';
      const isFenced = Boolean(node.lang) || /^\s*(?:```|~~~)/.test(startLine);
      if (!isFenced && /\$[^$\n]+\$/.test(node.value || '')) {
        for (const rawLine of String(node.value || '').split(/\r?\n/)) {
          const trimmed = rawLine.trim();
          if (!trimmed) continue;
          const leadingTabs = (rawLine.match(/^(\t+)/) || ['', ''])[1].length;
          blocks.push({ type: 'indented_body', text: trimmed, indentLevel: leadingTabs });
        }
      } else {
        blocks.push({ type: 'code_block', code: node.value || '', lang: node.lang || '' });
      }
      continue;
    }

    // 14. Blockquote
    if (node.type === 'blockquote') {
      for (const ch of node.children || []) {
        const txt = mdastPhrasingToInlineText(ch.children || ch).trim();
        if (txt) blocks.push({ type: 'blockquote', text: txt });
      }
      continue;
    }

    // 15. thematicBreak (---) -> skip decorative horizontal rules
  }

  // Mark intermediate lines of split multi-line display equations as unnumbered
  const CONTINUATION_START_RE = /^(?:=|\+|-|\\times|\\cdot|\\leq|\\le|\\geq|\\ge|\\approx|\\equiv|\\sim|\\to|\\rightarrow|\\Rightarrow)/;
  for (let bi = 0; bi + 1 < blocks.length; bi++) {
    if (
      blocks[bi].type === 'formula' &&
      blocks[bi + 1].type === 'formula' &&
      blocks[bi].tag === null &&
      CONTINUATION_START_RE.test(String(blocks[bi + 1].latex || '').trim())
    ) {
      blocks[bi].unnumbered = true;
    }
  }

  // Decide TOC insertion
  const wantToc = cliOpts.toc === 'true' || (cliOpts.toc === 'auto' && sawManualToc);

  return {
    blocks,
    sawManualToc,
    wantToc,
    tocInsertIndex: tocInsertIndex !== -1 ? tocInsertIndex : 0,
    hasFrontMatterContent: blocks.some((b) =>
      ['title', 'author', 'abstract_heading', 'abstract_body', 'keywords'].includes(b.type)
    ),
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// XML Tree & Serialization Helpers for Step B (--template)
// ─────────────────────────────────────────────────────────────────────────────

function escapeXmlText(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escapeXmlAttr(s) {
  return escapeXmlText(s).replace(/"/g, '&quot;');
}

function tagNameOf(node) {
  if (!node || typeof node !== 'object') return null;
  for (const k of Object.keys(node)) {
    if (k !== ':@' && k !== '#text') return k;
  }
  return null;
}

function childrenOf(node) {
  const t = tagNameOf(node);
  if (!t || !Array.isArray(node[t])) return [];
  return node[t].filter((c) => tagNameOf(c) !== null || (typeof c['#text'] === 'string' && c['#text'].trim() !== ''));
}

function collectPlainTextFromXmlNode(node) {
  if (!node || typeof node !== 'object') return '';
  if (typeof node['#text'] === 'string') return node['#text'];
  const t = tagNameOf(node);
  if (t === 'w:tab') return '\t';
  if (t === 'w:br' || t === 'w:cr') return '\n';
  return childrenOf(node).map(collectPlainTextFromXmlNode).join('');
}

const P_PR_ORDER = [
  'w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr',
  'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd',
  'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct',
  'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd',
  'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents',
  'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment',
  'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr',
];

const R_PR_ORDER = [
  'w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps',
  'w:strike', 'w:dstrike', 'w:outline', 'w:shadow', 'w:emboss', 'w:imprint',
  'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing',
  'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u',
  'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs',
  'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath',
];

const SECT_PR_ORDER = [
  'w:headerReference', 'w:footerReference',
  'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc',
  'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign',
  'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter',
  'w:docGrid', 'w:printerSettings', 'w:sectPrChange',
];

const SETTINGS_ORDER = [
  'w:writeProtection', 'w:view', 'w:zoom', 'w:removePersonalInformation',
  'w:removeDateAndTime', 'w:doNotDisplayPageBoundaries', 'w:displayBackgroundShape',
  'w:printPostScriptOverText', 'w:printFractionalCharacterWidth', 'w:printFormsData',
  'w:embedTrueTypeFonts', 'w:embedSystemFonts', 'w:saveSubsetFonts', 'w:saveFormsData',
  'w:mirrorMargins', 'w:alignBordersAndEdges', 'w:bordersDoNotSurroundHeader',
  'w:bordersDoNotSurroundFooter', 'w:gutterAtTop', 'w:hideSpellingErrors',
  'w:hideGrammaticalErrors', 'w:activeWritingStyle', 'w:proofState', 'w:formsDesign',
  'w:attachedTemplate', 'w:linkStyles', 'w:stylePaneFormatFilter', 'w:stylePaneSortMethod',
  'w:documentType', 'w:mailMerge', 'w:revisionView', 'w:trackRevisions',
  'w:doNotTrackMoves', 'w:doNotTrackFormatting', 'w:documentProtection',
  'w:autoFormatOverride', 'w:styleLockTheme', 'w:styleLockQFSet', 'w:defaultTabStop',
  'w:autoHyphenation', 'w:consecutiveHyphenLimit', 'w:hyphenationZone',
  'w:doNotHyphenateCaps', 'w:showEnvelope', 'w:summaryLength', 'w:clickAndTypeStyle',
  'w:defaultTableStyle', 'w:evenAndOddHeaders', 'w:bookFoldRevPrinting',
  'w:bookFoldPrinting', 'w:bookFoldPrintingSheets', 'w:drawingGridHorizontalSpacing',
  'w:drawingGridVerticalSpacing', 'w:displayHorizontalDrawingGridEvery',
  'w:displayVerticalDrawingGridEvery', 'w:doNotUseMarginsForDrawingGridOrigin',
  'w:drawingGridHorizontalOrigin', 'w:drawingGridVerticalOrigin', 'w:doNotShadeFormData',
  'w:noPunctuationKerning', 'w:characterSpacingControl', 'w:printTwoOnOne',
  'w:strictFirstAndLastChars', 'w:noLineBreaksAfter', 'w:noLineBreaksBefore',
  'w:savePreviewPicture', 'w:doNotValidateAgainstSchema', 'w:saveInvalidXml',
  'w:ignoreMixedContent', 'w:alwaysShowPlaceholderText', 'w:doNotDemarcateInvalidXml',
  'w:saveXmlDataOnly', 'w:useXSLTWhenSaving', 'w:saveThroughXslt', 'w:showXMLTags',
  'w:alwaysMergeEmptyNamespace', 'w:updateFields', 'w:hdrShapeDefaults',
  'w:footnotePr', 'w:endnotePr', 'w:compat', 'w:docVars', 'w:rsids',
  'm:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping',
  'w:doNotIncludeSubdocsInStats', 'w:doNotAutoCompressPictures', 'w:forceUpgrade',
  'w:captions', 'w:readModeInkLockDown', 'w:smartTagType', 'sl:schemaLibrary',
  'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator',
];

function parseInnerPropChildren(propXml, rootTag) {
  if (!propXml) return [];
  try {
    const ast = xmlParser.parse(propXml);
    const root = ast.find((n) => tagNameOf(n) === rootTag);
    return root ? childrenOf(root) : [];
  } catch {
    return [];
  }
}

function serializeNodes(nodes) {
  return xmlBuilder.build(nodes);
}

function sortBySchemaOrder(nodes, orderList) {
  return [...nodes].sort((a, b) => {
    const ta = tagNameOf(a) || '';
    const tb = tagNameOf(b) || '';
    const ia = orderList.indexOf(ta);
    const ib = orderList.indexOf(tb);
    const oa = ia === -1 ? orderList.length : ia;
    const ob = ib === -1 ? orderList.length : ib;
    return oa - ob;
  });
}

function buildOrderedPPrXml(roleEntry, overrides = {}) {
  const elems = [];
  const pushOrReplace = (tag, node) => {
    const idx = elems.findIndex((e) => tagNameOf(e) === tag);
    if (idx !== -1) elems.splice(idx, 1);
    if (node) elems.push(node);
  };

  // Clone sample_pPr_xml when direct-formatted OR to retain numPr/style alignment
  if (roleEntry?.sample_pPr_xml) {
    const sampled = parseInnerPropChildren(roleEntry.sample_pPr_xml, 'w:pPr');
    for (const el of sampled) {
      const t = tagNameOf(el);
      if (!t || t === 'w:sectPr') continue;
      if (roleEntry.is_direct_formatted || t === 'w:numPr' || t === 'w:ind') {
        pushOrReplace(t, el);
      }
    }
  }

  if (roleEntry?.style_id && !overrides.ignoreStyle) {
    pushOrReplace('w:pStyle', { 'w:pStyle': [], ':@': { '@_w:val': roleEntry.style_id } });
  }

  if (overrides.suppressNumPr) {
    pushOrReplace('w:numPr', {
      'w:numPr': [
        { 'w:ilvl': [], ':@': { '@_w:val': '0' } },
        { 'w:numId': [], ':@': { '@_w:val': '0' } },
      ],
    });
  } else if (overrides.numPrXml) {
    const np = parseInnerPropChildren(`<wrap>${overrides.numPrXml}</wrap>`, 'wrap');
    if (np.length) pushOrReplace('w:numPr', np[0]);
  }

  if (overrides.keepNext) pushOrReplace('w:keepNext', { 'w:keepNext': [] });
  if (overrides.keepLines) pushOrReplace('w:keepLines', { 'w:keepLines': [] });
  if (overrides.jc) pushOrReplace('w:jc', { 'w:jc': [], ':@': { '@_w:val': overrides.jc } });
  if (overrides.indAttrs) pushOrReplace('w:ind', { 'w:ind': [], ':@': overrides.indAttrs });
  if (overrides.spacingAttrs) pushOrReplace('w:spacing', { 'w:spacing': [], ':@': overrides.spacingAttrs });
  if (overrides.shdAttrs) pushOrReplace('w:shd', { 'w:shd': [], ':@': overrides.shdAttrs });
  if (overrides.pBdrXml) {
    const pb = parseInnerPropChildren(`<wrap>${overrides.pBdrXml}</wrap>`, 'wrap');
    if (pb.length) pushOrReplace('w:pBdr', pb[0]);
  }
  if (overrides.sectPrNode) pushOrReplace('w:sectPr', overrides.sectPrNode);

  if (elems.length === 0) return '';
  const sorted = sortBySchemaOrder(elems, P_PR_ORDER);
  return serializeNodes([{ 'w:pPr': sorted }]);
}

function buildOrderedRPrXml(baseRPrXml, flags = {}) {
  const elems = [];
  const pushOrReplace = (tag, node) => {
    const idx = elems.findIndex((e) => tagNameOf(e) === tag);
    if (idx !== -1) elems.splice(idx, 1);
    if (node) elems.push(node);
  };

  if (baseRPrXml) {
    for (const el of parseInnerPropChildren(baseRPrXml, 'w:rPr')) {
      const t = tagNameOf(el);
      if (t) pushOrReplace(t, el);
    }
  }

  if (flags.bold === true) {
    pushOrReplace('w:b', { 'w:b': [] });
    pushOrReplace('w:bCs', { 'w:bCs': [] });
  } else if (flags.bold === false) {
    pushOrReplace('w:b', null);
    pushOrReplace('w:bCs', null);
  }
  if (flags.italic) {
    pushOrReplace('w:i', { 'w:i': [] });
    pushOrReplace('w:iCs', { 'w:iCs': [] });
  }
  if (flags.superScript) {
    pushOrReplace('w:vertAlign', { 'w:vertAlign': [], ':@': { '@_w:val': 'superscript' } });
  }
  if (flags.code) {
    pushOrReplace('w:rFonts', {
      'w:rFonts': [],
      ':@': { '@_w:ascii': 'Consolas', '@_w:hAnsi': 'Consolas', '@_w:eastAsia': 'SimSun' },
    });
  }
  if (flags.sizeHalfPt) {
    const v = String(flags.sizeHalfPt);
    pushOrReplace('w:sz', { 'w:sz': [], ':@': { '@_w:val': v } });
    pushOrReplace('w:szCs', { 'w:szCs': [], ':@': { '@_w:val': v } });
  }
  if (flags.fontAscii || flags.fontEastAsia) {
    const existing = elems.find((e) => tagNameOf(e) === 'w:rFonts');
    const curAttrs = existing?.[':@'] || {};
    const nextAttrs = { ...curAttrs };
    if (flags.fontAscii) {
      nextAttrs['@_w:ascii'] = flags.fontAscii;
      nextAttrs['@_w:hAnsi'] = flags.fontAscii;
    }
    if (flags.fontEastAsia) {
      nextAttrs['@_w:eastAsia'] = flags.fontEastAsia;
    }
    pushOrReplace('w:rFonts', { 'w:rFonts': [], ':@': nextAttrs });
  }

  if (elems.length === 0) return '';
  const sorted = sortBySchemaOrder(elems, R_PR_ORDER);
  return serializeNodes([{ 'w:rPr': sorted }]);
}

function makeContinuousSectPrNode(baseSectPrXml, columnCount, colSpaceDxa = 360) {
  let children = [];
  if (baseSectPrXml) {
    try {
      const parsed = xmlParser.parse(baseSectPrXml);
      const root = parsed.find((n) => tagNameOf(n) === 'w:sectPr');
      if (root) children = childrenOf(root);
    } catch {
      children = [];
    }
  }
  // Strip headerReference/footerReference on intermediate continuous section breaks so main trailing sectPr owns them cleanly
  children = children.filter((c) => !['w:headerReference', 'w:footerReference', 'w:type', 'w:cols', 'w:sectPrChange'].includes(tagNameOf(c)));
  children.push({ 'w:type': [], ':@': { '@_w:val': 'continuous' } });

  if (columnCount === 1) {
    children.push({ 'w:cols': [], ':@': { '@_w:num': '1', '@_w:space': '0' } });
  } else {
    children.push({
      'w:cols': [],
      ':@': { '@_w:num': String(columnCount), '@_w:space': String(colSpaceDxa), '@_w:equalWidth': '1' },
    });
  }

  return { 'w:sectPr': sortBySchemaOrder(children, SECT_PR_ORDER) };
}

function renderInlineXml(text, baseRPrXml, flags = {}, inlineOpts = {}) {
  const tokens = tokenizeInline(text, inlineOpts);
  if (tokens.length === 0) {
    const rPr = buildOrderedRPrXml(baseRPrXml, flags);
    return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>`;
  }

  return tokens
    .map((tok) => {
      if (tok.type === 'math') {
        try {
          return latexToOmmlString(tok.latex, { displayMode: false, macros: inlineOpts.macros });
        } catch {
          const rPr = buildOrderedRPrXml(baseRPrXml, flags);
          return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(tok.raw || tok.latex)}</w:t></w:r>`;
        }
      }
      const mergedFlags = { ...flags };
      if (tok.bold) mergedFlags.bold = true;
      if (tok.italic) mergedFlags.italic = true;
      if (tok.superScript) mergedFlags.superScript = true;
      if (tok.code) mergedFlags.code = true;
      const rPr = buildOrderedRPrXml(baseRPrXml, mergedFlags);
      // Never emit raw \n inside <w:t>
      const safeText = String(tok.text ?? '').replace(/\r?\n/g, ' ');
      return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(safeText)}</w:t></w:r>`;
    })
    .join('');
}

function hasNumPrInRole(profile, role) {
  const r = profile.role_map?.[role];
  if (!r) return false;
  if (r.sample_pPr_xml && /<w:numPr\b/.test(r.sample_pPr_xml)) return true;
  if (r.style_id && Array.isArray(profile.styles)) {
    const st = profile.styles.find((s) => s.style_id === r.style_id);
    if (st && st.num_id !== null && st.num_id !== undefined) return true;
  }
  return false;
}

// ─────────────────────────────────────────────────────────────────────────────
// Step B: Package-Cloning Template Injector
// ─────────────────────────────────────────────────────────────────────────────

function runTemplateInjection(parsedDoc, templatePath, outputPath, cliOpts) {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'md2docx-'));
  try {
    const copyPath = path.join(tmpDir, 'template.docx');
    const unpackedDir = path.join(tmpDir, 'unpacked');

    const profileJson = runPythonScript(
      'scripts/inspect_template.py',
      [templatePath, '--convert-docx', copyPath, '--json', '-'],
      { needLxml: false }
    );
    const profile = JSON.parse(profileJson);

    runPythonScript(
      'scripts/office/unpack.py',
      [copyPath, unpackedDir, '--merge-runs', 'false', '--simplify-redlines', 'false'],
      { needLxml: true }
    );

    const docXmlPath = path.join(unpackedDir, 'word', 'document.xml');
    const relsPath = path.join(unpackedDir, 'word', '_rels', 'document.xml.rels');
    const contentTypesPath = path.join(unpackedDir, '[Content_Types].xml');
    const settingsPath = path.join(unpackedDir, 'word', 'settings.xml');

    const docXmlStr = fs.readFileSync(docXmlPath, 'utf8');
    const docAst = xmlParser.parse(docXmlStr);
    const docRoot = docAst.find((n) => tagNameOf(n) === 'w:document');
    if (!docRoot) throw new Error('Invalid template: missing <w:document> root');

    // Ensure required OOXML namespace declarations exist on <w:document>
    docRoot[':@'] = {
      ...(docRoot[':@'] || {}),
      '@_xmlns:w': docRoot[':@']?.['@_xmlns:w'] || W_NS,
      '@_xmlns:r': docRoot[':@']?.['@_xmlns:r'] || R_NS,
      '@_xmlns:m': docRoot[':@']?.['@_xmlns:m'] || M_NS,
      '@_xmlns:wp': docRoot[':@']?.['@_xmlns:wp'] || WP_NS,
      '@_xmlns:a': docRoot[':@']?.['@_xmlns:a'] || A_NS,
      '@_xmlns:pic': docRoot[':@']?.['@_xmlns:pic'] || PIC_NS,
    };

    const bodyNode = childrenOf(docRoot).find((n) => tagNameOf(n) === 'w:body');
    if (!bodyNode) throw new Error('Invalid template: missing <w:body>');
    const bodyChildren = childrenOf(bodyNode);

    // Separate trailing <w:sectPr>
    let trailingSectPr = null;
    const contentNodes = [];
    for (let i = 0; i < bodyChildren.length; i++) {
      const ch = bodyChildren[i];
      if (i === bodyChildren.length - 1 && tagNameOf(ch) === 'w:sectPr') {
        trailingSectPr = ch;
      } else {
        contentNodes.push(ch);
      }
    }

    // Resolve target section & column geometry
    const sections = profile.sections || [];
    let targetSectionIdx = Math.max(0, sections.length - 1);
    if (cliOpts.anchor) {
      let curSec = 0;
      for (const node of contentNodes) {
        if (collectPlainTextFromXmlNode(node).includes(cliOpts.anchor)) {
          targetSectionIdx = Math.min(curSec, Math.max(0, sections.length - 1));
          break;
        }
        const s = serializeNodes([node]);
        if (/<w:sectPr\b/.test(s)) curSec++;
      }
    }
    const targetSection = sections[targetSectionIdx] || {
      column_width_dxa: 9070,
      full_width_dxa: 9070,
      columns: { count: 1, space_dxa: 0 },
      sectPr_xml: trailingSectPr ? serializeNodes([trailingSectPr]) : null,
    };

    const colWidthDxa = targetSection.column_width_dxa || 9070;
    const fullWidthDxa = targetSection.full_width_dxa || colWidthDxa;
    const isTwoCol = (targetSection.columns?.count || 1) === 2;
    const colSpaceDxa = targetSection.columns?.space_dxa || 360;
    const baseSectPrXml = targetSection.sectPr_xml || (trailingSectPr ? serializeNodes([trailingSectPr]) : '');

    // Determine keepBeforeNodes and keepAfterNodes in <w:body>
    let keepBeforeNodes = [];
    let keepAfterNodes = [];
    let stripFrontMatterBlocks = false;
    let journalFrontSectPrXml = null;

    if (cliOpts.replaceBetween) {
      const [startText, endText] = cliOpts.replaceBetween;
      const startIdx = contentNodes.findIndex((n) => collectPlainTextFromXmlNode(n).includes(startText));
      if (startIdx === -1) {
        throw new Error(`--replace-between start marker not found: "${startText}"`);
      }
      const endIdx = contentNodes.findIndex(
        (n, idx) => idx > startIdx && collectPlainTextFromXmlNode(n).includes(endText)
      );
      if (endIdx === -1) {
        throw new Error(`--replace-between end marker not found after "${startText}": "${endText}"`);
      }
      keepBeforeNodes = contentNodes.slice(0, startIdx + 1);
      keepAfterNodes = contentNodes.slice(endIdx);
    } else if (cliOpts.anchor) {
      const anchorIdx = contentNodes.findIndex((n) => collectPlainTextFromXmlNode(n).includes(cliOpts.anchor));
      if (anchorIdx === -1) {
        throw new Error(`--anchor text not found in template: "${cliOpts.anchor}"`);
      }
      keepBeforeNodes = contentNodes.slice(0, anchorIdx + 1);
    } else {
      // Auto-detect front-matter / cover preservation vs sample paper replacement
      const furniture = profile.furniture_and_slots || {};
      const bodyStartParaIdx = furniture.body_start_paragraph_index || 0;

      // Map body_start_paragraph_index (count across <w:p>) to contentNodes child index
      let bodyStartChildIdx = 0;
      if (bodyStartParaIdx > 0) {
        let pCounter = 0;
        for (let ci = 0; ci < contentNodes.length; ci++) {
          const ch = contentNodes[ci];
          const pCountInNode = (serializeNodes([ch]).match(/<w:p(?:\s|>)/g) || []).length;
          if (pCounter >= bodyStartParaIdx) {
            bodyStartChildIdx = ci;
            break;
          }
          pCounter += pCountInNode;
          bodyStartChildIdx = ci + 1;
        }
      }

      const frontNodes = contentNodes.slice(0, bodyStartChildIdx);
      const hasCoverSect = frontNodes.some((n) => /<w:sectPr\b/.test(serializeNodes([n])));
      const hasCoverArt = frontNodes.some((n) => /<w:(?:tbl|drawing|pict)\b/.test(serializeNodes([n])));

      if (hasCoverSect && !hasCoverArt && parsedDoc.hasFrontMatterContent && sections.length >= 2 && (sections[0].columns?.count || 1) === 1 && targetSectionIdx > 0) {
        // Journal 1-col front-matter exemplar -> 2-col body: replace exemplar front-matter cleanly while preserving Section 0 sectPr boundary
        keepBeforeNodes = [];
        journalFrontSectPrXml = sections[0].sectPr_xml || null;
      } else if (hasCoverSect || hasCoverArt) {
        // Multi-section thesis/cover template: preserve cover & front-matter intact
        keepBeforeNodes = frontNodes;
        if (cliOpts.toc === 'false') {
          keepBeforeNodes = keepBeforeNodes.filter((n) => !/<w:instrText[^>]*>[^<]*\bTOC\b/.test(serializeNodes([n])));
        }
        stripFrontMatterBlocks = false;
      } else if (bodyStartChildIdx > 0 && !parsedDoc.hasFrontMatterContent) {
        // Body-only markdown injected into template that has title/abstract/TOC
        keepBeforeNodes = frontNodes;
        if (cliOpts.toc === 'false') {
          keepBeforeNodes = keepBeforeNodes.filter((n) => !/<w:instrText[^>]*>[^<]*\bTOC\b/.test(serializeNodes([n])));
        }
      } else {
        // Single-section exemplar template (e.g. 测试论文.docx) with full Markdown paper:
        // Replace entire body cleanly (we will re-emit TOC SDT if wantToc is true)
        keepBeforeNodes = [];
      }
    }

    // Track existing docPr ids across kept XML + headers/footers so new images never collide
    let maxDocPrId = 1;
    const scanDocPrIds = (xmlStr) => {
      for (const m of xmlStr.matchAll(/<(?:wp:docPr|pic:cNvPr)\b[^>]*\bid="(\d+)"/g)) {
        const val = Number(m[1]);
        if (val > maxDocPrId) maxDocPrId = val;
      }
    };
    const wordDir = path.join(unpackedDir, 'word');
    for (const f of fs.readdirSync(wordDir)) {
      if (f.endsWith('.xml')) {
        scanDocPrIds(fs.readFileSync(path.join(wordDir, f), 'utf8'));
      }
    }

    // Parse word/_rels/document.xml.rels to allocate new rIds
    let relsAst = relsPath && fs.existsSync(relsPath)
      ? xmlParser.parse(fs.readFileSync(relsPath, 'utf8'))
      : [{ Relationships: [], ':@': { '@_xmlns': REL_NS } }];
    const relsRoot = relsAst.find((n) => tagNameOf(n) === 'Relationships');
    const relList = childrenOf(relsRoot);
    let maxRid = 0;
    for (const r of relList) {
      const m = String(r[':@']?.['@_Id'] || '').match(/^rId(\d+)$/);
      if (m) maxRid = Math.max(maxRid, Number(m[1]));
    }

    const mediaDir = path.join(unpackedDir, 'word', 'media');
    fs.mkdirSync(mediaDir, { recursive: true });

    const addedMediaExts = new Set();
    let mediaSeq = 0;

    const embedImage = (imgPath, targetWidthDxa) => {
      if (!fs.existsSync(imgPath)) {
        console.warn(`[md2docx] Warning: Image not found: ${imgPath}`);
        return null;
      }
      const buf = fs.readFileSync(imgPath);
      const dim = imageSize(buf);
      let ext = path.extname(imgPath).slice(1).toLowerCase() || (dim.type || 'png').toLowerCase();
      if (!MEDIA_MIME_TYPES[ext]) ext = (dim.type || 'png').toLowerCase();
      if (ext === 'jpeg') ext = 'jpg';
      addedMediaExts.add(ext);

      let wPx = dim.width || 600;
      let hPx = dim.height || 400;
      const maxPx = targetWidthDxa / 15;
      if (wPx > maxPx) {
        const ratio = maxPx / wPx;
        wPx = Math.round(maxPx);
        hPx = Math.round(hPx * ratio);
      }
      const cx = Math.round(wPx * 9525);
      const cy = Math.round(hPx * 9525);

      const mediaFileName = `md2docx_img_${++mediaSeq}_${Date.now().toString(36)}.${ext}`;
      fs.writeFileSync(path.join(mediaDir, mediaFileName), buf);

      const rId = `rId${++maxRid}`;
      relList.push({
        Relationship: [],
        ':@': {
          '@_Id': rId,
          '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          '@_Target': `media/${mediaFileName}`,
        },
      });

      const docPrId = ++maxDocPrId;
      const cNvPrId = ++maxDocPrId;
      const imgName = escapeXmlAttr(path.basename(imgPath));

      return (
        `<w:drawing>` +
        `<wp:inline xmlns:wp="${WP_NS}" distT="0" distB="0" distL="0" distR="0">` +
        `<wp:extent cx="${cx}" cy="${cy}"/>` +
        `<wp:effectExtent t="0" r="0" b="0" l="0"/>` +
        `<wp:docPr id="${docPrId}" name="${imgName}"/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A_NS}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
        `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${PIC_NS}">` +
        `<pic:pic xmlns:pic="${PIC_NS}">` +
        `<pic:nvPicPr><pic:cNvPr id="${cNvPrId}" name="${imgName}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        `</pic:pic></a:graphicData></a:graphic>` +
        `</wp:inline></w:drawing>`
      );
    };

    // Determine caption / heading numbering mode
    const seqInfo = profile.detected_seq_ids || {};
    const numberingMode =
      cliOpts.numbering !== 'auto'
        ? cliOpts.numbering
        : (seqInfo.caption_format || 'chapter');

    const baseFigSeq = (seqInfo.figure?.[0] || 'figure').replace(/_c\d+$/, '');
    const baseTblSeq = (seqInfo.table?.[0] || 'table').replace(/_c\d+$/, '');
    const baseEqSeq = (seqInfo.equation?.[0] || 'equation').replace(/_c\d+$/, '');

    const h1AutoNum = hasNumPrInRole(profile, 'h1');
    const h2AutoNum = hasNumPrInRole(profile, 'h2');
    const h3AutoNum = hasNumPrInRole(profile, 'h3');
    const refAutoNum = hasNumPrInRole(profile, 'reference');

    const roleMap = profile.role_map || {};
    const bodyRole = roleMap.body || {};
    const bodyRPrXml = bodyRole.sample_rPr_xml || '';

    const rPrForRole = (role) => {
      const r = roleMap[role];
      if (!r) return '';
      if (r.is_direct_formatted) return r.sample_rPr_xml || '';
      return '';
    };

    let chapter = 0;
    let figContCounter = 0;
    let tblContCounter = 0;
    let eqContCounter = 0;
    let figChapCounter = 0;
    let tblChapCounter = 0;
    let eqChapCounter = 0;

    const tblStyle = profile.detected_table_style || {};
    const topSz = tblStyle.top_sz ?? 12;
    const headerBottomSz = tblStyle.header_bottom_sz ?? 6;
    const bottomSz = tblStyle.bottom_sz ?? 12;
    const tblFontAscii = tblStyle.font_ascii || null;
    const tblFontEA = tblStyle.font_east_asia || null;
    const tblSize = tblStyle.size_half_pt || null;

    // Emit normalized blocks into OOXML XML node strings
    // We also track wide-figure blocks so we can wrap 2 -> 1 -> 2 continuous sections cleanly
    const emittedItems = []; // Array<{ xml: string, isParagraph: boolean, wideStart?: boolean, wideEnd?: boolean }>

    const insertTocSdt = () => {
      const titleRPr = buildOrderedRPrXml(rPrForRole('abstract_heading') || bodyRPrXml, { bold: true });
      emittedItems.push({
        isParagraph: false,
        xml:
          `<w:sdt><w:sdtPr><w:alias w:val="目录"/></w:sdtPr><w:sdtContent>` +
          `<w:p><w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:r>${titleRPr}<w:t>目录</w:t></w:r></w:p>` +
          `<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/><w:instrText xml:space="preserve">TOC \\h \\o "1-3"</w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
          `<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` +
          `</w:sdtContent></w:sdt>`,
      });
      emittedItems.push({
        isParagraph: true,
        xml: `<w:p><w:pPr><w:ind w:firstLine="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`,
      });
    };

    let tocEmitted = false;
    let journalSectBreakEmitted = false;
    const frontMatterTypes = new Set(['title', 'author', 'abstract_heading', 'abstract_body', 'keywords']);
    const effectiveWantToc =
      cliOpts.toc === 'true' ||
      (cliOpts.toc === 'auto' && Boolean(profile.furniture_and_slots?.has_toc));
    const blocks = parsedDoc.blocks;

    for (let bi = 0; bi < blocks.length; bi++) {
      if (!tocEmitted && effectiveWantToc && keepBeforeNodes.length === 0 && bi === parsedDoc.tocInsertIndex) {
        insertTocSdt();
        tocEmitted = true;
      }

      const blk = blocks[bi];
      if (journalFrontSectPrXml && !journalSectBreakEmitted && !frontMatterTypes.has(blk.type)) {
        emittedItems.push({
          isParagraph: true,
          xml: `<w:p><w:pPr><w:ind w:firstLine="0"/>${journalFrontSectPrXml}</w:pPr></w:p>`,
        });
        journalSectBreakEmitted = true;
      }
      if (stripFrontMatterBlocks && frontMatterTypes.has(blk.type)) {
        continue;
      }

      switch (blk.type) {
        case 'title': {
          const pPr = buildOrderedPPrXml(roleMap.title, { jc: roleMap.title ? undefined : 'center', indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('title') || '<w:rPr><w:b/><w:bCs/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr>';
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, rPr)}</w:p>`,
          });
          break;
        }
        case 'author': {
          const pPr = buildOrderedPPrXml(roleMap.author, { jc: roleMap.author ? undefined : 'center', indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('author') || bodyRPrXml;
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, rPr)}</w:p>`,
          });
          break;
        }
        case 'abstract_heading': {
          const pPr = buildOrderedPPrXml(roleMap.abstract_heading, { jc: roleMap.abstract_heading ? undefined : 'center', indAttrs: { '@_w:firstLine': '0' }, keepNext: true });
          const rPr = rPrForRole('abstract_heading') || buildOrderedRPrXml(bodyRPrXml, { bold: true });
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, rPr)}</w:p>`,
          });
          break;
        }
        case 'abstract_body': {
          const role = roleMap.abstract_body || bodyRole;
          const pPr = buildOrderedPPrXml(role);
          const rPr = rPrForRole('abstract_body') || bodyRPrXml;
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, rPr)}</w:p>`,
          });
          break;
        }
        case 'keywords': {
          const pPr = buildOrderedPPrXml(roleMap.keywords, { indAttrs: { '@_w:firstLine': '0' } });
          const labelRPr = rPrForRole('keywords') || buildOrderedRPrXml(bodyRPrXml, { bold: true });
          const itemsRPr = rPrForRole('abstract_body') || bodyRPrXml;
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}<w:r>${labelRPr}<w:t xml:space="preserve">${escapeXmlText(blk.label)}</w:t></w:r>${renderInlineXml(blk.items, itemsRPr)}</w:p>`,
          });
          break;
        }
        case 'pageBreak': {
          if (isTwoCol && !effectiveWantToc) break;
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p><w:pPr><w:ind w:firstLine="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`,
          });
          break;
        }
        case 'h1_chinese':
        case 'h1': {
          chapter++;
          figChapCounter = 0;
          tblChapCounter = 0;
          eqChapCounter = 0;
          const textToEmit = blk.type === 'h1_chinese' ? blk.text : (h1AutoNum ? blk.text : blk.rawText);
          const pPr = buildOrderedPPrXml(roleMap.h1, { keepNext: true, keepLines: true, indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('h1');
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(textToEmit, rPr)}</w:p>`,
          });
          break;
        }
        case 'h1_plain': {
          const pPr = buildOrderedPPrXml(roleMap.h1, {
            keepNext: true,
            keepLines: true,
            indAttrs: { '@_w:firstLine': '0' },
            suppressNumPr: h1AutoNum,
          });
          const rPr = rPrForRole('h1');
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, rPr)}</w:p>`,
          });
          break;
        }
        case 'h2': {
          if (chapter === 0) chapter = 1;
          const textToEmit = h2AutoNum ? blk.text : blk.rawText;
          const pPr = buildOrderedPPrXml(roleMap.h2, { keepNext: true, keepLines: true, indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('h2');
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(textToEmit, rPr)}</w:p>`,
          });
          break;
        }
        case 'h3': {
          if (chapter === 0) chapter = 1;
          const textToEmit = h3AutoNum ? blk.text : blk.rawText;
          const pPr = buildOrderedPPrXml(roleMap.h3, { keepNext: true, keepLines: true, indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('h3');
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(textToEmit, rPr)}</w:p>`,
          });
          break;
        }
        case 'body': {
          const pPr = buildOrderedPPrXml(bodyRole);
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, bodyRPrXml)}</w:p>`,
          });
          break;
        }
        case 'indented_body': {
          const leftInd = 480 + blk.indentLevel * 360;
          const pPr = buildOrderedPPrXml(bodyRole, { indAttrs: { '@_w:left': String(leftInd), '@_w:firstLine': '0' } });
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, bodyRPrXml)}</w:p>`,
          });
          break;
        }
        case 'blockquote': {
          const pPr = buildOrderedPPrXml(bodyRole, {
            indAttrs: { '@_w:left': '480', '@_w:firstLine': '0' },
            shdAttrs: { '@_w:val': 'clear', '@_w:color': 'auto', '@_w:fill': 'F8F9FA' },
          });
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(blk.text, bodyRPrXml)}</w:p>`,
          });
          break;
        }
        case 'list_item': {
          const indentLeft = 720 + blk.level * 360;
          const pPr = buildOrderedPPrXml(bodyRole, {
            indAttrs: { '@_w:left': String(indentLeft), '@_w:hanging': '360', '@_w:firstLine': '0' },
          });
          const prefix = blk.ordered ? '• ' : '• ';
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}<w:r>${bodyRPrXml}<w:t xml:space="preserve">${prefix}</w:t></w:r>${renderInlineXml(blk.text, bodyRPrXml)}</w:p>`,
          });
          break;
        }
        case 'code_block': {
          const lines = String(blk.code ?? '').replace(/\r?\n/g, '\n').split('\n');
          const codeRPr = buildOrderedRPrXml('', { code: true, sizeHalfPt: 20 });
          for (let li = 0; li < lines.length; li++) {
            const pPr = buildOrderedPPrXml(null, {
              keepLines: true,
              indAttrs: { '@_w:left': '360', '@_w:firstLine': '0' },
              shdAttrs: { '@_w:val': 'clear', '@_w:color': 'auto', '@_w:fill': 'F6F8FA' },
              spacingAttrs: {
                '@_w:before': li === 0 ? '80' : '0',
                '@_w:after': li === lines.length - 1 ? '80' : '0',
                '@_w:line': '240',
                '@_w:lineRule': 'auto',
              },
            });
            const lineTxt = lines[li].length ? lines[li] : ' ';
            emittedItems.push({
              isParagraph: true,
              xml: `<w:p>${pPr}<w:r>${codeRPr}<w:t xml:space="preserve">${escapeXmlText(lineTxt)}</w:t></w:r></w:p>`,
            });
          }
          break;
        }
        case 'table_caption': {
          const useChapter = numberingMode === 'chapter' && chapter > 0;
          const seqId = useChapter ? `${baseTblSeq}_c${chapter}` : baseTblSeq;
          const val = useChapter ? ++tblChapCounter : ++tblContCounter;
          const prefix = useChapter ? `表 ${chapter}-` : '表 ';
          const pPr = buildOrderedPPrXml(roleMap.table_caption, { keepNext: true, keepLines: true, jc: 'center', indAttrs: { '@_w:firstLine': '0' } });
          const rPr = rPrForRole('table_caption') || buildOrderedRPrXml(bodyRPrXml, { bold: true, sizeHalfPt: 22 });
          emittedItems.push({
            isParagraph: true,
            xml:
              `<w:p>${pPr}` +
              `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(prefix)}</w:t></w:r>` +
              `<w:fldSimple w:instr="SEQ ${escapeXmlAttr(seqId)} \\* ARABIC" w:dirty="true"><w:r>${rPr}<w:t>${val}</w:t></w:r></w:fldSimple>` +
              `<w:r>${rPr}<w:t xml:space="preserve"> </w:t></w:r>` +
              `${renderInlineXml(blk.text, rPr)}` +
              `</w:p>`,
          });
          break;
        }
        case 'table': {
          const n = blk.headers.length;
          if (n === 0) break;
          const baseW = Math.floor(colWidthDxa / n);
          const colWidths = Array(n).fill(baseW);
          colWidths[n - 1] = colWidthDxa - baseW * (n - 1);

          const noBdr = '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>';
          const tblNoBdr = `${noBdr}<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;

          const cellXml = (text, w, topAttr, bottomAttr, align, bold) => {
            const cRPr = buildOrderedRPrXml(bodyRPrXml, {
              bold,
              fontAscii: tblFontAscii,
              fontEastAsia: tblFontEA,
              sizeHalfPt: tblSize,
            });
            return (
              `<w:tc><w:tcPr>` +
              `<w:tcW w:w="${w}" w:type="dxa"/>` +
              `<w:tcBorders><w:top ${topAttr}/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom ${bottomAttr}/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tcBorders>` +
              `<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>` +
              `<w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>` +
              `<w:vAlign w:val="center"/>` +
              `</w:tcPr><w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="${align}"/></w:pPr>${renderInlineXml(text, cRPr)}</w:p></w:tc>`
            );
          };

          const colAlign = (idx) => {
            const a = blk.aligns?.[idx];
            if (a === 'left' || a === 'right' || a === 'center') return a;
            return 'center';
          };

          const thickTop = `w:val="single" w:sz="${topSz}" w:space="0" w:color="000000"`;
          const thinMid = `w:val="single" w:sz="${headerBottomSz}" w:space="0" w:color="000000"`;
          const thickBot = `w:val="single" w:sz="${bottomSz}" w:space="0" w:color="000000"`;
          const noneBdr = `w:val="none" w:sz="0" w:space="0" w:color="auto"`;

          const gridXml = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
          const hdrCells = blk.headers.map((h, i) => cellXml(h, colWidths[i], thickTop, thinMid, colAlign(i), true)).join('');
          const hdrRow = `<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>${hdrCells}</w:tr>`;
          const bodyRows = blk.rows
            .map((row, ri) => {
              const isLast = ri === blk.rows.length - 1;
              const cells = colWidths
                .map((w, ci) => cellXml(ci < row.length ? row[ci] : '', w, noneBdr, isLast ? thickBot : noneBdr, colAlign(ci), false))
                .join('');
              return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cells}</w:tr>`;
            })
            .join('');

          emittedItems.push({
            isParagraph: false,
            xml:
              `<w:tbl><w:tblPr>` +
              `<w:tblW w:w="${colWidthDxa}" w:type="dxa"/>` +
              `<w:jc w:val="center"/>` +
              `<w:tblBorders>${tblNoBdr}</w:tblBorders>` +
              `<w:tblLayout w:type="fixed"/>` +
              `<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>` +
              `</w:tblPr><w:tblGrid>${gridXml}</w:tblGrid>${hdrRow}${bodyRows}</w:tbl>`,
          });
          break;
        }
        case 'figure': {
          const useWide = Boolean(blk.wide && isTwoCol && fullWidthDxa > colWidthDxa);
          const targetW = useWide ? fullWidthDxa : colWidthDxa;
          const drawingXml = embedImage(blk.path, targetW);
          if (!drawingXml) {
            emittedItems.push({
              isParagraph: true,
              xml: `<w:p><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:r>${bodyRPrXml}<w:t>[Image not found: ${escapeXmlText(blk.rawUrl)}]</w:t></w:r></w:p>`,
            });
            break;
          }

          const imgPPr = buildOrderedPPrXml(null, {
            keepNext: Boolean(blk.caption),
            spacingAttrs: { '@_w:before': '120', '@_w:after': '60', '@_w:line': '240', '@_w:lineRule': 'auto' },
            indAttrs: { '@_w:firstLine': '0' },
            jc: 'center',
          });

          if (blk.caption) {
            emittedItems.push({
              isParagraph: true,
              wideStart: useWide,
              xml: `<w:p>${imgPPr}<w:r>${drawingXml}</w:r></w:p>`,
            });

            const useChapter = numberingMode === 'chapter' && chapter > 0;
            const seqId = useChapter ? `${baseFigSeq}_c${chapter}` : baseFigSeq;
            const val = useChapter ? ++figChapCounter : ++figContCounter;
            const prefix = useChapter ? `图 ${chapter}-` : '图 ';
            const capPPr = buildOrderedPPrXml(roleMap.figure_caption, {
              keepLines: true,
              jc: 'center',
              indAttrs: { '@_w:firstLine': '0' },
              sectPrNode: useWide ? makeContinuousSectPrNode(baseSectPrXml, 1) : undefined,
            });
            const capRPr = rPrForRole('figure_caption') || buildOrderedRPrXml(bodyRPrXml, { bold: true, sizeHalfPt: 22 });
            emittedItems.push({
              isParagraph: true,
              wideEnd: useWide,
              xml:
                `<w:p>${capPPr}` +
                `<w:r>${capRPr}<w:t xml:space="preserve">${escapeXmlText(prefix)}</w:t></w:r>` +
                `<w:fldSimple w:instr="SEQ ${escapeXmlAttr(seqId)} \\* ARABIC" w:dirty="true"><w:r>${capRPr}<w:t>${val}</w:t></w:r></w:fldSimple>` +
                `<w:r>${capRPr}<w:t xml:space="preserve"> </w:t></w:r>` +
                `${renderInlineXml(blk.caption, capRPr)}` +
                `</w:p>`,
            });
          } else {
            const imgOnlyPPr = useWide
              ? buildOrderedPPrXml(null, {
                  spacingAttrs: { '@_w:before': '120', '@_w:after': '60', '@_w:line': '240', '@_w:lineRule': 'auto' },
                  indAttrs: { '@_w:firstLine': '0' },
                  jc: 'center',
                  sectPrNode: makeContinuousSectPrNode(baseSectPrXml, 1),
                })
              : imgPPr;
            emittedItems.push({
              isParagraph: true,
              wideStart: useWide,
              wideEnd: useWide,
              xml: `<w:p>${imgOnlyPPr}<w:r>${drawingXml}</w:r></w:p>`,
            });
          }
          break;
        }
        case 'formula': {
          const sideW = Math.min(992, Math.max(567, Math.round(colWidthDxa * 0.11)));
          const centerW = colWidthDxa - 2 * sideW;
          let ommlStr;
          try {
            ommlStr = latexToOmmlString(blk.latex, { displayMode: true });
          } catch {
            ommlStr = `<m:oMath xmlns:m="${M_NS}" xmlns:w="${W_NS}"><m:r><m:t xml:space="preserve">${escapeXmlText(blk.latex)}</m:t></m:r></m:oMath>`;
          }

          let numRunXml;
          if (blk.unnumbered) {
            numRunXml = '';
          } else if (blk.tag !== null && blk.tag !== undefined && blk.tag !== '') {
            if (/^\d+$/.test(String(blk.tag).trim())) {
              eqContCounter = Math.max(eqContCounter, Number(String(blk.tag).trim()));
            }
            const formatted = /^\(.*\)$/.test(blk.tag) ? blk.tag : `(${blk.tag})`;
            numRunXml = `<w:r>${bodyRPrXml}<w:t xml:space="preserve">${escapeXmlText(formatted)}</w:t></w:r>`;
          } else if (numberingMode === 'chapter' && chapter > 0) {
            const val = ++eqChapCounter;
            numRunXml =
              `<w:r>${bodyRPrXml}<w:t>(${chapter}-</w:t></w:r>` +
              `<w:fldSimple w:instr="SEQ ${escapeXmlAttr(baseEqSeq)}_c${chapter} \\* ARABIC" w:dirty="true"><w:r>${bodyRPrXml}<w:t>${val}</w:t></w:r></w:fldSimple>` +
              `<w:r>${bodyRPrXml}<w:t>)</w:t></w:r>`;
          } else {
            const val = ++eqContCounter;
            numRunXml =
              `<w:r>${bodyRPrXml}<w:t>(</w:t></w:r>` +
              `<w:fldSimple w:instr="SEQ ${escapeXmlAttr(baseEqSeq)} \\* ARABIC" w:dirty="true"><w:r>${bodyRPrXml}<w:t>${val}</w:t></w:r></w:fldSimple>` +
              `<w:r>${bodyRPrXml}<w:t>)</w:t></w:r>`;
          }

          const tcNoBdr = '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>';
          const tblNoBdr = `${tcNoBdr}<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;

          emittedItems.push({
            isParagraph: false,
            xml:
              `<w:tbl><w:tblPr><w:tblW w:w="${colWidthDxa}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${tblNoBdr}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>` +
              `<w:tblGrid><w:gridCol w:w="${sideW}"/><w:gridCol w:w="${centerW}"/><w:gridCol w:w="${sideW}"/></w:tblGrid>` +
              `<w:tr><w:trPr><w:cantSplit/></w:trPr>` +
              `<w:tc><w:tcPr><w:tcW w:w="${sideW}" w:type="dxa"/><w:tcBorders>${tcNoBdr}</w:tcBorders><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:ind w:firstLine="0"/></w:pPr></w:p></w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="${centerW}" w:type="dxa"/><w:tcBorders>${tcNoBdr}</w:tcBorders><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr>${ommlStr}</w:p></w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="${sideW}" w:type="dxa"/><w:tcBorders>${tcNoBdr}</w:tcBorders><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:ind w:firstLine="0"/><w:jc w:val="right"/></w:pPr>${numRunXml}</w:p></w:tc>` +
              `</w:tr></w:tbl>`,
          });
          break;
        }
        case 'reference': {
          const textToEmit = refAutoNum ? blk.text : blk.rawText;
          const pPr = buildOrderedPPrXml(roleMap.reference);
          const rPr = rPrForRole('reference') || bodyRPrXml;
          emittedItems.push({
            isParagraph: true,
            xml: `<w:p>${pPr}${renderInlineXml(textToEmit, rPr, {}, { unicodeMath: false })}</w:p>`,
          });
          break;
        }
      }
    }

    if (!tocEmitted && effectiveWantToc && keepBeforeNodes.length === 0) {
      insertTocSdt();
    }

    // Apply 2 -> 1 -> 2 continuous section break on paragraph immediately preceding each wideStart item
    if (isTwoCol) {
      for (let idx = 0; idx < emittedItems.length; idx++) {
        if (!emittedItems[idx].wideStart) continue;
        // If previous item already closed a 1-col wide section, merge into one continuous 1-col region
        if (idx > 0 && emittedItems[idx - 1].wideEnd) {
          emittedItems[idx - 1].xml = emittedItems[idx - 1].xml.replace(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g, '');
          emittedItems[idx - 1].wideEnd = false;
          continue;
        }
        // Inject 2-col continuous <w:sectPr> on previous paragraph (if it has no sectPr), else insert spacer paragraph
        const twoColSectNode = makeContinuousSectPrNode(baseSectPrXml, 2, colSpaceDxa);
        const twoColSectXml = serializeNodes([twoColSectNode]);
        if (idx > 0 && emittedItems[idx - 1].isParagraph && !/<w:sectPr\b/.test(emittedItems[idx - 1].xml)) {
          const prevXml = emittedItems[idx - 1].xml;
          if (/<\/w:pPr>/.test(prevXml)) {
            emittedItems[idx - 1].xml = prevXml.replace(/<\/w:pPr>/, `${twoColSectXml}</w:pPr>`);
          } else {
            emittedItems[idx - 1].xml = prevXml.replace(/^<w:p\b([^>]*)>/, `<w:p$1><w:pPr>${twoColSectXml}</w:pPr>`);
          }
        } else {
          emittedItems.splice(idx, 0, {
            isParagraph: true,
            xml: `<w:p><w:pPr><w:ind w:firstLine="0"/>${twoColSectXml}</w:pPr></w:p>`,
          });
          idx++;
        }
      }
    }

    // Parse emitted XML strings into AST nodes and splice into <w:body>
    const injectedNodes = [];
    for (const item of emittedItems) {
      const parsed = xmlParser.parse(item.xml);
      injectedNodes.push(...parsed);
    }

    const newBodyChildren = [...keepBeforeNodes, ...injectedNodes, ...keepAfterNodes];
    if (trailingSectPr) newBodyChildren.push(trailingSectPr);
    docRoot[tagNameOf(docRoot)][docRoot[tagNameOf(docRoot)].indexOf(bodyNode)]['w:body'] = newBodyChildren;

    fs.writeFileSync(docXmlPath, xmlBuilder.build(docAst), 'utf8');

    // Write updated rels
    fs.mkdirSync(path.dirname(relsPath), { recursive: true });
    fs.writeFileSync(relsPath, xmlBuilder.build(relsAst), 'utf8');

    // Relationship Hygiene: scan all active XML in word/ for rId refs and prune unreferenced media
    const activeDocRids = new Set();
    const scanRids = (xmlText) => {
      for (const m of xmlText.matchAll(/\br:(?:embed|id|link)="([^"]+)"/g)) {
        activeDocRids.add(m[1]);
      }
    };
    scanRids(fs.readFileSync(docXmlPath, 'utf8'));

    // Prune orphaned image relationships from word/_rels/document.xml.rels
    const cleanedRels = relList.filter((r) => {
      const attrs = r[':@'] || {};
      const type = attrs['@_Type'] || '';
      const target = attrs['@_Target'] || '';
      const id = attrs['@_Id'] || '';
      if (type.endsWith('/image') || /^\/?word\/media\/|^media\//.test(target)) {
        return activeDocRids.has(id);
      }
      return true;
    });
    relsRoot.Relationships = cleanedRels;
    fs.writeFileSync(relsPath, xmlBuilder.build(relsAst), 'utf8');

    // Collect ALL targets referenced across ALL .rels files in unpackedDir
    const referencedFiles = new Set();
    const walkRels = (dir) => {
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) {
          walkRels(full);
        } else if (entry.name.endsWith('.rels')) {
          const rAst = xmlParser.parse(fs.readFileSync(full, 'utf8'));
          const rootR = rAst.find((n) => tagNameOf(n) === 'Relationships');
          for (const rel of childrenOf(rootR)) {
            const target = rel[':@']?.['@_Target'];
            if (!target || /^(?:https?:|mailto:)/i.test(target)) continue;
            const resolved = target.startsWith('/')
              ? path.resolve(unpackedDir, target.slice(1))
              : path.basename(full) === '.rels'
                ? path.resolve(unpackedDir, target)
                : path.resolve(path.dirname(path.dirname(full)), target);
            referencedFiles.add(resolved);
          }
        }
      }
    };
    walkRels(unpackedDir);

    if (fs.existsSync(mediaDir)) {
      for (const f of fs.readdirSync(mediaDir)) {
        const full = path.resolve(mediaDir, f);
        if (fs.statSync(full).isFile() && !referencedFiles.has(full)) {
          fs.unlinkSync(full);
        }
      }
    }

    // Update [Content_Types].xml with any newly added media extensions
    if (addedMediaExts.size > 0 && fs.existsSync(contentTypesPath)) {
      const ctAst = xmlParser.parse(fs.readFileSync(contentTypesPath, 'utf8'));
      const typesNode = ctAst.find((n) => tagNameOf(n) === 'Types');
      if (typesNode) {
        const existingExts = new Set(
          childrenOf(typesNode)
            .filter((n) => tagNameOf(n) === 'Default')
            .map((n) => String(n[':@']?.['@_Extension'] || '').toLowerCase())
        );
        const typeKids = childrenOf(typesNode);
        const firstOverrideIdx = typeKids.findIndex((n) => tagNameOf(n) === 'Override');
        let insertIdx = firstOverrideIdx === -1 ? typeKids.length : firstOverrideIdx;

        for (const ext of addedMediaExts) {
          if (!existingExts.has(ext) && MEDIA_MIME_TYPES[ext]) {
            typeKids.splice(insertIdx++, 0, {
              Default: [],
              ':@': { '@_Extension': ext, '@_ContentType': MEDIA_MIME_TYPES[ext] },
            });
            existingExts.add(ext);
          }
        }
        typesNode.Types = typeKids;
        fs.writeFileSync(contentTypesPath, xmlBuilder.build(ctAst), 'utf8');
      }
    }

    // Update word/settings.xml to include <w:updateFields w:val="true"/> in valid CT_Settings order
    if (fs.existsSync(settingsPath)) {
      const sAst = xmlParser.parse(fs.readFileSync(settingsPath, 'utf8'));
      const sRoot = sAst.find((n) => tagNameOf(n) === 'w:settings');
      if (sRoot) {
        const kids = childrenOf(sRoot).filter((n) => {
          const t = tagNameOf(n);
          return t && t !== 'w:updateFields';
        });
        const ufIdx = SETTINGS_ORDER.indexOf('w:updateFields');
        let insertAt = -1;
        let lastPreIdx = -1;
        for (let i = 0; i < kids.length; i++) {
          const t = tagNameOf(kids[i]);
          if (!t) continue;
          const ord = SETTINGS_ORDER.indexOf(t);
          if (ord === -1) continue;
          if (ord > ufIdx) {
            insertAt = i;
            break;
          }
          if (ord < ufIdx) {
            lastPreIdx = i;
          }
        }
        if (insertAt === -1) {
          insertAt = lastPreIdx >= 0 ? lastPreIdx + 1 : kids.length;
        }
        kids.splice(insertAt, 0, { 'w:updateFields': [], ':@': { '@_w:val': 'true' } });
        sRoot['w:settings'] = kids;
        fs.writeFileSync(settingsPath, xmlBuilder.build(sAst), 'utf8');
      }
    }

    // Repack + validate loudly via scripts/office/pack.py (use normalized copyPath as --original)
    const outAbs = path.resolve(outputPath);
    fs.mkdirSync(path.dirname(outAbs), { recursive: true });
    runPythonScript(
      'scripts/office/pack.py',
      [unpackedDir, outAbs, '--original', copyPath],
      { needLxml: true }
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Step C: Priority 2 (--config) & Priority 3 (Default) Fallback via new_doc.js
// ─────────────────────────────────────────────────────────────────────────────

async function runBuilderGeneration(parsedDoc, outputPath, cliOpts) {
  let userConfig = {};
  if (cliOpts.config) {
    userConfig = JSON.parse(fs.readFileSync(path.resolve(cliOpts.config), 'utf8'));
  }
  if (cliOpts.numbering !== 'auto') {
    userConfig = {
      ...userConfig,
      numberingMode: cliOpts.numbering,
      equationNumbering: cliOpts.numbering,
    };
  }

  const b = createDocBuilder(userConfig);
  const children = [];
  let tocEmitted = false;

  for (let i = 0; i < parsedDoc.blocks.length; i++) {
    if (!tocEmitted && parsedDoc.wantToc && i === parsedDoc.tocInsertIndex) {
      children.push(b.toc('目录'), b.pageBreak());
      tocEmitted = true;
    }

    const blk = parsedDoc.blocks[i];
    switch (blk.type) {
      case 'title':
        children.push(b.title(blk.text));
        break;
      case 'author':
        children.push(b.author(blk.text));
        break;
      case 'abstract_heading':
        children.push(b.abstractTitle(blk.text));
        break;
      case 'abstract_body':
        children.push(b.body(blk.text));
        break;
      case 'keywords':
        children.push(b.keywords(blk.label, blk.items));
        break;
      case 'pageBreak':
        children.push(b.pageBreak());
        break;
      case 'h1_chinese':
        children.push(b.h1Chinese(blk.text));
        break;
      case 'h1':
        children.push(b.h1(blk.text));
        break;
      case 'h1_plain':
        children.push(b.h1Plain(blk.text));
        break;
      case 'h2':
        children.push(b.h2(blk.text));
        break;
      case 'h3':
        children.push(b.h3(blk.text));
        break;
      case 'body':
        children.push(b.body(blk.text));
        break;
      case 'indented_body':
        children.push(b.body(blk.text, { indent: { left: 480 + blk.indentLevel * 360, firstLine: 0 } }));
        break;
      case 'blockquote':
        children.push(b.body(blk.text, { indent: { left: 480, firstLine: 0 } }));
        break;
      case 'list_item':
        children.push(blk.ordered ? b.numberedItem(blk.text, { level: blk.level }) : b.bullet(blk.text, { level: blk.level }));
        break;
      case 'code_block':
        children.push(...b.codeBlock(blk.code, blk.lang));
        break;
      case 'table_caption':
        children.push(b.tableCaption(blk.text));
        break;
      case 'table':
        children.push(b.threeLineTable(blk.headers, blk.rows, null, { colAligns: blk.aligns }));
        break;
      case 'figure':
        if (fs.existsSync(blk.path)) {
          children.push(...b.figure(blk.path, blk.caption));
        } else {
          console.warn(`[md2docx] Warning: Image not found: ${blk.path}`);
          children.push(b.body(`[Image not found: ${blk.rawUrl}]`));
        }
        break;
      case 'formula':
        children.push(
          b.formula(blk.latex, blk.tag !== null ? blk.tag : 'auto', {
            unnumbered: Boolean(blk.unnumbered),
          })
        );
        break;
      case 'reference':
        children.push(b.ref(blk.text));
        break;
    }
  }

  if (!tocEmitted && parsedDoc.wantToc) {
    children.unshift(b.toc('目录'), b.pageBreak());
  }

  const outAbs = path.resolve(outputPath);
  fs.mkdirSync(path.dirname(outAbs), { recursive: true });
  const buf = await b.toBuffer(children);
  fs.writeFileSync(outAbs, buf);
}

// ─────────────────────────────────────────────────────────────────────────────
// Main Entrypoint
// ─────────────────────────────────────────────────────────────────────────────

async function main() {
  const opts = parseCliArgs(process.argv.slice(2));
  if (opts.help) {
    printHelp();
    process.exit(0);
  }
  if (!opts.input || !opts.output) {
    printHelp();
    console.error('Error: <input.md> and <output.docx> are required.');
    process.exit(1);
  }

  const inputAbs = path.resolve(opts.input);
  if (!fs.existsSync(inputAbs)) {
    console.error(`Error: Input markdown file not found: ${inputAbs}`);
    process.exit(1);
  }
  const mdText = fs.readFileSync(inputAbs, 'utf8');
  const parsedDoc = parseAcademicMarkdown(mdText, inputAbs, opts);

  if (opts.template) {
    const templateAbs = path.resolve(opts.template);
    if (!fs.existsSync(templateAbs)) {
      console.error(`Error: Template docx not found: ${templateAbs}`);
      process.exit(1);
    }
    runTemplateInjection(parsedDoc, templateAbs, opts.output, opts);
    console.log(`✓  Written (template-cloned): ${path.resolve(opts.output)}`);
  } else {
    await runBuilderGeneration(parsedDoc, opts.output, opts);
    console.log(`✓  Written: ${path.resolve(opts.output)}`);
  }
}

main().catch((err) => {
  console.error('Error:', [err.stdout?.toString?.(), err.stderr?.toString?.(), err.message].filter(Boolean).join('\n'));
  process.exit(1);
});
