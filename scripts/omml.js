'use strict';

const temml = require('temml');
const { mml2omml } = require('mathml2omml');
const { XMLParser, XMLBuilder } = require('fast-xml-parser');
const { ImportedXmlComponent, Math: DocxMath, MathRun } = require('docx');

const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

// Match mathml2omml's n-ary operator detection range
const NARY_REGEXP = /^[\u220f-\u2211]|[\u2229-\u2233]|[\u22c0-\u22c3]$/;
const NARY_SCRIPT_TAGS = new Set(['munderover', 'munder', 'mover', 'msubsup', 'msub', 'msup']);
const INVISIBLE_MO_RE = /^[\u2061-\u2064\u200B]*$/;
const ACCENT_CHARS = new Set(['^', '~', '\u2192', '\u2190', '\u203E', '\u00AF', '\u02D9', '\u00A8', '\u02C7', '\u02D8', '\u00B4', '`', '\u0302', '\u0303', '\u0304', '\u0305', '\u20D7', '\u20D6']);
const STOP_MO_TOKENS = new Set([
  '=', '+', '-', '\u2212', ',', ';', '<', '>', '\u2264', '\u2265', '\u2260', '\u2248',
  '\u2261', '\u2282', '\u2283', '\u2286', '\u2287', '\u2208', '\u2209', '\u2192',
  '\u2190', '\u2194', '\u21D2', '\u21D4', '|', '\u2016', '\u2225', ')', ']', '}', '\u27E9',
  '&lt;', '&gt;',
]);

const FENCE_OPEN_RE = /^⟦OMML_FENCE_OPEN:(\d+):([^⟧]*)⟧$/;
const FENCE_CLOSE_RE = /^⟦OMML_FENCE_CLOSE:(\d+):([^⟧]*)⟧$/;
const FENCE_SPLIT_RE = /(⟦OMML_FENCE_(?:OPEN|CLOSE):\d+:[^⟧]*⟧)/g;

const HTML_ENTITY_MAP = {
  '&nbsp;': '&#160;',
  '&ensp;': '&#8194;',
  '&emsp;': '&#8195;',
  '&thinsp;': '&#8201;',
  '&hellip;': '&#8230;',
  '&mdash;': '&#8212;',
  '&ndash;': '&#8211;',
  '&times;': '&#215;',
  '&div;': '&#247;',
  '&plusmn;': '&#177;',
  '&minus;': '&#8722;',
  '&middot;': '&#183;',
  '&le;': '&#8804;',
  '&ge;': '&#8805;',
  '&ne;': '&#8800;',
  '&approx;': '&#8776;',
  '&infin;': '&#8734;',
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

function normalizeHtmlEntities(xml) {
  return String(xml).replace(/&[a-zA-Z]+;/g, (ent) => HTML_ENTITY_MAP[ent] || ent);
}

/**
 * Strip \tag{...} or \tag*{...} from display LaTeX and return { cleanLatex, tag }.
 * Handles nested braces inside the tag content.
 * @param {string} latex
 * @returns {{ cleanLatex: string, tag: string|null }}
 */
function extractEquationTag(latex) {
  const input = String(latex ?? '');
  const re = /\\tag\s*\*?\s*\{/g;
  let match;
  let lastTag = null;
  const spans = [];

  while ((match = re.exec(input)) !== null) {
    let i = match.index + match[0].length;
    let depth = 1;
    while (i < input.length && depth > 0) {
      if (input[i] === '\\' && i + 1 < input.length) {
        i += 2;
        continue;
      }
      if (input[i] === '{') depth++;
      else if (input[i] === '}') depth--;
      i++;
    }
    if (depth === 0) {
      lastTag = input.slice(match.index + match[0].length, i - 1).trim();
      spans.push([match.index, i]);
      re.lastIndex = i;
    }
  }

  if (spans.length === 0) {
    return { cleanLatex: input.trim(), tag: null };
  }

  let out = '';
  let cursor = 0;
  for (const [start, end] of spans) {
    out += input.slice(cursor, start);
    cursor = end;
  }
  out += input.slice(cursor);

  return { cleanLatex: out.trim(), tag: lastTag };
}

function getTagName(node) {
  if (!node || typeof node !== 'object') return null;
  for (const k of Object.keys(node)) {
    if (k !== ':@' && k !== '#text') return k;
  }
  return null;
}

function getChildren(node) {
  const tag = getTagName(node);
  if (!tag) return [];
  const val = node[tag];
  return Array.isArray(val) ? val : [];
}

function setChildren(node, children) {
  const tag = getTagName(node);
  if (tag) node[tag] = children;
}

function getAttrs(node) {
  return (node && node[':@']) || {};
}

function makeNode(tag, children = [], attrs = null) {
  const obj = { [tag]: children };
  if (attrs && Object.keys(attrs).length > 0) {
    obj[':@'] = attrs;
  }
  return obj;
}

function makeText(text) {
  return { '#text': String(text) };
}

function collectText(node) {
  if (!node) return '';
  if (typeof node['#text'] === 'string') return node['#text'];
  const kids = getChildren(node);
  return kids.map(collectText).join('');
}

function decodedCharLength(s) {
  const decoded = String(s)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
  return Array.from(decoded).length;
}

function isNaryBase(node) {
  const text = collectText(node).replace(/[\u2061-\u2064\u200B\s]/g, '');
  return NARY_REGEXP.test(text);
}

function isNaryScriptNode(node) {
  const tag = getTagName(node);
  if (!tag || !NARY_SCRIPT_TAGS.has(tag)) return false;
  const attrs = getAttrs(node);
  if (String(attrs['@_accent'] || '').toLowerCase() === 'true') return false;
  if (String(attrs['@_accentunder'] || '').toLowerCase() === 'true') return false;
  const kids = getChildren(node);
  if (!kids.length) return false;
  return isNaryBase(kids[0]);
}

function isZeroWidthMspace(node) {
  if (getTagName(node) !== 'mspace') return false;
  const w = String(getAttrs(node)['@_width'] || '').trim();
  return w === '' || /^0(?:px|pt|em|rem)?$/i.test(w);
}

function isInvisibleMo(node) {
  if (getTagName(node) !== 'mo') return false;
  const kids = getChildren(node);
  if (kids.some((k) => getTagName(k) !== null)) return false;
  const txt = collectText(node);
  // Keep empty postfix stretchy fence <mo fence="true" form="postfix" stretchy="true"></mo>
  const attrs = getAttrs(node);
  if (attrs['@_fence'] === 'true') return false;
  return INVISIBLE_MO_RE.test(txt);
}

function isStopMo(node) {
  if (getTagName(node) !== 'mo') return false;
  const txt = collectText(node).trim();
  return STOP_MO_TOKENS.has(txt);
}

function isBinomInside(kids) {
  const nonSpace = kids.filter((k) => getTagName(k) !== null);
  return (
    nonSpace.length === 1 &&
    getTagName(nonSpace[0]) === 'mfrac' &&
    String(getAttrs(nonSpace[0])['@_linethickness'] || '') === '0'
  );
}

/**
 * Preprocess temml/MathML XML before mathml2omml conversion:
 * - Normalize stray HTML entities
 * - Unwrap <mpadded>
 * - Strip invisible function-application <mo> and zero-width <mspace>
 * - Flatten nested <mo> emitted by \mathop{\max} / \mathop{\sum}
 * - Normalize linethickness="0px|0pt|0em" -> "0"
 * - Mark single-char <mover> accents so mathml2omml produces native <m:acc>
 * - Unwrap single-child <mrow> around n-ary operators and wrap summand/integrand in <mrow>
 * - Convert matching stretchy fence pairs into sentinel markers for <m:d>
 * @param {string} mathml
 * @returns {string}
 */
function preprocessMathml(mathml) {
  const normalized = normalizeHtmlEntities(mathml);
  let ast;
  try {
    ast = xmlParser.parse(normalized);
  } catch {
    return normalized;
  }

  let fenceSeq = 0;

  function transformChildren(nodes) {
    const step1 = [];
    for (const raw of nodes) {
      const transformed = transformNode(raw);
      if (Array.isArray(transformed)) {
        step1.push(...transformed);
      } else if (transformed) {
        step1.push(transformed);
      }
    }

    // Unwrap <mrow> containing a single n-ary operator/script
    const step2 = [];
    for (const n of step1) {
      if (getTagName(n) === 'mrow') {
        const kids = getChildren(n).filter((k) => !(typeof k['#text'] === 'string' && !k['#text'].trim()));
        if (kids.length === 1 && isNaryScriptNode(kids[0])) {
          step2.push(kids[0]);
          continue;
        }
      }
      step2.push(n);
    }

    // Bind n-ary operator's following summand/integrand into a single <mrow>
    const step3 = [];
    for (let i = 0; i < step2.length; i++) {
      const cur = step2[i];
      step3.push(cur);
      if (!isNaryScriptNode(cur)) continue;

      // Skip immediate whitespace or <mspace> between n-ary operator and its body
      let j = i + 1;
      while (j < step2.length) {
        const nxt = step2[j];
        if (typeof nxt['#text'] === 'string' && !nxt['#text'].trim()) {
          j++;
          continue;
        }
        if (getTagName(nxt) === 'mspace') {
          j++;
          continue;
        }
        break;
      }

      const body = [];
      while (j < step2.length) {
        const cand = step2[j];
        if (isStopMo(cand)) break;
        const txt = getTagName(cand) === 'mtext' ? collectText(cand) : '';
        if (FENCE_CLOSE_RE.test(txt)) break;
        body.push(cand);
        j++;
      }

      if (body.length > 0) {
        if (body.length === 1 && getTagName(body[0]) === 'mrow') {
          step3.push(body[0]);
        } else {
          step3.push(makeNode('mrow', body));
        }
        i = j - 1;
      } else {
        i = j - 1;
      }
    }

    return step3;
  }

  function transformNode(node) {
    if (!node || typeof node !== 'object') return node;
    const tag = getTagName(node);
    if (!tag) return node;

    if (isZeroWidthMspace(node) || isInvisibleMo(node)) {
      return null;
    }

    // First recurse on children
    const origChildren = getChildren(node);
    let children = transformChildren(origChildren);

    // Unwrap <mpadded>
    if (tag === 'mpadded') {
      return children;
    }

    // Normalize mathvariant="normal" -> fontstyle="normal" so mathml2omml emits m:val="p" instead of "undefined"
    if (node[':@'] && node[':@']['@_mathvariant'] === 'normal') {
      delete node[':@']['@_mathvariant'];
      node[':@']['@_fontstyle'] = 'normal';
    }

    // Normalize linethickness="0px|0pt|0em" -> "0" on <mfrac>
    if (tag === 'mfrac' && node[':@'] && node[':@']['@_linethickness']) {
      const lt = String(node[':@']['@_linethickness']).trim();
      if (/^0(?:px|pt|em|rem)?$/i.test(lt)) {
        node[':@']['@_linethickness'] = '0';
      }
    }

    // Flatten nested <mo> emitted by temml for \mathop{\max} or \mathop{\sum}
    if (tag === 'mo') {
      const elemKids = children.filter((c) => getTagName(c) !== null);
      if (elemKids.length > 0) {
        let inner = elemKids;
        if (inner.length === 1 && getTagName(inner[0]) === 'mrow') {
          inner = getChildren(inner[0]).filter((c) => getTagName(c) !== null);
        }
        if (inner.length === 1 && ['mo', 'mi', 'mn'].includes(getTagName(inner[0]))) {
          const single = inner[0];
          const outerAttrs = getAttrs(node);
          if (outerAttrs['@_movablelimits'] && !getAttrs(single)['@_movablelimits']) {
            single[':@'] = { ...(single[':@'] || {}), '@_movablelimits': outerAttrs['@_movablelimits'] };
          }
          return single;
        }
        return makeNode('mrow', inner.length ? inner : children);
      }
    }

    // Normalize single-char accents on <mover>
    if (tag === 'mover' && children.length === 2) {
      const [base, over] = children;
      const attrs = getAttrs(node);
      if (!attrs['@_accent'] && !isNaryBase(base) && getTagName(over) === 'mo') {
        const overTxt = collectText(over).trim();
        if (ACCENT_CHARS.has(overTxt)) {
          node[':@'] = { ...attrs, '@_accent': 'true' };
          if (overTxt === '\u203E' || overTxt === '\u00AF') {
            setChildren(over, [makeText('\u0304')]);
          }
        }
      }
    }

    // Detect matching stretchy fence pairs in <mrow>:
    // <mrow><mo fence="true" form="prefix" stretchy="true">OPEN</mo> ... <mo fence="true" form="postfix" stretchy="true">CLOSE</mo></mrow>
    if (tag === 'mrow') {
      const elems = children.filter((c) => !(typeof c['#text'] === 'string' && !c['#text'].trim()));
      if (elems.length >= 2) {
        const first = elems[0];
        const last = elems[elems.length - 1];
        const fAttrs = getAttrs(first);
        const lAttrs = getAttrs(last);
        const middle = elems.slice(1, -1);

        const isPrefixFence =
          getTagName(first) === 'mo' &&
          fAttrs['@_fence'] === 'true' &&
          (fAttrs['@_form'] === 'prefix' || fAttrs['@_form'] === undefined) &&
          (fAttrs['@_stretchy'] === 'true' || isBinomInside(middle));

        const isPostfixFence =
          getTagName(last) === 'mo' &&
          lAttrs['@_fence'] === 'true' &&
          (lAttrs['@_form'] === 'postfix' || lAttrs['@_form'] === undefined) &&
          (lAttrs['@_stretchy'] === 'true' || isBinomInside(middle));

        if (isPrefixFence && isPostfixFence) {
          const openChar = collectText(first).trim();
          const closeChar = collectText(last).trim();
          if (decodedCharLength(openChar) <= 1 && decodedCharLength(closeChar) <= 1) {
            if (!openChar && !closeChar) {
              children = middle;
            } else {
              const id = ++fenceSeq;
              const innerGroup =
                middle.length === 1 && getTagName(middle[0]) === 'mrow'
                  ? middle[0]
                  : makeNode('mrow', middle);
              children = [
                makeNode('mtext', [makeText(`⟦OMML_FENCE_OPEN:${id}:${openChar}⟧`)]),
                innerGroup,
                makeNode('mtext', [makeText(`⟦OMML_FENCE_CLOSE:${id}:${closeChar}⟧`)]),
              ];
            }
          }
        }
      }
    }

    setChildren(node, children);
    return node;
  }

  const transformed = transformChildren(ast);
  return xmlBuilder.build(transformed);
}

function escapeXmlAttr(val) {
  return String(val)
    .replace(/&(?!lt;|gt;|amp;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function ensureOMathNamespaces(omml) {
  let result = omml.trim();
  // Unwrap <m:oMathPara> if present
  const paraMatch = result.match(/<m:oMathPara\b[^>]*>([\s\S]*?)<\/m:oMathPara>/);
  if (paraMatch) {
    const innerMatch = paraMatch[1].match(/<m:oMath\b[\s\S]*<\/m:oMath>/);
    if (innerMatch) result = innerMatch[0];
  }

  result = result.replace(/^<m:oMath\b([^>]*)>/, (_, attrs) => {
    let a = attrs || '';
    if (!/\bxmlns:m=/.test(a)) a += ` xmlns:m="${MATH_NS}"`;
    if (!/\bxmlns:w=/.test(a)) a += ` xmlns:w="${WORD_NS}"`;
    return `<m:oMath${a}>`;
  });
  return result;
}

function splitFenceSentinelRuns(nodeList) {
  const out = [];
  for (const node of nodeList) {
    if (getTagName(node) !== 'm:r') {
      out.push(node);
      continue;
    }
    const kids = getChildren(node);
    const tNode = kids.find((k) => getTagName(k) === 'm:t');
    if (!tNode) {
      out.push(node);
      continue;
    }
    const txt = collectText(tNode);
    if (!txt.includes('⟦OMML_FENCE_')) {
      out.push(node);
      continue;
    }
    const parts = txt.split(FENCE_SPLIT_RE).filter((p) => p.length > 0);
    if (parts.length <= 1) {
      out.push(node);
      continue;
    }
    const otherProps = kids.filter((k) => getTagName(k) !== 'm:t');
    for (const part of parts) {
      const clonedProps = JSON.parse(JSON.stringify(otherProps));
      const newT = makeNode('m:t', [makeText(part)], { '@_xml:space': 'preserve' });
      out.push(makeNode('m:r', [...clonedProps, newT]));
    }
  }
  return out;
}

function getFenceSentinel(node) {
  if (getTagName(node) !== 'm:r') return null;
  const tNode = getChildren(node).find((k) => getTagName(k) === 'm:t');
  if (!tNode) return null;
  const txt = collectText(tNode);
  let m = txt.match(FENCE_OPEN_RE);
  if (m) return { kind: 'open', id: m[1], ch: m[2] };
  m = txt.match(FENCE_CLOSE_RE);
  if (m) return { kind: 'close', id: m[1], ch: m[2] };
  return null;
}

function isEmptyMathRun(node) {
  if (getTagName(node) !== 'm:r') return false;
  const kids = getChildren(node);
  const tNodes = kids.filter((k) => getTagName(k) === 'm:t');
  if (tNodes.length === 0) {
    // Keep runs containing non-text elements like <w:br/> or <w:sym/>
    return kids.every((k) => ['m:rPr', 'w:rPr'].includes(getTagName(k)));
  }
  return tNodes.every((t) => collectText(t).length === 0);
}

/**
 * Post-process OMML string:
 * - Unwrap <m:oMathPara> if present
 * - Ensure xmlns:m and xmlns:w on <m:oMath>
 * - Convert fence sentinels to native <m:d> stretchy delimiters
 * - Fix mathml2omml <m:scrLvl> -> <m:argSz> and <m:sSup>/<m:sub> bugs
 * - Remove empty <m:r><m:t xml:space="preserve"></m:t></m:r> runs
 * @param {string} omml
 * @returns {string}
 */
function postprocessOmml(omml) {
  let cleaned = ensureOMathNamespaces(normalizeHtmlEntities(omml));
  let ast;
  try {
    ast = xmlParser.parse(cleaned);
  } catch {
    return cleaned.replace(/<m:r>(?:<m:rPr>[\s\S]*?<\/m:rPr>)?<m:t[^>]*><\/m:t><\/m:r>/g, '');
  }

  function processChildren(rawKids) {
    // Split any <m:r> that merged multiple fence sentinels
    const splitKids = splitFenceSentinelRuns(rawKids);

    // Recurse into child elements first
    const recursed = [];
    for (const k of splitKids) {
      const tag = getTagName(k);
      if (!tag) {
        recursed.push(k);
        continue;
      }

      // Fix mathml2omml's m:scrLvl -> m:argSz (shared-math.xsd CT_OMathArgPr)
      if (tag === 'm:scrLvl') {
        recursed.push(makeNode('m:argSz', getChildren(k), getAttrs(k)));
        continue;
      }

      // Fix mathml2omml's m:sSup -> m:sub typo on m:bar
      const fixedKids = processChildren(getChildren(k));
      if (tag === 'm:sSup') {
        for (const fk of fixedKids) {
          if (getTagName(fk) === 'm:sub') {
            fk['m:sup'] = fk['m:sub'];
            delete fk['m:sub'];
          }
        }
      }

      // Fix mathml2omml CT_RPR: <m:nor/> and <m:scr>/<m:sty> are mutually exclusive (<xsd:choice>)
      if (tag === 'm:rPr') {
        for (const fk of fixedKids) {
          if (getTagName(fk) === 'm:sty' && fk[':@']) {
            const val = fk[':@']['@_m:val'];
            if (!['p', 'b', 'i', 'bi'].includes(val)) {
              fk[':@']['@_m:val'] = 'p';
            }
          }
        }
        const hasStyOrScr = fixedKids.some((c) => ['m:sty', 'm:scr'].includes(getTagName(c)));
        if (hasStyOrScr) {
          for (let idx = fixedKids.length - 1; idx >= 0; idx--) {
            if (getTagName(fixedKids[idx]) === 'm:nor') fixedKids.splice(idx, 1);
          }
        }
      }

      // Drop empty <w:rPr/> or <m:rPr/>
      if ((tag === 'w:rPr' || tag === 'm:rPr') && fixedKids.length === 0) {
        continue;
      }

      // Fix mathml2omml CT_R: <m:rPr> MUST precede <w:rPr>
      if (tag === 'm:r') {
        const mRPr = fixedKids.filter((c) => getTagName(c) === 'm:rPr');
        const wRPr = fixedKids.filter((c) => getTagName(c) === 'w:rPr');
        const rest = fixedKids.filter((c) => !['m:rPr', 'w:rPr'].includes(getTagName(c)));
        setChildren(k, [...mRPr, ...wRPr, ...rest]);
      } else {
        setChildren(k, fixedKids);
      }

      if (!isEmptyMathRun(k)) {
        recursed.push(k);
      }
    }

    // Pair matching OPEN:id and CLOSE:id sentinels inside-out using a stack
    const frames = [{ sentinel: null, nodes: [] }];
    for (const node of recursed) {
      const sent = getFenceSentinel(node);
      if (sent && sent.kind === 'open') {
        frames.push({ sentinel: sent, nodes: [] });
        continue;
      }
      if (sent && sent.kind === 'close') {
        // Find matching open frame from top of stack
        let matchIdx = -1;
        for (let fi = frames.length - 1; fi >= 1; fi--) {
          if (frames[fi].sentinel.id === sent.id) {
            matchIdx = fi;
            break;
          }
        }
        if (matchIdx !== -1) {
          // Flush any unclosed frames above matchIdx back into matchIdx
          while (frames.length - 1 > matchIdx) {
            const unclosed = frames.pop();
            if (unclosed.sentinel.ch) {
              frames[frames.length - 1].nodes.push(
                makeNode('m:r', [makeNode('m:t', [makeText(unclosed.sentinel.ch)], { '@_xml:space': 'preserve' })])
              );
            }
            frames[frames.length - 1].nodes.push(...unclosed.nodes);
          }
          const matched = frames.pop();
          const dNode = makeNode('m:d', [
            makeNode('m:dPr', [
              makeNode('m:begChr', [], { '@_m:val': escapeXmlAttr(matched.sentinel.ch) }),
              makeNode('m:endChr', [], { '@_m:val': escapeXmlAttr(sent.ch) }),
              makeNode('m:grow', [], { '@_m:val': '1' }),
            ]),
            makeNode('m:e', matched.nodes),
          ]);
          frames[frames.length - 1].nodes.push(dNode);
          continue;
        }
        // Unmatched close sentinel
        if (sent.ch) {
          frames[frames.length - 1].nodes.push(
            makeNode('m:r', [makeNode('m:t', [makeText(sent.ch)], { '@_xml:space': 'preserve' })])
          );
        }
        continue;
      }
      frames[frames.length - 1].nodes.push(node);
    }
    while (frames.length > 1) {
      const unclosed = frames.pop();
      if (unclosed.sentinel.ch) {
        frames[frames.length - 1].nodes.push(
          makeNode('m:r', [makeNode('m:t', [makeText(unclosed.sentinel.ch)], { '@_xml:space': 'preserve' })])
        );
      }
      frames[frames.length - 1].nodes.push(...unclosed.nodes);
    }

    return frames[0].nodes;
  }

  const processed = processChildren(ast);
  const rebuilt = xmlBuilder.build(processed);
  return ensureOMathNamespaces(rebuilt);
}

/**
 * Convert MathML string to post-processed OMML <m:oMath>...</m:oMath> string.
 * @param {string} mathml
 * @returns {string}
 */
function mathmlToOmmlString(mathml) {
  const pre = preprocessMathml(mathml);
  const rawOmml = mml2omml(pre, { disableDecode: true });
  return postprocessOmml(rawOmml);
}

/**
 * Convert LaTeX string to post-processed OMML <m:oMath>...</m:oMath> string.
 * @param {string} latex
 * @param {{ displayMode?: boolean, macros?: object, stripTag?: boolean }} [opts]
 * @returns {string}
 */
function latexToOmmlString(latex, opts = {}) {
  const displayMode = opts.displayMode !== undefined ? Boolean(opts.displayMode) : true;
  const { cleanLatex } = opts.stripTag === false
    ? { cleanLatex: String(latex ?? '').trim() }
    : extractEquationTag(latex);
  const mathml = temml.renderToString(cleanLatex, {
    displayMode,
    xml: true,
    annotate: false,
    throwOnError: false,
    macros: opts.macros || {},
  });
  return mathmlToOmmlString(mathml);
}

/**
 * Convert an <m:oMath> XML string into a docx-compatible XmlComponent,
 * unwrapping ImportedXmlComponent.fromXmlString's rootKey: undefined wrapper.
 * @param {string} omml
 * @returns {object}
 */
function ommlStringToDocxComponent(omml) {
  const comp = ImportedXmlComponent.fromXmlString(omml);
  if (comp && comp.rootKey === undefined && Array.isArray(comp.root) && comp.root.length === 1) {
    return comp.root[0];
  }
  return comp;
}

/**
 * Convert LaTeX string directly to a docx XmlComponent (<m:oMath>) for Paragraph children.
 * Falls back cleanly to a docx Math + MathRun if conversion fails.
 * @param {string} latex
 * @param {{ displayMode?: boolean, macros?: object }} [opts]
 * @returns {object}
 */
function latexToDocxMath(latex, opts = {}) {
  try {
    const omml = latexToOmmlString(latex, opts);
    const comp = ommlStringToDocxComponent(omml);
    if (comp) return comp;
  } catch (err) {
    console.warn(`[omml] LaTeX conversion error for "${String(latex).slice(0, 60)}": ${err.message}`);
  }
  return new DocxMath({ children: [new MathRun(String(latex ?? ''))] });
}

module.exports = {
  extractEquationTag,
  preprocessMathml,
  postprocessOmml,
  mathmlToOmmlString,
  latexToOmmlString,
  ommlStringToDocxComponent,
  latexToDocxMath,
};
