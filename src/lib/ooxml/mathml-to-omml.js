// Pure MIT MathML Core -> OOXML OMML (<m:oMath> / <m:oMathPara>) Recursive Mapper
// Compliant with ECMA-376 Part 1 §22.1 Office Math Markup Language (OMML)
// Zero LGPL/GPL dependencies.

import temml from 'temml';
import { parseXml, escapeXml } from './xml-parser.js';

const MATH_FONT = 'Cambria Math';
const MATH_RPR_FONTS = `<w:rPr><w:rFonts w:ascii="${MATH_FONT}" w:hAnsi="${MATH_FONT}" w:cs="${MATH_FONT}"/></w:rPr>`;

// Large n-ary operators recognized by Word's <m:nary>
const NARY_CHARS = new Set([
  '∫', '∬', '∭', '∮', '∯', '∰',
  '∑', '∏', '∐',
  '⋃', '⋂', '⋁', '⋀', '⨁', '⨂', '⨀', '⨄', '⨆',
]);

// Integrals place limits in subSup position; sums/products/unions use undOvr in display mode
const INTEGRAL_CHARS = new Set(['∫', '∬', '∭', '∮', '∯', '∰']);

// Map spacing accent characters from MathML to Unicode combining diacritics for Word <m:acc>
const ACCENT_MAP = {
  '^': '\u0302',
  'ˆ': '\u0302',
  '\u0302': '\u0302',
  '~': '\u0303',
  '˜': '\u0303',
  '\u0303': '\u0303',
  '¯': '\u0304',
  '‾': '\u0304',
  '\u0304': '\u0304',
  '˙': '\u0307',
  '\u0307': '\u0307',
  '¨': '\u0308',
  '\u0308': '\u0308',
  'ˇ': '\u030C',
  '\u030C': '\u030C',
  '˘': '\u0306',
  '\u0306': '\u0306',
  '´': '\u0301',
  '\u0301': '\u0301',
  '`': '\u0300',
  '\u0300': '\u0300',
  '→': '\u20D7',
  '\u20D7': '\u20D7',
  '←': '\u20D6',
  '\u20D6': '\u20D6',
  '↔': '\u20E1',
  '\u20E1': '\u20E1',
};

// Characters that terminate an integrand/summand when grouping siblings into <m:nary><m:e>
const NARY_STOP_OPS = new Set([
  '=', '≠', '<', '>', '≤', '≥', '≈', '≡', '∼', '∝', '→', '⇒', '⇔',
  ',', ';', ':',
]);

// Strip invisible MathML operators that can render as boxes in some fonts
function cleanMathText(str) {
  return str.replace(/[\u2061\u2062\u2063\u2064]/g, '');
}

function getText(node) {
  if (!node) return '';
  if (node.type === 'text') return node.value;
  return (node.children || []).map(getText).join('');
}

function getElementChildren(node) {
  return (node?.children || []).filter((c) => c.type === 'element');
}

function buildMathRun(rawText, { normal = false, plain = false, style = null, script = null, align = false } = {}) {
  const text = cleanMathText(rawText);
  if (!text) return '';

  // Strict ECMA-376 CT_RPR child order: m:lit, m:nor, m:scr, m:sty, m:brk, m:aln
  let mrPrInner = '';
  if (normal) {
    mrPrInner += '<m:nor/>';
  } else {
    if (script) {
      mrPrInner += `<m:scr m:val="${escapeXml(script)}"/>`;
    }
    if (style) {
      mrPrInner += `<m:sty m:val="${escapeXml(style)}"/>`;
    } else if (plain) {
      mrPrInner += '<m:sty m:val="p"/>';
    }
  }
  if (align) {
    mrPrInner += '<m:aln/>';
  }

  const mrPr = mrPrInner ? `<m:rPr>${mrPrInner}</m:rPr>` : '';
  const needsSpacePreserve = /^\s|\s$|\s{2}|\u00A0/.test(text);
  const tTag = needsSpacePreserve
    ? `<m:t xml:space="preserve">${escapeXml(text)}</m:t>`
    : `<m:t>${escapeXml(text)}</m:t>`;

  return `<m:r>${mrPr}${MATH_RPR_FONTS}${tTag}</m:r>`;
}

function unwrapSingleMrow(node) {
  let cur = node;
  while (cur && cur.type === 'element' && (cur.tag === 'mrow' || cur.tag === 'mstyle')) {
    const els = getElementChildren(cur);
    if (els.length === 1 && !hasNonWhitespaceText(cur)) {
      cur = els[0];
    } else {
      break;
    }
  }
  return cur;
}

function hasNonWhitespaceText(node) {
  return (node.children || []).some((c) => c.type === 'text' && c.value.trim() !== '');
}

/**
 * Inspect whether a node (possibly wrapped in a single-child mrow) is a n-ary operator with limits.
 * Returns { chr, subNode, supNode, isUnderOver } or null.
 */
function extractNary(node) {
  const inner = unwrapSingleMrow(node);
  if (!inner || inner.type !== 'element') return null;

  if (inner.tag === 'mo') {
    const ch = cleanMathText(getText(inner)).trim();
    if (NARY_CHARS.has(ch)) {
      return { chr: ch, subNode: null, supNode: null, isUnderOver: !INTEGRAL_CHARS.has(ch) };
    }
    return null;
  }

  const kids = getElementChildren(inner);
  if (
    inner.tag === 'msubsup' ||
    inner.tag === 'munderover' ||
    inner.tag === 'msub' ||
    inner.tag === 'msup' ||
    inner.tag === 'munder' ||
    inner.tag === 'mover'
  ) {
    const base = unwrapSingleMrow(kids[0]);
    if (base && base.tag === 'mo') {
      const ch = cleanMathText(getText(base)).trim();
      if (NARY_CHARS.has(ch)) {
        const isUnderOver = inner.tag === 'munderover' || inner.tag === 'munder' || inner.tag === 'mover';
        let subNode = null;
        let supNode = null;
        if (inner.tag === 'msubsup' || inner.tag === 'munderover') {
          subNode = kids[1] || null;
          supNode = kids[2] || null;
        } else if (inner.tag === 'msub' || inner.tag === 'munder') {
          subNode = kids[1] || null;
        } else if (inner.tag === 'msup' || inner.tag === 'mover') {
          supNode = kids[1] || null;
        }
        return { chr: ch, subNode, supNode, isUnderOver };
      }
    }
  }
  return null;
}

/**
 * Build <m:nary> with STRICT ECMA-376 child order:
 * 1. <m:naryPr> (m:chr -> m:limLoc -> m:grow -> m:subHide -> m:supHide)
 * 2. <m:sub>
 * 3. <m:sup>
 * 4. <m:e>
 */
function buildNary(info, bodyOmml, ctx) {
  const { chr, subNode, supNode, isUnderOver } = info;
  const limLoc = INTEGRAL_CHARS.has(chr)
    ? 'subSup'
    : (isUnderOver && ctx.displayMode ? 'undOvr' : 'subSup');

  let naryPr = `<m:chr m:val="${escapeXml(chr)}"/>`;
  naryPr += `<m:limLoc m:val="${limLoc}"/>`;
  naryPr += '<m:grow m:val="1"/>';
  if (!subNode) naryPr += '<m:subHide m:val="1"/>';
  if (!supNode) naryPr += '<m:supHide m:val="1"/>';

  const subXml = subNode ? convertNode(subNode, { ...ctx, displayMode: false }) : '';
  const supXml = supNode ? convertNode(supNode, { ...ctx, displayMode: false }) : '';

  return (
    `<m:nary>` +
    `<m:naryPr>${naryPr}</m:naryPr>` +
    `<m:sub>${subXml}</m:sub>` +
    `<m:sup>${supXml}</m:sup>` +
    `<m:e>${bodyOmml}</m:e>` +
    `</m:nary>`
  );
}

/**
 * Check if an <mrow>'s children represent a fenced group:
 * first child <mo fence="true" form="prefix"> ... last child <mo fence="true" form="postfix">
 */
function isFencedMrow(els) {
  if (els.length < 2) return false;
  const first = els[0];
  const last = els[els.length - 1];
  if (first.tag !== 'mo' || last.tag !== 'mo') return false;
  const firstIsOpen = first.attrs.fence === 'true' && first.attrs.form === 'prefix';
  const lastIsClose = last.attrs.fence === 'true' && last.attrs.form === 'postfix';
  if (!firstIsOpen || !lastIsClose) return false;
  // Make sure there is no intermediate unmatched closing/opening fence at top level of this mrow
  return true;
}

function buildDelimiter(begChr, endChr, innerElementsOmml, sepChr = null) {
  // Strict ECMA-376 CT_DPr order: m:begChr -> m:sepChr -> m:endChr -> m:grow -> m:shp
  let dPr = `<m:begChr m:val="${escapeXml(begChr)}"/>`;
  if (sepChr !== null) {
    dPr += `<m:sepChr m:val="${escapeXml(sepChr)}"/>`;
  }
  dPr += `<m:endChr m:val="${escapeXml(endChr)}"/>`;

  const eTags = innerElementsOmml.map((content) => `<m:e>${content}</m:e>`).join('');
  return `<m:d><m:dPr>${dPr}</m:dPr>${eTags}</m:d>`;
}

/**
 * Convert a sequence of sibling element nodes (e.g. inside <mrow> or <math>),
 * intelligently grouping <m:nary> operators with their following operand terms.
 */
function convertSiblingList(els, ctx) {
  let out = '';
  let i = 0;

  while (i < els.length) {
    const node = els[i];
    const naryInfo = extractNary(node);

    if (naryInfo) {
      // Collect following sibling nodes that belong to the integrand / summand
      // Stop at relational/punctuation operators (=, ,, ;, etc.) or top-level binary + / -
      // (after at least one operand token has been collected).
      const bodyNodes = [];
      let j = i + 1;
      while (j < els.length) {
        const next = els[j];
        if (next.tag === 'mo') {
          const op = cleanMathText(getText(next)).trim();
          if (NARY_STOP_OPS.has(op)) break;
          if (bodyNodes.length > 0 && (op === '+' || op === '-' || op === '−' || op === '±')) {
            break;
          }
        }
        // Stop before another standalone nary if preceded by quad/comma
        if (next.tag === 'mspace') {
          const w = parseFloat(next.attrs.width || '0');
          if (bodyNodes.length > 0 && w >= 1) break;
        }
        bodyNodes.push(next);
        j++;
      }
      const bodyOmml = convertSiblingList(bodyNodes, ctx);
      out += buildNary(naryInfo, bodyOmml, ctx);
      i = j;
      continue;
    }

    out += convertNode(node, ctx);
    i++;
  }

  return out;
}

function getColumnAlignment(tdNode) {
  const cls = tdNode.attrs?.class || '';
  const align = tdNode.attrs?.columnalign || '';
  if (align === 'left' || cls.includes('tml-left')) return 'left';
  if (align === 'right' || cls.includes('tml-right')) return 'right';
  return 'center';
}

function isAlignedTable(rowCells, ctx) {
  // Detect LaTeX \begin{aligned} / \begin{align*}:
  // Not inside delimiter brackets (bmatrix/cases), 2+ even columns with alternating right/left alignments
  if (ctx.inDelimiter) return false;
  if (rowCells.length === 0) return false;
  const colCount = Math.max(...rowCells.map((r) => r.length), 0);
  if (colCount < 2 || colCount % 2 !== 0) return false;

  for (const cells of rowCells) {
    if (cells.length >= 2) {
      const a0 = getColumnAlignment(cells[0]);
      const a1 = getColumnAlignment(cells[1]);
      if (a0 === 'right' && a1 === 'left') return true;
    }
  }
  return false;
}

/**
 * Inject <m:aln/> into the very first <m:r> of an OMML fragment (for <m:eqArr> alignment on '=').
 */
function markFirstRunAligned(ommlFragment) {
  // Insert <m:aln/> at the end of the first <m:rPr>...</m:rPr>, or add <m:rPr><m:aln/></m:rPr> right after <m:r>
  let replaced = false;
  return ommlFragment.replace(/<m:r>(<m:rPr>([\s\S]*?)<\/m:rPr>)?/, (full, rprTag, inner) => {
    if (replaced) return full;
    replaced = true;
    if (rprTag) {
      return `<m:r><m:rPr>${inner}<m:aln/></m:rPr>`;
    }
    return `<m:r><m:rPr><m:aln/></m:rPr>`;
  });
}

function convertTable(node, ctx) {
  const rows = getElementChildren(node).filter((c) => c.tag === 'mtr' || c.tag === 'mlabeledtr');
  if (rows.length === 0) return '';

  const rowCells = rows.map((tr) =>
    getElementChildren(tr).filter((c) => c.tag === 'mtd')
  );
  const colCount = Math.max(...rowCells.map((r) => r.length), 1);

  // Convert \begin{aligned} -> native OOXML <m:eqArr> (Equation Array)
  // Prevents binary-operator syntax errors in LibreOffice and gives true '=' vertical alignment in Word!
  if (isAlignedTable(rowCells, ctx)) {
    const eqRows = rowCells.map((cells) => {
      const parts = [];
      for (let c = 0; c < cells.length; c++) {
        let cellOmml = convertSiblingList(getElementChildren(cells[c]), ctx);
        // Prevent missing-left-operand syntax markers in LibreOffice when a continuation line starts with '&='
        if (c % 2 === 0 && !cellOmml && cells[c + 1]) {
          cellOmml = buildMathRun(' ', { normal: true });
        }
        // Mark the alignment point at the start of every odd (right-hand-side) column (typically '=')
        if (c % 2 === 1 && cellOmml) {
          cellOmml = markFirstRunAligned(cellOmml);
        }
        if (c >= 2 && c % 2 === 0) {
          // Separation between multiple alignment column pairs
          parts.push(buildMathRun('\u2003\u2003', { normal: true }));
        }
        parts.push(cellOmml);
      }
      return `<m:e>${parts.join('')}</m:e>`;
    });
    return `<m:eqArr><m:eqArrPr><m:baseJc m:val="center"/></m:eqArrPr>${eqRows.join('')}</m:eqArr>`;
  }

  // Standard matrix / cases -> <m:m> with per-column <m:mcs> alignment
  const colAligns = [];
  for (let c = 0; c < colCount; c++) {
    let align = 'center';
    for (const cells of rowCells) {
      if (cells[c]) {
        align = getColumnAlignment(cells[c]);
        break;
      }
    }
    colAligns.push(align);
  }

  const mcXml = colAligns
    .map(
      (jc) =>
        `<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="${jc}"/></m:mcPr></m:mc>`
    )
    .join('');
  const mPr = `<m:mPr><m:mcs>${mcXml}</m:mcs></m:mPr>`;

  const mrXml = rowCells
    .map((cells) => {
      const eList = [];
      for (let c = 0; c < colCount; c++) {
        const cell = cells[c];
        const cellOmml = cell ? convertSiblingList(getElementChildren(cell), ctx) : '';
        eList.push(`<m:e>${cellOmml}</m:e>`);
      }
      return `<m:mr>${eList.join('')}</m:mr>`;
    })
    .join('');

  return `<m:m>${mPr}${mrXml}</m:m>`;
}

function convertMspace(node) {
  const wAttr = node.attrs?.width || '';
  if (!wAttr) return '';
  const num = parseFloat(wAttr);
  if (Number.isNaN(num) || num <= 0) return '';
  // Approximate em widths using Unicode space characters inside a normal run
  if (wAttr.endsWith('em')) {
    if (num >= 1.8) return buildMathRun('\u2003\u2003', { normal: true }); // \qquad
    if (num >= 0.9) return buildMathRun('\u2003', { normal: true });       // \quad
    if (num >= 0.25) return buildMathRun('\u2002', { normal: true });      // medium/thick space
    return buildMathRun('\u2009', { normal: true });                        // thin space \,
  }
  return '';
}

function convertNode(node, ctx) {
  if (!node) return '';
  if (node.type === 'text') {
    const t = node.value.trim();
    return t ? buildMathRun(t, { plain: true }) : '';
  }

  const tag = node.tag;
  const els = getElementChildren(node);

  switch (tag) {
    case 'math':
    case 'mstyle':
    case 'mpadded':
    case 'mphantom': {
      return convertSiblingList(els, ctx);
    }

    case 'semantics': {
      // Only convert the primary presentation child (first element), skip <annotation>
      return els.length > 0 ? convertNode(els[0], ctx) : '';
    }

    case 'annotation':
    case 'annotation-xml':
      return '';

    case 'mrow': {
      if (isFencedMrow(els)) {
        const beg = cleanMathText(getText(els[0])).trim();
        const end = cleanMathText(getText(els[els.length - 1])).trim();
        const middle = els.slice(1, -1);
        const innerOmml = convertSiblingList(middle, { ...ctx, inDelimiter: true });
        return buildDelimiter(beg, end, [innerOmml]);
      }
      return convertSiblingList(els, ctx);
    }

    case 'mfenced': {
      const open = node.attrs.open ?? '(';
      const close = node.attrs.close ?? ')';
      const sep = node.attrs.separators ?? ',';
      const parts = els.map((child) => convertNode(child, { ...ctx, inDelimiter: true }));
      return buildDelimiter(open, close, parts.length ? parts : [''], sep[0] || ',');
    }

    case 'mi': {
      const text = cleanMathText(getText(node));
      if (!text) return '';
      const mv = node.attrs.mathvariant || '';
      // Multi-char identifiers (sin, cos, det, log, max, etc.) or mathvariant="normal" render upright
      // Using <m:nor/> ensures upright rendering in BOTH Microsoft Word and LibreOffice
      const isMultiChar = [...text].length > 1;
      if (mv === 'normal' || isMultiChar) {
        return buildMathRun(text, { normal: true });
      }
      if (mv === 'bold') {
        return buildMathRun(text, { style: 'b' });
      }
      if (mv === 'bold-italic') {
        return buildMathRun(text, { style: 'bi' });
      }
      if (mv === 'script') {
        return buildMathRun(text, { script: 'script' });
      }
      if (mv === 'double-struck') {
        return buildMathRun(text, { script: 'double-struck' });
      }
      if (mv === 'fraktur') {
        return buildMathRun(text, { script: 'fraktur' });
      }
      if (mv === 'monospace') {
        return buildMathRun(text, { script: 'monospace', style: 'p' });
      }
      // Single letter defaults to italic in OMML (Unicode bold/script chars retain their glyphs in Cambria Math)
      return buildMathRun(text);
    }

    case 'mn': {
      const text = cleanMathText(getText(node));
      return buildMathRun(text, { plain: true });
    }

    case 'mo': {
      const text = cleanMathText(getText(node));
      if (!text) return '';
      // Standalone n-ary operator (rare when not inside mrow/msubsup)
      if (NARY_CHARS.has(text.trim())) {
        return buildNary({ chr: text.trim(), subNode: null, supNode: null, isUnderOver: false }, '', ctx);
      }
      return buildMathRun(text, { plain: true });
    }

    case 'mtext': {
      const text = getText(node);
      return buildMathRun(text, { normal: true });
    }

    case 'mspace':
      return convertMspace(node);

    case 'mfrac': {
      const num = els[0] ? convertNode(els[0], ctx) : '';
      const den = els[1] ? convertNode(els[1], ctx) : '';
      const lt = node.attrs.linethickness;
      let fPr = '';
      if (lt === '0' || lt === '0px' || lt === '0pt' || lt === '0em') {
        fPr = '<m:fPr><m:type m:val="noBar"/></m:fPr>';
      }
      // Strict ECMA-376 order: m:fPr -> m:num -> m:den
      return `<m:f>${fPr}<m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
    }

    case 'msqrt': {
      const body = convertSiblingList(els, ctx);
      // Strict ECMA-376 order: m:radPr -> m:deg -> m:e
      return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${body}</m:e></m:rad>`;
    }

    case 'mroot': {
      const body = els[0] ? convertNode(els[0], ctx) : '';
      const deg = els[1] ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      // Strict ECMA-376 order: m:radPr -> m:deg -> m:e
      return `<m:rad><m:radPr/><m:deg>${deg}</m:deg><m:e>${body}</m:e></m:rad>`;
    }

    case 'msup': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const sup = els[1] ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      return `<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
    }

    case 'msub': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const sub = els[1] ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      return `<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
    }

    case 'msubsup': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const sub = els[1] ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      const sup = els[2] ? convertNode(els[2], { ...ctx, displayMode: false }) : '';
      // Strict ECMA-376 order: m:e -> m:sub -> m:sup
      return `<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;
    }

    case 'munder': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const underNode = els[1];
      const underText = cleanMathText(getText(underNode)).trim();
      if (underText === '_' || underText === '‾' || underText === '̲' || (node.attrs.class || '').includes('underline')) {
        return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${base}</m:e></m:bar>`;
      }
      if (underText === '⏟') {
        return `<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr><m:e>${base}</m:e></m:groupChr>`;
      }
      const lim = underNode ? convertNode(underNode, { ...ctx, displayMode: false }) : '';
      return `<m:limLow><m:e>${base}</m:e><m:lim>${lim}</m:lim></m:limLow>`;
    }

    case 'mover': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const baseNode = els[0];
      const overNode = els[1];
      const base = baseNode ? convertNode(baseNode, ctx) : '';
      const overText = cleanMathText(getText(overNode)).trim();
      const cls = node.attrs.class || '';

      // Overline bar (\overline{AB})
      if (cls.includes('tml-overline') || (overNode?.attrs?.stretchy === 'true' && (overText === '‾' || overText === '¯'))) {
        return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${base}</m:e></m:bar>`;
      }
      // Overbrace
      if (overText === '⏞') {
        return `<m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>${base}</m:e></m:groupChr>`;
      }
      // Single-char math accents (\hat, \bar, \tilde, \vec, \dot, \ddot)
      if (overNode && overNode.tag === 'mo' && ACCENT_MAP[overText]) {
        const comb = ACCENT_MAP[overText];
        return `<m:acc><m:accPr><m:chr m:val="${escapeXml(comb)}"/></m:accPr><m:e>${base}</m:e></m:acc>`;
      }
      const lim = overNode ? convertNode(overNode, { ...ctx, displayMode: false }) : '';
      return `<m:limUpp><m:e>${base}</m:e><m:lim>${lim}</m:lim></m:limUpp>`;
    }

    case 'munderover': {
      const naryInfo = extractNary(node);
      if (naryInfo) return buildNary(naryInfo, '', ctx);
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const sub = els[1] ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      const sup = els[2] ? convertNode(els[2], { ...ctx, displayMode: false }) : '';
      return `<m:limUpp><m:e><m:limLow><m:e>${base}</m:e><m:lim>${sub}</m:lim></m:limLow></m:e><m:lim>${sup}</m:lim></m:limUpp>`;
    }

    case 'mtable':
      return convertTable(node, ctx);

    case 'mtr':
    case 'mtd':
      return convertSiblingList(els, ctx);

    case 'mmultiscripts': {
      // Basic support for pre/post scripts (e.g. mhchem isotopes)
      const base = els[0] ? convertNode(els[0], ctx) : '';
      const sub = els[1] && els[1].tag !== 'none' && els[1].tag !== 'mprescripts' ? convertNode(els[1], { ...ctx, displayMode: false }) : '';
      const sup = els[2] && els[2].tag !== 'none' && els[2].tag !== 'mprescripts' ? convertNode(els[2], { ...ctx, displayMode: false }) : '';
      if (sub && sup) return `<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;
      if (sub) return `<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
      if (sup) return `<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
      return base;
    }

    default:
      return convertSiblingList(els, ctx);
  }
}

/**
 * Convert a MathML string to OOXML OMML (<m:oMath> or <m:oMathPara>).
 */
export function mathmlToOmml(mathmlStr, { displayMode = false } = {}) {
  const ast = parseXml(mathmlStr);
  const inner = convertNode(ast, { displayMode });
  if (displayMode) {
    return (
      `<m:oMathPara>` +
      `<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>` +
      `<m:oMath>${inner}</m:oMath>` +
      `</m:oMathPara>`
    );
  }
  return `<m:oMath>${inner}</m:oMath>`;
}

/**
 * Convert LaTeX string directly to OOXML OMML via Temml (MIT) + mathmlToOmml (MIT).
 * Gracefully falls back to plain math run if LaTeX has syntax errors.
 */
export function latexToOmml(latex, { displayMode = false } = {}) {
  const cleaned = String(latex || '').trim();
  if (!cleaned) {
    return displayMode
      ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath/></m:oMathPara>`
      : `<m:oMath/>`;
  }
  try {
    const mathml = temml.renderToString(cleaned, {
      displayMode,
      xml: true,
      throwOnError: true,
      strict: false,
      trust: false,
    });
    return mathmlToOmml(mathml, { displayMode });
  } catch {
    // Graceful fallback: emit as clean Cambria Math run instead of breaking the document
    const fallback = buildMathRun(cleaned, { normal: true });
    return displayMode
      ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${fallback}</m:oMath></m:oMathPara>`
      : `<m:oMath>${fallback}</m:oMath>`;
  }
}
