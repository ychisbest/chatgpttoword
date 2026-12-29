// Unified MDAST -> Native OOXML .docx Builder (100% MIT Pure Frontend)
// - Native Heading1-Heading4 styles
// - Explicit Western (Calibri) + East Asian (Microsoft YaHei) + Math (Cambria Math) font stack
// - Native multi-level lists (4 levels)
// - Wide tables (7+ cols) with explicit <w:tblBorders>, fixed <w:tblGrid> fitting page width
// - Preserved code blocks (verbatim indentation, never touched by math engine)
// - Inline <m:oMath> and display centered <m:oMathPara>

import { unified } from 'unified';
import remarkParse from 'remark-parse';
import remarkGfm from 'remark-gfm';
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ExternalHyperlink,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  TableLayoutType,
  BorderStyle,
  ShadingType,
  AlignmentType,
  VerticalAlign,
  LevelFormat,
  ImportedXmlComponent,
  convertInchesToTwip,
} from 'docx';
import { extractMathSafely, PLACEHOLDER_RE } from './math-tokenizer.js';
import { latexToOmml } from './mathml-to-omml.js';

const PRESETS = {
  'clean-modern': {
    western: 'Calibri',
    eastAsia: 'Microsoft YaHei',
    mono: 'Consolas',
    bodySize: 21, // 10.5pt
    bodyColor: '1C1917',
    headingColor: '1C1917',
    mutedColor: '57534E',
    accentBorder: 'C2593F',
    lineSpacing: 276,
    paraAfter: 120,
    marginLR: 1008, // 0.7in
    marginTB: 1080,
    h1: 34,
    h2: 28,
    h3: 24,
    h4: 22,
  },
  academic: {
    western: 'Times New Roman',
    eastAsia: 'SimSun',
    mono: 'Consolas',
    bodySize: 24, // 12pt standard academic
    bodyColor: '111111',
    headingColor: '111111',
    mutedColor: '333333',
    accentBorder: '1C1917',
    lineSpacing: 320, // ~1.33x academic spacing
    paraAfter: 140,
    marginLR: 1440, // 1.0in standard academic margins
    marginTB: 1440,
    h1: 32,
    h2: 28,
    h3: 24,
    h4: 24,
  },
};

function makeFontObj(western, eastAsia) {
  return { ascii: western, hAnsi: western, cs: western, eastAsia };
}

// A4 page (11906 x 16838 dxa = 210mm x 297mm)
const PAGE_WIDTH_DXA = 11906;
const PAGE_HEIGHT_DXA = 16838;
const DXA_PER_CSS_PX = 15; // 1440 twips/in / 96 css-px/in

export const DOCX_PAGE_LAYOUT = {
  widthDxa: PAGE_WIDTH_DXA,
  heightDxa: PAGE_HEIGHT_DXA,
  widthPx: Math.round(PAGE_WIDTH_DXA / DXA_PER_CSS_PX), // 794px at 96dpi
  heightPx: Math.round(PAGE_HEIGHT_DXA / DXA_PER_CSS_PX), // 1123px at 96dpi
  presets: {
    'clean-modern': {
      marginLRDxa: PRESETS['clean-modern'].marginLR,
      marginTBDxa: PRESETS['clean-modern'].marginTB,
      marginLRPx: Math.round(PRESETS['clean-modern'].marginLR / DXA_PER_CSS_PX), // 67px (0.7in)
      marginTBPx: Math.round(PRESETS['clean-modern'].marginTB / DXA_PER_CSS_PX), // 72px (0.75in)
      usableWidthPx:
        Math.round(PAGE_WIDTH_DXA / DXA_PER_CSS_PX) -
        Math.round(PRESETS['clean-modern'].marginLR / DXA_PER_CSS_PX) * 2, // 660px
      usableHeightPx:
        Math.round(PAGE_HEIGHT_DXA / DXA_PER_CSS_PX) -
        Math.round(PRESETS['clean-modern'].marginTB / DXA_PER_CSS_PX) * 2, // 979px
    },
    academic: {
      marginLRDxa: PRESETS.academic.marginLR,
      marginTBDxa: PRESETS.academic.marginTB,
      marginLRPx: Math.round(PRESETS.academic.marginLR / DXA_PER_CSS_PX), // 96px (1.0in)
      marginTBPx: Math.round(PRESETS.academic.marginTB / DXA_PER_CSS_PX), // 96px (1.0in)
      usableWidthPx:
        Math.round(PAGE_WIDTH_DXA / DXA_PER_CSS_PX) -
        Math.round(PRESETS.academic.marginLR / DXA_PER_CSS_PX) * 2, // 602px
      usableHeightPx:
        Math.round(PAGE_HEIGHT_DXA / DXA_PER_CSS_PX) -
        Math.round(PRESETS.academic.marginTB / DXA_PER_CSS_PX) * 2, // 931px
    },
  },
};

const HEADING_MAP = {
  1: HeadingLevel.HEADING_1,
  2: HeadingLevel.HEADING_2,
  3: HeadingLevel.HEADING_3,
  4: HeadingLevel.HEADING_4,
  5: HeadingLevel.HEADING_5,
  6: HeadingLevel.HEADING_6,
};

const processor = unified().use(remarkParse).use(remarkGfm);

/**
 * Lightweight LaTeX document preprocessor (runs outside fenced code blocks).
 * Converts common section/equation macros into standard Markdown + $$ math so
 * users pasting LaTeX paper excerpts get native Word headings & OMML equations.
 */
export function preprocessLatexDocument(input) {
  const src = String(input || '').replace(/\r\n?/g, '\n');
  const lines = src.split('\n');
  let inFence = false;
  let fenceChar = '';
  const processed = lines.map((line) => {
    const trim = line.trimStart();
    if (!inFence && (trim.startsWith('```') || trim.startsWith('~~~'))) {
      inFence = true;
      fenceChar = trim.slice(0, 3);
      return line;
    }
    if (inFence) {
      if (trim.startsWith(fenceChar)) inFence = false;
      return line;
    }
    return line
      .replace(/^\s*\\section\*?\{([^}]+)\}\s*$/, '# $1')
      .replace(/^\s*\\subsection\*?\{([^}]+)\}\s*$/, '## $1')
      .replace(/^\s*\\subsubsection\*?\{([^}]+)\}\s*$/, '### $1')
      .replace(/^\s*\\paragraph\*?\{([^}]+)\}\s*$/, '#### $1')
      .replace(/^\s*\\begin\{equation\*?\}\s*$/, () => '$$')
      .replace(/^\s*\\end\{equation\*?\}\s*$/, () => '$$');
  });
  return processed.join('\n');
}

/**
 * Parse Markdown into a docx Document instance (pure JS, browser-safe).
 */
export function buildDocxDocument(markdown, options = {}) {
  const presetKey = options.stylePreset === 'academic' ? 'academic' : 'clean-modern';
  const preset = PRESETS[presetKey];
  const bodyFont = makeFontObj(preset.western, preset.eastAsia);
  const monoFont = makeFontObj(preset.mono, preset.eastAsia);
  const usableWidthDxa = PAGE_WIDTH_DXA - preset.marginLR * 2;

  const normalizedInput = options.preprocessLatex === false ? markdown : preprocessLatexDocument(markdown);
  const { maskedMarkdown, mathStore } = extractMathSafely(normalizedInput);
  const mdast = processor.parse(maskedMarkdown);

  const stats = {
    inlineMathCount: 0,
    blockMathCount: 0,
    tableCount: 0,
    codeBlockCount: 0,
    stylePreset: presetKey,
  };

  const ctx = { mathStore, stats, preset, bodyFont, monoFont, usableWidthDxa };
  const children = [];

  for (const node of mdast.children || []) {
    children.push(...renderBlockNode(node, ctx));
  }

  // Ensure non-empty document
  if (children.length === 0) {
    children.push(new Paragraph({ children: [new TextRun({ text: '', font: bodyFont })] }));
  }

  const doc = new Document({
    creator: options.creator || 'chatgpttoword',
    title: options.title || 'Converted Document',
    styles: {
      default: {
        document: {
          run: {
            font: bodyFont,
            size: preset.bodySize,
            color: preset.bodyColor,
          },
          paragraph: {
            spacing: { after: preset.paraAfter, line: preset.lineSpacing },
          },
        },
        heading1: {
          run: {
            font: bodyFont,
            size: preset.h1,
            bold: true,
            color: preset.headingColor,
          },
          paragraph: {
            spacing: { before: 240, after: 140 },
            keepNext: true,
            keepLines: true,
            outlineLevel: 0,
          },
        },
        heading2: {
          run: {
            font: bodyFont,
            size: preset.h2,
            bold: true,
            color: preset.headingColor,
          },
          paragraph: {
            spacing: { before: 220, after: 110 },
            keepNext: true,
            keepLines: true,
            outlineLevel: 1,
          },
        },
        heading3: {
          run: {
            font: bodyFont,
            size: preset.h3,
            bold: true,
            color: preset.bodyColor,
          },
          paragraph: {
            spacing: { before: 180, after: 90 },
            keepNext: true,
            keepLines: true,
            outlineLevel: 2,
          },
        },
        heading4: {
          run: {
            font: bodyFont,
            size: preset.h4,
            bold: true,
            color: preset.mutedColor,
          },
          paragraph: {
            spacing: { before: 150, after: 80 },
            keepNext: true,
            keepLines: true,
            outlineLevel: 3,
          },
        },
      },
    },
    numbering: {
      config: [
        {
          reference: 'ordered-list',
          levels: [0, 1, 2, 3].map((level) => ({
            level,
            format: level === 0 ? LevelFormat.DECIMAL : level === 1 ? LevelFormat.LOWER_LETTER : LevelFormat.LOWER_ROMAN,
            text: `%${level + 1}.`,
            alignment: AlignmentType.START,
            style: {
              paragraph: {
                indent: { left: convertInchesToTwip(0.32 * (level + 1)), hanging: convertInchesToTwip(0.22) },
              },
            },
          })),
        },
        {
          reference: 'bullet-list',
          levels: [
            { level: 0, text: '\u2022' },
            { level: 1, text: '\u25E6' },
            { level: 2, text: '\u25AA' },
            { level: 3, text: '\u2022' },
          ].map(({ level, text }) => ({
            level,
            format: LevelFormat.BULLET,
            text,
            alignment: AlignmentType.START,
            style: {
              paragraph: {
                indent: { left: convertInchesToTwip(0.32 * (level + 1)), hanging: convertInchesToTwip(0.22) },
              },
            },
          })),
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
            margin: {
              top: preset.marginTB,
              bottom: preset.marginTB,
              left: preset.marginLR,
              right: preset.marginLR,
            },
          },
        },
        children,
      },
    ],
  });

  return { doc, stats };
}

function renderBlockNode(node, ctx, extra = {}) {
  switch (node.type) {
    case 'heading': {
      const runs = renderInlineNodes(node.children || [], ctx, {
        ...extra.runStyle,
      });
      return [
        new Paragraph({
          heading: HEADING_MAP[node.depth] || HeadingLevel.HEADING_4,
          children: runs.map((x) => x.node),
          ...extra.paraOpts,
        }),
      ];
    }

    case 'paragraph': {
      return renderParagraphWithPossibleBlockMath(node.children || [], ctx, extra);
    }

    case 'blockquote': {
      const out = [];
      for (const child of node.children || []) {
        out.push(
          ...renderBlockNode(child, ctx, {
            paraOpts: {
              indent: { left: 320, right: 160 },
              border: {
                left: { color: ctx.preset.accentBorder, space: 10, style: BorderStyle.SINGLE, size: 18 },
              },
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F6F4EF' },
              spacing: { before: 100, after: 120, line: ctx.preset.lineSpacing },
            },
            runStyle: { color: ctx.preset.mutedColor },
          })
        );
      }
      return out;
    }

    case 'list': {
      const depth = extra.listDepth ?? 0;
      const ref = node.ordered ? 'ordered-list' : 'bullet-list';
      const out = [];
      for (const item of node.children || []) {
        if (item.type !== 'listItem') continue;
        let firstPara = true;
        for (const child of item.children || []) {
          if (child.type === 'list') {
            out.push(...renderBlockNode(child, ctx, { listDepth: Math.min(depth + 1, 3) }));
          } else if (child.type === 'paragraph') {
            const paraOpts = firstPara
              ? {
                  numbering: { reference: ref, level: depth },
                  spacing: { after: 60, line: 264 },
                }
              : {
                  indent: { left: convertInchesToTwip(0.32 * (depth + 1)) },
                  spacing: { after: 60, line: 264 },
                };
            out.push(...renderParagraphWithPossibleBlockMath(child.children || [], ctx, { paraOpts }));
            firstPara = false;
          } else {
            out.push(...renderBlockNode(child, ctx, { listDepth: depth }));
          }
        }
      }
      return out;
    }

    case 'code': {
      ctx.stats.codeBlockCount++;
      return renderCodeBlock(node.value || '', node.lang || '', ctx);
    }

    case 'table': {
      ctx.stats.tableCount++;
      return [renderTable(node, ctx)];
    }

    case 'thematicBreak': {
      return [
        new Paragraph({
          border: {
            bottom: { color: 'CBD5E1', space: 4, style: BorderStyle.SINGLE, size: 6 },
          },
          spacing: { before: 140, after: 140 },
          children: [],
        }),
      ];
    }

    default:
      return [];
  }
}

/**
 * Splits a paragraph if it contains block math placeholders `⟦MATHB#⟧` so every
 * display equation gets its own dedicated `<w:p><m:oMathPara>...</m:oMathPara></w:p>`
 * (Word schema forbids sibling <w:r> alongside <m:oMathPara> inside the same <w:p>).
 */
function renderParagraphWithPossibleBlockMath(inlineNodes, ctx, extra = {}) {
  const flatItems = renderInlineNodes(inlineNodes, ctx, extra.runStyle || {});
  const paragraphs = [];
  let currentRuns = [];

  const flushRuns = () => {
    // Drop pure whitespace-only runs around block math
    const hasContent = currentRuns.some(
      (item) => item.__isMath || (item.__text && item.__text.trim().length > 0) || item.__isHyperlink
    );
    if (hasContent) {
      paragraphs.push(
        new Paragraph({
          children: currentRuns.map((it) => it.node),
          ...extra.paraOpts,
        })
      );
    }
    currentRuns = [];
  };

  for (const item of flatItems) {
    if (item.__isBlockMath) {
      flushRuns();
      paragraphs.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 140, after: 140 },
          children: [item.node],
        })
      );
    } else {
      currentRuns.push(item);
    }
  }
  flushRuns();

  return paragraphs;
}

/**
 * Render MDAST inline nodes into an array of tagged docx children:
 * { node, __isMath?, __isBlockMath?, __isHyperlink?, __text? }
 */
function renderInlineNodes(nodes, ctx, style = {}) {
  const out = [];

  for (const n of nodes) {
    switch (n.type) {
      case 'text': {
        out.push(...splitTextAndMath(n.value || '', ctx, style));
        break;
      }

      case 'strong': {
        out.push(...renderInlineNodes(n.children || [], ctx, { ...style, bold: true }));
        break;
      }

      case 'emphasis': {
        out.push(...renderInlineNodes(n.children || [], ctx, { ...style, italics: true }));
        break;
      }

      case 'delete': {
        out.push(...renderInlineNodes(n.children || [], ctx, { ...style, strike: true }));
        break;
      }

      case 'inlineCode': {
        out.push({
          __text: n.value || '',
          node: new TextRun({
            text: n.value || '',
            font: ctx.monoFont,
            size: style.size ? style.size - 1 : Math.max(18, ctx.preset.bodySize - 2),
            color: '1C1917',
            shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F2EFE9' },
            bold: style.bold,
            italics: style.italics,
            strike: style.strike,
          }),
        });
        break;
      }

      case 'break': {
        out.push({
          __text: '\n',
          node: new TextRun({ break: 1 }),
        });
        break;
      }

      case 'link': {
        const innerRuns = renderInlineNodes(n.children || [], ctx, {
          ...style,
          color: '1D4ED8',
          underline: {},
        });
        // Hyperlinks only accept TextRun children cleanly
        const textRuns = innerRuns.filter((x) => !x.__isMath && !x.__isBlockMath).map((x) => x.node);
        if (textRuns.length > 0 && n.url) {
          out.push({
            __isHyperlink: true,
            node: new ExternalHyperlink({
              link: n.url,
              children: textRuns,
            }),
          });
        } else {
          out.push(...innerRuns);
        }
        break;
      }

      default:
        if (n.children) {
          out.push(...renderInlineNodes(n.children, ctx, style));
        }
    }
  }

  return out;
}

function splitTextAndMath(str, ctx, style) {
  const out = [];
  PLACEHOLDER_RE.lastIndex = 0;
  let last = 0;
  let match;

  while ((match = PLACEHOLDER_RE.exec(str)) !== null) {
    if (match.index > last) {
      const seg = str.slice(last, match.index);
      out.push({
        __text: seg,
        node: makeTextRun(seg, ctx, style),
      });
    }
    const kind = match[1]; // 'I' or 'B'
    const id = Number(match[2]);
    const entry = ctx.mathStore[id];
    if (entry) {
      const isBlock = kind === 'B' && !style.forceInlineMath;
      const omml = latexToOmml(entry.latex, { displayMode: isBlock });
      const xmlComp = ImportedXmlComponent.fromXmlString(omml);
      if (isBlock) {
        ctx.stats.blockMathCount++;
        out.push({ __isBlockMath: true, __isMath: true, node: xmlComp });
      } else {
        ctx.stats.inlineMathCount++;
        out.push({ __isMath: true, node: xmlComp });
      }
    }
    last = match.index + match[0].length;
  }

  if (last < str.length) {
    const seg = str.slice(last);
    out.push({
      __text: seg,
      node: makeTextRun(seg, ctx, style),
    });
  }

  return out;
}

function makeTextRun(text, ctx, style = {}) {
  const opts = {
    text,
    font: ctx.bodyFont,
    language: { value: 'en-US', eastAsia: 'zh-CN' },
  };
  if (style.bold) opts.bold = true;
  if (style.italics) opts.italics = true;
  if (style.strike) opts.strike = true;
  if (style.size) opts.size = style.size;
  if (style.color) opts.color = style.color;
  if (style.underline) opts.underline = style.underline;
  return new TextRun(opts);
}

function renderCodeBlock(codeText, lang, ctx) {
  const lines = String(codeText || '').replace(/\r\n?/g, '\n').split('\n');
  const runs = [];
  const boxWidth = ctx.usableWidthDxa;

  if (lang) {
    runs.push(
      new TextRun({
        text: `# ${lang}`,
        font: ctx.monoFont,
        size: 16,
        color: '57534E',
        bold: true,
      }),
      new TextRun({ break: 1 })
    );
  }

  lines.forEach((line, idx) => {
    if (idx > 0) runs.push(new TextRun({ break: 1 }));
    // Preserve exact leading indentation and spaces verbatim
    runs.push(
      new TextRun({
        text: line.length > 0 ? line : ' ',
        font: ctx.monoFont,
        size: 17, // 8.5pt fits 88+ chars across page width without ugly wrapping
        color: '1C1917',
      })
    );
  });

  // Wrap in a single-cell bordered table for crisp clean code box across Word, WPS, LibreOffice, Google Docs
  return [
    new Table({
      width: { size: boxWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: [boxWidth],
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: 'DFD9CE' },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: 'DFD9CE' },
        left: { style: BorderStyle.SINGLE, size: 12, color: '57534E' },
        right: { style: BorderStyle.SINGLE, size: 4, color: 'DFD9CE' },
      },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: boxWidth, type: WidthType.DXA },
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F2EFE9' },
              margins: { top: 120, bottom: 120, left: 160, right: 160 },
              children: [
                new Paragraph({
                  spacing: { before: 0, after: 0, line: 240 },
                  children: runs,
                }),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({ spacing: { before: 0, after: 80 }, children: [] }),
  ];
}

function getPlainCellWeight(cellNode, mathStore) {
  let len = 0;
  let hasMath = false;
  function walk(n) {
    if (!n) return;
    if (n.type === 'text') {
      const s = n.value || '';
      if (PLACEHOLDER_RE.test(s)) hasMath = true;
      PLACEHOLDER_RE.lastIndex = 0;
      const expanded = s.replace(PLACEHOLDER_RE, (_, __, id) => {
        const entry = mathStore[Number(id)];
        return entry ? entry.latex.slice(0, 28) : 'xxxxxx';
      });
      len += expanded.length;
    } else if (n.type === 'inlineCode') {
      len += Math.ceil((n.value || '').length * 1.35);
    } else if (n.children) {
      for (const c of n.children) walk(c);
    }
  }
  walk(cellNode);
  // Give math columns extra weight so equations don't get cramped
  return Math.max(8, Math.min(44, len + (hasMath ? 14 : 0)));
}

function renderTable(tableNode, ctx) {
  const rows = tableNode.children || [];
  const aligns = tableNode.align || [];
  const colCount = Math.max(...rows.map((r) => (r.children || []).length), 1);
  const usableWidth = ctx.usableWidthDxa;

  // Compute proportional fixed column widths summing strictly to usableWidth
  const weights = new Array(colCount).fill(8);
  for (const r of rows) {
    (r.children || []).forEach((cell, cIdx) => {
      const w = getPlainCellWeight(cell, ctx.mathStore);
      if (w > weights[cIdx]) weights[cIdx] = w;
    });
  }
  const totalWeight = weights.reduce((a, b) => a + b, 0);
  const minColDxa = colCount >= 6 ? Math.min(1080, Math.floor(usableWidth / colCount)) : Math.min(1100, Math.floor(usableWidth / colCount));
  let colWidths = weights.map((w) => Math.max(minColDxa, Math.floor((w / totalWeight) * usableWidth)));
  // Normalize sum strictly to usableWidth so table never overflows right page margin
  const currentSum = colWidths.reduce((a, b) => a + b, 0);
  const scale = usableWidth / currentSum;
  colWidths = colWidths.map((w) => Math.floor(w * scale));
  // Ensure no column shrinks below floor when colCount <= 7 (prevents mid-word wraps)
  if (colCount <= 7) {
    const floorDxa = Math.min(1100, Math.floor(usableWidth / colCount) - 40);
    let deficit = 0;
    for (let i = 0; i < colWidths.length; i++) {
      if (colWidths[i] < floorDxa) {
        deficit += floorDxa - colWidths[i];
        colWidths[i] = floorDxa;
      }
    }
    if (deficit > 0) {
      const widestIdx = colWidths.indexOf(Math.max(...colWidths));
      colWidths[widestIdx] -= deficit;
    }
  }
  const remainder = usableWidth - colWidths.reduce((a, b) => a + b, 0);
  colWidths[0] += remainder;

  // Slightly compact font for wide tables (6+ columns)
  const cellFontSize = colCount >= 6 ? 17 : 19; // 8.5pt for 7-col wide tables, 9.5pt for normal tables

  const alignMap = {
    left: AlignmentType.LEFT,
    center: AlignmentType.CENTER,
    right: AlignmentType.RIGHT,
  };

  const docxRows = rows.map((row, rIdx) => {
    const isHeader = rIdx === 0;
    const cells = row.children || [];
    const docxCells = [];

    for (let c = 0; c < colCount; c++) {
      const cell = cells[c];
      const cellAlign = alignMap[aligns[c]] || AlignmentType.LEFT;
      const inlineItems = cell
        ? renderInlineNodes(cell.children || [], ctx, {
            bold: isHeader,
            size: cellFontSize,
            color: isHeader ? '1C1917' : '1C1917',
            forceInlineMath: true,
          })
        : [];

      docxCells.push(
        new TableCell({
          width: { size: colWidths[c], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          shading: isHeader
            ? { type: ShadingType.CLEAR, color: 'auto', fill: 'F6F4EF' }
            : rIdx % 2 === 0
              ? { type: ShadingType.CLEAR, color: 'auto', fill: 'FAF9F6' }
              : undefined,
          margins: { top: 80, bottom: 80, left: 90, right: 90 },
          children: [
            new Paragraph({
              alignment: cellAlign,
              spacing: { before: 0, after: 0, line: 240 },
              children: inlineItems.map((x) => x.node),
            }),
          ],
        })
      );
    }

    return new TableRow({
      tableHeader: isHeader,
      cantSplit: true,
      children: docxCells,
    });
  });

  const borderDef = { style: BorderStyle.SINGLE, size: 4, color: 'B8B2A6' };

  return new Table({
    width: { size: usableWidth, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: colWidths,
    borders: {
      top: borderDef,
      bottom: borderDef,
      left: borderDef,
      right: borderDef,
      insideHorizontal: borderDef,
      insideVertical: borderDef,
    },
    rows: docxRows,
  });
}

/**
 * High-level API: Convert Markdown -> Uint8Array (.docx)
 */
export async function markdownToDocxBytes(markdown, options = {}) {
  const { doc, stats } = buildDocxDocument(markdown, options);
  const ab = await Packer.toArrayBuffer(doc);
  return { bytes: new Uint8Array(ab), stats };
}

/**
 * High-level Browser API: Convert Markdown -> Blob (.docx)
 */
export async function markdownToDocxBlob(markdown, options = {}) {
  const { doc, stats } = buildDocxDocument(markdown, options);
  const blob = await Packer.toBlob(doc);
  return { blob, stats };
}
