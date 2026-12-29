import { unified } from 'unified';
import remarkParse from 'remark-parse';
import remarkGfm from 'remark-gfm';
import temml from 'temml';
import { extractMathSafely, PLACEHOLDER_RE } from './math-tokenizer.js';
import { preprocessLatexDocument } from './docx-builder.js';
import type { StylePreset } from './index';

export interface PreviewStats {
  inlineMathCount: number;
  blockMathCount: number;
  totalMathCount: number;
  tableCount: number;
  maxTableCols: number;
  codeBlockCount: number;
  headingCount: number;
  fallbackWarnings: number;
}

export interface PreviewTableMeta {
  wide: boolean;
  colgroupHtml: string;
  theadHtml: string;
  bodyRowsHtml: string[];
}

export interface PreviewCodeMeta {
  lang: string;
  linesHtml: string[];
}

export interface PreviewListMeta {
  ordered: boolean;
  start: number;
  itemsHtml: string[];
}

export type PreviewBlockKind =
  | 'heading'
  | 'paragraph'
  | 'math'
  | 'table'
  | 'code'
  | 'list'
  | 'blockquote'
  | 'hr';

export interface PreviewBlock {
  kind: PreviewBlockKind;
  depth?: number;
  html: string;
  tableMeta?: PreviewTableMeta;
  codeMeta?: PreviewCodeMeta;
  listMeta?: PreviewListMeta;
  quoteBlocksHtml?: string[];
}

export interface PreviewResult {
  html: string;
  blocks: PreviewBlock[];
  copyHtml: string;
  plainText: string;
  stats: PreviewStats;
}

const processor = unified().use(remarkParse).use(remarkGfm);

function escapeHtml(str: string): string {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function renderMathHtml(latex: string, displayMode: boolean, stats: PreviewStats): string {
  try {
    const rendered = temml.renderToString(latex, {
      displayMode,
      xml: false,
      throwOnError: false,
      errorColor: '#C2593F',
    });
    if (displayMode) {
      return `<div class="a4-math-block" data-math-block="1">${rendered}</div>`;
    }
    return `<span class="a4-math-inline" data-math-inline="1">${rendered}</span>`;
  } catch {
    stats.fallbackWarnings += 1;
    const safe = escapeHtml(latex);
    return displayMode
      ? `<div class="a4-math-block a4-math-fallback" data-math-block="1">${safe}</div>`
      : `<span class="a4-math-inline a4-math-fallback" data-math-inline="1">${safe}</span>`;
  }
}

interface RenderCtx {
  mathStore: Array<{ id: number; type: 'inline' | 'block'; latex: string }>;
  stats: PreviewStats;
  forCopy: boolean;
  preset: StylePreset;
  h2Index: number;
}

function renderInlineText(str: string, ctx: RenderCtx, forceInlineMath = false): string {
  const re = new RegExp(PLACEHOLDER_RE.source, 'g');
  let out = '';
  let last = 0;
  let match: RegExpExecArray | null;

  while ((match = re.exec(str)) !== null) {
    if (match.index > last) {
      out += escapeHtml(str.slice(last, match.index));
    }
    const kind = match[1];
    const id = Number(match[2]);
    const entry = ctx.mathStore[id];
    if (entry) {
      const isBlock = kind === 'B' && !forceInlineMath;
      if (!ctx.forCopy) {
        if (isBlock) ctx.stats.blockMathCount += 1;
        else ctx.stats.inlineMathCount += 1;
      }
      out += renderMathHtml(entry.latex, isBlock, ctx.stats);
    }
    last = match.index + match[0].length;
  }

  if (last < str.length) {
    out += escapeHtml(str.slice(last));
  }
  return out;
}

function renderInlines(nodes: any[], ctx: RenderCtx, forceInlineMath = false): string {
  let out = '';
  for (const n of nodes || []) {
    switch (n.type) {
      case 'text':
        out += renderInlineText(n.value || '', ctx, forceInlineMath);
        break;
      case 'strong':
        out += `<strong>${renderInlines(n.children, ctx, forceInlineMath)}</strong>`;
        break;
      case 'emphasis':
        out += `<em>${renderInlines(n.children, ctx, forceInlineMath)}</em>`;
        break;
      case 'delete':
        out += `<del>${renderInlines(n.children, ctx, forceInlineMath)}</del>`;
        break;
      case 'inlineCode':
        out += ctx.forCopy
          ? `<code style="font-family:Consolas,monospace;background:#F2EFE9;padding:1px 4px;border-radius:3px;">${escapeHtml(n.value || '')}</code>`
          : `<code class="a4-inline-code">${escapeHtml(n.value || '')}</code>`;
        break;
      case 'break':
        out += '<br />';
        break;
      case 'link': {
        const href = String(n.url || '');
        const safeHref = /^(https?:|mailto:|#)/i.test(href) ? escapeHtml(href) : '#';
        out += `<a href="${safeHref}" rel="noopener noreferrer">${renderInlines(n.children, ctx, forceInlineMath)}</a>`;
        break;
      }
      default:
        if (n.children) out += renderInlines(n.children, ctx, forceInlineMath);
    }
  }
  return out;
}

/**
 * Mirrors docx-builder.js getPlainCellWeight so preview table column proportions
 * match exported .docx fixed column grid and remain stable across split pages.
 */
function getCellWeight(cellNode: any, mathStore: RenderCtx['mathStore']): number {
  let len = 0;
  let hasMath = false;
  function walk(n: any) {
    if (!n) return;
    if (n.type === 'text') {
      const s = String(n.value || '');
      const re = new RegExp(PLACEHOLDER_RE.source, 'g');
      if (re.test(s)) hasMath = true;
      const expanded = s.replace(new RegExp(PLACEHOLDER_RE.source, 'g'), (_, __, id) => {
        const entry = mathStore[Number(id)];
        return entry ? entry.latex.slice(0, 28) : 'xxxxxx';
      });
      len += expanded.length;
    } else if (n.type === 'inlineCode') {
      len += Math.ceil(String(n.value || '').length * 1.35);
    } else if (n.children) {
      for (const c of n.children) walk(c);
    }
  }
  walk(cellNode);
  return Math.max(8, Math.min(44, len + (hasMath ? 14 : 0)));
}

function buildColgroupHtml(rows: any[], colCount: number, mathStore: RenderCtx['mathStore']): string {
  const weights = new Array<number>(colCount).fill(8);
  for (const r of rows) {
    (r.children || []).forEach((cell: any, cIdx: number) => {
      const w = getCellWeight(cell, mathStore);
      if (w > weights[cIdx]) weights[cIdx] = w;
    });
  }
  const total = weights.reduce((a, b) => a + b, 0) || 1;
  const minPct = Math.min(11, 100 / colCount);
  let pcts = weights.map((w) => Math.max(minPct, (w / total) * 100));
  const sum = pcts.reduce((a, b) => a + b, 0) || 1;
  pcts = pcts.map((p) => Math.round((p / sum) * 10000) / 100);
  const cols = pcts.map((p) => `<col style="width:${p}%" />`).join('');
  return `<colgroup>${cols}</colgroup>`;
}

export function buildTableBlockHtml(
  meta: PreviewTableMeta,
  rowsHtml: string[],
  isContinuation = false,
): string {
  const tbody = rowsHtml.length > 0 ? `<tbody>${rowsHtml.join('')}</tbody>` : '';
  const contClass = isContinuation ? ' is-continued' : '';
  const wideClass = meta.wide ? ' a4-table-wide' : '';
  return `<div class="a4-table-scroll${contClass}"><table class="a4-table${wideClass}">${meta.colgroupHtml}${meta.theadHtml}${tbody}</table></div>`;
}

export function buildCodeBlockHtml(
  lang: string,
  linesHtml: string[],
  isContinuation = false,
): string {
  const label = isContinuation ? (lang ? `${lang} · continued` : 'continued') : lang;
  const header = label ? `<div class="a4-code-lang">${label}</div>` : '';
  const safeLines = linesHtml.length > 0 ? linesHtml : [''];
  const linesMarkup = safeLines
    .map((line) => `<span class="a4-code-line">${line.length > 0 ? line : ' '}</span>`)
    .join('');
  const contClass = isContinuation ? ' is-continued' : '';
  return `<div class="a4-code-wrap${contClass}">${header}<pre class="a4-code"><code>${linesMarkup}</code></pre></div>`;
}

export function buildListBlockHtml(
  ordered: boolean,
  itemsHtml: string[],
  start = 1,
): string {
  const tag = ordered ? 'ol' : 'ul';
  const startAttr = ordered && start > 1 ? ` start="${start}"` : '';
  return `<${tag} class="a4-list"${startAttr}>${itemsHtml.join('')}</${tag}>`;
}

/**
 * Split paragraph inline nodes at standalone block-math placeholders (`⟦MATHB#⟧`)
 * just like docx-builder.js `renderParagraphWithPossibleBlockMath`, so every
 * display equation is an independent atomic block that never gets sliced across pages.
 */
function renderParagraphPreviewBlocks(nodes: any[], ctx: RenderCtx): PreviewBlock[] {
  const html = renderInlines(nodes, ctx, false);
  if (!html.trim()) return [];

  if (!html.includes('data-math-block="1"')) {
    return [{ kind: 'paragraph', html: `<p>${html}</p>` }];
  }

  const blocks: PreviewBlock[] = [];
  const mathBlockRe = /<div class="a4-math-block[^"]*" data-math-block="1">[\s\S]*?<\/div>/g;
  let lastIdx = 0;
  let m: RegExpExecArray | null;

  while ((m = mathBlockRe.exec(html)) !== null) {
    const before = html.slice(lastIdx, m.index).replace(/^(?:<br\s*\/?>|\s)+|(?:<br\s*\/?>|\s)+$/g, '');
    if (before) {
      blocks.push({ kind: 'paragraph', html: `<p>${before}</p>` });
    }
    blocks.push({ kind: 'math', html: m[0] });
    lastIdx = m.index + m[0].length;
  }

  const after = html.slice(lastIdx).replace(/^(?:<br\s*\/?>|\s)+|(?:<br\s*\/?>|\s)+$/g, '');
  if (after) {
    blocks.push({ kind: 'paragraph', html: `<p>${after}</p>` });
  }

  return blocks;
}

function renderPreviewBlocks(node: any, ctx: RenderCtx): PreviewBlock[] {
  switch (node.type) {
    case 'heading': {
      ctx.stats.headingCount += 1;
      const depth = Math.min(4, Math.max(1, Number(node.depth) || 2));
      const inner = renderInlines(node.children, ctx, true);
      if (depth === 2) {
        ctx.h2Index += 1;
        const prefixMatch = inner.match(/^(\d{1,2}(?:\.\d+)?)\s+([\s\S]+)$/);
        if (prefixMatch) {
          return [
            {
              kind: 'heading',
              depth,
              html: `<h2 class="a4-h2"><span class="a4-sec-num">${prefixMatch[1]}</span> ${prefixMatch[2]}</h2>`,
            },
          ];
        }
        return [{ kind: 'heading', depth, html: `<h2 class="a4-h2">${inner}</h2>` }];
      }
      return [{ kind: 'heading', depth, html: `<h${depth} class="a4-h${depth}">${inner}</h${depth}>` }];
    }

    case 'paragraph':
      return renderParagraphPreviewBlocks(node.children, ctx);

    case 'blockquote': {
      const innerBlocks = (node.children || []).flatMap((c: any) => renderPreviewBlocks(c, ctx));
      const quoteBlocksHtml = innerBlocks.map((b: PreviewBlock) => b.html);
      return [
        {
          kind: 'blockquote',
          html: `<blockquote class="a4-quote">${quoteBlocksHtml.join('')}</blockquote>`,
          quoteBlocksHtml,
        },
      ];
    }

    case 'list': {
      const ordered = Boolean(node.ordered);
      const start = typeof node.start === 'number' && node.start > 0 ? node.start : 1;
      const itemsHtml = (node.children || [])
        .filter((c: any) => c.type === 'listItem')
        .map((li: any) => {
          const parts = (li.children || []).map((child: any) => {
            if (child.type === 'paragraph') {
              return renderInlines(child.children, ctx, false);
            }
            return renderPreviewBlocks(child, ctx)
              .map((b) => b.html)
              .join('');
          });
          return `<li>${parts.join('')}</li>`;
        });
      if (itemsHtml.length === 0) return [];
      const html = buildListBlockHtml(ordered, itemsHtml, start);
      return [
        {
          kind: 'list',
          html,
          listMeta: { ordered, start, itemsHtml },
        },
      ];
    }

    case 'code': {
      ctx.stats.codeBlockCount += 1;
      const lang = escapeHtml(node.lang || '');
      const rawLines = String(node.value || '').replace(/\r\n?/g, '\n').split('\n');
      const linesHtml = rawLines.map((line) => escapeHtml(line));
      const html = buildCodeBlockHtml(lang, linesHtml, false);
      return [
        {
          kind: 'code',
          html,
          codeMeta: { lang, linesHtml },
        },
      ];
    }

    case 'table': {
      const rows = node.children || [];
      const aligns: Array<string | null> = node.align || [];
      const colCount = Math.max(...rows.map((r: any) => (r.children || []).length), 1);
      ctx.stats.tableCount += 1;
      if (colCount > ctx.stats.maxTableCols) ctx.stats.maxTableCols = colCount;

      const renderRow = (row: any, isHeader: boolean) => {
        const tag = isHeader ? 'th' : 'td';
        const cells = row.children || [];
        let rowHtml = '<tr>';
        for (let i = 0; i < colCount; i++) {
          const cell = cells[i];
          const align = aligns[i] || 'left';
          const content = cell ? renderInlines(cell.children, ctx, true) : '';
          rowHtml += `<${tag} style="text-align:${align};">${content}</${tag}>`;
        }
        rowHtml += '</tr>';
        return rowHtml;
      };

      const colgroupHtml = buildColgroupHtml(rows, colCount, ctx.mathStore);
      const theadHtml = rows[0] ? `<thead>${renderRow(rows[0], true)}</thead>` : '';
      const bodyRowsHtml = rows.length > 1 ? rows.slice(1).map((r: any) => renderRow(r, false)) : [];
      const tableMeta: PreviewTableMeta = {
        wide: colCount >= 6,
        colgroupHtml,
        theadHtml,
        bodyRowsHtml,
      };
      return [
        {
          kind: 'table',
          html: buildTableBlockHtml(tableMeta, bodyRowsHtml, false),
          tableMeta,
        },
      ];
    }

    case 'thematicBreak':
      return [{ kind: 'hr', html: '<hr class="a4-hr" />' }];

    default:
      return [];
  }
}

function renderCopyBlock(node: any, ctx: RenderCtx): string {
  switch (node.type) {
    case 'heading': {
      const depth = Math.min(4, Math.max(1, Number(node.depth) || 2));
      const inner = renderInlines(node.children, ctx, true);
      return `<h${depth}>${inner}</h${depth}>`;
    }

    case 'paragraph': {
      const html = renderInlines(node.children, ctx, false);
      if (!html.trim()) return '';
      if (html.includes('data-math-block="1"')) {
        return `<div>${html}</div>`;
      }
      return `<p>${html}</p>`;
    }

    case 'blockquote': {
      const inner = (node.children || []).map((c: any) => renderCopyBlock(c, ctx)).join('');
      return `<blockquote style="border-left:3px solid #C2593F;background:#F6F4EF;padding:8px 14px;margin:10px 0;color:#57534E;">${inner}</blockquote>`;
    }

    case 'list': {
      const tag = node.ordered ? 'ol' : 'ul';
      const items = (node.children || [])
        .filter((c: any) => c.type === 'listItem')
        .map((li: any) => {
          const parts = (li.children || []).map((child: any) => {
            if (child.type === 'paragraph') {
              return renderInlines(child.children, ctx, false);
            }
            return renderCopyBlock(child, ctx);
          });
          return `<li>${parts.join('')}</li>`;
        })
        .join('');
      return `<${tag}>${items}</${tag}>`;
    }

    case 'code': {
      const code = escapeHtml(node.value || '');
      return `<pre style="font-family:Consolas,monospace;font-size:10pt;background:#F2EFE9;border:1px solid #DFD9CE;border-left:3px solid #57534E;padding:10px 12px;white-space:pre-wrap;"><code>${code}</code></pre>`;
    }

    case 'table': {
      const rows = node.children || [];
      const aligns: Array<string | null> = node.align || [];
      const colCount = Math.max(...rows.map((r: any) => (r.children || []).length), 1);

      const renderRow = (row: any, isHeader: boolean) => {
        const tag = isHeader ? 'th' : 'td';
        const cells = row.children || [];
        let rowHtml = '<tr>';
        for (let i = 0; i < colCount; i++) {
          const cell = cells[i];
          const align = aligns[i] || 'left';
          const content = cell ? renderInlines(cell.children, ctx, true) : '';
          const styleAttr = ` style="border:1px solid #B8B2A6;padding:6px 8px;text-align:${align};${isHeader ? 'background:#F6F4EF;font-weight:700;' : ''}"`;
          rowHtml += `<${tag}${styleAttr}>${content}</${tag}>`;
        }
        rowHtml += '</tr>';
        return rowHtml;
      };

      const thead = rows[0] ? `<thead>${renderRow(rows[0], true)}</thead>` : '';
      const tbody =
        rows.length > 1 ? `<tbody>${rows.slice(1).map((r: any) => renderRow(r, false)).join('')}</tbody>` : '';
      return `<table style="border-collapse:collapse;width:100%;margin:12px 0;font-size:10pt;">${thead}${tbody}</table>`;
    }

    case 'thematicBreak':
      return '<hr />';

    default:
      return '';
  }
}

export function renderPreviewDocument(
  markdown: string,
  preset: StylePreset = 'clean-modern',
): PreviewResult {
  const stats: PreviewStats = {
    inlineMathCount: 0,
    blockMathCount: 0,
    totalMathCount: 0,
    tableCount: 0,
    maxTableCols: 0,
    codeBlockCount: 0,
    headingCount: 0,
    fallbackWarnings: 0,
  };

  const trimmed = String(markdown || '').trim();
  if (!trimmed) {
    return { html: '', blocks: [], copyHtml: '', plainText: '', stats };
  }

  const normalized = preprocessLatexDocument(markdown);
  const { maskedMarkdown, mathStore } = extractMathSafely(normalized);
  const mdast = processor.parse(maskedMarkdown);

  const previewCtx: RenderCtx = { mathStore, stats, forCopy: false, preset, h2Index: 0 };
  const blocks = (mdast.children || []).flatMap((n: any) => renderPreviewBlocks(n, previewCtx));
  const html = blocks.map((b) => b.html).join('\n');
  stats.totalMathCount = stats.inlineMathCount + stats.blockMathCount;

  const copyCtx: RenderCtx = { mathStore, stats, forCopy: true, preset, h2Index: 0 };
  const fontFamily =
    preset === 'academic'
      ? "'Times New Roman', Georgia, serif"
      : "Calibri, 'Segoe UI', Arial, sans-serif";
  const fontSize = preset === 'academic' ? '12pt' : '10.5pt';
  const copyInner = (mdast.children || []).map((n: any) => renderCopyBlock(n, copyCtx)).join('\n');
  const copyHtml = `<div style="font-family:${fontFamily};font-size:${fontSize};color:#1C1917;line-height:1.5;">${copyInner}</div>`;

  return {
    html,
    blocks,
    copyHtml,
    plainText: normalized,
    stats,
  };
}
