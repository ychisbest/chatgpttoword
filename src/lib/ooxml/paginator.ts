import { DOCX_PAGE_LAYOUT, type StylePreset } from './index';
import {
  buildCodeBlockHtml,
  buildListBlockHtml,
  buildTableBlockHtml,
  type PreviewBlock,
} from './preview-renderer';

export interface MeasuredBlock {
  height: number;
  mt: number;
  mb: number;
  lineHeight: number;
  table?: {
    theadHeight: number;
    rowHeights: number[];
    frameOverhead: number;
  };
  list?: {
    itemHeights: number[];
    itemMbs: number[];
    listOverhead: number;
  };
  code?: {
    langHeight: number;
    lineHeights: number[];
    boxOverhead: number;
  };
  quote?: {
    childHeights: number[];
    boxOverhead: number;
  };
}

// 2px sub-pixel safety buffer so lines never graze the bottom page margin
const HEIGHT_EPSILON_PX = 2;

export function getPageMaxContentHeight(preset: StylePreset): number {
  const spec = DOCX_PAGE_LAYOUT.presets[preset] || DOCX_PAGE_LAYOUT.presets['clean-modern'];
  return spec.usableHeightPx - HEIGHT_EPSILON_PX;
}

interface DomBreakPoint {
  node: Node;
  offset: number;
}

/**
 * Collect safe word/token break boundaries inside a rendered <p> without EVER
 * cutting inside inline math (`[data-math-inline]`, `math`), `code`, or `a`.
 */
function collectParagraphBreakPoints(root: HTMLElement): DomBreakPoint[] {
  const points: DomBreakPoint[] = [];

  function walk(parent: Node) {
    const children = parent.childNodes;
    for (let i = 0; i < children.length; i++) {
      const child = children[i];
      if (child.nodeType === Node.ELEMENT_NODE) {
        const el = child as HTMLElement;
        const tag = el.tagName.toLowerCase();
        const isAtomic =
          el.hasAttribute('data-math-inline') ||
          el.hasAttribute('data-math-block') ||
          tag === 'math' ||
          tag === 'code' ||
          tag === 'br' ||
          tag === 'img' ||
          tag === 'svg';
        if (isAtomic) {
          points.push({ node: parent, offset: i + 1 });
        } else {
          walk(el);
        }
      } else if (child.nodeType === Node.TEXT_NODE) {
        const text = child.textContent || '';
        const wordRe = /\S+\s*/g;
        let m: RegExpExecArray | null;
        while ((m = wordRe.exec(text)) !== null) {
          points.push({ node: child, offset: m.index + m[0].length });
        }
      }
    }
  }

  walk(root);
  return points;
}

function fragmentToInnerHtml(frag: DocumentFragment): string {
  const holder = document.createElement('div');
  holder.appendChild(frag);
  return holder.innerHTML.trim();
}

/**
 * Splits a tall <p> across a page break using live DOM Range geometry and Word-style
 * widow/orphan control (>= 2 lines on current page and >= 2 lines carried to next page),
 * while keeping inline MathML and inline code tokens strictly intact.
 */
function splitParagraphAcrossBreak(
  pEl: HTMLElement,
  availHeight: number,
  lineHeight: number,
  forceProgress: boolean,
): { firstHtml: string; firstHeight: number; restInnerHtml: string } | null {
  const totalHeight = pEl.getBoundingClientRect().height;
  const pTop = pEl.getBoundingClientRect().top;
  const points = collectParagraphBreakPoints(pEl);
  if (points.length < 2) return null;

  const range = document.createRange();
  let lo = 0;
  let hi = points.length - 2; // Never select the very final point (that would leave empty rest)
  let bestIdx = -1;
  let bestHeight = 0;

  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const pt = points[mid];
    range.setStart(pEl, 0);
    range.setEnd(pt.node, pt.offset);
    const h = range.getBoundingClientRect().bottom - pTop;
    if (h <= availHeight + 0.5) {
      bestIdx = mid;
      bestHeight = h;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }

  if (bestIdx < 0) {
    if (!forceProgress) return null;
    // Extreme case: single huge token at top of an empty page; guarantee forward progress
    bestIdx = 0;
    range.setStart(pEl, 0);
    range.setEnd(points[0].node, points[0].offset);
    bestHeight = Math.min(availHeight, range.getBoundingClientRect().bottom - pTop);
  }

  // Enforce Word orphan rule (>= 2 lines at bottom of page) unless forced on empty page
  if (!forceProgress && bestHeight < lineHeight * 1.75) {
    return null;
  }

  // Enforce Word widow rule: avoid leaving just 1 lonely line on the next page
  if (totalHeight - bestHeight < lineHeight * 1.35) {
    const targetMaxH = totalHeight - lineHeight * 1.75;
    if (!forceProgress && targetMaxH < lineHeight * 1.75) {
      return null;
    }
    while (bestIdx > 0) {
      bestIdx -= 1;
      const pt = points[bestIdx];
      range.setStart(pEl, 0);
      range.setEnd(pt.node, pt.offset);
      const h = range.getBoundingClientRect().bottom - pTop;
      if (h <= targetMaxH + 0.5) {
        bestHeight = h;
        break;
      }
    }
    if (!forceProgress && bestHeight < lineHeight * 1.75) {
      return null;
    }
  }

  const chosen = points[bestIdx];
  const rFirst = document.createRange();
  rFirst.setStart(pEl, 0);
  rFirst.setEnd(chosen.node, chosen.offset);
  const firstInner = fragmentToInnerHtml(rFirst.cloneContents());

  const rRest = document.createRange();
  rRest.setStart(chosen.node, chosen.offset);
  rRest.setEnd(pEl, pEl.childNodes.length);
  const restInner = fragmentToInnerHtml(rRest.cloneContents());

  if (!firstInner || !restInner) return null;

  return {
    firstHtml: `<p>${firstInner}</p>`,
    firstHeight: bestHeight,
    restInnerHtml: restInner,
  };
}

function measureSingleBlock(block: PreviewBlock, el: HTMLElement, index: number): MeasuredBlock {
  const cs = window.getComputedStyle(el);
  const height = el.getBoundingClientRect().height;
  // Note: index === 0 has margin-top suppressed by `.a4-body > :first-child { margin-top: 0 }`,
  // which is fine because block 0 is always at the top of Page 1 anyway.
  const mt = index === 0 ? 0 : parseFloat(cs.marginTop) || 0;
  const mb = parseFloat(cs.marginBottom) || 0;
  const lineHeight = parseFloat(cs.lineHeight) || 21;

  const measured: MeasuredBlock = { height, mt, mb, lineHeight };

  if (block.kind === 'table' && block.tableMeta) {
    const theadEl = el.querySelector('thead');
    const theadHeight = theadEl ? theadEl.getBoundingClientRect().height : 0;
    const trEls = Array.from(el.querySelectorAll('tbody > tr')) as HTMLElement[];
    const rowHeights = trEls.map((tr) => tr.getBoundingClientRect().height);
    const rowsSum = rowHeights.reduce((a, b) => a + b, 0);
    const frameOverhead = Math.max(2, height - theadHeight - rowsSum);
    measured.table = { theadHeight, rowHeights, frameOverhead };
  } else if (block.kind === 'list' && block.listMeta) {
    const liEls = Array.from(el.children) as HTMLElement[];
    const itemHeights = liEls.map((li) => li.getBoundingClientRect().height);
    const itemMbs = liEls.map((li) => parseFloat(window.getComputedStyle(li).marginBottom) || 0);
    const itemsTotal = itemHeights.reduce(
      (acc, h, idx) => acc + h + (idx < itemHeights.length - 1 ? itemMbs[idx] : 0),
      0,
    );
    const listOverhead = Math.max(0, height - itemsTotal);
    measured.list = { itemHeights, itemMbs, listOverhead };
  } else if (block.kind === 'code' && block.codeMeta) {
    const langEl = el.querySelector('.a4-code-lang') as HTMLElement | null;
    const langHeight = langEl ? langEl.getBoundingClientRect().height : 0;
    const lineEls = Array.from(el.querySelectorAll('.a4-code-line')) as HTMLElement[];
    const lineHeights = lineEls.map((le) => le.getBoundingClientRect().height);
    const linesSum = lineHeights.reduce((a, b) => a + b, 0);
    const boxOverhead = Math.max(16, height - langHeight - linesSum);
    measured.code = { langHeight, lineHeights, boxOverhead };
  } else if (block.kind === 'blockquote' && block.quoteBlocksHtml && block.quoteBlocksHtml.length > 1) {
    const childEls = Array.from(el.children) as HTMLElement[];
    const childHeights = childEls.map((c) => c.getBoundingClientRect().height);
    const childrenSum = childHeights.reduce((a, b) => a + b, 0);
    const boxOverhead = Math.max(16, height - childrenSum);
    measured.quote = { childHeights, boxOverhead };
  }

  return measured;
}

/**
 * Minimum height needed after a heading chain so the heading is never left
 * orphaned at the bottom of a page (matches Word `w:keepNext`).
 */
function getMinKeepNextStarterHeight(block: PreviewBlock, m: MeasuredBlock): number {
  if (block.kind === 'table' && m.table) {
    const firstRow = m.table.rowHeights[0] ?? 0;
    return m.table.frameOverhead + m.table.theadHeight + firstRow;
  }
  if (block.kind === 'list' && m.list && m.list.itemHeights.length > 0) {
    return m.list.listOverhead + m.list.itemHeights[0];
  }
  if (block.kind === 'code' && m.code && m.code.lineHeights.length > 0) {
    const take = Math.min(2, m.code.lineHeights.length);
    let linesH = 0;
    for (let i = 0; i < take; i++) linesH += m.code.lineHeights[i];
    return m.code.boxOverhead + m.code.langHeight + linesH;
  }
  if (block.kind === 'paragraph') {
    // Either whole short paragraph or at least 2 lines of a splittable long paragraph
    return m.height >= m.lineHeight * 3.8 ? m.lineHeight * 2.1 : m.height;
  }
  if (block.kind === 'blockquote' && m.quote && m.quote.childHeights.length > 0) {
    return m.quote.boxOverhead + m.quote.childHeights[0];
  }
  return m.height;
}

/**
 * Measure rendered blocks inside an unscaled canonical A4 `.a4-body` container
 * and partition them into discrete A4 pages matching `docx-builder.js` geometry.
 */
export function paginatePreviewBlocks(
  blocks: PreviewBlock[],
  measureBodyEl: HTMLElement,
  preset: StylePreset,
): string[] {
  if (!blocks || blocks.length === 0) {
    return [''];
  }

  const maxContentHeight = getPageMaxContentHeight(preset);

  // Render all top-level blocks into the hidden canonical A4 body in a single DOM write
  measureBodyEl.innerHTML = blocks.map((b) => b.html).join('');

  const children = Array.from(measureBodyEl.children) as HTMLElement[];
  if (children.length !== blocks.length) {
    // Defensive fallback if markup ever produced mismatched root count
    return [blocks.map((b) => b.html).join('\n')];
  }

  // Single-pass DOM geometry read (zero layout thrashing)
  const metrics = blocks.map((b, idx) => measureSingleBlock(b, children[idx], idx));

  // Fast path: check if entire document fits comfortably on Page 1
  let totalSinglePageH = 0;
  let simPrevMb = 0;
  for (let i = 0; i < metrics.length; i++) {
    const gap = i === 0 ? 0 : Math.max(simPrevMb, metrics[i].mt);
    totalSinglePageH += gap + metrics[i].height;
    simPrevMb = metrics[i].mb;
  }
  if (totalSinglePageH <= maxContentHeight) {
    return [blocks.map((b) => b.html).join('\n')];
  }

  const pages: string[][] = [];
  let curPage: string[] = [];
  let usedHeight = 0;
  let prevMb = 0;

  const gapFor = (mt: number) => (curPage.length === 0 ? 0 : Math.max(prevMb, mt));
  const remainingFor = (mt: number) => maxContentHeight - usedHeight - gapFor(mt);
  const canFit = (h: number, mt: number) => usedHeight + gapFor(mt) + h <= maxContentHeight;

  const pushToPage = (html: string, h: number, mt: number, mb: number) => {
    const gap = gapFor(mt);
    curPage.push(html);
    usedHeight += gap + h;
    prevMb = mb;
  };

  const flushPage = () => {
    if (curPage.length > 0) {
      pages.push(curPage);
      curPage = [];
      usedHeight = 0;
      prevMb = 0;
    }
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const m = metrics[i];

    // 1. Heading Keep-With-Next (H1-H4): prevent orphaned headings at page bottom
    if (block.kind === 'heading' && curPage.length > 0) {
      let simH = usedHeight;
      let simMb = prevMb;
      let k = i;
      while (k < blocks.length && blocks[k].kind === 'heading') {
        const g = Math.max(simMb, metrics[k].mt);
        simH += g + metrics[k].height;
        simMb = metrics[k].mb;
        k += 1;
      }
      if (k < blocks.length) {
        const starterH = getMinKeepNextStarterHeight(blocks[k], metrics[k]);
        const g = Math.max(simMb, metrics[k].mt);
        simH += g + starterH;
      }
      if (simH > maxContentHeight) {
        flushPage();
      }
    }

    // 2. Block fits intact on current page
    if (canFit(m.height, m.mt)) {
      pushToPage(block.html, m.height, m.mt, m.mb);
      continue;
    }

    // 3. Block overflows current page -> apply structure-aware splitting
    if (
      block.kind === 'table' &&
      block.tableMeta &&
      m.table &&
      m.table.rowHeights.length > 1 &&
      m.table.rowHeights.length === block.tableMeta.bodyRowsHtml.length
    ) {
      const { theadHeight, rowHeights, frameOverhead } = m.table;
      const minFirstChunk = frameOverhead + theadHeight + rowHeights[0];

      // If table fits on a single fresh page AND current page is not yet half full,
      // or if remaining space cannot even hold thead + first row, start on next page.
      if (
        curPage.length > 0 &&
        ((m.height <= maxContentHeight && usedHeight < maxContentHeight * 0.5) ||
          remainingFor(m.mt) < minFirstChunk)
      ) {
        flushPage();
      }

      if (canFit(m.height, m.mt)) {
        pushToPage(block.html, m.height, m.mt, m.mb);
        continue;
      }

      let rowIdx = 0;
      let isFirstChunk = true;
      while (rowIdx < block.tableMeta.bodyRowsHtml.length) {
        const chunkMt = isFirstChunk ? m.mt : 0;
        let avail = remainingFor(chunkMt);
        const minNeeded = frameOverhead + theadHeight + rowHeights[rowIdx];
        if (curPage.length > 0 && avail < minNeeded) {
          flushPage();
          avail = remainingFor(0);
        }

        let accH = frameOverhead + theadHeight;
        const chunkRows: string[] = [];
        while (rowIdx < block.tableMeta.bodyRowsHtml.length) {
          const rh = rowHeights[rowIdx];
          if (chunkRows.length > 0 && accH + rh > avail) break;
          chunkRows.push(block.tableMeta.bodyRowsHtml[rowIdx]);
          accH += rh;
          rowIdx += 1;
          if (accH >= avail) break;
        }

        const isLastChunk = rowIdx >= block.tableMeta.bodyRowsHtml.length;
        const chunkHtml = buildTableBlockHtml(block.tableMeta, chunkRows, !isFirstChunk);
        pushToPage(chunkHtml, accH, chunkMt, isLastChunk ? m.mb : 0);
        if (!isLastChunk) flushPage();
        isFirstChunk = false;
      }
      continue;
    }

    if (
      block.kind === 'list' &&
      block.listMeta &&
      m.list &&
      m.list.itemHeights.length > 1 &&
      m.list.itemHeights.length === block.listMeta.itemsHtml.length
    ) {
      const { itemHeights, itemMbs, listOverhead } = m.list;
      if (curPage.length > 0 && remainingFor(m.mt) < listOverhead + itemHeights[0]) {
        flushPage();
      }
      if (canFit(m.height, m.mt)) {
        pushToPage(block.html, m.height, m.mt, m.mb);
        continue;
      }

      let itemIdx = 0;
      let isFirstChunk = true;
      while (itemIdx < block.listMeta.itemsHtml.length) {
        const chunkMt = isFirstChunk ? m.mt : 0;
        let avail = remainingFor(chunkMt);
        if (curPage.length > 0 && avail < listOverhead + itemHeights[itemIdx]) {
          flushPage();
          avail = remainingFor(0);
        }

        const startNumber = block.listMeta.start + itemIdx;
        let accH = listOverhead;
        const chunkItems: string[] = [];
        while (itemIdx < block.listMeta.itemsHtml.length) {
          const ih = itemHeights[itemIdx];
          const extraGap = chunkItems.length > 0 ? itemMbs[itemIdx - 1] : 0;
          if (chunkItems.length > 0 && accH + extraGap + ih > avail) break;
          chunkItems.push(block.listMeta.itemsHtml[itemIdx]);
          accH += extraGap + ih;
          itemIdx += 1;
          if (accH >= avail) break;
        }

        const isLastChunk = itemIdx >= block.listMeta.itemsHtml.length;
        const chunkHtml = buildListBlockHtml(block.listMeta.ordered, chunkItems, startNumber);
        pushToPage(chunkHtml, accH, chunkMt, isLastChunk ? m.mb : 0);
        if (!isLastChunk) flushPage();
        isFirstChunk = false;
      }
      continue;
    }

    if (
      block.kind === 'code' &&
      block.codeMeta &&
      m.code &&
      m.code.lineHeights.length > 1 &&
      m.code.lineHeights.length === block.codeMeta.linesHtml.length
    ) {
      const { langHeight, lineHeights, boxOverhead } = m.code;
      const minStarterLines = Math.min(3, lineHeights.length);
      let starterLinesH = 0;
      for (let s = 0; s < minStarterLines; s++) starterLinesH += lineHeights[s];

      if (
        curPage.length > 0 &&
        remainingFor(m.mt) < boxOverhead + langHeight + starterLinesH
      ) {
        flushPage();
      }
      if (canFit(m.height, m.mt)) {
        pushToPage(block.html, m.height, m.mt, m.mb);
        continue;
      }

      let lineIdx = 0;
      let isFirstChunk = true;
      const contHeaderH = langHeight > 0 ? langHeight : 18;
      while (lineIdx < block.codeMeta.linesHtml.length) {
        const chunkMt = isFirstChunk ? m.mt : 0;
        const headerH = isFirstChunk ? langHeight : contHeaderH;
        let avail = remainingFor(chunkMt);
        if (curPage.length > 0 && avail < boxOverhead + headerH + lineHeights[lineIdx]) {
          flushPage();
          avail = remainingFor(0);
        }

        let accH = boxOverhead + headerH;
        const chunkLines: string[] = [];
        while (lineIdx < block.codeMeta.linesHtml.length) {
          const lh = lineHeights[lineIdx];
          if (chunkLines.length > 0 && accH + lh > avail) break;
          chunkLines.push(block.codeMeta.linesHtml[lineIdx]);
          accH += lh;
          lineIdx += 1;
          if (accH >= avail) break;
        }

        const isLastChunk = lineIdx >= block.codeMeta.linesHtml.length;
        const chunkHtml = buildCodeBlockHtml(block.codeMeta.lang, chunkLines, !isFirstChunk);
        pushToPage(chunkHtml, accH, chunkMt, isLastChunk ? m.mb : 0);
        if (!isLastChunk) flushPage();
        isFirstChunk = false;
      }
      continue;
    }

    if (
      block.kind === 'blockquote' &&
      block.quoteBlocksHtml &&
      m.quote &&
      m.quote.childHeights.length > 1 &&
      m.quote.childHeights.length === block.quoteBlocksHtml.length
    ) {
      if (m.height <= maxContentHeight && curPage.length > 0) {
        flushPage();
        pushToPage(block.html, m.height, m.mt, m.mb);
        continue;
      }
      const { childHeights, boxOverhead } = m.quote;
      let qIdx = 0;
      let isFirstChunk = true;
      while (qIdx < block.quoteBlocksHtml.length) {
        const chunkMt = isFirstChunk ? m.mt : 0;
        let avail = remainingFor(chunkMt);
        if (curPage.length > 0 && avail < boxOverhead + childHeights[qIdx]) {
          flushPage();
          avail = remainingFor(0);
        }
        let accH = boxOverhead;
        const chunkParts: string[] = [];
        while (qIdx < block.quoteBlocksHtml.length) {
          const ch = childHeights[qIdx];
          if (chunkParts.length > 0 && accH + ch > avail) break;
          chunkParts.push(block.quoteBlocksHtml[qIdx]);
          accH += ch;
          qIdx += 1;
          if (accH >= avail) break;
        }
        const isLastChunk = qIdx >= block.quoteBlocksHtml.length;
        pushToPage(
          `<blockquote class="a4-quote">${chunkParts.join('')}</blockquote>`,
          accH,
          chunkMt,
          isLastChunk ? m.mb : 0,
        );
        if (!isLastChunk) flushPage();
        isFirstChunk = false;
      }
      continue;
    }

    if (block.kind === 'paragraph') {
      const avail = remainingFor(m.mt);
      const canTrySplit =
        m.height > maxContentHeight || (avail >= m.lineHeight * 2.1 && m.height >= m.lineHeight * 3.8);

      if (canTrySplit) {
        let currentEl = children[i];
        let tempEl: HTMLElement | null = null;
        let isFirstChunk = true;
        let handled = false;

        try {
          while (true) {
            const chunkMt = isFirstChunk ? m.mt : 0;
            const curAvail = remainingFor(chunkMt);
            const curH = currentEl.getBoundingClientRect().height;

            if (curH <= curAvail) {
              pushToPage(`<p>${currentEl.innerHTML}</p>`, curH, chunkMt, m.mb);
              handled = true;
              break;
            }

            const forceProgress = curPage.length === 0 && curH > maxContentHeight;
            const split = splitParagraphAcrossBreak(
              currentEl,
              curAvail,
              m.lineHeight,
              forceProgress,
            );

            if (!split) {
              if (curPage.length > 0) {
                flushPage();
                // Retry placing remaining paragraph on fresh page
                continue;
              }
              // Single unbreakable oversized paragraph token on empty page
              pushToPage(`<p>${currentEl.innerHTML}</p>`, curH, chunkMt, m.mb);
              handled = true;
              break;
            }

            pushToPage(split.firstHtml, split.firstHeight, chunkMt, 0);
            flushPage();
            isFirstChunk = false;

            if (!tempEl) {
              tempEl = document.createElement('p');
              measureBodyEl.appendChild(tempEl);
            }
            tempEl.innerHTML = split.restInnerHtml;
            currentEl = tempEl;
          }
        } finally {
          if (tempEl) tempEl.remove();
        }

        if (handled) continue;
      }
    }

    // 4. Atomic block (display math, horizontal rule, short paragraph, etc.): push intact to next page
    if (curPage.length > 0) {
      flushPage();
    }
    pushToPage(block.html, m.height, m.mt, m.mb);
  }

  flushPage();

  return pages.length > 0 ? pages.map((p) => p.join('\n')) : [''];
}
