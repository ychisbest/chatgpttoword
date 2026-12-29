// Pure-Frontend ChatGPT / AI Rich-Text HTML Clipboard Sanitizer -> Clean GFM Markdown (MIT License)
// - Extracts KaTeX <annotation encoding="application/x-tex"> and removes .katex-html -> ZERO E=mc^2E=mc2 duplication
// - Strips gray chat-bubble backgrounds (#f7f7f8, rgb(247,247,248), inline style attrs)
// - Strips zero-width & hidden watermark chars (\u200B-\u200D, \u2060, \uFEFF, \u00AD)
// - Preserves headings H1-H4, nested lists, GFM tables, code blocks with language, bold/italic/strike, blockquotes

const ZERO_WIDTH_RE = /[\u200B\u200C\u200D\u2060\uFEFF\u00AD]/g;

export function stripZeroWidth(str) {
  return String(str || '').replace(ZERO_WIDTH_RE, '');
}

/**
 * Convert ChatGPT / Claude / Gemini rich-text HTML clipboard payload to clean GFM Markdown.
 * Works natively in browsers via globalThis.DOMParser; accepts optional { DOMParser } for Node tests.
 */
export function sanitizeHtmlToMarkdown(html, options = {}) {
  const Parser = options.DOMParser || globalThis.DOMParser;
  if (!Parser) {
    throw new Error('DOMParser is required (native in browsers; pass options.DOMParser in Node)');
  }

  const cleanedHtml = stripZeroWidth(html);
  const fullHtml = /<body[\s>]/i.test(cleanedHtml)
    ? cleanedHtml
    : `<!doctype html><html><body>${cleanedHtml}</body></html>`;
  const parser = new Parser();
  const doc = parser.parseFromString(fullHtml, 'text/html');
  const root = doc.body || doc.documentElement;

  // Step 1: Remove UI noise (copy buttons, SVGs, scripts, styles)
  for (const sel of ['script', 'style', 'svg', 'button', 'noscript']) {
    const nodes = Array.from(root.querySelectorAll(sel));
    for (const n of nodes) n.remove();
  }

  // Step 2: Normalize KaTeX / MathML dual-DOM nodes BEFORE walking
  // Process display math first (.katex-display wraps .katex)
  const katexDisplays = Array.from(root.querySelectorAll('.katex-display'));
  for (const el of katexDisplays) {
    const tex = extractTexFromMathContainer(el);
    const placeholder = doc.createElement('div');
    placeholder.setAttribute('data-clean-math-block', '1');
    placeholder.textContent = tex;
    el.replaceWith(placeholder);
  }

  // Process remaining inline .katex nodes
  const katexInlines = Array.from(root.querySelectorAll('.katex'));
  for (const el of katexInlines) {
    const tex = extractTexFromMathContainer(el);
    const placeholder = doc.createElement('span');
    placeholder.setAttribute('data-clean-math-inline', '1');
    placeholder.textContent = tex;
    el.replaceWith(placeholder);
  }

  // Process any standalone <math> nodes not inside .katex
  const standaloneMaths = Array.from(root.querySelectorAll('math'));
  for (const el of standaloneMaths) {
    const isBlock = el.getAttribute('display') === 'block';
    const tex = extractTexFromMathContainer(el);
    const placeholder = doc.createElement(isBlock ? 'div' : 'span');
    placeholder.setAttribute(isBlock ? 'data-clean-math-block' : 'data-clean-math-inline', '1');
    placeholder.textContent = tex;
    el.replaceWith(placeholder);
  }

  // Also strip any orphan .katex-html nodes if present
  for (const el of Array.from(root.querySelectorAll('.katex-html'))) {
    el.remove();
  }

  // Step 3: Strip inline style/bgcolor/background attributes from all elements
  for (const el of Array.from(root.querySelectorAll('*'))) {
    el.removeAttribute('style');
    el.removeAttribute('bgcolor');
    el.removeAttribute('background');
  }

  // Step 4: Walk clean DOM -> GFM Markdown
  const md = renderChildren(root, { listDepth: 0, inTable: false });
  return stripZeroWidth(md)
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function extractTexFromMathContainer(container) {
  const ann = container.querySelector('annotation[encoding="application/x-tex"], annotation');
  if (ann && ann.textContent && ann.textContent.trim()) {
    return stripZeroWidth(ann.textContent.trim());
  }
  // Fallback: prefer .katex-mathml text over .katex-html so we never duplicate
  const mml = container.querySelector('.katex-mathml');
  if (mml) return stripZeroWidth(mml.textContent.trim());
  return stripZeroWidth(container.textContent.trim());
}

function renderChildren(parent, ctx) {
  let out = '';
  for (const child of Array.from(parent.childNodes)) {
    out += renderNode(child, ctx);
  }
  return out;
}

function renderNode(node, ctx) {
  if (!node) return '';
  // Text node (nodeType === 3)
  if (node.nodeType === 3) {
    const val = stripZeroWidth(node.nodeValue || '');
    if (ctx.inPre) return val;
    // Collapse internal HTML formatting newlines/indentation into single space
    return val.replace(/\s+/g, ' ');
  }
  // Element node (nodeType === 1)
  if (node.nodeType !== 1) return '';

  const tag = node.tagName.toLowerCase();

  if (node.getAttribute('data-clean-math-block') === '1') {
    const tex = node.textContent.trim();
    return `\n\n$$\n${tex}\n$$\n\n`;
  }
  if (node.getAttribute('data-clean-math-inline') === '1') {
    const tex = node.textContent.trim();
    return `$${tex}$`;
  }

  switch (tag) {
    case 'h1':
    case 'h2':
    case 'h3':
    case 'h4':
    case 'h5':
    case 'h6': {
      const level = Number(tag[1]);
      const inner = renderChildren(node, ctx).trim();
      return `\n\n${'#'.repeat(level)} ${inner}\n\n`;
    }

    case 'p': {
      const inner = renderChildren(node, ctx).trim();
      if (!inner) return '';
      return ctx.inListItem ? `${inner}\n` : `\n\n${inner}\n\n`;
    }

    case 'br':
      return ctx.inTable ? ' ' : '  \n';

    case 'hr':
      return '\n\n---\n\n';

    case 'strong':
    case 'b': {
      const inner = renderChildren(node, ctx);
      if (!inner.trim()) return inner;
      return `**${inner.trim()}**`;
    }

    case 'em':
    case 'i': {
      const inner = renderChildren(node, ctx);
      if (!inner.trim()) return inner;
      return `*${inner.trim()}*`;
    }

    case 'del':
    case 's':
    case 'strike': {
      const inner = renderChildren(node, ctx);
      if (!inner.trim()) return inner;
      return `~~${inner.trim()}~~`;
    }

    case 'code': {
      if (ctx.inPre) {
        return stripZeroWidth(node.textContent || '');
      }
      const code = stripZeroWidth(node.textContent || '');
      if (code.includes('`')) return `\`\` ${code} \`\``;
      return `\`${code}\``;
    }

    case 'pre': {
      const codeEl = node.querySelector('code');
      const cls = (codeEl?.getAttribute('class') || node.getAttribute('class') || '');
      const langMatch = cls.match(/language-([a-zA-Z0-9_+-]+)/);
      const lang = langMatch ? langMatch[1] : '';
      const raw = stripZeroWidth((codeEl || node).textContent || '').replace(/^\n+|\n+$/g, '');
      return `\n\n\`\`\`${lang}\n${raw}\n\`\`\`\n\n`;
    }

    case 'blockquote': {
      const inner = renderChildren(node, ctx).trim();
      const lines = inner.split('\n').map((l) => `> ${l}`).join('\n');
      return `\n\n${lines}\n\n`;
    }

    case 'a': {
      const href = node.getAttribute('href') || '';
      const label = renderChildren(node, ctx).trim() || href;
      return href ? `[${label}](${href})` : label;
    }

    case 'ul':
    case 'ol': {
      const isOrdered = tag === 'ol';
      const items = Array.from(node.children).filter((c) => c.tagName.toLowerCase() === 'li');
      const indent = '   '.repeat(ctx.listDepth);
      const lines = items.map((li, idx) => {
        const marker = isOrdered ? `${idx + 1}. ` : '- ';
        const parts = [];
        let inlineBuf = '';
        for (const child of Array.from(li.childNodes)) {
          const cTag = child.nodeType === 1 ? child.tagName.toLowerCase() : '';
          if (cTag === 'ul' || cTag === 'ol') {
            if (inlineBuf.trim()) {
              parts.push(inlineBuf.trim());
              inlineBuf = '';
            }
            parts.push(renderNode(child, { ...ctx, listDepth: ctx.listDepth + 1 }).replace(/^\n+|\n+$/g, ''));
          } else {
            inlineBuf += renderNode(child, { ...ctx, inListItem: true });
          }
        }
        if (inlineBuf.trim()) parts.unshift(inlineBuf.trim());
        const firstLine = `${indent}${marker}${parts[0] || ''}`;
        const rest = parts.slice(1).join('\n');
        return rest ? `${firstLine}\n${rest}` : firstLine;
      });
      const joined = lines.join('\n');
      return ctx.listDepth === 0 ? `\n\n${joined}\n\n` : `\n${joined}`;
    }

    case 'table':
      return `\n\n${renderTable(node, ctx)}\n\n`;

    case 'div':
    case 'section':
    case 'article':
    case 'main':
    case 'span':
    default: {
      const inner = renderChildren(node, ctx);
      if (tag === 'div' || tag === 'section' || tag === 'article') {
        return inner.trim() ? `\n${inner}\n` : '';
      }
      return inner;
    }
  }
}

function renderTable(tableEl, ctx) {
  const rows = Array.from(tableEl.querySelectorAll('tr'));
  if (rows.length === 0) return '';

  const matrix = rows.map((tr) => {
    const cells = Array.from(tr.children).filter((c) => {
      const t = c.tagName.toLowerCase();
      return t === 'th' || t === 'td';
    });
    return cells.map((cell) => {
      const raw = renderChildren(cell, { ...ctx, inTable: true })
        .replace(/\n+/g, ' ')
        .trim()
        .replace(/\|/g, '\\|');
      const align = (cell.getAttribute('align') || '').toLowerCase();
      return { text: raw, align };
    });
  }).filter((r) => r.length > 0);

  if (matrix.length === 0) return '';
  const colCount = Math.max(...matrix.map((r) => r.length));

  const padRow = (row) => {
    const copy = [...row];
    while (copy.length < colCount) copy.push({ text: '', align: '' });
    return copy;
  };

  const header = padRow(matrix[0]);
  const sep = header.map((cell) => {
    if (cell.align === 'center') return ':---:';
    if (cell.align === 'right') return '---:';
    return ':---';
  });

  const mdRows = [
    `| ${header.map((c) => c.text).join(' | ')} |`,
    `| ${sep.join(' | ')} |`,
    ...matrix.slice(1).map((r) => `| ${padRow(r).map((c) => c.text).join(' | ')} |`),
  ];

  return mdRows.join('\n');
}
