// Pure-Frontend Browser Entry Point (100% MIT, 0 Node builtins)

import { extractMathSafely } from './math-tokenizer.js';
import { latexToOmml, mathmlToOmml } from './mathml-to-omml.js';
import { sanitizeHtmlToMarkdown, stripZeroWidth } from './html-sanitizer.js';
import {
  DOCX_PAGE_LAYOUT,
  buildDocxDocument,
  markdownToDocxBytes,
  markdownToDocxBlob,
  preprocessLatexDocument,
} from './docx-builder.js';

export {
  DOCX_PAGE_LAYOUT,
  extractMathSafely,
  latexToOmml,
  mathmlToOmml,
  sanitizeHtmlToMarkdown,
  stripZeroWidth,
  preprocessLatexDocument,
  buildDocxDocument,
  markdownToDocxBytes,
  markdownToDocxBlob,
};

export async function htmlPasteToDocxBytes(html, options = {}) {
  const cleanMarkdown = sanitizeHtmlToMarkdown(html, options);
  const result = await markdownToDocxBytes(cleanMarkdown, options);
  return { ...result, cleanMarkdown };
}

export async function htmlPasteToDocxBlob(html, options = {}) {
  const cleanMarkdown = sanitizeHtmlToMarkdown(html, options);
  const result = await markdownToDocxBlob(cleanMarkdown, options);
  return { ...result, cleanMarkdown };
}
