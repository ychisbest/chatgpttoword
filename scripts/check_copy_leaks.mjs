#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { DOMParser } from 'linkedom';

// Automated Front-End Copy Leak & Broken Comment Gate for chatgpttoword (chatgpttoword.com).
// Modes:
//   1. Static build check (default): scans all HTML files under ./dist/
//      `node scripts/check_copy_leaks.mjs`
//   2. Live URL check: fetches specified URLs and runs identical raw-comment + visible-text assertions
//      `node scripts/check_copy_leaks.mjs --urls https://chatgpttoword.com/ ...`

const BLACKLIST_PATTERNS = [
  // 1. Broken or leaked HTML comment fragments
  { category: 'comment-leak', label: '-->', regex: /-->/g },
  { category: 'comment-leak', label: '<!--', regex: /<!--/g },
  { category: 'comment-leak', label: 'clearance below', regex: /clearance\s+below/gi },

  // 2. Internal test filenames, stress-test tokens & engineering audit metrics
  { category: 'test-artifact', label: 'out_from_', regex: /out_from_/gi },
  { category: 'test-artifact', label: 'real_sample', regex: /real_sample/gi },
  { category: 'test-artifact', label: 'scale_theta', regex: /scale_theta/gi },
  { category: 'test-artifact', label: 'XML Schema', regex: /XML\s+Schema/gi },
  { category: 'test-artifact', label: 'Warm Export', regex: /Warm\s+Export/gi },
  { category: 'test-artifact', label: '5,263', regex: /5,263/g },
  { category: 'test-artifact', label: '17/17', regex: /\b17\/17\b/g },
  { category: 'test-artifact', label: 'Pricing guard', regex: /Pricing\s+guard/gi },
  { category: 'test-artifact', label: 'Inline checks', regex: /Inline\s+checks/gi },

  // 3. Low-level protocol, XML tag, license & library jargon
  { category: 'eng-jargon', label: 'OOXML', regex: /\bOOXML\b/gi },
  { category: 'eng-jargon', label: 'OMML', regex: /\bOMML\b/gi },
  { category: 'eng-jargon', label: 'oMathPara', regex: /oMathPara/gi },
  { category: 'eng-jargon', label: 'oMath', regex: /\boMath\b|m:oMath/gi },
  { category: 'eng-jargon', label: 'eqArr', regex: /\beqArr\b|m:eqArr/gi },
  { category: 'eng-jargon', label: 'tblBorders', regex: /tblBorders/gi },
  { category: 'eng-jargon', label: 'altChunk', regex: /altChunk/gi },
  { category: 'eng-jargon', label: 'word/document.xml', regex: /word\/document\.xml/gi },
  { category: 'eng-jargon', label: 'LGPL', regex: /\bLGPL\b/gi },
  { category: 'eng-jargon', label: 'DOM node', regex: /DOM\s+nodes?/gi },
  { category: 'eng-jargon', label: 'KaTeX', regex: /KaTeX/gi },
  { category: 'eng-jargon', label: 'remark-gfm', regex: /remark-gfm/gi },
  { category: 'eng-jargon', label: 'Temml', regex: /\bTemml\b/gi },
  { category: 'eng-jargon', label: 'unified +', regex: /unified\s*\+/gi },
  { category: 'eng-jargon', label: 'Next.js', regex: /Next\.js/gi },
  { category: 'eng-jargon', label: 'Render server', regex: /Render\s+server/gi },
  { category: 'eng-jargon', label: 'Hollow landing', regex: /Hollow\s+landing/gi },
  { category: 'eng-jargon', label: 'hex-color (#RRGGBB)', regex: /#[0-9a-fA-F]{6}\b/g },

  // 4. Named competitor domains
  { category: 'competitor-domain', label: 'mspkchatgpttoword', regex: /mspkchatgpttoword/gi },
  { category: 'competitor-domain', label: 'md2doc', regex: /md2doc/gi },
  { category: 'competitor-domain', label: 'markdowntoword', regex: /markdowntoword/gi },
  { category: 'competitor-domain', label: 'docstomarkdown', regex: /docstomarkdown/gi },
  { category: 'competitor-domain', label: 'mathtoword', regex: /mathtoword/gi },

  // 5. Retired synthetic brand name (must use domain brand chatgpttoword everywhere)
  { category: 'retired-brand', label: 'DocxClean', regex: /\bdocxclean\b/gi },
];

function walkHtmlFiles(dir) {
  const results = [];
  if (!fs.existsSync(dir)) return results;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...walkHtmlFiles(full));
    } else if (entry.isFile() && entry.name.endsWith('.html')) {
      results.push(full);
    }
  }
  return results.sort();
}

/**
 * Inspect raw HTML (outside <script> and <style>) for hazardous or non-Astro HTML comments,
 * such as `<!-- ... >= ... -->` that can break naive edge/HTML parsers.
 */
function checkRawHtmlComments(rawHtml) {
  const stripped = rawHtml
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ');

  const issues = [];
  const commentRegex = /<!--([\s\S]*?)-->/g;
  let m;
  while ((m = commentRegex.exec(stripped)) !== null) {
    const body = m[1];
    if (body.trim() === 'astro:end') continue;
    if (body.includes('>')) {
      issues.push({
        category: 'hazardous-html-comment',
        label: '">" inside HTML comment',
        snippet: m[0].slice(0, 120),
      });
    }
  }

  // Remove valid comments and check for any dangling `<!--` or `-->` outside tags
  const withoutValidComments = stripped.replace(/<!--[\s\S]*?-->/g, ' ');
  const textBetweenTags = withoutValidComments.replace(/<[^>]+>/g, ' ');
  if (textBetweenTags.includes('-->') || textBetweenTags.includes('<!--')) {
    const idx = Math.max(textBetweenTags.indexOf('-->'), textBetweenTags.indexOf('<!--'));
    issues.push({
      category: 'dangling-comment-token',
      label: 'unclosed <!-- or --> in raw HTML text',
      snippet: textBetweenTags.slice(Math.max(0, idx - 50), idx + 60).replace(/\s+/g, ' ').trim(),
    });
  }
  return issues;
}

/**
 * Extract all user-visible text + SEO metadata + accessible attributes from an HTML document,
 * after stripping <script> and <style> elements (while separately auditing JSON-LD visible fields).
 */
function extractAuditableText(rawHtml) {
  const doc = new DOMParser().parseFromString(rawHtml, 'text/html');
  const chunks = [];

  const titleText = doc.querySelector('title')?.textContent?.trim();
  if (titleText) chunks.push(`[title] ${titleText}`);

  const seoMetaSelectors = [
    'meta[name="description"]',
    'meta[property="og:title"]',
    'meta[property="og:description"]',
    'meta[name="twitter:title"]',
    'meta[name="twitter:description"]',
  ];
  for (const sel of seoMetaSelectors) {
    for (const meta of doc.querySelectorAll(sel)) {
      const content = meta.getAttribute('content');
      if (content) chunks.push(`[${sel}] ${content}`);
    }
  }

  // Also audit JSON-LD structured data text so schema descriptions/FAQs never leak dev jargon
  for (const ld of doc.querySelectorAll('script[type="application/ld+json"]')) {
    if (ld.textContent) chunks.push(`[json-ld] ${ld.textContent}`);
  }

  // Strip executable/styling blocks before extracting visible text
  for (const el of doc.querySelectorAll('script, style, noscript, template, svg')) {
    el.remove();
  }

  // Collect user-facing attributes (placeholder, alt, title, aria-label)
  for (const el of doc.querySelectorAll('[placeholder], [alt], [title], [aria-label]')) {
    for (const attr of ['placeholder', 'alt', 'title', 'aria-label']) {
      const val = el.getAttribute(attr);
      if (val) chunks.push(`[attr:${attr}] ${val}`);
    }
  }

  const bodyText = doc.body?.textContent || '';
  chunks.push(bodyText);

  return chunks.join('\n');
}

function scanSource(sourceName, rawHtml) {
  const violations = [...checkRawHtmlComments(rawHtml)];
  const visibleText = extractAuditableText(rawHtml);

  for (const rule of BLACKLIST_PATTERNS) {
    rule.regex.lastIndex = 0;
    let match;
    while ((match = rule.regex.exec(visibleText)) !== null) {
      const start = Math.max(0, match.index - 45);
      const end = Math.min(visibleText.length, match.index + match[0].length + 45);
      const snippet = visibleText.slice(start, end).replace(/\s+/g, ' ').trim();
      violations.push({
        category: rule.category,
        label: rule.label,
        matched: match[0],
        snippet,
      });
    }
  }

  return { sourceName, violations };
}

async function main() {
  const args = process.argv.slice(2);
  const urlFlagIdx = args.indexOf('--urls');
  const targets = [];

  if (urlFlagIdx !== -1) {
    const urls = args.slice(urlFlagIdx + 1).filter((u) => !u.startsWith('--'));
    if (urls.length === 0) {
      console.error('[check_copy_leaks] --urls requires at least one URL.');
      process.exit(1);
    }
    for (const url of urls) {
      const res = await fetch(url, {
        headers: { 'Cache-Control': 'no-cache', Pragma: 'no-cache' },
      });
      if (!res.ok) {
        console.error(`[check_copy_leaks] HTTP ${res.status} when fetching ${url}`);
        process.exit(1);
      }
      const html = await res.text();
      targets.push({ name: url, html });
    }
  } else {
    const distDir = path.resolve(process.cwd(), args[0] || 'dist');
    const files = walkHtmlFiles(distDir);
    if (files.length === 0) {
      console.error(`[check_copy_leaks] No HTML files found under ${distDir}. Run "npm run build" first.`);
      process.exit(1);
    }
    for (const file of files) {
      targets.push({
        name: path.relative(process.cwd(), file),
        html: fs.readFileSync(file, 'utf8'),
      });
    }
  }

  let totalViolations = 0;
  for (const target of targets) {
    const { violations } = scanSource(target.name, target.html);
    if (violations.length > 0) {
      totalViolations += violations.length;
      console.error(`\n✗ ${target.name} (${violations.length} leak(s)):`);
      for (const v of violations) {
        console.error(`  - [${v.category}] ${v.label}: "${v.snippet}"`);
      }
    } else {
      console.log(`✓ ${target.name} — 0 copy leaks, 0 comment fragments`);
    }
  }

  if (totalViolations > 0) {
    console.error(`\n[check_copy_leaks] FAILED: ${totalViolations} prohibited term/comment leak(s) detected.`);
    process.exit(1);
  }

  console.log(
    `\n[check_copy_leaks] PASSED: ${targets.length} page(s) verified against ${BLACKLIST_PATTERNS.length} blacklist rules (0 hits).`,
  );
}

main().catch((err) => {
  console.error('[check_copy_leaks] Unexpected error:', err);
  process.exit(1);
});
