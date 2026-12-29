// Code-First Lexical Math Masker (MIT License)
// 1. Protects fenced code blocks (``` / ~~~) and inline code spans (`...`) FIRST.
// 2. Supports both ChatGPT native \(...\) / \[...\] and standard $...$ / $$...$$.
// 3. Airtight Currency Guard: $5, $25.99, $10/250 credits, from $10 to $50, $5/$25,
//    and "预计成本为 $10 至 $25。" are NEVER misclassified as math.

export const INLINE_MATH_PREFIX = '⟦MATHI';
export const BLOCK_MATH_PREFIX = '⟦MATHB';
export const MATH_SUFFIX = '⟧';

export const PLACEHOLDER_RE = /⟦MATH([IB])(\d+)⟧/g;

function isWhitespace(ch) {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r';
}

function isDigit(ch) {
  return ch >= '0' && ch <= '9';
}

/**
 * Scan raw Markdown and replace math expressions outside of code blocks/spans
 * with Markdown-safe placeholders `⟦MATHI0⟧` / `⟦MATHB0⟧`.
 * Returns { maskedMarkdown, mathStore: Array<{ id, type: 'inline'|'block', latex }> }
 */
export function extractMathSafely(markdown) {
  const text = String(markdown || '').replace(/\r\n?/g, '\n');
  const mathStore = [];

  function addMath(type, latex) {
    const id = mathStore.length;
    mathStore.push({ id, type, latex: latex.trim() });
    const prefix = type === 'block' ? BLOCK_MATH_PREFIX : INLINE_MATH_PREFIX;
    return `${prefix}${id}${MATH_SUFFIX}`;
  }

  let out = '';
  let i = 0;
  const len = text.length;

  // Track fenced code blocks line-by-line
  let atLineStart = true;

  while (i < len) {
    // 1. Check for fenced code block at start of line (allowing up to 3 spaces or blockquote '>' prefix)
    if (atLineStart) {
      let linePrefixEnd = i;
      while (linePrefixEnd < len && (text[linePrefixEnd] === ' ' || text[linePrefixEnd] === '>')) {
        linePrefixEnd++;
      }
      const fenceChar = text[linePrefixEnd];
      if (fenceChar === '`' || fenceChar === '~') {
        let fenceEnd = linePrefixEnd;
        while (fenceEnd < len && text[fenceEnd] === fenceChar) fenceEnd++;
        const fenceLen = fenceEnd - linePrefixEnd;
        if (fenceLen >= 3) {
          // Verify info string on backtick fence does not contain backticks (CommonMark rule)
          const lineEnd = text.indexOf('\n', fenceEnd);
          const infoStr = lineEnd === -1 ? text.slice(fenceEnd) : text.slice(fenceEnd, lineEnd);
          if (fenceChar === '~' || !infoStr.includes('`')) {
            // Copy entire fenced code block VERBATIM until matching closing fence
            const closeRe = new RegExp(`^[ >]*${fenceChar}{${fenceLen},}[ \\t]*$`);
            let cur = lineEnd === -1 ? len : lineEnd + 1;
            let blockEnd = len;
            while (cur < len) {
              const nextNl = text.indexOf('\n', cur);
              const line = nextNl === -1 ? text.slice(cur) : text.slice(cur, nextNl);
              if (closeRe.test(line)) {
                blockEnd = nextNl === -1 ? len : nextNl + 1;
                break;
              }
              cur = nextNl === -1 ? len : nextNl + 1;
            }
            out += text.slice(i, blockEnd);
            i = blockEnd;
            atLineStart = true;
            continue;
          }
        }
      }
    }

    const ch = text[i];

    // 2. Inline code span (`...` or ``...``) — copy verbatim!
    if (ch === '`') {
      let ticks = 0;
      while (i + ticks < len && text[i + ticks] === '`') ticks++;
      const closing = '`'.repeat(ticks);
      let search = i + ticks;
      let found = -1;
      while (search < len) {
        const idx = text.indexOf(closing, search);
        if (idx === -1) break;
        // Must match exact tick count
        const prevIsTick = idx > 0 && text[idx - 1] === '`';
        const nextIsTick = idx + ticks < len && text[idx + ticks] === '`';
        if (!prevIsTick && !nextIsTick) {
          found = idx + ticks;
          break;
        }
        search = idx + 1;
      }
      if (found !== -1) {
        const slice = text.slice(i, found);
        out += slice;
        atLineStart = slice.endsWith('\n');
        i = found;
        continue;
      } else {
        out += closing;
        i += ticks;
        atLineStart = false;
        continue;
      }
    }

    // 3. Escaped characters: \$ stays literal, \[ and \( start ChatGPT math!
    if (ch === '\\' && i + 1 < len) {
      const next = text[i + 1];

      // Escaped dollar \$ -> literal
      if (next === '$') {
        out += '\\$';
        i += 2;
        atLineStart = false;
        continue;
      }

      // ChatGPT display math \[ ... \]
      if (next === '[') {
        const closeIdx = findClosingBackslash(text, i + 2, ']');
        if (closeIdx !== -1) {
          const latex = text.slice(i + 2, closeIdx);
          if (latex.trim().length > 0) {
            const ph = addMath('block', latex);
            // Ensure standalone paragraph boundaries for block math if not already separated
            out += ph;
            i = closeIdx + 2;
            atLineStart = false;
            continue;
          }
        }
      }

      // ChatGPT inline math \( ... \)
      if (next === '(') {
        const closeIdx = findClosingBackslash(text, i + 2, ')');
        if (closeIdx !== -1) {
          const latex = text.slice(i + 2, closeIdx);
          if (latex.trim().length > 0 && !latex.includes('\n\n')) {
            out += addMath('inline', latex);
            i = closeIdx + 2;
            atLineStart = false;
            continue;
          }
        }
      }
    }

    // 4. Display math $$ ... $$
    if (ch === '$' && text[i + 1] === '$') {
      const closeIdx = findClosingDoubleDollar(text, i + 2);
      if (closeIdx !== -1) {
        const latex = text.slice(i + 2, closeIdx);
        if (latex.trim().length > 0) {
          out += addMath('block', latex);
          i = closeIdx + 2;
          atLineStart = false;
          continue;
        }
      }
    }

    // 5. Inline math $ ... $ with Airtight Currency Guard
    if (ch === '$' && text[i + 1] !== '$') {
      const nextCh = text[i + 1];
      // Rule A: Opening $ cannot be followed by whitespace or EOF
      if (nextCh && !isWhitespace(nextCh)) {
        // Find the NEXT unescaped single $ on the same line (inline math does not span blank lines;
        // restricting to single line prevents runaway matching across paragraphs)
        const closeIdx = findNextSingleDollarOnLine(text, i + 1);
        if (closeIdx !== -1) {
          const prevBeforeClose = text[closeIdx - 1];
          const afterClose = text[closeIdx + 1];
          const content = text.slice(i + 1, closeIdx);

          // Rule B: Closing $ cannot be preceded by whitespace
          const closeNotAfterSpace = !isWhitespace(prevBeforeClose);
          // Rule C: Closing $ cannot be followed immediately by a digit (blocks $5/$25, $5-$10, $10 to $50)
          const closeNotBeforeDigit = !afterClose || !isDigit(afterClose);
          // Rule D: Content must be non-empty and not look like a pure currency list
          const validContent = content.trim().length > 0 && !isLikelyCurrencySpan(content);

          if (closeNotAfterSpace && closeNotBeforeDigit && validContent) {
            out += addMath('inline', content);
            i = closeIdx + 1;
            atLineStart = false;
            continue;
          }
        }
      }
      // Failed currency guard -> emit literal $ and continue!
      out += '$';
      i += 1;
      atLineStart = false;
      continue;
    }

    // Default character
    out += ch;
    atLineStart = ch === '\n';
    i += 1;
  }

  return { maskedMarkdown: out, mathStore };
}

function findClosingBackslash(text, start, endChar) {
  let i = start;
  const len = text.length;
  while (i < len - 1) {
    if (text[i] === '\\') {
      if (text[i + 1] === endChar) return i;
      i += 2; // Skip escaped char (e.g. \\ inside bmatrix/cases/aligned)
      continue;
    }
    i++;
  }
  return -1;
}

function findClosingDoubleDollar(text, start) {
  let i = start;
  const len = text.length;
  while (i < len - 1) {
    if (text[i] === '\\') {
      i += 2;
      continue;
    }
    if (text[i] === '$' && text[i + 1] === '$') {
      return i;
    }
    i++;
  }
  return -1;
}

function findNextSingleDollarOnLine(text, start) {
  let i = start;
  const len = text.length;
  while (i < len) {
    const c = text[i];
    if (c === '\n') return -1;
    if (c === '\\') {
      i += 2;
      continue;
    }
    if (c === '`') {
      // Do not cross an inline code span
      return -1;
    }
    if (c === '$') {
      if (text[i + 1] === '$') return -1; // Hit a $$ delimiter, abort single-$ match
      return i;
    }
    i++;
  }
  return -1;
}

function isLikelyCurrencySpan(content) {
  // Reject spans that start with a currency amount followed by natural prose words
  // e.g. "10/250 credits..." or "5 and " or "25.99 per month"
  if (/^\d[\d,]*(?:\.\d+)?\s+(?:to|and|or|per|for|from|至|到|元|美元|credits|USD)\b/i.test(content)) {
    return true;
  }
  if (/^\d[\d,]*(?:\.\d+)?\/\d+\s+[a-zA-Z]+/.test(content)) {
    return true;
  }
  return false;
}
