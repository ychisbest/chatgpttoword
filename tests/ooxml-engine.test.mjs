import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import { DOMParser } from 'linkedom';
import {
  DOCX_PAGE_LAYOUT,
  markdownToDocxBytes,
  htmlPasteToDocxBytes,
  preprocessLatexDocument,
} from '../src/lib/ooxml/index.js';

/** Minimal ZIP reader (zero deps) to inspect word/document.xml and word/styles.xml */
function unzipEntries(bytes) {
  const buf = Buffer.from(bytes);
  const files = new Map();
  let offset = 0;
  while (offset + 30 <= buf.length) {
    if (buf.readUInt32LE(offset) !== 0x04034b50) break;
    const compMethod = buf.readUInt16LE(offset + 8);
    const compSize = buf.readUInt32LE(offset + 18);
    const nameLen = buf.readUInt16LE(offset + 26);
    const extraLen = buf.readUInt16LE(offset + 28);
    const name = buf.subarray(offset + 30, offset + 30 + nameLen).toString('utf8');
    const dataStart = offset + 30 + nameLen + extraLen;
    // Handle data descriptor (flag bit 3) if compSize is 0
    if ((buf.readUInt16LE(offset + 6) & 0x08) !== 0 && compSize === 0) {
      break;
    }
    const raw = buf.subarray(dataStart, dataStart + compSize);
    files.set(name, compMethod === 8 ? inflateRawSync(raw) : raw);
    offset = dataStart + compSize;
  }
  // Fallback: parse Central Directory if local headers used data descriptors
  if (!files.has('word/document.xml')) {
    let eocd = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
      if (buf.readUInt32LE(i) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    assert.ok(eocd >= 0, 'Valid ZIP EOCD required');
    const cdCount = buf.readUInt16LE(eocd + 10);
    let cdOff = buf.readUInt32LE(eocd + 16);
    for (let i = 0; i < cdCount; i++) {
      assert.equal(buf.readUInt32LE(cdOff), 0x02014b50);
      const compMethod = buf.readUInt16LE(cdOff + 10);
      const compSize = buf.readUInt32LE(cdOff + 20);
      const nameLen = buf.readUInt16LE(cdOff + 28);
      const extraLen = buf.readUInt16LE(cdOff + 30);
      const commentLen = buf.readUInt16LE(cdOff + 32);
      const localOff = buf.readUInt32LE(cdOff + 42);
      const name = buf.subarray(cdOff + 46, cdOff + 46 + nameLen).toString('utf8');
      const lNameLen = buf.readUInt16LE(localOff + 26);
      const lExtraLen = buf.readUInt16LE(localOff + 28);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const raw = buf.subarray(dataStart, dataStart + compSize);
      files.set(name, compMethod === 8 ? inflateRawSync(raw) : raw);
      cdOff += 46 + nameLen + extraLen + commentLen;
    }
  }
  return files;
}

const TORTURE_MD = `# Quantitative Modeling Report

Inline math $E=mc^2$ and ChatGPT native \\( \\Delta G = \\Delta H - T\\Delta S \\).
Currency guard: $5 starter, $25.99 pro, $10/250 credits, from $10 to $50.

$$\\int_0^\\infty x^{k-1} e^{-x/\\theta}\\,dx = \\Gamma(k)\\theta^k$$

\\[
\\phi(x) = \\begin{cases}
x^2 + 1, & x \\ge 0 \\\\
-\\sqrt{-x}, & x < 0
\\end{cases}
\\]

| Module | Formula | Tier | p50 | p95 | Heap | Status |
| :--- | :--- | :---: | ---: | ---: | ---: | :---: |
| OMML | $T(n) = \\mathcal{O}(n \\log n)$ | Core | \`2 ms\` | \`4 ms\` | \`18 MB\` | Passed |

\`\`\`python
def gamma_eval(shape_k: float, scale_theta: float) -> float:
    # Evaluates \\int_0^\\infty x^(k-1) * exp(-x/theta) dx
    return shape_k * scale_theta
\`\`\`
`;

test('markdownToDocxBytes produces valid OOXML with native OMML, bordered table, code isolation & currency guard', async () => {
  const { bytes, stats } = await markdownToDocxBytes(TORTURE_MD, { stylePreset: 'clean-modern' });
  assert.ok(bytes.byteLength > 4000, 'Generated docx should be non-trivial');
  assert.ok(stats.inlineMathCount >= 3, 'Should count inline equations');
  assert.ok(stats.blockMathCount >= 2, 'Should count block equations');

  const files = unzipEntries(bytes);
  const docXml = files.get('word/document.xml')?.toString('utf8') || '';
  const stylesXml = files.get('word/styles.xml')?.toString('utf8') || '';

  assert.ok(docXml.includes('<m:oMath>'), 'Must contain native <m:oMath>');
  assert.ok(docXml.includes('<m:oMathPara>'), 'Must contain native <m:oMathPara>');
  assert.ok(docXml.includes('<w:tblBorders>'), 'Must contain explicit table borders');
  assert.ok(docXml.includes('scale_theta'), 'Must preserve Python scale_theta identifier verbatim');
  assert.ok(docXml.includes('\\int_0^\\infty'), 'Must preserve LaTeX inside Python comment verbatim');
  assert.ok(docXml.includes('$25.99') && docXml.includes('$10/250 credits'), 'Must protect currency');
  assert.ok(!docXml.includes('<w:drawing>'), 'Must not degrade math to PNG images');
  assert.ok(!docXml.includes('<w:altChunk'), 'Must not emit fake MHT altChunk');
  assert.ok(!docXml.includes('CONVERTED INTO WORD'), 'Must not inject watermark');
  assert.ok(stylesXml.includes('Calibri'), 'Clean Modern preset must configure Calibri');
});

test('Academic Standard preset configures Times New Roman 12pt', async () => {
  const { bytes } = await markdownToDocxBytes('# Academic Paper\n\n$$E = mc^2$$', {
    stylePreset: 'academic',
  });
  const files = unzipEntries(bytes);
  const stylesXml = files.get('word/styles.xml')?.toString('utf8') || '';
  assert.ok(stylesXml.includes('Times New Roman'), 'Academic preset must configure Times New Roman');
  assert.ok(stylesXml.includes('w:val="24"'), 'Academic preset must configure 12pt (24 half-pt)');
});

test('htmlPasteToDocxBytes strips #f7f7f8 gray shading, zero-width chars, and KaTeX duplication', async () => {
  const chatgptHtml = `
    <div style="background-color:#f7f7f8;">
      <p>Energy\u200B equation:
        <span class="katex">
          <span class="katex-mathml"><math><semantics><annotation encoding="application/x-tex">E=mc^2</annotation></semantics></math></span>
          <span class="katex-html" aria-hidden="true">E=mc2</span>
        </span>
      </p>
      <table>
        <tr><th>Var</th><th>Value</th></tr>
        <tr><td>scale_theta</td><td>$25.99</td></tr>
      </table>
      <pre><code class="language-python">scale_theta = 1.5\n# \\int_0^\\infty</code></pre>
    </div>
  `;

  const { bytes, cleanMarkdown } = await htmlPasteToDocxBytes(chatgptHtml, { DOMParser });
  assert.ok(!cleanMarkdown.includes('#f7f7f8'), 'Gray shading must be stripped');
  assert.ok(!cleanMarkdown.includes('\u200B'), 'Zero-width chars must be stripped');
  assert.ok(!cleanMarkdown.includes('E=mc^2E=mc2'), 'KaTeX duplication must be eliminated');
  assert.ok(cleanMarkdown.includes('$E=mc^2$'), 'Clean LaTeX must be extracted from annotation');

  const files = unzipEntries(bytes);
  const docXml = files.get('word/document.xml')?.toString('utf8') || '';
  assert.ok(docXml.includes('<m:oMath>'), 'Pasted KaTeX must become native OMML');
  assert.ok(docXml.includes('<w:tblBorders>'), 'Pasted HTML table must have borders');
  assert.ok(docXml.includes('scale_theta'), 'Code variable must stay intact');
  assert.ok(!docXml.includes('#f7f7f8'), 'No gray background in OOXML');
});

test('preprocessLatexDocument converts section & equation macros while protecting code fences', () => {
  const src = `\\section{Intro}\n\\begin{equation}\na^2 + b^2 = c^2\n\\end{equation}\n\`\`\`tex\n\\section{KeepMe}\n\`\`\``;
  const out = preprocessLatexDocument(src);
  assert.ok(out.includes('# Intro'));
  assert.ok(out.includes('$$\na^2 + b^2 = c^2\n$$'));
  assert.ok(out.includes('\\section{KeepMe}'));
});

test('aligned multi-line equations with empty left-hand continuation (&=) emit normal left operand run for LibreOffice compatibility', async () => {
  const md = `$$\\begin{aligned}\n\\frac{dE}{dt} &= m\\dot{x}\\ddot{x} + kx\\dot{x} \\\\\n&= -c\\,\\dot{x}^2 \\le 0\n\\end{aligned}$$`;
  const { bytes } = await markdownToDocxBytes(md, { stylePreset: 'academic' });
  const files = unzipEntries(bytes);
  const docXml = files.get('word/document.xml')?.toString('utf8') || '';
  assert.ok(docXml.includes('<m:eqArr>'), 'Aligned system must map to <m:eqArr>');
  assert.ok(
    docXml.includes('<m:e><m:r><m:rPr><m:nor/></m:rPr>'),
    'Continuation line starting with &= must prepend normal run before aligned operator',
  );
});

test('DOCX_PAGE_LAYOUT aligns canonical 96dpi A4 dimensions & preset margins with Word styles keepNext', async () => {
  assert.equal(DOCX_PAGE_LAYOUT.widthDxa, 11906);
  assert.equal(DOCX_PAGE_LAYOUT.heightDxa, 16838);
  assert.equal(DOCX_PAGE_LAYOUT.widthPx, 794);
  assert.equal(DOCX_PAGE_LAYOUT.heightPx, 1123);
  assert.deepEqual(DOCX_PAGE_LAYOUT.presets['clean-modern'], {
    marginLRDxa: 1008,
    marginTBDxa: 1080,
    marginLRPx: 67,
    marginTBPx: 72,
    usableWidthPx: 660,
    usableHeightPx: 979,
  });
  assert.deepEqual(DOCX_PAGE_LAYOUT.presets.academic, {
    marginLRDxa: 1440,
    marginTBDxa: 1440,
    marginLRPx: 96,
    marginTBPx: 96,
    usableWidthPx: 602,
    usableHeightPx: 931,
  });

  const { bytes } = await markdownToDocxBytes('# Title\n\n## Section\n\nBody text', {
    stylePreset: 'clean-modern',
  });
  const files = unzipEntries(bytes);
  const stylesXml = files.get('word/styles.xml')?.toString('utf8') || '';
  assert.ok(stylesXml.includes('<w:keepNext/>'), 'Heading styles must enforce Word keepNext');
  assert.ok(stylesXml.includes('<w:keepLines/>'), 'Heading styles must enforce Word keepLines');
});
