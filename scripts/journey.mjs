import { inflateRawSync } from 'node:zlib';

/** Minimal ZIP Central Directory extractor to inspect word/document.xml inside downloaded .docx */
function readDocxXml(uint8Array) {
  const buf = Buffer.from(uint8Array);
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error('Invalid .docx ZIP: EOCD not found');
  const cdCount = buf.readUInt16LE(eocd + 10);
  let cdOff = buf.readUInt32LE(eocd + 16);
  for (let i = 0; i < cdCount; i++) {
    if (buf.readUInt32LE(cdOff) !== 0x02014b50) throw new Error('Corrupt ZIP central directory');
    const compMethod = buf.readUInt16LE(cdOff + 10);
    const compSize = buf.readUInt32LE(cdOff + 20);
    const nameLen = buf.readUInt16LE(cdOff + 28);
    const extraLen = buf.readUInt16LE(cdOff + 30);
    const commentLen = buf.readUInt16LE(cdOff + 32);
    const localOff = buf.readUInt32LE(cdOff + 42);
    const name = buf.subarray(cdOff + 46, cdOff + 46 + nameLen).toString('utf8');
    if (name === 'word/document.xml') {
      const lNameLen = buf.readUInt16LE(localOff + 26);
      const lExtraLen = buf.readUInt16LE(localOff + 28);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const raw = buf.subarray(dataStart, dataStart + compSize);
      return (compMethod === 8 ? inflateRawSync(raw) : raw).toString('utf8');
    }
    cdOff += 46 + nameLen + extraLen + commentLen;
  }
  throw new Error('word/document.xml missing from generated .docx');
}

async function verifyLastDocx(page, label, expectedSnippets = []) {
  const payload = await page.evaluate(() => {
    const exp = window.__lastDocxExport;
    if (!exp || !exp.bytes) return null;
    return {
      filename: exp.filename,
      byteLength: exp.byteLength,
      inlineMathCount: exp.inlineMathCount,
      blockMathCount: exp.blockMathCount,
      bytes: Array.from(exp.bytes),
    };
  });
  if (!payload || payload.byteLength < 3000) {
    throw new Error(`${label}: missing or empty .docx export payload`);
  }
  const xml = readDocxXml(Uint8Array.from(payload.bytes));
  const oMathCount = (xml.match(/<m:oMath>/g) || []).length;
  const tblBordersCount = (xml.match(/<w:tblBorders>/g) || []).length;
  if (oMathCount <= 0) throw new Error(`${label}: expected <m:oMath> > 0, got 0`);
  if (tblBordersCount <= 0) throw new Error(`${label}: expected <w:tblBorders> > 0, got 0`);
  if (expectedSnippets.length > 0 && !expectedSnippets.some((token) => xml.includes(token))) {
    throw new Error(`${label}: expected code token (${expectedSnippets.join(' | ')}) missing in document.xml`);
  }
  if (xml.includes('CONVERTED INTO WORD')) throw new Error(`${label}: watermark detected`);
  if (/w:fill="f7f7f8"/i.test(xml)) throw new Error(`${label}: gray #f7f7f8 shading leaked`);
  return { oMathCount, tblBordersCount, byteLength: payload.byteLength };
}

export async function journey(page, capture, size) {
  const isMobile = size.startsWith('375x') || size.startsWith('390x');

  // Snapshot initial interactive controls
  await page.snapshot();

  // Verify initial status diagnostic bar uses clean human labels (no low-level OMML/OOXML jargon)
  const initialDiagText = await page.evaluate(
    () => document.querySelector('[data-diagnostic-bar]')?.textContent || '',
  );
  if (!initialDiagText.includes('Editable Equation') || !initialDiagText.includes('Bordered Table')) {
    throw new Error(`Unexpected initial status badges: ${initialDiagText}`);
  }
  if (!initialDiagText.includes('Clean Formatting') || !initialDiagText.includes('No Upload')) {
    throw new Error(`Missing Clean Formatting / No Upload badges: ${initialDiagText}`);
  }
  if (/OMML|OOXML/i.test(initialDiagText)) {
    throw new Error(`Developer jargon leaked into status bar: ${initialDiagText}`);
  }

  // 1. Load Complex Sample -> verify multi-page A4 pagination, diagnostic badge & real .docx generation + XML audit
  await page.click('[data-action="load-sample"]');
  await page.waitForFunction(() => {
    const el = document.querySelector('[data-diag-equations]');
    const sheets = document.querySelectorAll('[data-preview-sheet]');
    return el && Number(el.getAttribute('data-diag-equations')) >= 10 && sheets.length >= 2;
  }, undefined, { timeout: 6000 });

  const modernPageCount = await page.evaluate(
    () => document.querySelectorAll('[data-preview-sheet]').length,
  );
  if (modernPageCount < 2) {
    throw new Error(`Expected >= 2 paginated A4 sheets on Complex Sample, got ${modernPageCount}`);
  }

  // Switch preset to Academic and verify A4 preview updates & keeps clean multi-page pagination
  await page.click('[data-preset-btn="academic"]');
  const academicCheck = await page.evaluate(() => {
    const sheets = Array.from(document.querySelectorAll('[data-preview-sheet]'));
    const footers = Array.from(document.querySelectorAll('[data-page-footer]')).map((f) =>
      (f.textContent || '').trim(),
    );
    return {
      preset: sheets[0]?.getAttribute('data-preset'),
      count: sheets.length,
      firstFooter: footers[0] || '',
      secondFooter: footers[1] || '',
    };
  });
  if (academicCheck.preset !== 'academic') throw new Error('Academic preset did not apply to preview');
  if (academicCheck.count < 2 || !academicCheck.firstFooter.startsWith('Page 1 of ')) {
    throw new Error(`Unexpected paginated Academic state: ${JSON.stringify(academicCheck)}`);
  }

  // Trigger real Download .docx and audit generated ZIP -> word/document.xml
  await page.click('[data-action="download-docx"]');
  await page.waitForFunction(() => Boolean(window.__lastDocxExport?.bytes?.length), undefined, { timeout: 8000 });
  const complexAudit = await verifyLastDocx(page, `${size} complex-sample`, [
    'expected_weekly_cost',
    'backoff_ms',
    'step_oscillator',
  ]);
  if (complexAudit.oMathCount < 10) {
    throw new Error(`${size} complex-sample expected >= 10 editable Word equations, got ${complexAudit.oMathCount}`);
  }

  if (isMobile) {
    await page.click('button[role="tab"]:nth-child(2)');
  }
  await page.evaluate(() => window.scrollTo(0, 0));
  await capture('result', '.a4-meta-eyebrow');

  // 2. Clear -> Undo recovery check (>= 5s window)
  if (isMobile) {
    await page.click('button[role="tab"]:nth-child(1)');
  }
  await page.click('[data-action="clear"]');
  await page.waitForSelector('[data-undo-bar]', { timeout: 4000 });
  const emptyVal = await page.evaluate(() => document.getElementById('source-editor')?.value || '');
  if (emptyVal !== '') throw new Error('Clear did not empty editor');

  await page.click('[data-action="undo"]');
  const restoredLen = await page.evaluate(() => (document.getElementById('source-editor')?.value || '').length);
  if (restoredLen < 500) throw new Error('Undo did not restore previous content');

  // 3. Edge case: Clear again -> click Download on empty state -> gentle inline alert, editor NOT locked
  await page.click('[data-action="clear"]');
  await page.click('[data-action="download-docx"]');
  await page.waitForSelector('[data-validation-alert]', { timeout: 4000 });
  const editorLocked = await page.evaluate(() => Boolean(document.getElementById('source-editor')?.disabled));
  if (editorLocked) throw new Error('Empty validation locked the editor');

  await page.evaluate(() => window.scrollTo(0, 0));
  await capture('edge', '[data-validation-alert]');

  // 4. Recovery: Simulate real ChatGPT rich-text HTML paste (gray wrapper + dual math DOM + table + Python code)
  await page.evaluate(() => {
    window.__lastDocxExport = undefined;
    const editor = document.getElementById('source-editor');
    const html = `
      <div style="background-color:#f7f7f8;">
        <h1>Capacity Forecast Memo</h1>
        <p>Verified inline math:
          <span class="katex">
            <span class="katex-mathml"><math><semantics><annotation encoding="application/x-tex">E=mc^2</annotation></semantics></math></span>
            <span class="katex-html">E=mc2</span>
          </span>
          with starter tier $15/month and team seat $49/seat intact.
        </p>
        <table>
          <tr><th>Tier</th><th>Formula</th><th>Status</th></tr>
          <tr><td>Standard</td><td>$E=mc^2$</td><td>Ready</td></tr>
        </table>
        <pre><code class="language-python">def required_nodes(peak_rps=1200.0):\n    # \\int_0^\\infty\n    return peak_rps</code></pre>
      </div>
    `;
    const dt = new DataTransfer();
    dt.setData('text/html', html);
    dt.setData('text/plain', 'fallback plain');
    const pasteEvent = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
    editor.dispatchEvent(pasteEvent);
  });

  await page.waitForFunction(() => {
    const val = document.getElementById('source-editor')?.value || '';
    return val.includes('$E=mc^2$') && val.includes('required_nodes') && !val.includes('#f7f7f8');
  }, undefined, { timeout: 5000 });

  const pasteCleanCheck = await page.evaluate(() => {
    const val = document.getElementById('source-editor')?.value || '';
    return {
      hasDupe: val.includes('E=mc^2E=mc2'),
      hasAlert: Boolean(document.querySelector('[data-validation-alert]')),
    };
  });
  if (pasteCleanCheck.hasDupe) throw new Error('Rich-text paste produced duplicated E=mc^2E=mc2');
  if (pasteCleanCheck.hasAlert) throw new Error('Validation alert did not clear on recovery');

  // Download recovered real user document and verify .docx XML
  await page.click('[data-preset-btn="clean-modern"]');
  await page.click('[data-action="download-docx"]');
  await page.waitForFunction(() => Boolean(window.__lastDocxExport?.bytes?.length), undefined, { timeout: 8000 });
  await verifyLastDocx(page, `${size} recovered-paste`, ['required_nodes']);

  await page.evaluate(() => window.scrollTo(0, 0));
  await capture('recovery', '[data-action="download-docx"]');
}
