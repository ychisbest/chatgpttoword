import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'preact/hooks';
import {
  DOCX_PAGE_LAYOUT,
  markdownToDocxBytes,
  sanitizeHtmlToMarkdown,
  type StylePreset,
} from '../lib/ooxml';
import { renderPreviewDocument } from '../lib/ooxml/preview-renderer';
import { paginatePreviewBlocks } from '../lib/ooxml/paginator';
import { trackEvent } from '../lib/telemetry';
import type { RouteScenario } from '../data/scenarios';

interface Props {
  scenario: RouteScenario;
}

const PRESET_STORAGE_PREFIX = 'chatgpttoword_style_preset_v1_';
const MAX_UPLOAD_BYTES = 2 * 1024 * 1024;
const UNDO_WINDOW_MS = 8000;
const TYPING_DEBOUNCE_MS = 72;

const useIsoLayoutEffect = typeof window !== 'undefined' ? useLayoutEffect : useEffect;

declare global {
  interface Window {
    __lastDocxExport?: {
      filename: string;
      byteLength: number;
      stylePreset: StylePreset;
      inlineMathCount: number;
      blockMathCount: number;
      tableCount: number;
      codeBlockCount: number;
      bytes: Uint8Array;
    };
  }
}

export default function Workbench({ scenario }: Props) {
  const [source, setSource] = useState<string>(scenario.initialContent);
  const [renderSource, setRenderSource] = useState<string>(scenario.initialContent);
  const [inputMode, setInputMode] = useState<'rich' | 'markdown'>(scenario.defaultInputMode);
  const [preset, setPreset] = useState<StylePreset>(scenario.defaultPreset);
  const [mobileTab, setMobileTab] = useState<'source' | 'preview'>('source');
  const [isDragging, setIsDragging] = useState(false);
  const [undoBuffer, setUndoBuffer] = useState<string | null>(null);
  const [undoReason, setUndoReason] = useState<'cleared' | 'replaced'>('cleared');
  const [validationMsg, setValidationMsg] = useState<string | null>(null);
  const [liveStatus, setLiveStatus] = useState<string>('');
  const [copyLabel, setCopyLabel] = useState<string>('Copy for Word');
  const [downloadLabel, setDownloadLabel] = useState<string>('Download .docx');
  const [pasteMeta, setPasteMeta] = useState<string>('');
  const [sheetScale, setSheetScale] = useState<number | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const toolbarRef = useRef<HTMLDivElement>(null);
  const deskRef = useRef<HTMLDivElement>(null);
  const stackRef = useRef<HTMLDivElement>(null);
  const measureBodyRef = useRef<HTMLDivElement>(null);
  const undoTimerRef = useRef<number | null>(null);
  const typingTimerRef = useRef<number | null>(null);
  const typingRafRef = useRef<number | null>(null);
  const lastAnnouncementRef = useRef<string>('');

  // Track real vs default/demo funnel state cleanly
  const isUserModifiedRef = useRef<boolean>(false);
  const primaryTrackedRef = useRef<boolean>(false);
  const firstResultTrackedRef = useRef<boolean>(false);
  const exportCountRef = useRef<number>(0);
  const hadValidationErrorRef = useRef<boolean>(false);

  const announce = (msg: string) => {
    let next = msg;
    if (next === lastAnnouncementRef.current) next += '\u00A0';
    lastAnnouncementRef.current = next;
    setLiveStatus(next);
  };

  const cancelPendingTypingSync = () => {
    if (typingTimerRef.current !== null) {
      window.clearTimeout(typingTimerRef.current);
      typingTimerRef.current = null;
    }
    if (typingRafRef.current !== null) {
      window.cancelAnimationFrame(typingRafRef.current);
      typingRafRef.current = null;
    }
  };

  const applyImmediateSource = (next: string) => {
    cancelPendingTypingSync();
    setSource(next);
    setRenderSource(next);
  };

  useEffect(() => {
    return () => {
      cancelPendingTypingSync();
    };
  }, []);

  // Load persisted style preset for this studio route
  useEffect(() => {
    trackEvent('page_view', { tab: scenario.key });
    try {
      const saved = localStorage.getItem(`${PRESET_STORAGE_PREFIX}${scenario.key}`);
      if (saved === 'clean-modern' || saved === 'academic') {
        setPreset(saved);
      }
    } catch {
      /* ignore storage errors */
    }
  }, [scenario.key]);

  // Roving tabindex fallback when native focusgroup is unsupported (Modern Web Guidance toolbar pattern)
  useEffect(() => {
    const bar = toolbarRef.current;
    if (!bar || 'focusGroup' in HTMLElement.prototype) return;

    const getItems = () =>
      Array.from(bar.querySelectorAll<HTMLButtonElement>('button:not([disabled])')).filter(
        (b) => b.offsetParent !== null,
      );

    const items = getItems();
    items.forEach((b, i) => {
      b.tabIndex = i === 0 ? 0 : -1;
    });

    const onFocusIn = (e: FocusEvent) => {
      const list = getItems();
      const target = e.target as HTMLButtonElement;
      if (list.includes(target)) {
        list.forEach((b) => {
          b.tabIndex = b === target ? 0 : -1;
        });
      }
    };

    const onKeyDown = (e: KeyboardEvent) => {
      const list = getItems();
      const idx = list.indexOf(document.activeElement as HTMLButtonElement);
      if (idx === -1 || list.length === 0) return;
      const rtl = getComputedStyle(bar).direction === 'rtl';
      let nextIdx = -1;
      if (e.key === 'ArrowRight') nextIdx = (idx + (rtl ? -1 : 1) + list.length) % list.length;
      else if (e.key === 'ArrowLeft') nextIdx = (idx + (rtl ? 1 : -1) + list.length) % list.length;
      else if (e.key === 'Home') nextIdx = 0;
      else if (e.key === 'End') nextIdx = list.length - 1;
      if (nextIdx !== -1) {
        e.preventDefault();
        list[nextIdx]?.focus();
      }
    };

    bar.addEventListener('focusin', onFocusIn);
    bar.addEventListener('keydown', onKeyDown);
    return () => {
      bar.removeEventListener('focusin', onFocusIn);
      bar.removeEventListener('keydown', onKeyDown);
    };
  }, []);

  const preview = useMemo(() => renderPreviewDocument(renderSource, preset), [renderSource, preset]);
  const [pages, setPages] = useState<string[]>(() => [preview.html]);

  // Measure canonical A4 blocks and slice into discrete pages before paint
  useIsoLayoutEffect(() => {
    const measureEl = measureBodyRef.current;
    if (!measureEl) return;

    const recompute = () => {
      if (!measureBodyRef.current) return;
      const nextPages = paginatePreviewBlocks(preview.blocks, measureBodyRef.current, preset);
      setPages((prev) => {
        if (prev.length === nextPages.length && prev.every((html, idx) => html === nextPages[idx])) {
          return prev;
        }
        return nextPages;
      });
    };

    recompute();

    let cancelled = false;
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      void document.fonts.ready.then(() => {
        if (!cancelled) recompute();
      });
    }
    return () => {
      cancelled = true;
    };
  }, [preview, preset]);

  // Keep canonical 794x1123 A4 sheets proportionally scaled to available preview width (0 horizontal overflow)
  useIsoLayoutEffect(() => {
    const stackEl = stackRef.current;
    if (!stackEl) return;

    const updateScale = () => {
      const width = stackEl.clientWidth;
      if (width <= 0) return;
      const nextScale = Math.min(1, width / DOCX_PAGE_LAYOUT.widthPx);
      setSheetScale((prev) =>
        prev !== null && Math.abs(prev - nextScale) < 0.0005 ? prev : nextScale,
      );
    };

    updateScale();

    if (typeof ResizeObserver === 'undefined') {
      window.addEventListener('resize', updateScale);
      return () => window.removeEventListener('resize', updateScale);
    }

    const ro = new ResizeObserver(() => updateScale());
    ro.observe(stackEl);
    return () => ro.disconnect();
  }, [mobileTab]);

  // Track first_result only after real user content (never on default seed or demo sample)
  useEffect(() => {
    if (isUserModifiedRef.current && !firstResultTrackedRef.current && source.trim().length > 0) {
      firstResultTrackedRef.current = true;
      trackEvent('first_result', {
        tab: scenario.key,
        count: preview.stats.totalMathCount,
      });
    }
  }, [source, preview.stats.totalMathCount, scenario.key]);

  const clearUndoBanner = () => {
    if (undoTimerRef.current !== null) {
      window.clearTimeout(undoTimerRef.current);
      undoTimerRef.current = null;
    }
    setUndoBuffer(null);
  };

  const markRealUserInput = (actionName: string) => {
    isUserModifiedRef.current = true;
    setValidationMsg(null);
    clearUndoBanner();
    if (!primaryTrackedRef.current) {
      primaryTrackedRef.current = true;
      trackEvent('primary_action', { tab: scenario.key, action: actionName });
    }
    if (hadValidationErrorRef.current) {
      hadValidationErrorRef.current = false;
      trackEvent('recovery_success', { tab: scenario.key, action: actionName });
    }
  };

  const openUndoWindow = (previousText: string, reason: 'cleared' | 'replaced') => {
    if (undoTimerRef.current !== null) window.clearTimeout(undoTimerRef.current);
    setUndoReason(reason);
    setUndoBuffer(previousText);
    undoTimerRef.current = window.setTimeout(() => {
      setUndoBuffer(null);
      undoTimerRef.current = null;
    }, UNDO_WINDOW_MS);
  };

  const handlePresetChange = (next: StylePreset) => {
    if (renderSource !== source) {
      cancelPendingTypingSync();
      setRenderSource(source);
    }
    setPreset(next);
    try {
      localStorage.setItem(`${PRESET_STORAGE_PREFIX}${scenario.key}`, next);
    } catch {
      /* ignore */
    }
    announce(next === 'academic' ? 'Switched to Academic Times New Roman 12pt' : 'Switched to Clean Modern Calibri');
  };

  const handleEditorChange = (val: string) => {
    setSource(val);
    setPasteMeta('');
    if (val.trim().length > 0) {
      markRealUserInput('type');
    }
    cancelPendingTypingSync();
    typingTimerRef.current = window.setTimeout(() => {
      typingTimerRef.current = null;
      typingRafRef.current = window.requestAnimationFrame(() => {
        typingRafRef.current = null;
        setRenderSource(val);
      });
    }, TYPING_DEBOUNCE_MS);
  };

  const handlePaste = (e: ClipboardEvent) => {
    const dt = e.clipboardData;
    if (!dt) return;
    const html = dt.getData('text/html');
    const plain = dt.getData('text/plain');

    // Automatically sanitize HTML clipboard payloads when in Rich Text mode or when KaTeX/HTML formatting is detected
    const hasRichSignal =
      html &&
      (inputMode === 'rich' ||
        /katex|mathml|<table|<h[1-4]|#f7f7f8|background-color/i.test(html));

    if (hasRichSignal) {
      e.preventDefault();
      try {
        const cleaned = sanitizeHtmlToMarkdown(html);
        const resultText = cleaned || plain;
        if (resultText) {
          const el = textareaRef.current;
          const start = el ? el.selectionStart : source.length;
          const end = el ? el.selectionEnd : source.length;
          const next =
            source.trim() === scenario.initialContent.trim() && !isUserModifiedRef.current
              ? resultText
              : source.slice(0, start) + resultText + source.slice(end);
          applyImmediateSource(next);
          setPasteMeta('Cleaned pasted formatting and equations');
          markRealUserInput('paste_html');
          announce('Rich text pasted and cleaned');
        }
      } catch {
        if (plain) {
          applyImmediateSource(plain);
          markRealUserInput('paste_plain');
        }
      }
      return;
    }

    if (plain) {
      // If editor still holds untouched default seed, replace cleanly on full paste
      if (!isUserModifiedRef.current && source.trim() === scenario.initialContent.trim()) {
        e.preventDefault();
        applyImmediateSource(plain);
        setPasteMeta('Pasted plain Markdown / LaTeX');
        markRealUserInput('paste_plain');
        announce('Text pasted');
      } else {
        setTimeout(() => markRealUserInput('paste_plain'), 0);
      }
    }
  };

  const handleLoadComplexSample = () => {
    if (isUserModifiedRef.current && source.trim().length > 0 && source !== scenario.complexSample) {
      openUndoWindow(source, 'replaced');
    } else {
      clearUndoBanner();
    }
    applyImmediateSource(scenario.complexSample);
    setValidationMsg(null);
    setPasteMeta('Loaded complex sample with equations, bordered table, and code');
    if (deskRef.current) deskRef.current.scrollTop = 0;
    // Explicitly record as demo_action with isDefault=true so real user funnel stays denoised
    trackEvent('demo_action', { tab: scenario.key, action: 'load_complex_sample' }, true);
    announce('Complex sample loaded');
  };

  const handleClear = () => {
    if (source.trim().length > 0) {
      openUndoWindow(source, 'cleared');
    }
    applyImmediateSource('');
    setPasteMeta('');
    setValidationMsg(null);
    if (deskRef.current) deskRef.current.scrollTop = 0;
    announce('Editor cleared. Undo available.');
    textareaRef.current?.focus();
  };

  const handleUndo = () => {
    if (undoBuffer === null) return;
    if (undoTimerRef.current !== null) {
      window.clearTimeout(undoTimerRef.current);
      undoTimerRef.current = null;
    }
    applyImmediateSource(undoBuffer);
    setUndoBuffer(null);
    setValidationMsg(null);
    hadValidationErrorRef.current = false;
    trackEvent('recovery_success', { tab: scenario.key, action: 'undo_restore' });
    announce('Previous document restored');
  };

  const loadFile = async (file: File) => {
    if (file.size > MAX_UPLOAD_BYTES) {
      hadValidationErrorRef.current = true;
      setValidationMsg('File exceeds 2 MB browser limit. Split the document or paste a section.');
      trackEvent('validation_error', { tab: scenario.key, reason: 'file_too_large' });
      announce('File exceeds 2 MB limit');
      return;
    }
    const text = await file.text();
    if (!text.trim()) {
      hadValidationErrorRef.current = true;
      setValidationMsg('The selected file is empty. Paste text or load the sample instead.');
      trackEvent('validation_error', { tab: scenario.key, reason: 'empty_file' });
      return;
    }
    if (source.trim().length > 0) openUndoWindow(source, 'replaced');
    applyImmediateSource(text);
    setPasteMeta(`Loaded ${file.name} locally`);
    if (deskRef.current) deskRef.current.scrollTop = 0;
    markRealUserInput('upload_file');
    announce(`Loaded ${file.name}`);
  };

  const handleCopyForWord = async () => {
    if (!source.trim()) {
      hadValidationErrorRef.current = true;
      setValidationMsg('Add or paste content before copying for Word — editor stays ready.');
      trackEvent('validation_error', { tab: scenario.key, reason: 'empty_copy' });
      announce('Nothing to copy');
      textareaRef.current?.focus();
      return;
    }

    const latestPreview =
      renderSource === source ? preview : renderPreviewDocument(source, preset);

    let ok = false;
    try {
      if (typeof ClipboardItem !== 'undefined' && navigator.clipboard?.write) {
        const item = new ClipboardItem({
          'text/html': new Blob([latestPreview.copyHtml], { type: 'text/html' }),
          'text/plain': new Blob([latestPreview.plainText], { type: 'text/plain' }),
        });
        await navigator.clipboard.write([item]);
        ok = true;
      } else if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(latestPreview.plainText);
        ok = true;
      }
    } catch {
      try {
        await navigator.clipboard?.writeText(latestPreview.plainText);
        ok = true;
      } catch {
        ok = false;
      }
    }

    if (ok) {
      setCopyLabel('Copied');
      announce('Copied clean Word formatting to clipboard');
      if (isUserModifiedRef.current) {
        exportCountRef.current += 1;
        trackEvent(
          exportCountRef.current === 1 ? 'task_complete' : 'repeat_action',
          { tab: scenario.key, action: 'copy_rich_text', count: latestPreview.stats.totalMathCount },
        );
      } else {
        trackEvent('demo_action', { tab: scenario.key, action: 'demo_copy' }, true);
      }
      window.setTimeout(() => setCopyLabel('Copy for Word'), 2000);
    } else {
      setCopyLabel('Copy failed');
      announce('Copy failed; check browser clipboard permission');
      window.setTimeout(() => setCopyLabel('Copy for Word'), 2200);
    }
  };

  const handleDownloadDocx = async () => {
    if (!source.trim()) {
      hadValidationErrorRef.current = true;
      setValidationMsg('Editor is empty. Paste from ChatGPT, drop a .md file, or click Load Complex Sample.');
      trackEvent('validation_error', { tab: scenario.key, reason: 'empty_download' });
      announce('Cannot download empty document');
      textareaRef.current?.focus();
      return;
    }

    try {
      setValidationMsg(null);
      setDownloadLabel('Exporting...');
      const { bytes, stats } = await markdownToDocxBytes(source, {
        stylePreset: preset,
        title: `chatgpttoword ${scenario.navLabel} Export`,
      });

      const filename = `chatgpttoword-${scenario.key}-${preset}.docx`;
      window.__lastDocxExport = {
        filename,
        byteLength: bytes.byteLength,
        stylePreset: preset,
        inlineMathCount: stats.inlineMathCount,
        blockMathCount: stats.blockMathCount,
        tableCount: stats.tableCount,
        codeBlockCount: stats.codeBlockCount,
        bytes,
      };

      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 4000);

      setDownloadLabel('Downloaded .docx');
      announce(`Downloaded ${filename}`);

      if (isUserModifiedRef.current) {
        exportCountRef.current += 1;
        trackEvent(
          exportCountRef.current === 1 ? 'task_complete' : 'repeat_action',
          {
            tab: scenario.key,
            action: 'download_docx',
            count: stats.inlineMathCount + stats.blockMathCount,
          },
        );
      } else {
        trackEvent('demo_action', { tab: scenario.key, action: 'demo_download' }, true);
      }

      window.setTimeout(() => setDownloadLabel('Download .docx'), 2200);
    } catch {
      hadValidationErrorRef.current = true;
      setDownloadLabel('Download .docx');
      setValidationMsg('Could not package .docx. Check malformed syntax or try again.');
      trackEvent('validation_error', { tab: scenario.key, reason: 'docx_build_error' });
      announce('Download failed');
    }
  };

  const hasContent = Boolean(source.trim());
  const visiblePages = hasContent && pages.length > 0 && pages[0] ? pages : [''];
  const pageCount = visiblePages.length;
  const pageCountUpper = pageCount === 1 ? '1 PAGE' : `${pageCount} PAGES`;
  const pageCountTitle = pageCount === 1 ? '1 A4 Page' : `${pageCount} A4 Pages`;

  const totalEq = preview.stats.totalMathCount;
  const eqLabel =
    totalEq === 1 ? '1 Editable Equation' : `${totalEq} Editable Equations`;
  const tableLabel =
    preview.stats.tableCount > 0
      ? `${preview.stats.tableCount} Bordered Table${preview.stats.tableCount > 1 ? 's' : ''}`
      : 'Bordered Table';

  const scaledWidth =
    sheetScale !== null ? Math.round(DOCX_PAGE_LAYOUT.widthPx * sheetScale) : undefined;
  const scaledHeight =
    sheetScale !== null ? Math.round(DOCX_PAGE_LAYOUT.heightPx * sheetScale) : undefined;

  const frameInlineStyle =
    sheetScale !== null
      ? ({
          width: `${scaledWidth}px`,
          height: `${scaledHeight}px`,
          '--a4-scale': String(sheetScale),
        } as Record<string, string>)
      : undefined;

  return (
    <section class="workbench-shell" aria-label="Document conversion workbench">
      {/* Unified Single-Row Workbench Toolbar */}
      <div
        ref={toolbarRef}
        class="wb-toolbar"
        role="toolbar"
        {...({ focusgroup: 'toolbar wrap' } as Record<string, string>)}
        aria-label="Workbench controls"
      >
        <div class="wb-toolbar-left">
          <div class="seg-pill" role="group" aria-label="Input mode">
            <button
              type="button"
              class="seg-btn"
              aria-pressed={inputMode === 'rich'}
              onClick={() => setInputMode('rich')}
            >
              Rich Text
            </button>
            <button
              type="button"
              class="seg-btn"
              aria-pressed={inputMode === 'markdown'}
              onClick={() => setInputMode('markdown')}
            >
              Markdown
            </button>
          </div>

          <span class="tb-sep" role="separator" aria-orientation="vertical" />

          <button
            type="button"
            class="tb-ghost"
            data-action="load-sample"
            onClick={handleLoadComplexSample}
          >
            <span class="hide-sm">Load Complex </span>Sample
          </button>

          <button type="button" class="tb-ghost" data-action="clear" onClick={handleClear}>
            Clear
          </button>

          <button
            type="button"
            class={scenario.uploadHighlight ? 'tb-ghost tb-ghost-highlight' : 'tb-ghost'}
            data-action="upload"
            onClick={() => fileInputRef.current?.click()}
          >
            Open .md<span class="hide-sm"> File</span>
          </button>

          <input
            ref={fileInputRef}
            type="file"
            accept=".md,.markdown,.txt,.tex"
            style={{ display: 'none' }}
            aria-hidden="true"
            tabIndex={-1}
            onChange={(e) => {
              const file = (e.currentTarget as HTMLInputElement).files?.[0];
              if (file) void loadFile(file);
              (e.currentTarget as HTMLInputElement).value = '';
            }}
          />
        </div>

        <div class="wb-toolbar-right">
          <div class="wb-preview-heading">
            <span class="wb-eyebrow wb-eyebrow-toolbar">02 / WORD PREVIEW</span>
            <span
              class="wb-page-count wb-eyebrow-toolbar"
              data-preview-page-count={pageCount}
              aria-label={`Preview spans ${pageCount === 1 ? '1 page' : `${pageCount} pages`}`}
            >
              {pageCountUpper}
            </span>
          </div>

          <div class="wb-toolbar-right-actions">
            <div class="seg-pill" role="group" aria-label="Word typography preset">
              <button
                type="button"
                class="seg-btn"
                data-preset-btn="clean-modern"
                aria-pressed={preset === 'clean-modern'}
                onClick={() => handlePresetChange('clean-modern')}
                title="Clean Modern (Calibri 10.5pt)"
              >
                Modern
              </button>
              <button
                type="button"
                class="seg-btn"
                data-preset-btn="academic"
                aria-pressed={preset === 'academic'}
                onClick={() => handlePresetChange('academic')}
                title="Academic Standard (Times New Roman 12pt)"
              >
                Academic
              </button>
            </div>

            <button
              type="button"
              class="tb-secondary"
              data-action="copy-word"
              onClick={() => void handleCopyForWord()}
            >
              {copyLabel === 'Copy for Word' ? (
                <>
                  Copy<span class="hide-sm"> for Word</span>
                </>
              ) : (
                copyLabel
              )}
            </button>

            <button
              type="button"
              class="tb-primary"
              data-primary=""
              data-action="download-docx"
              onClick={() => void handleDownloadDocx()}
            >
              <span aria-hidden="true">↓</span>
              <span>{downloadLabel}</span>
            </button>
          </div>
        </div>
      </div>

      {/* Undo Recovery Banner (>= 5s window) */}
      {undoBuffer !== null && (
        <div class="wb-banner wb-banner-undo" role="status" data-undo-bar="">
          <span>
            {undoReason === 'cleared'
              ? 'Editor cleared. Undo to restore your previous text.'
              : 'Content replaced. Undo to restore your previous text.'}
          </span>
          <div style={{ display: 'flex', gap: '8px' }}>
            <button type="button" class="wb-banner-btn" data-action="undo" onClick={handleUndo}>
              Undo
            </button>
            <button
              type="button"
              class="wb-banner-dismiss"
              onClick={clearUndoBanner}
            >
              Dismiss
            </button>
          </div>
        </div>
      )}

      {/* Gentle Non-Blocking Validation Banner */}
      {validationMsg && (
        <div class="wb-banner wb-banner-warn" role="alert" data-validation-alert="">
          <span>{validationMsg}</span>
          <div style={{ display: 'flex', gap: '8px' }}>
            <button
              type="button"
              class="wb-banner-btn"
              onClick={handleLoadComplexSample}
            >
              Load Sample
            </button>
            <button
              type="button"
              class="wb-banner-dismiss"
              onClick={() => setValidationMsg(null)}
            >
              Dismiss
            </button>
          </div>
        </div>
      )}

      {/* Mobile Pane Switcher */}
      <div class="mobile-pane-tabs" role="tablist" aria-label="Switch workbench view">
        <button
          type="button"
          role="tab"
          class="mobile-tab-btn"
          aria-selected={mobileTab === 'source'}
          onClick={() => setMobileTab('source')}
        >
          01 / Source
        </button>
        <button
          type="button"
          role="tab"
          class="mobile-tab-btn"
          aria-selected={mobileTab === 'preview'}
          onClick={() => setMobileTab('preview')}
        >
          02 / Preview ({pageCount === 1 ? '1 Page' : `${pageCount} Pages`})
        </button>
      </div>

      {/* Dual-Pane Workspace */}
      <div class="wb-stage">
        {/* Left Pane: 01 / SOURCE */}
        <div
          class={`pane-source${isDragging ? ' is-dragging' : ''}${mobileTab === 'preview' ? ' mobile-hidden' : ''}`}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const file = e.dataTransfer?.files?.[0];
            if (file) void loadFile(file);
          }}
        >
          <div class="pane-source-head">
            <span class="wb-eyebrow">01 / SOURCE</span>
            <span class="source-hint">
              {pasteMeta ||
                (scenario.uploadHighlight
                  ? 'Open a .md file or paste Markdown text'
                  : 'Paste a ChatGPT reply, Markdown note, or LaTeX draft')}
            </span>
          </div>
          <textarea
            ref={textareaRef}
            id="source-editor"
            class="source-editor"
            aria-label="Source content to convert to Word"
            spellcheck={false}
            value={source}
            placeholder={scenario.sourcePlaceholder}
            onInput={(e) => handleEditorChange((e.currentTarget as HTMLTextAreaElement).value)}
            onPaste={handlePaste}
          />
        </div>

        {/* Right Pane: 02 / WORD PREVIEW */}
        <div class={`pane-preview${mobileTab === 'source' ? ' mobile-hidden' : ''}`}>
          <div ref={deskRef} class="desk-surface">
            <div ref={stackRef} class="a4-pages-stack" data-pages-stack="">
              {visiblePages.map((pageHtml, idx) => (
                <div
                  key={idx}
                  class="a4-sheet-frame"
                  data-page-frame={idx + 1}
                  style={frameInlineStyle}
                >
                  <article
                    class="a4-sheet"
                    data-preset={preset}
                    data-preview-sheet=""
                    data-page-number={idx + 1}
                    data-total-pages={pageCount}
                    aria-label={`Live Word A4 document preview, Page ${idx + 1} of ${pageCount}`}
                  >
                    {idx === 0 ? (
                      <div class="a4-meta-eyebrow">
                        <span>{scenario.paperEyebrow}</span>
                        <span>
                          {preset === 'academic'
                            ? 'TIMES NEW ROMAN · 12PT'
                            : 'CALIBRI · CLEAN MODERN'}
                        </span>
                      </div>
                    ) : (
                      <div class="a4-running-head" aria-hidden="true">
                        <span>{scenario.paperEyebrow}</span>
                        <span>
                          {preset === 'academic'
                            ? 'TIMES NEW ROMAN · 12PT'
                            : 'CALIBRI · CLEAN MODERN'}
                        </span>
                      </div>
                    )}

                    {pageHtml ? (
                      <div class="a4-body" dangerouslySetInnerHTML={{ __html: pageHtml }} />
                    ) : (
                      <div class="a4-empty" data-preview-empty="">
                        <p class="a4-empty-title">Blank A4 Sheet Ready</p>
                        <p style={{ margin: 0, fontSize: '13.5px', maxWidth: '320px' }}>
                          Paste a ChatGPT reply, Markdown note, or LaTeX draft to begin, or click{' '}
                          <strong>Load Complex Sample</strong>.
                        </p>
                      </div>
                    )}

                    <footer class="a4-page-footer" data-page-footer="">
                      <span>
                        Page {idx + 1} of {pageCount}
                      </span>
                    </footer>
                  </article>
                </div>
              ))}
            </div>
          </div>

          {/* Real-Time Status Strip */}
          <div class="diag-bar" data-diagnostic-bar="">
            {hasContent ? (
              <>
                <span class="diag-item" data-diag-pages={pageCount}>
                  <span class="diag-check" aria-hidden="true">✓</span>
                  <span>{pageCountTitle}</span>
                </span>
                <span class="diag-item" data-diag-equations={totalEq}>
                  <span class="diag-check" aria-hidden="true">✓</span>
                  <span>{eqLabel}</span>
                </span>
                <span class="diag-item">
                  <span class="diag-check" aria-hidden="true">✓</span>
                  <span>{tableLabel}</span>
                </span>
                <span class="diag-item">
                  <span class="diag-check" aria-hidden="true">✓</span>
                  <span>Clean Formatting</span>
                </span>
                <span class="diag-item">
                  <span class="diag-check" aria-hidden="true">✓</span>
                  <span>No Upload</span>
                </span>
              </>
            ) : (
              <span class="diag-item">Paste a ChatGPT reply, Markdown note, or LaTeX draft to begin.</span>
            )}
          </div>
        </div>
      </div>

      {/* Off-screen unscaled canonical A4 measurement sheet (always active even when mobile preview tab is hidden) */}
      <div class="a4-measure-host" aria-hidden="true">
        <div class="a4-sheet a4-measure-sheet" data-preset={preset}>
          <div ref={measureBodyRef} class="a4-body" />
        </div>
      </div>

      {/* Live region outside buttons for reliable screen-reader announcements */}
      <p class="sr-status" role="status" aria-live="polite">
        {liveStatus}
      </p>
    </section>
  );
}
