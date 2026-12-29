export type StylePreset = 'clean-modern' | 'academic';

export interface DocxPresetLayoutSpec {
  marginLRDxa: number;
  marginTBDxa: number;
  marginLRPx: number;
  marginTBPx: number;
  usableWidthPx: number;
  usableHeightPx: number;
}

export interface DocxPageLayoutSpec {
  widthDxa: number;
  heightDxa: number;
  widthPx: number;
  heightPx: number;
  presets: Record<StylePreset, DocxPresetLayoutSpec>;
}

export declare const DOCX_PAGE_LAYOUT: DocxPageLayoutSpec;

export interface DocxBuildOptions {
  creator?: string;
  title?: string;
  stylePreset?: StylePreset;
  preprocessLatex?: boolean;
  DOMParser?: typeof DOMParser;
}

export interface DocxStats {
  inlineMathCount: number;
  blockMathCount: number;
  tableCount: number;
  codeBlockCount: number;
  stylePreset?: StylePreset;
}

export interface MathStoreEntry {
  id: number;
  type: 'inline' | 'block';
  latex: string;
}

export declare const PLACEHOLDER_RE: RegExp;

export declare function extractMathSafely(markdown: string): {
  maskedMarkdown: string;
  mathStore: MathStoreEntry[];
};

export declare function latexToOmml(latex: string, options?: { displayMode?: boolean }): string;
export declare function mathmlToOmml(mathml: string, options?: { displayMode?: boolean }): string;
export declare function sanitizeHtmlToMarkdown(html: string, options?: { DOMParser?: typeof DOMParser }): string;
export declare function stripZeroWidth(str: string): string;
export declare function preprocessLatexDocument(input: string): string;

export declare function markdownToDocxBytes(
  markdown: string,
  options?: DocxBuildOptions,
): Promise<{ bytes: Uint8Array; stats: DocxStats }>;

export declare function markdownToDocxBlob(
  markdown: string,
  options?: DocxBuildOptions,
): Promise<{ blob: Blob; stats: DocxStats }>;

export declare function htmlPasteToDocxBytes(
  html: string,
  options?: DocxBuildOptions,
): Promise<{ bytes: Uint8Array; stats: DocxStats; cleanMarkdown: string }>;

export declare function htmlPasteToDocxBlob(
  html: string,
  options?: DocxBuildOptions,
): Promise<{ blob: Blob; stats: DocxStats; cleanMarkdown: string }>;
