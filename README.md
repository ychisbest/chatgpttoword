# chatgpttoword

A **100% browser-local, pure MIT** converter that turns pasted ChatGPT / AI chat rich text, Markdown, and LaTeX into clean, editable Microsoft Word (`.docx`) documents with **native Word Equation Editor (OMML)** formulas, full-bordered tables, and protected code blocks.

Live web app: **[https://chatgpttoword.com/](https://chatgpttoword.com/)**

> **Disclaimer:** Unofficial independent open-source project. Not affiliated with, endorsed by, or sponsored by OpenAI or Microsoft.

---

## Live Tool Routes

- **[ChatGPT to Word](https://chatgpttoword.com/)** — Paste browser-selected AI responses (rich text or Markdown), automatically strip gray chat backgrounds and duplicate math DOM nodes, preview on a paginated A4 sheet, and export native `.docx`.
- **[Markdown to Word](https://chatgpttoword.com/markdown-to-word/)** — Convert `.md` files or pasted GitHub-Flavored Markdown (headings, nested lists, wide tables, fenced code blocks, and inline/display math) into clean Word documents.
- **[LaTeX to Word](https://chatgpttoword.com/latex-to-word/)** — Convert LaTeX equations (`$...$`, `$$...$$`, `\(...\)`, `\[...\]`, matrices, `cases`, `aligned`) into native editable Microsoft Word formulas (`<m:oMath>` / `<m:oMathPara>`).

---

## Key Features

- **100% Client-Side Conversion:** Your documents, prompts, and formulas never leave your browser. All parsing, math compilation, and `.docx` generation run locally in JavaScript/TypeScript.
- **Pure MIT Dependency Chain:** Uses `unified`, `remark-parse`, `remark-gfm`, `temml`, a custom pure-MIT MathML-to-OMML XML builder, and `docx`—zero LGPL bundling.
- **Native Editable Word Equations:** Exports real `<m:oMath>` and `<m:oMathPara>` elements rendered with `Cambria Math` rather than static rasterized PNG images.
- **Code & Currency Protection:** Fenced code blocks, inline code identifiers (e.g., `scale_theta`), and currency values (e.g., `$25`) are protected before math tokenization runs.
- **Clean Word Styling:** Maps headings to native Word `Heading 1`–`Heading 4` styles, adds crisp grid borders to wide tables, and preserves monospaced indentation in code blocks.
- **Live Paginated A4 Preview:** Real-time preview synced with the exported `.docx` structure, plus `Copy Rich Text` and instant `.docx` download.

---

## Local Development

### Prerequisites

- Node.js `>= 22.12.0`
- npm

### Commands

```bash
# Install dependencies
npm install

# Run Astro dev server
npm run dev

# Run unit tests
npm test

# Type-check, build static assets, and run the copy-leak gate
npm run build
```

### Cloudflare Deployment (Optional)

1. Copy `wrangler.example.jsonc` to `wrangler.jsonc`.
2. Fill in your own Cloudflare `account_id` and D1 `database_id`.
3. Optionally create `src/config/ads.local.json` (ignored by Git) if you want local configuration overrides; the committed `src/config/ads.json` ships with all optional slots disabled by default.
4. Apply D1 migrations if using the optional aggregate worker endpoints:
   ```bash
   npm run db:migrate:local
   npm run preview
   ```

---

## Project Structure

```text
src/
  components/    # Interactive dual-pane workbench & A4 preview components
  config/        # Default disabled configuration placeholder (ads.json)
  lib/           # Sanitizer, Markdown/LaTeX parser, MathML-to-OMML builder, docx exporter
  pages/         # Astro static routes (/, /markdown-to-word/, /latex-to-word/, legal pages)
migrations/      # Optional D1 SQL migrations
scripts/         # Automated copy-leak verification gate
tests/           # Node test runner suite
worker/          # Cloudflare Worker entrypoint for static assets & optional aggregate API
```

---

## License

Released under the [MIT License](./LICENSE).
