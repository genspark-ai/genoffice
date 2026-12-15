# PDF proofread channel — investigation

Read-only investigation, no code changed. Question: how OneDesk connects a
PDF to the LangFixer proofread channel that Word (docx) already uses.

Background: OneDesk is a local desktop Office suite; LangFixer is the
proofread/grammar engine. Word reaches it through `127.0.0.1:4801`'s
`/gec/detect` API + token auth on this machine. The repo also carries a
pdf↔docx/xlsx/pptx/md/html conversion pipeline.

## 1. The Word proofread chain (wired, full path below)

### 1.1 Entry points

- Command registration: `apps/docs/src/shared/commands.ts:431`
  (`'ai-proofread'`, menu key `menuAiProofread`); pro-mode toggle
  `commands.ts:163-166` (`proofread-pro-mode`).
- Handler: `apps/docs/src/renderer/commands/menu-commands.ts:2686-2688` →
  `host.aiProofread()`; F7 shortcut at
  `apps/docs/src/renderer/shortcuts.ts:640`.
- Renderer entry: `apps/docs/src/renderer/App.tsx:8980` (`runAiProofread`) →
  the real pass at `App.tsx:8840` (`runProofreadPassFrom`).

### 1.2 Where docx text is extracted

The docx is loaded into a Tiptap/ProseMirror editor state by docx-engine;
proofreading does not go through a separate docx parse — it walks the editor
document directly:

- `apps/docs/src/renderer/editor/proofread.ts:57`
  `collectProofreadParagraphs()` — every non-empty textblock in document
  order (body and table cells only; header/footer and text-box sub-editors are
  separate ProseMirror states with their own AI flows).
- Paragraph text comes from `editor.state.doc.textBetween(from, to, '\u2029')`.

### 1.3 Where the proofread request goes out

- The walker: `proofread.ts:447` `runProofreadDetectPass()` — one
  `opts.detect(lang, text, signal)` call per paragraph; language inferred by
  `proofread.ts:302` `proofreadLangHint()` (kana→ja, Han→zh, Latin→en).
- The renderer delegates detect to the main process (CORS/CSP): around
  `App.tsx:8870`, `window.desktop.proofreadDetect({ requestId, baseUrl, token,
lang, text, level, forceLlm })`.
- Main process posts it: `apps/docs/src/main/docs-main.ts:8366`
  `ipcMain.handle('ai:proofread-detect')` —
  `net.fetch POST {baseUrl}/gec/detect`, `Authorization: Bearer <token>`, body
  `{lang, text, level, force_llm}`, 180s timeout (`docs-main.ts:8378`). Cancel
  goes through `ai:proofread-detect-cancel` (`docs-main.ts:8427`).
- Service URL and token: default `https://langfixer.jiulu.ltd` in
  `packages/ai-provider/src/providers.ts:596`
  (`proofread: { baseUrl, token }`); settings UI in
  `apps/shell/src/renderer/src/SettingsModal.tsx` (~line 1366, placeholder is
  the default URL). The local test instance `http://127.0.0.1:4801` is just a
  baseUrl swap in settings (recorded in `skills/onedesk/SKILL.md:305`).
- Response parsing: `proofread.ts:340` `detectEdits()` — service spans are
  UTF-8 BYTE offsets; `proofread.ts:315` `byteSpanToUtf16()` converts to JS
  character offsets, drops no-op corrections, de-overlaps.

### 1.4 How suggestions land

- The scan writes nothing: each suggestion becomes a `ProofreadSuggestion`
  row reported through `onSuggestion` into the AI panel
  (`apps/docs/src/renderer/ai/AiPanel.tsx:320-326`, diff rendering in
  `apps/docs/src/renderer/ai/proofread-diff-rows.tsx`).
- Accepting a row: `App.tsx:5230` `resolveProofreadSuggestion` →
  `proofread.ts:582` `landProofreadSuggestion()`:
  - `proofread.ts:541` `locateProofreadLanding()` re-locates BY TEXT, not by
    remembered offsets, tolerating edits since the scan;
  - `proofread.ts:122` `minimalEdits()` token-LCS strikes and re-inserts only
    the differing islands as one tracked revision authored
    `PROOFREAD_AUTHOR = 'AI'` (`w:ins`/`w:del`, via `revisions.ts`'s
    `TRACK_AUTHOR`);
  - the pass turns Track Changes on by itself and hands the toggle back once
    the results list is worked through (`App.tsx:8864` area `autoTrack`,
    `settleProofreadIfEmpty` at `App.tsx:5209`).
- Feedback loop: accept/reject posts the service's raw error object verbatim
  to `{baseUrl}/gec/feedback` — `App.tsx:5186` `sendProofreadFeedback` →
  `docs-main.ts:8484` `ai:proofread-feedback`; matching uses
  `proofread.ts:732` `matchFeedbackEdit()` (text first, positions only tie-break).
- Pro mode (flow P06, see the `proofread.ts` header): the original is saved as
  a copy (`docs-main.ts:10537` `docs:save-proofread-copy`) and the copy tab
  auto-starts a proofread pass on boot
  (`apps/docs/src/shared/ipc.ts:37-43` `ProofreadCopyPayload`).

## 2. Existing PDF capabilities

### 2.1 Open / render

- PDF is its own app: `apps/pdf`. Rendering happens in the renderer with
  **pdfjs-dist**: `apps/pdf/src/renderer/PdfPage.tsx:3`
  (`pdfjs-dist/legacy/build/pdf.mjs`, canvas render + TextLayer + AnnotationMode).
- Editing/operational work happens in the main process with **PDFium wasm**
  (`@embedpdf/pdfium`): `apps/pdf/src/main/text-edit.ts` (char-level text
  editing), `pdf-shrink.ts`, `redaction.ts`, etc.; wasm singleton at
  `apps/pdf/src/main/wasm-path.ts`.
- Note the CLAUDE.md build trap: `apps/pdf/src/main` compiles into the **shell**
  build.

### 2.2 Text extraction (three ready paths)

1. `apps/pdf/src/renderer/search.ts:77` — pdfjs `page.getTextContent()`,
   building a full-text search index (with quad positioning for highlight/search).
2. `apps/pdf/src/main/read-text.ts` — PDFium read-only text extraction (MCP
   `read_pdf`): per-page content-order text + per-page char counts (scanned
   pages probe as 0).
3. `packages/pdf2docx/src/extract/` — PDFium **char-level** extraction
   (`ir.ts:16` `PdfChar`: unicode, tight/loose glyph box, baseline, fontSize,
   font) — the highest-quality extraction layer.

The CLI/agent side also has `packages/file-parse/src/pdf.ts` `pdfToText`
(pdfjs on Node).

### 2.3 Paragraph / position analysis

- `apps/pdf/src/renderer/text-block.ts` — clusters the search-index items into
  lines → paragraphs → text boxes on top of the index (per-line rect,
  paragraph-break heuristics) — a working "paragraphs per page" prototype.
- `packages/pdf2docx/src/pipeline.ts` — extract→analyze pure-geometry layout
  analysis, including cross-page paragraph stitching (from
  `pipeline.ts:206`).

### 2.4 PDF → docx conversion: exists, and it is a complete loop

- Pure-function package `@onedesk/pdf2docx`:
  `packages/pdf2docx/src/index.ts:47` `convertPdfToDocx()` (PDFium extraction →
  geometry analysis → docx-engine rebuild; scanned pages can go through local
  OCR, `ocr-vision.ts`: macOS Vision / Windows.Media.Ocr).
- Main-process wrapper: `apps/shell/src/main/pdf2docx-local.ts:84`
  `convertPdfFileToDocxLocal()` (wasm singleton + OCR engine + password retry
  `convertWithPasswordRetry`).
- User entry: the PDF app's converter dropdown
  (`apps/pdf/src/renderer/App.tsx:8017` `convertTo` → `pdf:convert-office`) and
  the File menu → `apps/shell/src/main/index.ts:7487` →
  `exportPdfAsDocxLocal()` (`index.ts:7084`): save dialog, password prompt,
  progress bar, degraded/scanned-page notices, and finally
  `index.ts:7211` **`openDocumentPath(picked.filePath)` opens the converted
  file directly in a Word tab**.

## 3. What each candidate route is missing

### Route a: convert PDF → docx, then reuse the Word chain

Already in place: the full converter chain (2.4) + the Word proofread chain
(1) + opening into a Word tab.

Gaps:

- **Entry point**: no one-click "proofread this PDF". The converted artifact
  would need to open as a pro-mode copy (`ProofreadCopyPayload` +
  `autoProofread` already exist, `ipc.ts:37-43`) with the save dialog skipped/
  adapted. Small work: a `pdf:proofread` flow in the shell main reusing
  `convertPdfFileToDocxLocal` + the existing tab-open logic.
- **Landing positions**: every suggestion lands on the **converted docx copy**,
  with no positional correspondence to the original; the original PDF gets no
  annotations. A design trade-off rather than a defect (conversion itself costs
  fidelity).
- **Conversion-quality dependency**: scanned pages need OCR; image-fallback
  pages lose text (`index.ts:7150-7175` already has warnings/OCR notices) —
  they should be surfaced to the user before proofreading.
- Pagination/page mapping: the converted docx's pagination ≠ the PDF's (docx
  reflows), so "page N has an issue" counts on the copy only.

### Route b: send PDF-extracted text straight to the proofread API

Already in place:

- The proofread core is all **pure text functions**, directly reusable:
  `byteSpanToUtf16`, `detectEdits`, `minimalEdits`, `proofreadLangHint`
  (`proofread.ts`). They are currently buried in the docs renderer with
  Tiptap-typed imports — they need extracting into a package (or copying).
- The detect IPC handler `ai:proofread-detect` registers in `docs-main.ts`,
  and docs main compiles into the shell process (CLAUDE.md trap #1), so the
  **handler is available to every window** — the pdf preload only needs a
  bridge.
- The pdf app already has `getAiSettings()`
  (`apps/pdf/src/shared/ipc.ts:1332`); `AiSettings.proofread` is shared config,
  no new settings surface needed.
- Write-back has a ready channel: the PDF annotation layer
  (`apps/pdf/src/renderer/annotations.ts`, `annotation-catalog.ts`, markup
  highlight) + the search index's quad data (`search.ts`) can do "click a row →
  highlight the page spot".

Gaps:

- **Paragraph extraction**: pdfjs textContent is unstructured line fragments;
  paragraph clustering needs `text-block.ts` (currently serving text editing/
  comparison only) or pdf2docx's analyze layer. Scanned pages need OCR hooked
  up (the pdf app already has `ocr.ts`/`ocr-layer.tsx`).
- **Position mapping**: byte offset → in-paragraph UTF-16 offset is solved,
  but "paragraph ↔ page quads" mapping is new: detect returns spans only to
  paragraph text; landing highlight needs the paragraph's `text-block.ts`
  line/quad structure carried on the suggestion object (docs'
  `ProofreadSuggestion` has no page/quad fields).
- **Accept/land**: Word lands a tracked revision; PDF has no equivalent. A PDF
  "landing" can only be (i) an annotation highlight + user edits text by hand
  (pdf already has pdfium text editing, `text-edit.ts`), or (ii) rewrite text
  with local reflow (PDF has none; a longer sentence breaks layout). This is
  the biggest design gap — recommend PDF does "detect + highlight + suggestion
  list" only, no auto-landing.
- **Feedback loop**: `/gec/feedback` needs the raw error object + paragraph
  text; the `ProofreadFeedbackEdit` structure carries over, cheap.
- **Pagination**: per-page detect is naturally page-safe, but one request per
  paragraph must respect the 180s timeout; cross-page paragraph stitching is an
  optional enhancement.

## 4. Recommendation

**Do route a first (recommended, effort ≈ 2-4 days)**: the converter → Word tab
chain is fully wired; what is missing is one "AI proofread" entry that opens
the converted artifact as a pro-mode copy and auto-runs
`runProofreadPassFrom(0)`. Output is immediately usable: suggestion list,
tracked-revision landing, feedback loop all inherited, zero new proofread
logic. Risks: ① conversion quality (scanned/image pages → surface warnings +
OCR hints, already present); ② copy file naming and on-disk location (a
proofread copy not landing next to the original PDF confuses users); ③ large
document conversion time (progress bar and in-flight guard exist).

**Route b as phase two (effort ≈ 1.5-2 weeks)**: extract `proofread-core` +
pdf-side paragraph extraction (text-block clustering) + suggestion row → page
highlight (annotation layer) + feedback loop. Risks: ① the line-fragment
clustering quality of pdfjs/pdfium extraction decides detection paragraph
boundaries (cross-line word breaks, hyphens — `restoreLineHyphens` exists but
only on the read-text path); ② no tracked-changes equivalent, accept/land goes
annotation + hand edit, weaker than Word; ③ quad mapping is error-prone on
multi-column / vertical / rotated pages. Fits the "mark problems directly on
the PDF" scenario; coexists with route a.
