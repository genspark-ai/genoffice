# PDF proofread design (narrowed)

Prerequisite investigation: `docs/pdf-proofread-investigation.md`. The owner's
decisions (item 133, follow-up):

1. Build the **internal-integration** backend first (lightweight local
   extraction); the MinerU API backend is phase two — this design keeps the
   abstraction slot only, no implementation details.
2. Intermediate parse products stay **invisible to the user** (no exposed parse
   structure, no conversion-copy presentation).
3. Proofread results present **as annotations directly on the PDF**
   (annotation-style landing, not the convert-to-docx-copy presentation).

Main chain in one line: **local parse (per-page paragraphs + char↔quad mapping)
→ per-paragraph LangFixer `/gec/detect` → suggestions mapped back to PDF
coordinates, presented as annotations + a review list**.

## 1. Parse-layer abstraction: a switchable `pdf-parse`

### 1.1 Interface (new `packages/pdf-parse/`, pure functions + types)

```ts
export type PdfParseBackendId = 'local' | 'mineru'

/** Parse product: flows through main/internal only; the UI never renders it */
export interface PdfParsedPage {
  page: number // 1-based
  widthPt: number
  heightPt: number
  /** reading-ordered paragraph blocks; text stays consistent with charMap */
  blocks: PdfParsedBlock[]
  /** the page's full text (paragraph texts concatenated in order, for offset
   *  arithmetic and auditing) */
  text: string
  hasTextLayer: boolean // false for scanned pages (same probe as
  // read-text.ts's chars===0 semantics)
}
export interface PdfParsedBlock {
  kind: 'paragraph' | 'table' | 'heading' | 'list-item' | 'caption'
  text: string
  /** [start, end) of text inside the page's concatenated text */
  range: [number, number]
  /** per-line PDF-coordinate quads (y-up, same shape as MarkupInput.quads,
   *  annotations.ts:278) — annotation landing depends entirely on this */
  quads: number[][]
}
export interface PdfParsedDoc {
  pages: PdfParsedPage[]
}

export interface PdfParseBackend {
  id: PdfParseBackendId
  /** bytes in, structured product out; the caller owns pdfium/pdfjs setup */
  parse(req: PdfParseRequest): Promise<PdfParsedDoc>
}
export async function parsePdfDocument(req: PdfParseRequest): Promise<PdfParsedDoc>
```

### 1.2 Local backend (phase one, zero new dependencies)

Two ready sources; **(a) is the recommended default**, (b) is the upgrade slot
for complex layouts:

- **(a) pdfjs search index + block clustering** (renderer-side, existing):
  `apps/pdf/src/renderer/search.ts:73` `buildSearchIndex`'s `IndexedItem`
  (`search.ts:12`: char range `[start,end)` + PDF-space box) natively carries
  the char↔quad mapping; `text-block.ts:203` `groupPageBlocks` already clusters
  lines→paragraphs. A paragraph `range` intersected back into `IndexedItem`s
  yields per-line quads — **the only new glue for annotation landing**
  (intersect by char range, cluster quads per line), zero extraction cost.
- **(b) `packages/pdf2docx`'s extract→analyze**: `pipeline.ts`'s
  `extractIrDocument` emits char-level IR (`ir.ts`'s `PdfChar`/`Line`/
  `TextBlock`/`TableBlock`, with reading order, `ListInfo` lists, footnotes,
  cross-page paragraph stitching); layout analysis far stronger than (a), but
  IR offsets are pdfium char order and quad mapping needs new arithmetic. Keep
  it for raising complex-layout quality when MinerU is absent, or enable on
  demand in phase two.

Local backend packaging: path (a) becomes `packages/pdf-parse/src/local.ts`;
input is `SearchIndex`/`PageEntry` (or the index rebuilt from PDF bytes in the
main process with the same pdfjs), output `PdfParsedDoc`. Table/heading
recognition starts as `groupPageBlocks`' existing heuristics give coarse
kinds — enough (products are invisible; the kind only affects annotation
style).

### 1.3 MinerU backend (phase two, interface slot only)

- Implementation lands in `packages/pdf-parse/src/mineru.ts`: POST the file to
  `{baseUrl}` (self-hosted MinerU on dual3090: MinerU 4.4.4 + DocVortex 0.9,
  both with narrative), adapt the structured response (layout blocks, tables,
  reading order, bboxes) into the same `PdfParsedDoc`. **Benefit for the
  chain**: more accurate reading order and table recognition → cleaner
  paragraph boundaries, tables as whole blocks; quads come from bboxes, so the
  annotation landing regresses least. The interface is fixed now:
  `PdfParseBackend` + the `backend: 'local' | 'mineru'` config field; phase
  two only fills the implementation.
- Network egress mirrors the LangFixer channel: main-process `net.fetch`
  (renderer has CORS/CSP), `sanitizeBaseUrl` cleaning, token only in the
  Authorization header — copying `docs-main.ts:8366-8426`'s
  `ai:proofread-detect` pattern.

### 1.4 Configuration (LangFixer channel's pattern)

Add to `packages/ai-provider/src/types.ts`'s `AiSettings`:

```ts
/** PDF parse backend for the proofread chain; absent = 'local' (default,
 *  zero dependencies) */
pdfParse?: {
  backend?: 'local' | 'mineru'
  mineru?: { baseUrl: string; token: string }  // points at the local MinerU service
} | undefined
```

- Sits next to `proofread` (`types.ts:294`); with default `local` there is no
  configuration burden.
- Settings surface: a "PDF parse backend" card in
  `apps/shell/src/renderer/src/SettingsModal.tsx` (mirroring the proofread
  card near line 1366).
- Empty-baseUrl semantics match LangFixer: blank = explicit fallback to local.

## 2. Proofread main chain: file/module-level implementation plan

The proofread core is reused: request, suggestion collection, and feedback
loop data structures are all built out on the Word side
(`apps/docs/src/renderer/editor/proofread.ts`); its **pure functions**
(`byteSpanToUtf16:315`, `detectEdits:340`, `minimalEdits:122`,
`proofreadLangHint:302`, `errorTypeLabelKey`) are Tiptap-free and move into a
shared package as-is.

### Stage 0: abstraction + config (≈2-3 days)

| Action                                                                                         | Location                                                                                                   |
| ---------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------- |
| New `packages/pdf-parse`: `PdfParseBackend`/`PdfParsedDoc` types + `parsePdfDocument` dispatch | New package; when added to an app's deps, sync the `externalizeDepsPlugin` exclude list (CLAUDE.md trap 3) |
| Local backend (a): SearchIndex→PdfParsedDoc glue + per-line quad computation                   | `packages/pdf-parse/src/local.ts`                                                                          |
| MinerU stub: `parsePdfDocument` reports not-ready for `backend:'mineru'`                       | `packages/pdf-parse/src/mineru.ts` (interface slot)                                                        |
| Config field + settings card                                                                   | `packages/ai-provider/src/types.ts`, `SettingsModal.tsx`, new `pdf:parse-test` IPC                         |

### Stage 1: detection main chain (≈4-5 days)

| Action                                    | Location                                                                                                                                                                                                                                                                                                                                                               |
| ----------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Extract the proofread pure functions      | New `packages/proofread-core`; docs' `proofread.ts` re-imports, behavior unchanged, docs tests as the safety net                                                                                                                                                                                                                                                       |
| pdf preload exposes the proofread channel | `apps/pdf/src/preload/index.ts`: `proofreadDetect`/`proofreadDetectCancel`/`proofreadFeedback` bridges to the shell main's already-registered `ai:proofread-detect` etc. handlers (docs main compiles into the shell process — CLAUDE.md trap 1 used in reverse, **zero main-process additions**)                                                                      |
| Paragraph walker                          | New `apps/pdf/src/renderer/proofread/pass.ts`: mirrors `runProofreadDetectPass` (`proofread.ts:447`) but walks `PdfParsedDoc` blocks; language via `proofreadLangHint`; one detect per block, `onSuggestion` carries `{ page, block.range, span(UTF-16), quads }`                                                                                                      |
| Suggestion model                          | Same directory `suggestions.ts`: Word's `ProofreadSuggestion` minus the ProseMirror locator fields (`locateProofreadLanding`'s text re-location is unneeded on the PDF side — page coordinates are static; only text editing needs it), plus `quads` and `pageIndex`; `ProofreadFeedbackEdit` carries over (feedback only needs the raw error object + paragraph text) |
| Entry                                     | PDF ribbon "AI proofread" button + F7: `apps/pdf/src/renderer/App.tsx` (ribbon-group pattern near `runAiPreset` ~line 8010); i18n keys into `apps/pdf/src/renderer/i18n` (sharded, zh defines the key set)                                                                                                                                                             |

### Stage 2: annotation presentation + feedback loop (≈4-5 days)

| Action                                                                                                                                                                                          | Location                                                                                                                                                                                                                                                                                                                                                             |
| ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Suggestions are annotations: each renders as a squiggly/highlight annotation on its quads (error color from `errorTypeLabelKey` coarse buckets mapped into `MARKUP_COLORS`, `annotations.ts:7`) | New `apps/pdf/src/renderer/proofread/annot-layer.tsx`; **before acceptance a light overlay renders (document untouched), after acceptance it enters the annotation pipeline**                                                                                                                                                                                        |
| Landing writes annotations                                                                                                                                                                      | Accept → the existing `MarkupInput` save pipeline (`apps/pdf/src/shared/ipc.ts:279`: `markups` array + `annotationAuthor`, pdfium persistence, `annotDeletes` supports undo/reject removal)                                                                                                                                                                          |
| Suggestion list                                                                                                                                                                                 | Reuse Word's interaction shape: `apps/docs/src/renderer/ai/AiPanel.tsx:320-326`'s list rows / accept / reject semantics ported into a PDF-side panel (`apps/pdf/src/renderer/proofread/ReviewPanel.tsx`); clicking a row → flip to the page and flash the annotation (PDF equivalent of `showProofreadSuggestion`; quads are carried, no re-location needed)         |
| Feedback loop                                                                                                                                                                                   | Accept/reject → `proofreadFeedback` (`ai:proofread-feedback`, `docs-main.ts:8484`) reports the raw error + paragraph text verbatim; matching follows `matchFeedbackEdit` (`proofread.ts:732`)                                                                                                                                                                        |
| Wrap-up                                                                                                                                                                                         | Scanned pages (`hasTextLayer:false`) skipped with a summary toast; long-document progress/stop/resume (mirror flow X02; `onProgress`+AbortController already designed into pass.ts); optional: accept-then-edit-in-place (`apps/pdf/src/main/text-edit.ts`'s pdfium text editing) — shortening does not break layout, lengthening does; default off, behind a switch |

**Stages 0-2 total ≈ 2 weeks** (solo), producing the owner's shape: open a PDF
→ proofread → errors presented as annotations on the page + a right-side list
to accept/reject row by row; parse intermediates invisible throughout.

### Stage 3 (phase two, scheduled separately): MinerU backend

Implement `packages/pdf-parse/src/mineru.ts` + settings-card connectivity +
layout-quality regression tests. Estimated 1 week + integration testing
(dual3090 service availability, token signing under the same dual-instance
lesson as LangFixer — see `skills/onedesk/SKILL.md` for test/production tokens
not interoperating).

## 3. Combination matrix (the narrowed presentation route × both backends)

|                                                                   | Local backend                                                                                                                                                                                                                                            | MinerU backend                                                                                                                                                                        |
| ----------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Annotation landing (this design)**                              | Paragraph boundaries ride `groupPageBlocks` heuristics; multi-column / vertical / rotated pages get error-prone quads but detectable (rotated runs already excluded by `IndexedItem.rot`); scanned pages need OCR (pdf app has `ocr.ts`/`ocr-layer.tsx`) | Reading order / table / heading recognition markedly better → cleaner paragraphs, tables as whole blocks, steadier bbox positioning; the annotation-landing quality ceiling is higher |
| **Convert-then-copy (the investigation's route a, narrowed out)** | Full chain exists (`shell/index.ts:7084`)                                                                                                                                                                                                                | Can improve rebuild quality, but the presentation is no longer the owner's shape — demoted to fallback                                                                                |

Conclusion: annotation landing is most sensitive to parse quality at **paragraph
boundaries** and **quad positioning** — exactly MinerU's strengths, so the
interface slot is worth fixing now; the local backend's (a) char↔quad glue
quality decides phase-one experience, and stage 1 should regression-test it on
real documents first.

## 4. Risk points

1. **Coordinate-system agreement between pdfjs text layer and annotation
   writes**: quads come from `getTextContent` transforms while writes go
   through pdfium's `MarkupInput` (y-up) — `selectionQuadsByPage`
   (`annotations.ts:242`) already walked this path; copying its conversion
   works, but real-PDF regression is required.
2. **Fragmented quads from char-range intersection**: a paragraph spanning
   multiple `IndexedItem`s intersected per item can yield fragment quads; the
   glue layer must merge per line (`quadSetsMatch`, `annotations.ts:106`, is a
   precedent for approximate matching).
3. **No tracked-changes equivalent**: on the PDF side "accept" = write
   annotation + (optional) edit in place; a longer replacement breaks layout —
   default to annotation-only, keep text edit behind a switch to avoid the
   experience backfiring.
4. **Large documents**: per-paragraph detect means requests = paragraph count;
   the 180s timeout and resume semantics must ship in stage one's pass.ts
   (Word's flow X02 design ports directly).
5. **`apps/pdf/src/main` compiles into the shell**: preload/main changes need a
   shell rebuild to take effect (CLAUDE.md traps 1 and 2).
