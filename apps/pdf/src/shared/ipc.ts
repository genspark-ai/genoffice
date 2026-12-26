import type { AiPanelPrefs } from '@genoffice/ui'
import type { Lang } from '@genoffice/i18n'
import type { AiSettings, AiStreamChunk, AiStreamRequest } from '@genoffice/ai-provider'
import type { PrintDuplex, PrintJobOptions, PrinterInfo } from '@genoffice/electron-utils/print-job'
import type { PrinterOption } from '@genoffice/electron-utils/printer-options'
import type { PrintLayout } from './print-layout'
export type { PrintDuplex, PrintJobOptions, PrinterInfo }
export type { PrinterOption }
export type { PaperSize } from '@genoffice/electron-utils/paper-sizes'
import type { PaperSize } from '@genoffice/electron-utils/paper-sizes'

/** largest slice readFileChunk hands over IPC; the renderer loops over them */
export const PDF_READ_CHUNK_BYTES = 8 * 1024 * 1024

export type PdfDefaultZoom = 'width' | 'page' | 'last'

export const PDF_CHANNELS = {
  consumePending: 'pdf:consume-pending',
  readFile: 'pdf:read-file',
  readFileChunk: 'pdf:read-file-chunk',
  decryptPdf: 'pdf:decrypt',
  checkPdfPassword: 'pdf:check-password',
  fileHasXfaMarker: 'pdf:file-has-xfa-marker',
  save: 'pdf:save',
  pickAttachmentFile: 'pdf:pick-attachment-file',
  exportAttachment: 'pdf:export-attachment',
  requestRedactionCopy: 'pdf:request-redaction-copy',
  autoRename: 'pdf:auto-rename',
  isUntitled: 'pdf:is-untitled',
  validateTextEdits: 'pdf:validate-text-edits',
  listEditFonts: 'pdf:list-edit-fonts',
  listFontFamilies: 'pdf:list-font-families',
  canDrawText: 'pdf:can-draw-text',
  listPageImages: 'pdf:list-page-images',
  listStaticFormFills: 'pdf:list-static-form-fills',
  surveyPages: 'pdf:survey-pages',
  collectGarbage: 'pdf:collect-garbage',
  pageImagePng: 'pdf:page-image-png',
  ocrPage: 'pdf:ocr-page',
  pagePreviewPng: 'pdf:page-preview-png',
  savedStampPicture: 'pdf:saved-stamp-picture',
  extractPages: 'pdf:extract-pages',
  insertPdf: 'pdf:insert-pdf',
  compareReadPdf: 'pdf:compare-read-pdf',
  compareReadOpen: 'pdf:compare-read-open',
  reduceFileSize: 'pdf:reduce-file-size',
  insertBlankPage: 'pdf:insert-blank-page',
  splitPdf: 'pdf:split-pdf',
  mergePdf: 'pdf:merge-pdf',
  mergePages: 'pdf:merge-pages',
  replacePages: 'pdf:replace-pages',
  setPageSize: 'pdf:set-page-size',
  splitPages: 'pdf:split-pages',
  cropPages: 'pdf:crop-pages',
  restoreFile: 'pdf:restore-file',
  snapshotFile: 'pdf:snapshot-file',
  dropSnapshots: 'pdf:drop-snapshots',
  exportImages: 'pdf:export-images',
  convertOffice: 'pdf:convert-office',
  createDocument: 'pdf:create-document',
  generateImage: 'pdf:generate-image',
  listDigitalSignatures: 'pdf:list-digital-signatures',
  pickCertificate: 'pdf:pick-certificate',
  listSystemCertificates: 'pdf:list-system-certificates',
  releaseCertificate: 'pdf:release-certificate',
  inspectCertificate: 'pdf:inspect-certificate',
  signWithCertificate: 'pdf:sign-with-certificate',
  listSignatures: 'pdf:list-signatures',
  addSignature: 'pdf:add-signature',
  removeSignature: 'pdf:remove-signature',
  getUsername: 'pdf:get-username',
  getDefaultZoom: 'pdf:get-default-zoom',
  dirtyChanged: 'pdf:dirty-changed',
  closeSaveRequest: 'pdf:close-save-request',
  closeSaveResult: 'pdf:close-save-result',
  saveAsRequest: 'pdf:save-as-request',
  saveAsResult: 'pdf:save-as-result',
  saveAsFlow: 'pdf:save-as-flow',
  /** build the pending-edits-applied bytes of the open document WITHOUT
   *  writing it to the document path (versions panel inline PDF diff,
   *  design 2026-12-25 round 4) */
  buildForDiff: 'pdf:build-for-diff',
  printRequest: 'pdf:print-request',
  print: 'pdf:print',
  printFile: 'pdf:print-file',
  printImposed: 'pdf:print-imposed',
  imposePrint: 'pdf:impose-print',
  releasePrintSheets: 'pdf:release-print-sheets',
  saveImposedPdf: 'pdf:save-imposed-pdf',
  paperSizes: 'pdf:paper-sizes',
  printerDuplex: 'pdf:printer-duplex',
  printerOptions: 'pdf:printer-options',
  printers: 'pdf:printers',
  fileRenamed: 'pdf:file-renamed',
  getLanguage: 'app:get-language',
  languageChanged: 'app:language-changed',
  getTheme: 'app:get-theme',
  themeChanged: 'app:theme-changed',
  getAiPanelPrefs: 'app:get-ai-panel-prefs',
  aiPanelPrefsChanged: 'app:ai-panel-prefs-changed',
  authorNameChanged: 'app:author-name-changed',
} as const

export const VISUAL_SIGNATURE_CONTENT_PREFIX = 'GenOffice visual signature field: '

/** Signature strokes: pad pixel coords, scaled proportionally and y-flipped when placed on the page */
export interface SignatureStrokes {
  paths: number[][]
  width: number
  height: number
}

/** Confirmed signature awaiting placement: hand strokes (Ink) or a bitmap (Stamp) */
export type SignatureData =
  | ({ kind: 'strokes' } & SignatureStrokes)
  | {
      kind: 'image'
      /** base64 PNG, without the data: prefix */
      image: string
      width: number
      height: number
      /** A seal rather than a signature: the width it lands at on the page, in mm */
      sealWidthMm?: number
    }

/** One X.509 certificate, flattened for display */
export interface CertificateInfo {
  /** Subject common name, falling back to the whole subject when no CN is present */
  commonName: string
  /** Full subject, one RDN per line ("CN=…") */
  subject: string
  issuerCommonName: string
  issuer: string
  /** Hex, upper case, no separators */
  serialNumber: string
  /** ISO 8601 */
  validFrom: string
  validTo: string
  /** SHA-256 fingerprint, "AA:BB:…" */
  fingerprint: string
  /** e.g. "RSA 2048", "EC prime256v1" */
  keyAlgorithm: string
  selfSigned: boolean
}

export type PdfSignatureProblem =
  /** The signed bytes no longer match the signature: the document was altered */
  | 'digest-mismatch'
  | 'signature-invalid'
  | 'malformed'
  | 'unsupported-algorithm'
  | 'signer-certificate-missing'
  /** Bytes were appended after the signed revision (later edits or signatures) */
  | 'document-changed-after-signing'
  | 'self-signed'
  | 'untrusted-issuer'
  | 'certificate-expired'
  | 'certificate-not-yet-valid'

/** One signature field that carries a value, as read from the file (not trusting the file's own claims) */
export interface PdfSignatureInfo {
  fieldName: string
  /** Zero-based page of the signature widget; -1 when it has none */
  pageIndex: number
  kind: 'signature' | 'timestamp'
  /** Derived from `problems`: invalid (altered or unreadable) > warning (weakened) > untrusted (intact, chain reaches no trusted root) > valid */
  status: 'valid' | 'untrusted' | 'warning' | 'invalid'
  problems: PdfSignatureProblem[]
  subFilter: string
  signerName?: string
  reason?: string
  location?: string
  contactInfo?: string
  /** ISO 8601; the signed signingTime attribute when present, else the unverified /M entry */
  signingTime?: string
  /** Whether `signingTime` comes from the signature itself */
  signingTimeSigned: boolean
  digestAlgorithm?: string
  /** True when the signature covers every byte of the file */
  coversWholeDocument: boolean
  /** DocMDP level (1 no changes, 2 form fill + signing, 3 plus annotations) of a certifying signature */
  certifiedLevel?: 1 | 2 | 3
  signer?: CertificateInfo
  /** Signer first, then each issuer found in the signature; the last entry may be a root */
  chain: CertificateInfo[]
  /** Whether the chain ends at a root in the operating-system / Mozilla trust store */
  trusted: boolean
}

export type CertificateErrorCode =
  | 'cert-password'
  | 'cert-invalid'
  | 'cert-unsupported-key'
  | 'cert-no-key'
  /** The system store holds the key but will not hand it over */
  | 'cert-not-exportable'
  | 'cert-store-locked'
  | 'cert-store-tool-missing'
  /** The system store is not supported on this platform (macOS for now) */
  | 'cert-store-unsupported'

/** A signing identity found in the operating system's certificate store */
export interface SystemCertificateInfo {
  /** Opaque id for this view; pass it where a picked certificate file's id goes */
  certId: string
  label: string
  commonName: string
  issuerCommonName: string
  /** ISO 8601 */
  validTo: string
  expired: boolean
}

export type SystemStoreIssue = 'nss-tools-missing' | 'store-locked' | 'platform-unsupported'

export interface ListSystemCertificatesResult {
  certs: SystemCertificateInfo[]
  issues: SystemStoreIssue[]
}

export type InspectCertificateResult =
  | { ok: true; signer: CertificateInfo; chain: CertificateInfo[] }
  | { ok: false; error: CertificateErrorCode }

export type SignaturePosition = 'bottom-right' | 'bottom-left' | 'top-right' | 'top-left' | 'center'

export interface SignWithCertificateRequest {
  path: string
  /** Opaque id returned by pickCertificate for this view */
  certId: string
  password: string
  /** Unlocks a locked system store (NSS) when the identity has to be exported again */
  storePassword?: string
  reason?: string
  location?: string
  contactInfo?: string
  /** Makes this a certifying signature (DocMDP); only valid for a document with no signatures yet */
  certifyLevel?: 1 | 2 | 3
  /** Visible signature box; omitted = invisible signature */
  visible?: {
    pageIndex: number
    position: SignaturePosition
    /** Box size in PDF points */
    width: number
    height: number
    /** base64 PNG of the box contents, drawn by the renderer (any script or font) */
    png: string
  }
}

export type SignWithCertificateResult =
  | { ok: true; path: string }
  | { ok: false; cancelled: true }
  | {
      ok: false
      cancelled?: false
      error: CertificateErrorCode | 'pdf-encrypted' | 'sign-failed'
      message?: string
    }

/** A reusable signature persisted in userData (shared across documents, WPS-style) */
export interface SavedSignature {
  id: string
  createdAt: number
  data: SignatureData
}

export type PdfConvertFormat = 'docx' | 'xlsx' | 'pptx' | 'md' | 'html'

/** target file type of the AI create_document tool (mirrors the docs app's contract) */
export type CreateDocumentType = 'docx' | 'pdf' | 'md' | 'html'

export interface CreateDocumentRequest {
  type: CreateDocumentType
  /** file name stem (sanitized main-side) */
  title: string
  /** docx/pdf: restricted HTML; md: Markdown source */
  content: string
}

export interface CreateDocumentResult {
  ok: boolean
  /** the created file, when it is written directly (pdf/md); docx opens as a new tab that saves itself */
  path?: string
  error?: string
}

export type UiTheme = 'light' | 'dark' | 'system'

export type MarkupType = 'highlight' | 'underline' | 'strikeout' | 'squiggly'

/** A text markup to write; quads are 4-point groups in PDF coords (y up) [x1,yTop,x2,yTop,x1,yBottom,x2,yBottom] */
export interface MarkupInput {
  pageIndex: number
  type: MarkupType
  /** rgb normalized to 0-1 */
  color: [number, number, number]
  quads: number[][]
}

/** Delete an annotation already saved in the file. Object number is only a lookup
    hint; subtype + rect guard against (and recover from) object renumbering by a rewrite.
    'note' targets Text (comment) annotations, the rest the drawn shape annotations. */
export interface AnnotDeleteInput {
  pageIndex: number
  /** PDF object number (pdf.js annotation id "123R" → 123) */
  objNum: number
  subtype:
    MarkupType | 'note' | 'ink' | 'square' | 'circle' | 'line' | 'polygon' | 'caret' | 'stamp'
  /** Text-markup geometry when rect reflects a synthesized viewer appearance. */
  quadPoints?: number[]
  /** Annotation /Rect in PDF user space, for fallback matching */
  rect: [number, number, number, number]
  /** /Contents to match. Required identity for notes: every comment of a thread shares
      the root's rect, so rect alone would delete the wrong member. */
  contents?: string
}

/** Reply target: a Text or supported text-markup comment saved in the file. The object number is only a
    lookup hint — pdfium stages that run before pdf-lib may renumber objects — so the
    parent is confirmed by rect + contents at write time. */
export interface NoteReplyTarget {
  /** Absent for legacy Text comments. */
  subtype?: MarkupType | 'note'
  quadPoints?: number[]
  objNum: number
  rect: [number, number, number, number]
  contents: string
}

/** Rewrite the /Contents of a Text or supported text-markup comment saved in the file, in place —
    the object keeps its number so saved replies' /IRT chains stay intact (unlike
    delete + re-add). Identity matches like NoteReplyTarget: rect + current contents,
    with the object number as a tie-break hint. */
export interface NoteEditInput {
  /** Absent for legacy Text comments. */
  subtype?: MarkupType | 'note'
  quadPoints?: number[]
  pageIndex: number
  objNum: number
  rect: [number, number, number, number]
  /** /Contents currently in the file (identity match) */
  oldContents: string
  contents: string
}

/** Drawing annotations (all coords in PDF user space, y up).
    One union member per kind; a union-literal kind would break TS narrowing. */
interface DrawBase {
  pageIndex: number
  color: [number, number, number]
  width: number
  /** AcroForm field explicitly associated with a visual Ink signature. */
  formFieldName?: string
}

export type DrawingInput =
  | (DrawBase & {
      kind: 'ink'
      /** Each stroke as [x1,y1,x2,y2,...] */
      paths: number[][]
    })
  | (DrawBase & { kind: 'rect'; rect: [number, number, number, number] })
  | (DrawBase & { kind: 'ellipse'; rect: [number, number, number, number] })
  | {
      /** Hyperlink placed by the user; written as a Link annotation */
      kind: 'link'
      pageIndex: number
      /** PDF user space [x1,y1,x2,y2] */
      rect: [number, number, number, number]
      /** External target (http/https/mailto/…); exactly one of url / destPage is set */
      url?: string
      /** In-document jump: 1-based page number */
      destPage?: number
    }
  | (DrawBase & { kind: 'line'; from: [number, number]; to: [number, number] })
  | {
      /** Calibrated measurement: a Line annotation whose label shows the real-world
          length the session computed (the file stays geometry-only). */
      kind: 'measure'
      pageIndex: number
      color: [number, number, number]
      width: number
      from: [number, number]
      to: [number, number]
      /** Displayed text, e.g. "2.35 m" — non-empty, ≤ 64 chars */
      label: string
    }
  | (DrawBase & { kind: 'arrow'; from: [number, number]; to: [number, number] })
  | {
      /** Text insertion mark placed by a click; written as a Caret annotation with
          its own appearance stream (no viewer synthesises one) */
      kind: 'caret'
      pageIndex: number
      color: [number, number, number]
      /** PDF user space insertion point */
      point: [number, number]
    }
  | (DrawBase & {
      /** Closed polygon placed vertex by vertex; stroke-only (no /IC fill) */
      kind: 'polygon'
      /** Each corner in PDF user space; at least 3 */
      vertices: [number, number][]
    })
  | {
      /** Image signature/stamp placed by the user; written as a Stamp annotation */
      kind: 'image'
      pageIndex: number
      /** base64 PNG, without the data: prefix */
      image: string
      /** PDF user space [x1,y1,x2,y2] */
      rect: [number, number, number, number]
      /** AcroForm field explicitly associated with a visual image signature. */
      formFieldName?: string
      /** The stamp annotation in the file this picture stands for: saving sets that
          annotation's /Rect instead of writing a second one. `rect` is its rect on disk;
          `pictureRot` the page display rotation (degrees) `image` was drawn for. */
      saved?: { objNum: number; rect: [number, number, number, number]; pictureRot?: number }
    }
  | {
      kind: 'note'
      pageIndex: number
      color: [number, number, number]
      at: [number, number]
      contents: string
      /** Annotation author (/T); omitted → the request's annotationAuthor */
      author?: string
      /** Creation time (ms since epoch) → /CreationDate and /M; omitted → save time */
      createdMs?: number
      /** Key for parenting replies inside the same request (parents sort before children) */
      localId?: string
      /** This note replies to a note saved in the file */
      replyToSaved?: NoteReplyTarget
      /** This note replies to another note in this request, by its localId */
      replyToLocalId?: string
    }

/**
 * Stamp layer (watermark/header/footer/page numbers all go through it).
 * The renderer rasterizes the bitmap via canvas (with rotation and fonts, bypassing
 * pdf-lib's lack of CJK support); the main process only embeds and positions it.
 */
export interface StampInput {
  pageIndex: number
  /** base64 PNG, without the data: prefix */
  image: string
  /** PDF user space [x1,y1,x2,y2] */
  rect: [number, number, number, number]
  opacity?: number
}

/** Document info; an empty string clears the field */
export interface MetadataInput {
  title?: string
  author?: string
  subject?: string
  keywords?: string
}

/**
 * Content-stream text replacement (pdfium). The renderer only knows pdf.js text items;
 * the main process re-locates the actual text objects by rect intersection and verifies
 * against oldText, because one pdf.js item may span many objects (CJK is often one per glyph).
 */
export interface TextEditInput {
  pageIndex: number
  /** PDF user space [x1,y1,x2,y2] of the run being replaced */
  rect: [number, number, number, number]
  /** Text currently displayed in rect; matching is whitespace-insensitive */
  oldText: string
  /** Replacement; '\n' splits it into stacked lines (one text object per line) */
  newText: string
  /** Rebuild the replaced run as visible text (the OCR bake layer's objects are
      render mode 3 with a white fill, so an edit that keeps them can never be
      seen). Forces the full-redraw path and defaults the fill to black when the
      caller sends no color; absent = keep the run's own visibility. */
  reveal?: boolean
  /** Original run's font size in PDF pt (fallback sizing for the rebuilt object) */
  fontSize: number
  /** User-chosen size in PDF pt; absent = keep the original run's size */
  newFontSize?: number
  /** User-chosen fill color (0-255 RGB); absent = keep the original run's color */
  newColor?: [number, number, number]
  /** Selection-level fill colors: [start,end) code-unit ranges into newText, ascending
      and non-overlapping. Chars outside every range keep newColor ?? the original run's
      color. The engine splits each rebuilt line into one text object per color.
      Legacy input form — new senders use styleRuns; still accepted by the engine. */
  colorRuns?: { start: number; end: number; color: [number, number, number] }[]
  /** Selection-level style overrides: [start,end) code-unit ranges into newText,
      ascending and non-overlapping. Each present field overrides the whole-edit value
      (newColor / newFont / newFontSize / newBold / newItalic) for the covered range;
      absent fields inherit it. The engine splits each rebuilt line into one text
      object per distinct style, drawing each with its own font face and size.
      Generalizes colorRuns. */
  styleRuns?: {
    start: number
    end: number
    color?: [number, number, number]
    font?: string
    size?: number
    bold?: boolean
    italic?: boolean
  }[]
  /** User-chosen rebuild font (EDIT_FONTS id, or an installed family as systemFontId
      gives it); absent = keep the original font (embedded
      subset when it covers the replacement, else the same-named installed font, else
      fallback). An explicit id is honored only when the face's cmap covers the whole
      replacement (else fallback) */
  newFont?: string
  /** Baseline origin (PDF user space) for the rebuilt first line. Paragraph edits set
      this to the block's left edge / first baseline — the matched anchor object may be
      an indented or mid-paragraph run. Absent = the anchor object's own position.
      Ignored when the edit resolves to a fragment of a larger run. */
  origin?: [number, number]
  /** Baseline-to-baseline step between '\n' lines in PDF pt (paragraph edits pass the
      block's original leading); absent = fontSize × 1.2. Ignored for fragment matches. */
  lineLeading?: number
  /** Per-'\n'-line horizontal offset from origin.x in PDF pt — centered/right-aligned
      paragraph reflow places each line at its own x. Missing entries mean 0; ignored
      for fragment matches. */
  lineXOffsets?: number[]
  /** Per-'\n'-line baseline y in PDF user space (y-up). When present the engine puts
      line i on that baseline (x still origin.x + lineXOffsets[i]) instead of stepping
      lineLeading down from origin.y, so a box whose paragraphs sit at different
      spacings keeps each where the reflow placed it. A missing entry steps one
      lineLeading below the previous line. Ignored for fragment matches. */
  lineBaselines?: number[]
  /** Paragraph alignment, renderer-side metadata (preview rendering and draft reopen);
      the engine positions lines purely from origin + lineXOffsets */
  align?: 'left' | 'center' | 'right'
  /** The paragraph editor's logical text as typed (hard line breaks intact),
      renderer-side metadata for reopening the draft — the wrapped newText can't
      tell a soft wrap from a deliberate break. The engine ignores it. */
  blockSource?: string
  /** Bold/italic for the rebuilt run, resolved via font variants: the chosen edit
      font's matching face file, or the original family's matching installed face.
      Degrades silently to the base face when no variant covers the replacement. */
  newBold?: boolean
  newItalic?: boolean
  /** Move the matched run as-is: every matched text object is translated by this
      PDF-user-space delta instead of being rewritten (fonts/kerning/colors survive
      untouched). Requires the match to cover the objects exactly (whole) — moving a
      fragment would drag the surrounding text along, so such edits are skipped.
      newText must be textually equivalent to oldText; nothing is rebuilt. */
  translate?: [number, number]
}

/** A new searchable/selectable text object inserted into a page content stream. */
export interface TextInsertInput {
  pageIndex: number
  /** First-line baseline origin in PDF user space. */
  origin: [number, number]
  /** Text to insert; '\n' creates stacked text objects. */
  text: string
  fontSize: number
  color: [number, number, number]
  font?: string
  bold?: boolean
  italic?: boolean
  lineLeading?: number
  lineXOffsets?: number[]
  align?: 'left' | 'center' | 'right'
  /** Final displayed page rotation; insertion matrix counter-rotates text into screen space. */
  rotate?: number
  /** PDF text render mode 3 — present, selectable and searchable, never painted.
      The OCR bake layer's inserts: white glyphs would still show on grey paper,
      photos and dark headers, and light up under selection. */
  invisible?: boolean
}

/** Dry-run match result for one pending text edit */
export interface TextEditValidation {
  /** null = the edit would apply; string = reason it would be skipped */
  reason: string | null
  /** The engine's own reading of the matched run, when the edit's text could not
      read some of its glyphs (U+0000 or dropped); the editor repairs its draft from
      it (repairUnread) before anything is typed, so the edit then matches as is */
  engineText?: string
  /** Ink bounds [x1,y1,x2,y2] of the matched text objects (PDF user space). The renderer's
      edit rect is a pdf.js layout box (font metrics); glyph ink can poke out of it, so the
      preview cover must use the engine's real bounds or remnants of the old run show through */
  bounds?: [number, number, number, number]
  /** Fill colors the matched objects already draw with (earlier saved selection colors),
      as [start,end) ranges into oldText. Present only when the match spans differently
      colored objects. Editors seed their selection-color state from these so existing
      colors show while editing and survive the rebuild. */
  colorRuns?: { start: number; end: number; color: [number, number, number] }[]
  /** Base fill color of the matched run (its first object in reading order), for
      display while editing — a uniformly colored run has no colorRuns to seed from */
  baseColor?: [number, number, number]
  /** New chars no kept face has glyphs for, and the family the save draws them in */
  substitute?: { chars: string; face: string }
  /** The matched run draws nothing (render mode 3): the OCR bake layer's
      invisible form. The reveal toggle follows the data, so a scan that was
      recognized, saved and reopened still offers it. */
  invisible?: boolean
}

/** Curated fonts selectable for rebuilt text runs. Single-face .ttf on every platform we
    ship — the subsetter cannot read .ttc collections, which rules out the macOS CJK faces.
    Availability is machine-dependent: the main process reports the usable subset. */
/** Stroke width of a synthetic-bold run as a fraction of the em. Bold on the document's
    own face is a same-color fill+stroke (advances unchanged, layout survives); only an
    explicit edit font loads a real bold face. Shared by the engine and the preview. */
export const SYNTHETIC_BOLD_STROKE_EM = 0.035

/** Font id of an installed family ('sys:Inter'): the edit draws it through the
    system font index, at the weight and slant the bold/italic toggles ask for */
const SYSTEM_FONT_PREFIX = 'sys:'
export const systemFontId = (family: string): string => `${SYSTEM_FONT_PREFIX}${family}`
/** The family a system font id names; null for an EDIT_FONTS id */
export const systemFontFamily = (id: string): string | null =>
  id.startsWith(SYSTEM_FONT_PREFIX) && id.length > SYSTEM_FONT_PREFIX.length
    ? id.slice(SYSTEM_FONT_PREFIX.length)
    : null

export const EDIT_FONTS = [
  { id: 'arial', label: 'Arial', css: "Arial, 'Helvetica Neue', sans-serif" },
  { id: 'times', label: 'Times New Roman', css: "'Times New Roman', Times, serif" },
  { id: 'courier', label: 'Courier New', css: "'Courier New', monospace" },
] as const

/** Target z-band for a content-stream image: under every text run (above the page
    background) or on top of the page's content */
export type ImageLayer = 'belowText' | 'aboveText'

/**
 * Content-stream image operations (pdfium). Existing images are addressed by their
 * bounds as reported by listPageImages — the main process re-matches the actual object
 * by rect at save time (fail-soft, like text edits), since object indices shift.
 */
export type ImageEditInput =
  | {
      kind: 'insertImage'
      pageIndex: number
      /** base64 PNG, without the data: prefix */
      image: string
      /** PDF user space [x1,y1,x2,y2] footprint */
      rect: [number, number, number, number]
      layer: ImageLayer
      /** Final display rotation of the page (0/90/180/270); the image content is
          counter-rotated so it shows upright on rotated pages */
      rotate?: number
    }
  | {
      kind: 'transformImage'
      pageIndex: number
      /** Bounds of the target image when listed (match key) */
      oldRect: [number, number, number, number]
      /** Final footprint (already width/height-swapped when quarterTurns is odd) */
      rect: [number, number, number, number]
      /** Present = also move the object to this z-band */
      layer?: ImageLayer
      /** Screen-clockwise quarter turns (0-3) applied about the image center.
          2D rotations commute with the page /Rotate mapping, so no adjustment
          for rotated pages is needed */
      quarterTurns?: number
    }
  | {
      kind: 'replaceImage'
      pageIndex: number
      /** Bounds of the target image when listed (match key) */
      oldRect: [number, number, number, number]
      /** Final footprint (drag/resize/rotate after the swap works like a transform) */
      rect: [number, number, number, number]
      /** base64 PNG replacing the image's pixels */
      image: string
      layer?: ImageLayer
      quarterTurns?: number
    }
  | { kind: 'deleteImage'; pageIndex: number; oldRect: [number, number, number, number] }

/** An existing content-stream image on a page */
export interface PageImageRef {
  pageIndex: number
  /** PDF user space [x1,y1,x2,y2] */
  rect: [number, number, number, number]
  /** Painted after the page's first text run (i.e. covers text it overlaps) */
  aboveText: boolean
}

/** Editable metadata for a GenOffice static form fill embedded as a page image. */
export interface StaticFormFillRecord {
  id: string
  kind: 'text' | 'check' | 'cross'
  pageIndex: number
  rect: [number, number, number, number]
  text?: string
  fontSize?: number
  color?: string
  align?: 'left' | 'center' | 'right'
}

/** A pending area selected for permanent native PDF redaction. PDF user space, y up. */
/** Max redaction rects per request: prevents 100k-rect DoS on native redact. */
export const MAX_REDACTION_REGIONS = 500

export interface RedactionInput {
  pageIndex: number
  rect: [number, number, number, number]
}

/** One OCR line from the system engine: normalized bottom-left boxes relative to
    the submitted image ([x0,y0,x1,y1], 0..1), with optional word-level char boxes. */
export interface PdfOcrLine {
  text: string
  confidence: number
  box: [number, number, number, number]
  chars?: { text: string; box: [number, number, number, number] }[]
}

/** A stamp annotation saved in the file, drawn alone on a transparent ground */
export interface SavedStampPictureRequest {
  path: string
  annot: AnnotDeleteInput
  /** Longest side of the picture in px */
  pxSize: number
  /** Quarter turns the page is shown at beyond its saved /Rotate */
  rotate: number
}

export interface SavedStampPicture {
  width: number
  height: number
  /** Straight (not premultiplied) RGBA */
  rgba: Uint8Array
}

/** Live-preview render request: a page region with some images removed */
export interface PagePreviewRequest {
  path: string
  pageIndex: number
  /** Images to erase, addressed by their listed rects (PDF user space) */
  excludeRects: [number, number, number, number][]
  /** Saved annotations to erase. Full identity data is required because object numbers
      may be stale after a save rewrites the PDF. */
  excludeAnnots?: AnnotDeleteInput[]
  /** Text runs being edited, to erase before rendering (same probe shape the open
      validation sends; newText is ignored). The editor then sits transparent over
      the page instead of covering the original run with a paper box. */
  excludeText?: TextEditInput[]
  /** Region to render, in display coords at scale 1 (after total rotation, y down) */
  clip: { x: number; y: number; width: number; height: number }
  /** Output bitmap width in px (height follows the clip aspect) */
  pxWidth: number
  /** Extra unsaved display rotation on top of the page's /Rotate: 0-3 quarter turns cw */
  rotate: number
}

export interface PagePreviewResult {
  /** Base64 PNG of the clip */
  png: string
  /** Per entry of excludeText: whether the run was erased from the render */
  textErased: boolean[]
}

/** An image edit that could not be matched to the document at save time and was skipped */
export interface ImageEditFailure {
  /** Position in the request's imageEdits array */
  editIndex: number
  pageIndex: number
  reason: string
}

/** A stamp of the file that was to be moved but is no longer found on its page */
export interface StampMoveFailure {
  pageIndex: number
  /** The rect the stamp was looked for at */
  rect: [number, number, number, number]
  reason: string
}

export interface FormValueInput {
  name: string
  kind: 'text' | 'checkbox' | 'radio' | 'choice'
  /** For radio: selected exportValue; for choice: selected option; empty string clears selection */
  value?: string
  checked?: boolean
}

export type FormFieldKind = 'text' | 'checkbox' | 'radio' | 'choice' | 'signature'

/** A new AcroForm field authored in Form Design; becomes a real widget on save. PDF user space, y up. */
export interface FormFieldInput {
  name: string
  kind: FormFieldKind
  pageIndex: number
  rect: [number, number, number, number]
  required?: boolean
  /** text only */
  multiLine?: boolean
  /** text only; 0 or absent = no limit */
  maxLen?: number
  /** text only; absent = auto size */
  fontSize?: number
  textAlignment?: 'left' | 'center' | 'right'
  /** text: initial value; choice: selected option; checkbox/radio: initial state */
  value?: string
  checked?: boolean
  /** radio only: this button's export value; buttons sharing a name form one group */
  exportValue?: string
  /** choice only */
  options?: string[]
  /** text only: Acrobat AFDate format (e.g. yyyy-mm-dd) installs date format/keystroke actions */
  dateFormat?: string
}

/** Design-time change to an AcroForm widget already in the file, addressed by its pdf.js annotation id (object ref). */
export interface FormWidgetEditInput {
  widgetId: string
  fieldName: string
  rect?: [number, number, number, number]
  required?: boolean
  remove?: boolean
}

/** A blank page authored in the session. `pageIndex` is its virtual original index: the
    document's page count plus its rank among the session's blank pages, so every other
    pending edit can address it like a real page; the save appends it there first. */
export interface BlankPageInput {
  pageIndex: number
  width: number
  height: number
}

/** What a reader may do with a protected document (§7.6.3.2 Table 24, grouped) */
export interface PdfPermissions {
  printing: boolean
  modifying: boolean
  annotating: boolean
  copying: boolean
}

/** Password protection carried on a save: the source is opened with the user
    password and the output is written back under the same configuration. */
export interface PdfEncryptionInput {
  userPassword: string
  /** who may lift the limits; defaults to the user password in the UI */
  ownerPassword: string
  permissions: PdfPermissions
}

/** An embedded file to add on the next save */
export interface PdfAttachmentAdd {
  name: string
  bytesBase64: string
  description?: string
}

/** Embedded-file edits for the next save: removals run first, then additions */
export interface PdfAttachmentOps {
  add?: PdfAttachmentAdd[]
  remove?: string[]
}

export interface SavePdfRequest {
  path: string
  /**
   * Save As destination. When set, `path` is only read (source bytes) and the edited PDF
   * is written to this path instead — the original file must never be mutated.
   * Must match the target granted to the view by the main process (save dialog pick).
   */
  targetPath?: string
  /** Present while the session works on a password-protected document: the source
      bytes are opened with the user password and the output is re-protected. */
  encryption?: PdfEncryptionInput
  /**
   * true when this save writes the protection in `encryption` (a dialog change),
   * false when the source file's own /Encrypt entries are kept: the session
   * usually holds only one of the two passwords, and re-deriving the key would
   * replace both. Omitted by callers that always write `encryption`.
   */
  protectionDirty?: boolean
  /** Password of the file currently on disk, when it is protected — needed even when
      this save writes plain (protection removed): a password change makes it differ
      from `encryption.userPassword`. */
  decryption?: { userPassword: string }
  markups: MarkupInput[]
  /** Author (/T) of the markups and drawings this save adds; a note keeps its own
      author when it has one. Omitted → 'GenOffice' */
  annotationAuthor?: string
  /** Saved markup annotations to remove (applied before every other stage) */
  annotDeletes?: AnnotDeleteInput[]
  drawings: DrawingInput[]
  /** In-place content edits of saved note comments. Applied after `drawings`, so
      replies in the same request still match their /IRT parent by its old contents. */
  noteEdits?: NoteEditInput[]
  formValues: FormValueInput[]
  stamps: StampInput[]
  /** Applied to the source bytes before all annotation work — these rewrite page content streams */
  textEdits?: TextEditInput[]
  /** New searchable text objects, applied in the same content-stream stage as textEdits. */
  textInserts?: TextInsertInput[]
  /** Content-stream image operations, applied right after textEdits (same pdfium stage) */
  imageEdits?: ImageEditInput[]
  /** Permanent redactions are accepted only for an explicitly authorized Save As copy. */
  redactions?: RedactionInput[]
  /** Complete resulting set; omitted means preserve existing embedded metadata. */
  staticFormFills?: StaticFormFillRecord[]
  /** Moves/flag changes/removals of existing widgets, applied before formFields */
  formWidgetEdits?: FormWidgetEditInput[]
  /** New AcroForm fields, created after formValues (names must not collide with existing fields) */
  formFields?: FormFieldInput[]
  /** Blank pages appended (in pageIndex order) before every page-addressed stage runs */
  blankPages?: BlankPageInput[]
  /** Page rotation deltas (original page index → multiple of 90 clockwise) */
  rotations?: { pageIndex: number; delta: number }[]
  /** Pages to delete (original page indices) */
  deletedPages?: number[]
  /** New page order (array of original page indices, excluding deleted); omitted if unreordered */
  pageOrder?: number[]
  metadata?: MetadataInput
  /** Full bookmark-tree replacement, written when the user edited the outline.
   * Every entry must carry an explicit page target (0-based index); entries
   * the writer cannot rebuild exactly make the save refuse the replacement
   * (the file's own /Outlines stay untouched). */
  outline?: OutlineEntryInput[]

  /** Embedded-file edits, applied after every content stage */
  attachments?: PdfAttachmentOps
}

/** One bookmark of a replacement outline; children nest one level deeper */
export interface OutlineEntryInput {
  title: string
  /** 0-based page index the bookmark jumps to */
  pageIndex: number
  /** Vertical position on the page, PDF user space; null keeps the default */
  top?: number | null
  children?: OutlineEntryInput[]
}

/** A text edit that could not be matched to the document at save time and was skipped */
export interface TextEditFailure {
  pageIndex: number
  oldText: string
  reason: string
}

export interface TextInsertFailure {
  editIndex: number
  pageIndex: number
  reason: string
}

/** Answer to autoRename; `path`/`name` present when renamed */
export interface PdfAutoRenameResult {
  renamed: boolean
  path?: string
  name?: string
}

export type SavePdfResult =
  | {
      ok: true
      skippedTextEdits?: TextEditFailure[]
      skippedTextInserts?: TextInsertFailure[]
      skippedImageEdits?: ImageEditFailure[]
      skippedStampMoves?: StampMoveFailure[]
    }
  | { ok: false; error: string }

/** Dry-run matching for pending text edits against the file on disk (no mutation) */
export interface ValidateTextEditsRequest {
  path: string
  edits: TextEditInput[]
  /** The edits are an opening editor's untouched text, not edits to be saved */
  probe?: boolean
}

/** Extract pages into a new PDF written to the GenOffice save dir and opened in a new tab */
export interface ExtractPagesRequest {
  path: string
  /** Page indices in the file as saved (the renderer flushes first, so visible positions) */
  pages: number[]
  suggestedName: string
}

export type ExtractPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

/** Insert (merge) another PDF after a page of the current file: main process shows a picker and writes back immediately */
export interface InsertPdfRequest {
  path: string
  /** Insert after this original page index; -1 means front of the document */
  afterPageIndex: number
}

export type InsertPdfResult =
  { ok: true; insertedCount: number } | { ok: true; canceled: true } | { ok: false; error: string }

/** Insert a blank page (sized like the neighboring page) and write back immediately — no dialog */
export interface InsertBlankPageRequest {
  path: string
  /** Insert after this original page index; -1 means front of the document */
  afterPageIndex: number
}

export type InsertBlankPageResult = { ok: true } | { ok: false; error: string }

/** Split the file into chunks of chunkSize pages: main shows a folder picker and writes one PDF per chunk */
export interface SplitPdfRequest {
  path: string
  chunkSize: number
  /** Base for output file names: <baseName>-1.pdf, <baseName>-2.pdf, … */
  baseName: string
}

export type SplitPdfResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** Merge the current file with other PDFs into a new file: main shows a multi-file picker then a save dialog */
export interface MergePdfRequest {
  path: string
  suggestedName: string
}

export type MergePdfResult =
  | { ok: true; savedPath: string; appendedCount: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** A print-dialog page layout (Page Sizing & Handling) applied to the
 *  flushed file: `pages` are 1-based file pages, undefined = the whole document */
export interface ImposePrintRequest {
  path: string
  pages?: number[]
  layout: PrintLayout
}

/** N-up imposition (WPS "merge pages"): every perSheet pages onto one sheet, saved as a new file */
export interface MergePagesRequest {
  path: string
  /** Pages per sheet, 2-16 */
  perSheet: number
  /** Fill order: horizontal = left→right then down, vertical = top→bottom then right */
  direction: 'horizontal' | 'vertical'
  /** Draw hairline separators on the internal cell boundaries */
  separator: boolean
  suggestedName: string
}

export type MergePagesResult =
  { ok: true; savedPath: string } | { ok: true; canceled: true } | { ok: false; error: string }

/** Replace pages with all pages of another PDF (main shows a picker), written back in place */
export interface ReplacePagesRequest {
  path: string
  /** Original page indices to replace */
  pages: number[]
}

export type ReplacePagesResult =
  | { ok: true; removed: number; inserted: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** The file put back as it was around a change written in place (Undo and Redo of that change) */
export interface RestoreFileRequest {
  path: string
  /** from `snapshotFile` */
  snapshot: string
}

export type SnapshotFileResult = { ok: true; snapshot: string } | { ok: false; error: string }

export type RestoreFileResult = { ok: true } | { ok: false; error: string }

/** Resize all pages to a target paper size (points), content scaled to fit; written back in place */
export interface SetPageSizeRequest {
  path: string
  width: number
  height: number
}

export type SetPageSizeResult = { ok: true } | { ok: false; error: string }

/** Split every page into a grid of pages (inverse of merge pages), written to the
 * GenOffice save dir and opened in a new tab */
export interface SplitPagesRequest {
  path: string
  perPage: 2 | 4 | 9
  suggestedName: string
}

export type SplitPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

/** Shrink the CropBox of the given pages to a fractional rect of the displayed page; in place */
export interface CropPagesRequest {
  path: string
  /** Original page indices */
  pages: number[]
  /** Fractions of the displayed page (after /Rotate), y down from the top */
  rect: { l: number; t: number; r: number; b: number }
}

export type CropPagesResult = { ok: true } | { ok: false; error: string }

/** Export pages as PNG or JPEG: renderer rasterizes the bitmaps, main process shows a dialog and writes to disk */
export interface ExportImagesRequest {
  /** base64 PNGs or JPEGs (without the data: prefix), in page order, matching format */
  images: string[]
  /** 1-based page numbers, same length as images, used for file names */
  pageNumbers: number[]
  baseName: string
  /** Image encoding; anything other than 'jpg' falls back to png */
  format: 'png' | 'jpg'
}

export type ExportImagesResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** AI channels are app-wide shared ipcMain handlers (shell registers via docs-main registerAiIpc); pass-through only */
export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export const AI_CHANNELS = {
  getSettings: 'ai:get-settings',
  setSettings: 'ai:set-settings',
  settingsChanged: 'ai:settings-changed',
  openModelSettings: 'ai:open-model-settings',
  openSkillsSettings: 'ai:open-skills-settings',
  skillsList: 'ai:skills-list',
  skillText: 'ai:skill-text',
  gskStatus: 'ai:gsk-status',
  stream: 'ai:stream',
  streamChunk: 'ai:stream-chunk',
  streamCancel: 'ai:stream-cancel',
  imageSearch: 'ai:image-search',
  fetchImage: 'ai:fetch-image',
} as const

export interface ImageSearchResponse {
  images: Array<{
    title: string
    imageUrl: string
    sourceUrl: string
    source: string
    width?: number
    height?: number
  }>
  method: string
  /** failure reason when method === 'error' */
  error?: string
}

/** API exposed by preload to the renderer (window.pdfApi) */
/** Result of build-for-diff: the bytes the document would have if saved */
export interface BuildForDiffResult {
  ok: boolean
  bytes?: Uint8Array
  error?: string
}

export interface PdfApi {
  /** Take the pdf path pending for this view (queued at tab creation); null if none */
  consumePending(): Promise<string | null>
  /** Buffer bridge for the shell versions panel (2026-12-24 unification) */
  onVersionsBufferRequest(
    handler: (reqId: string, purpose: 'stats' | 'diff' | 'commit') => void,
  ): () => void
  versionsBufferReply(
    reqId: string,
    bytes: Uint8Array | null,
    text: string | null,
    dirty: boolean,
    error?: string,
  ): void
  /** open any shell-routed document path (an AI answer's filenav citation) */
  openSourcePath(path: string, opts?: { page?: number }): Promise<void>
  /** open/refresh the shell versions drawer for the active tab's document
   *  (ribbon entry, 2026-12-24); the shell authorizes by active tab */
  versionsToggle(): Promise<unknown>
  /** Read pdf bytes. Only paths granted to this view are allowed */
  readFile(path: string): Promise<ArrayBuffer>
  /** one slice of a granted file, with the file's size so the reader loop
   *  needs no separate stat: a 42 MB one-shot ArrayBuffer over IPC has
   *  killed renderers before first paint on Windows (genoffice#2366) */
  readFileChunk(
    path: string,
    start: number,
    end: number,
  ): Promise<{ data: Uint8Array; fileSize: number; mtimeMs: number }>
  /** Whether a granted file carries an /XFA name anywhere in its bytes */
  fileHasXfaMarker(path: string): Promise<boolean>
  /** decryptPdf for a granted file on disk, without its bytes in either direction */
  checkPdfPassword(
    path: string,
    password: string,
  ): Promise<
    | {
        ok: true
        permissions: PdfPermissions
        neededPassword: boolean
        unlockedAs: 'user' | 'owner'
      }
    | { ok: false; reason: 'wrong-password' | string }
  >
  /** Open a password-protected document for editing: plain bytes, the /P the file
      carried, whether a password was needed at all (false: owner-only file) and
      which password opened it (the owner's ignores the /P limits) */
  decryptPdf(
    bytes: Uint8Array,
    password: string,
  ): Promise<
    | {
        ok: true
        bytes: Uint8Array
        permissions: PdfPermissions
        neededPassword: boolean
        unlockedAs: 'user' | 'owner'
      }
    | { ok: false; reason: 'wrong-password' | string }
  >
  /** Pick a second document for Compare and read its per-page text (the pick is
      main-side; no grant and no bytes travel to the render side) */
  compareReadPdf(): Promise<
    | { ok: true; name: string; pageCount: number; pages: string[] }
    | { ok: false; canceled: true }
    | { ok: false; reason: string }
  >
  /** The open document's own per-page text, extracted main-side by the same
      pdfium engine as the picked side — two engines break lines differently,
      and the diff would report phantom changes on identical files */
  compareReadOpen(
    path: string,
    password?: string,
  ): Promise<
    { ok: true; name: string; pageCount: number; pages: string[] } | { ok: false; reason: string }
  >
  /** Ask for a file to embed (open dialog); the bytes come back base64-encoded */
  pickAttachmentFile(): Promise<
    | { ok: true; name: string; bytesBase64: string }
    | { ok: false; cancelled: true }
    | { ok: false; reason: string }
  >
  /** Save an embedded file's bytes to a user-chosen path (save dialog defaults to its name) */
  exportAttachment(
    path: string,
    name: string,
    bytesBase64: string,
  ): Promise<
    | { ok: true; targetPath: string }
    | { ok: false; cancelled: true }
    | { ok: false; reason: string }
  >
  /** Reduce file size: re-compress streams and downsample oversized Flate images.
      The picked save target (main-side dialog) receives the shrunk copy; the open
      document is untouched and reloads from the target when the caller asks. */
  reduceFileSize(path: string): Promise<
    | {
        ok: true
        targetPath: string
        bytesBefore: number
        bytesAfter: number
        streamsRecompressed: number
        imagesDownsampled: number
      }
    | { ok: false; canceled: true }
    | { ok: false; reason: string }
  >
  /** Write markups/form values/page ops back to the original file (pdf-lib, content streams untouched); path grants same as readFile. With targetPath set (Save As), the original is only read and the result goes to targetPath */
  save(request: SavePdfRequest): Promise<SavePdfResult>
  /** materialise the pending edits as bytes (main writes a temp file and
   *  removes it before returning) — the inline PDF diff source */
  buildForDiff(request: SavePdfRequest): Promise<BuildForDiffResult>
  /** Creates a redacted working copy on first apply; subsequent applies save that copy in place. */
  requestRedactionCopy(path: string): Promise<boolean>
  /** Content-derived naming (docs/sheets analog): propose a file base name after a save.
      The main process renames only while the file still carries the shell's auto-created
      untitled name, so user-chosen names are never touched. */
  autoRename(path: string, baseName: string): Promise<PdfAutoRenameResult>
  /** Whether the file is a shell-created blank still carrying its untitled name
      (gates the after-AI-run silent save; a PDF the user merely opened must never auto-write) */
  isUntitled(path: string): Promise<boolean>
  /** Dry-run match of pending text edits against the file: reason null = would apply */
  validateTextEdits(request: ValidateTextEditsRequest): Promise<TextEditValidation[]>
  /** EDIT_FONTS ids whose font file exists on this machine */
  listEditFonts(): Promise<string[]>
  /** Every installed font family, for the text-edit font menu */
  listFontFamilies(): Promise<string[]>
  /** Whether any embeddable font on this machine can draw `text` (insert-time gate:
      the preview renders with browser fallback, which proves nothing about save) */
  canDrawText(text: string, font?: string, bold?: boolean, italic?: boolean): Promise<boolean>
  /** Enumerate the content-stream images of every page (for image edit mode) */
  listPageImages(path: string): Promise<PageImageRef[]>
  /** Read GenOffice static-fill metadata stored inside the PDF. */
  listStaticFormFills(path: string): Promise<StaticFormFillRecord[]>
  /** What the file's structure says about its pages (0-based): the ones that can
      hold next to no text and the ones with a form widget; null when the
      structure cannot be read that way */
  surveyPages(path: string): Promise<{ sparse: number[]; widgets: number[] } | null>
  /** Has this view's memory collected now; resolves when it is done (or could not be asked for) */
  collectGarbage(): Promise<void>
  /** System-OCR one rendered page image (PNG, base64); null when no engine is
      available on this platform, [] when recognition failed for this image */
  ocrPage(png: string): Promise<PdfOcrLine[] | null>
  /** Render one existing image object to PNG (base64) for move/resize ghost previews; null if it can't be matched */
  pageImagePng(request: {
    path: string
    pageIndex: number
    rect: [number, number, number, number]
    /** Upscale factor over the on-page size (default 1); use >1 when the pixels feed a
        pixel edit (crop/flip/…) so the baked result keeps print-quality resolution */
    scale?: number
  }): Promise<string | null>
  /** Live-preview render of a page region with the given images removed (base64 PNG);
      the renderer patches it over the raster so touched images vanish before save */
  pagePreviewPng(request: PagePreviewRequest): Promise<PagePreviewResult | null>
  savedStampPicture(request: SavedStampPictureRequest): Promise<SavedStampPicture | null>
  extractPages(request: ExtractPagesRequest): Promise<ExtractPagesResult>
  insertPdf(request: InsertPdfRequest): Promise<InsertPdfResult>
  insertBlankPage(request: InsertBlankPageRequest): Promise<InsertBlankPageResult>
  splitPdf(request: SplitPdfRequest): Promise<SplitPdfResult>
  mergePdf(request: MergePdfRequest): Promise<MergePdfResult>
  mergePages(request: MergePagesRequest): Promise<MergePagesResult>
  replacePages(request: ReplacePagesRequest): Promise<ReplacePagesResult>
  setPageSize(request: SetPageSizeRequest): Promise<SetPageSizeResult>
  splitPages(request: SplitPagesRequest): Promise<SplitPagesResult>
  cropPages(request: CropPagesRequest): Promise<CropPagesResult>
  /** Keeps the file as it is now, on disk, to be put back by `restoreFile` */
  snapshotFile(path: string): Promise<SnapshotFileResult>
  restoreFile(request: RestoreFileRequest): Promise<RestoreFileResult>
  /** Snapshots no Undo or Redo step can reach any more */
  dropSnapshots(snapshots: string[]): Promise<void>
  exportImages(request: ExportImagesRequest): Promise<ExportImagesResult>
  /** Convert the current PDF to Word / Excel / PowerPoint via the shell's local conversion flows */
  convertOffice(format: PdfConvertFormat): Promise<void>
  /** AI create_document: build a new standalone file in the default folder and open it in a new tab */
  createDocument(request: CreateDocumentRequest): Promise<CreateDocumentResult>
  /** Web image search for AI tools (app-wide ai:image-search handler) */
  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResponse>
  /** Download an image URL in the main process (SSRF-guarded, avoids CORS); null on failure */
  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>
  /** AI image generation via Genspark (gsk); returns a downloadable URL or an error message */
  generateImage(op: { prompt: string; aspectRatio?: string }): Promise<{
    url?: string
    error?: string
  }>
  /** Read and verify the digital (certificate) signatures embedded in a granted PDF */
  listDigitalSignatures(path: string): Promise<PdfSignatureInfo[]>
  /** Open the OS file picker for a PKCS#12 certificate (.p12/.pfx); the file is referenced by the returned opaque id */
  pickCertificate(): Promise<{ certId: string; fileName: string } | null>
  /** Decrypt the picked certificate with its password and describe the signer (nothing is signed) */
  /** Signing identities in the OS certificate store (NSS on Linux, personal store on Windows, keychain on macOS) */
  listSystemCertificates(storePassword?: string): Promise<ListSystemCertificatesResult>
  /** Forget a certificate id and any key material the main process still holds for it */
  releaseCertificate(certId: string): void
  inspectCertificate(
    certId: string,
    password: string,
    storePassword?: string,
  ): Promise<InspectCertificateResult>
  /** Sign the granted PDF with the picked certificate; asks for a destination, never modifies the source, and re-points this view at the signed copy */
  signWithCertificate(request: SignWithCertificateRequest): Promise<SignWithCertificateResult>
  /** Saved signatures reusable across documents (persisted in userData), newest first */
  listSavedSignatures(): Promise<SavedSignature[]>
  /** Persist a signature for reuse; returns the updated list (capped, deduplicated) */
  addSavedSignature(data: SignatureData): Promise<SavedSignature[]>
  /** Delete one saved signature by id; returns the updated list */
  removeSavedSignature(id: string): Promise<SavedSignature[]>
  /** Settings → General user name (the OS account name when unset), used as the default author of new note comments */
  getUsername(): Promise<string>
  onUsernameChanged(handler: (name: string) => void): () => void
  /** Settings → General default zoom, applied to files without a remembered reading position */
  getDefaultZoom(): Promise<PdfDefaultZoom>
  /** Mirror unsaved-changes state to the main process; drives the save prompt before closing a tab/window */
  setDirty(dirty: boolean): void
  /** Main process asks for a save (close prompt, menu Save, export flows) and waits for sendCloseSaveResult.
   *  flushAll: success must mean everything on screen is in the file, including the form field whose card is open */
  onCloseSaveRequest(handler: (opts: { flushAll: boolean }) => void): () => void
  sendCloseSaveResult(ok: boolean): void
  /** Shell menu Save As → renderer writes pending edits to targetPath only (original untouched) and replies via sendSaveAsResult */
  onSaveAsRequest(handler: (targetPath: string) => void): () => void
  sendSaveAsResult(ok: boolean): void
  /** True while the shell's Save As flow (dialog included) is open — the renderer pauses autosave, since the dialog's window blur would otherwise trigger a save into the original */
  onSaveAsFlow(handler: (inFlight: boolean) => void): () => void
  /** Shell menu Print → renderer runs its print flow (save, rasterize, system dialog) */
  onPrintRequest(handler: () => void): () => void
  /** print this window's print stylesheet output on a named printer ('' = OS default)
   *  without the system dialog; ok=false without error = canceled */
  print(job: PrintJobOptions): Promise<{ ok: boolean; error?: string }>
  /** macOS CUPS route: spool the flushed file itself through lp — the vector
   *  original reaches the driver untouched (no rasterization pass). pages are
   *  1-based file pages; undefined = the whole document. ok=false without
   *  error = canceled (never happens on this route; both sides report). */
  printFile(
    job: PrintJobOptions & { path: string; pages?: number[] },
  ): Promise<{ ok: boolean; error?: string }>
  /** macOS CUPS route for a page layout: main lays the sheets out (vector) and
   *  spools them through lp */
  printImposed(job: PrintJobOptions & ImposePrintRequest): Promise<{ ok: boolean; error?: string }>
  /** The laid-out sheets as a PDF the view may read (a per-view temp file), for the
   *  raster print route */
  imposePrint(
    request: ImposePrintRequest,
  ): Promise<{ ok: true; path: string } | { ok: false; error: string }>
  /** The view is done with a file `imposePrint` wrote for it: it is removed */
  releasePrintSheets(path: string): Promise<void>
  /** The laid-out sheets saved as a new PDF in the default save folder, then opened */
  saveImposedPdf(
    request: ImposePrintRequest & { suggestedName: string },
  ): Promise<{ ok: true; savedPath: string } | { ok: false; error: string }>
  /** the papers a queue offers and its default paper, for Page Setup ('' = the system's
   *  default printer, '*' = any printer: the standard papers) */
  paperSizes(queue: string): Promise<{ sizes: PaperSize[]; defaultName?: string }>
  /** whether a queue prints two-sided by itself ('' = the system's default printer);
   *  null where it cannot be told (other platforms, no driver data) */
  printerDuplex(queue: string): Promise<boolean | null>
  /** installed printers for the in-app print dialog */
  listPrinters(): Promise<PrinterInfo[]>
  /** the driver option groups a queue advertises (quality, color, media type),
   *  for the print dialog's driver-options dropdowns; empty when none */
  printerOptions(queue: string): Promise<PrinterOption[]>
  /** The file was renamed or moved from the shell (home Folders / Files pane); the viewer follows the new path */
  onFileRenamed(handler: (newPath: string) => void): () => void
  getLanguage(): Promise<Lang>
  onLanguageChanged(handler: (lang: Lang) => void): () => void
  getTheme(): Promise<UiTheme>
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  /** AI panel text size + chat-input spellcheck (Settings → General in the shell) */
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void
  /** press on the shell chrome (tab strip is a sibling WebContentsView whose
   *  clicks produce no DOM event here) — dismiss open popovers */
  onChromePressed(handler: () => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  /** ai-settings.json was rewritten by any renderer; re-read it */
  onAiSettingsChanged(handler: () => void): () => void
  /** shell only: switch to Home and open Settings › AI Model (rejects in standalone) */
  openAiModelSettings(): Promise<void>
  /** shell only: switch to Home and open Settings › Integrations (the skills list) */
  openSkillsSettings(): Promise<void>
  /** the skills the user installed into GenOffice */
  skillsList(): Promise<UserSkillEntry[]>
  /** one installed skill's body, by name */
  skillText(name: string): Promise<string>
  /** Genspark login state (gsk); gates the cloud-only generate_image tool */
  gskStatus(): Promise<{ loggedIn: boolean }>
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
}
