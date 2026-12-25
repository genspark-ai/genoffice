import type { LocalMarkup } from './annotations'
import type { LocalDrawing } from './DrawLayer'
import type { LocalImageEdit } from './ImageEditLayer'
import type { SavedNoteAnnot } from './note-threads'
import type { SavedShapeAnnot } from './shape-hit'
import type { HeaderFooterConfig, WatermarkConfig } from './stamps'
import type { LocalTextEdit, LocalTextInsert } from './text-edit-preview'
import type {
  BlankPageInput,
  FormFieldInput,
  FormWidgetEditInput,
  FormValueInput,
  MarkupType,
  MetadataInput,
  OutlineEntryInput,
  PageImageRef,
} from '../shared/ipc'
import type { StampMove } from './saved-stamp'

/** Shared pdf.js subtype mapping for saved markups and their comments. */
export { PDFJS_MARKUP_TYPE_BY_ANNOT as MARKUP_TYPE_BY_ANNOT } from './note-threads'

export const rectsNear = (a: readonly number[], b: readonly number[], tolerance = 2): boolean =>
  a.length === 4 &&
  b.length === 4 &&
  a.every((value, index) => Math.abs(value - b[index]!) <= tolerance)

/** Full snapshot of unsaved edits (for undo/redo; data is small, whole-copy replace is safest) */
/** Watermark/header-footer are kept as config and rendered in final page order only at save time, so page numbers survive reorders/deletions */
export interface StampConfig {
  wm: WatermarkConfig | null
  hf: HeaderFooterConfig | null
}

/** A markup annotation already saved in the file (read via pdf.js getAnnotations) */
export interface SavedMarkupAnnot {
  pageIndex: number
  /** PDF object number (pdf.js id "123R" → 123) */
  objNum: number
  type: MarkupType
  quads: number[][]
  rect: [number, number, number, number]
}

export type SavedAnnot = SavedMarkupAnnot | SavedNoteAnnot | SavedShapeAnnot

/** Pending deletion of a saved markup, note or drawn shape annotation */
export interface LocalAnnotDelete {
  id: string
  annot: SavedAnnot
}

/** Pending in-place content edit of a note comment saved in the file.
    `annot.contents` stays the on-disk text — the save path matches by it. */
export interface LocalNoteEdit {
  id: string
  annot: SavedNoteAnnot
  contents: string
}

/** A form field authored in Form Design, pending until saved */
export interface LocalFormField {
  id: string
  input: FormFieldInput
}

/** A blank page added in the session, pending until saved; `input.pageIndex` is its virtual original index */
export interface LocalBlankPage {
  id: string
  input: BlankPageInput
}

export interface EditSnapshot {
  markups: LocalMarkup[]
  annotDeletes: LocalAnnotDelete[]
  noteEdits: LocalNoteEdit[]
  drawings: LocalDrawing[]
  textEdits: LocalTextEdit[]
  textInserts: LocalTextInsert[]
  imageEdits: LocalImageEdit[]
  stampCfg: StampConfig | null
  formEdits: Map<string, FormValueInput>
  formFields: LocalFormField[]
  /** widget id → pending design-time edit of an existing widget */
  formWidgetEdits: Map<string, FormWidgetEditInput>
  blankPages: LocalBlankPage[]
  rotations: Map<number, number>
  deleted: Set<number>
  order: number[] | null
  metadata: MetadataInput | null
}

/** What a running save wrote, captured when the save starts. The post-save reload
    subtracts exactly this instead of wiping all edit state, so anything the user did
    while the write was in flight stays pending on the reloaded document. */
export interface SavedSnapshot {
  markupIds: Set<string>
  annotDeleteIds: Set<string>
  noteEditIds: Set<string>
  /** objNum → /Contents this save wrote via noteEdits. A re-edit of the same note made
      while the write was in flight still carries the pre-save on-disk text as its match
      key; the post-save subtraction retargets it to what the file now says. */
  noteEditWritten: Map<number, string>
  drawingIds: Set<string>
  /** Stamps of the file this save moved: a delete queued meanwhile still names the old rect */
  stampMoves: StampMove[]
  textEditIds: Set<string>
  textInsertIds: Set<string>
  imageEditIds: Set<string>
  stampCfg: StampConfig | null
  formEdits: Map<string, FormValueInput>
  formFieldIds: Set<string>
  formWidgetEdits: Map<string, FormWidgetEditInput>
  blankPageIds: Set<string>
  rotations: Map<number, number>
  metadata: MetadataInput | null
  /** The edited bookmark tree this save wrote (same object the pending edit holds), or null */
  outline: OutlineEntryInput[] | null
  /** Old original page index → its index in the saved file (saved deletions/reorder applied) */
  pageMap: Map<number, number>
}

/** Selected annotation with the anchor of its floating delete popup; a stamp click selects the whole watermark/header-footer set */
export type AnnotSelection =
  | {
      kind: 'markup' | 'drawing' | 'textEdit' | 'textInsert' | 'imageEdit'
      id: string
      x: number
      y: number
    }
  | { kind: 'savedMarkup'; annot: SavedMarkupAnnot; x: number; y: number }
  | { kind: 'savedShape'; annot: SavedShapeAnnot; x: number; y: number }
  | { kind: 'pageImage'; ref: PageImageRef; x: number; y: number }
  | { kind: 'stamp'; x: number; y: number }
