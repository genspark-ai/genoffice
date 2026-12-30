import type { Dispatch, RefObject, SetStateAction } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { RibbonCollapse } from '@genoffice/ui'
import type {
  FormWidgetEditInput,
  MarkupType,
  PageImageRef,
  PdfConvertFormat,
  PdfSignatureInfo,
  StaticFormFillRecord,
  TextInsertInput,
} from '../../shared/ipc'
import type { AiRegion } from '../ai/region'
import type { DrawTool } from '../DrawLayer'
import type { DrawRgb } from '../draw-prefs'
import type { EditSnapshot, LocalFormField } from '../edit-state'
import type { FormDesignTool } from '../FormDesignLayer'
import type { FormWidget } from '../form-catalog'
import type { StringKey, TFunc } from '../i18n/locale'
import type { OutlineNode } from '../OutlinePanel'
import type { RedactPattern } from '../redact-patterns'
import type { LocalRedaction } from '../RedactionLayer'
import type { SignatureData } from '../SignatureDialog'
import type { StaticFormFillKind } from '../static-form-fill'
import type { TextDraft } from '../text-edit-preview'
import type { usePrintJob } from '../usePrintJob'
import type { FitMode } from '../view-config'

/**
 * Annotate ▸ drawing tools. `docs`: the command Docs also has, wearing Docs'
 * drawing (Draw ▸ Pen / Eraser, Insert ▸ New Comment for a sticky note);
 * `glyph`: PDF's own (big buttons never wear a Fluent icon, PF-8).
 */
export const DRAW_TOOLS = [
  { tool: 'ink' as const, docs: 'drawPen' as const, key: 'drawInk' as const },
  { tool: 'eraser' as const, docs: 'drawEraser' as const, key: 'drawEraser' as const },
  { tool: 'measure' as const, glyph: 'measure' as const, key: 'drawMeasure' as const },
  { tool: 'rect' as const, glyph: 'rect' as const, key: 'drawRect' as const },
  { tool: 'ellipse' as const, glyph: 'ellipse' as const, key: 'drawEllipse' as const },
  { tool: 'arrow' as const, glyph: 'arrow' as const, key: 'drawArrow' as const },
  { tool: 'polygon' as const, glyph: 'polygon' as const, key: 'drawPolygon' as const },
  { tool: 'caret' as const, glyph: 'caret' as const, key: 'drawCaret' as const },
  { tool: 'note' as const, docs: 'comment' as const, key: 'drawNote' as const },
]

// ── ribbon tabs (docs-style tab strip over a fixed 80px band) ──
export const RIBBON_TABS = [
  { id: 'home', labelKey: 'ribbonTabHome' },
  { id: 'annotate', labelKey: 'ribbonTabAnnotate' },
  { id: 'edit', labelKey: 'ribbonTabEdit' },
  { id: 'page', labelKey: 'ribbonTabPage' },
  { id: 'view', labelKey: 'ribbonTabView' },
] as const
export type RibbonTab = (typeof RIBBON_TABS)[number]['id'] | 'fillForm' | 'formDesign'

export type Arrange =
  | 'left'
  | 'right'
  | 'top'
  | 'bottom'
  | 'centerH'
  | 'centerV'
  | 'distributeH'
  | 'distributeV'
  | 'sameWidth'
  | 'sameHeight'
  | 'sameSize'

export const REDACT_PATTERN_LABELS: Record<RedactPattern, StringKey> = {
  phone: 'redactPatternPhone',
  email: 'redactPatternEmail',
  'credit-card': 'redactPatternCreditCard',
  ssn: 'redactPatternSsn',
  date: 'redactPatternDate',
  iban: 'redactPatternIban',
}

/**
 * What the ribbon and the status bar read from App: its state, setters and
 * handlers, passed through unchanged.
 */
export interface PdfRibbonHost {
  activeFormIndex: number
  activeFormWidget: FormWidget | null
  aiCollapsed: boolean
  aiRegionMode: boolean
  aiSelection: { page: number; lastPage: number; text: string; region?: AiRegion } | null
  aiSidebarEnabled: boolean
  applyMarkup: (type: MarkupType) => void
  applyScale: (next: number, mode: FitMode) => void
  arrangeItems: [Arrange, string, number][]
  arrangeOpen: boolean
  arrangeSelected: (how: Arrange) => void
  arrangeWrapRef: RefObject<HTMLDivElement | null>
  closeSearch: () => void
  collapse: RibbonCollapse
  colorOpen: boolean
  commitPageInput: () => void
  completeForm: () => void
  convertBusy: boolean
  convertOpen: boolean
  convertTo: (format: PdfConvertFormat) => Promise<void>
  convertWrapRef: RefObject<HTMLDivElement | null>
  curOrigIdx: number
  currentPage: number
  deletePage: (origIdx: number) => void
  deleteSelectedFormFields: () => void
  detectFields: () => Promise<void>
  detectingFields: boolean
  digitalSignatures: PdfSignatureInfo[]
  dirty: boolean
  doc: PDFDocumentProxy | null
  drawColor: DrawRgb
  drawColorWrapRef: RefObject<HTMLDivElement | null>
  drawTool: DrawTool | null
  drawWidth: number
  drawWidthWrapRef: RefObject<HTMLDivElement | null>
  editImageMode: boolean
  editTextMode: boolean
  exportImages: (allPages: boolean, format?: 'png' | 'jpg') => Promise<void | undefined>
  exporting: 'png' | 'jpg' | null
  firstSignatureWidget: FormWidget | null
  fitModeRef: RefObject<FitMode>
  formDesignKeepTool: boolean
  formDesignPreview: boolean
  formDesignTool: FormDesignTool | null
  formFields: LocalFormField[]
  formHasXfa: boolean
  formWidgetEdits: Map<string, FormWidgetEditInput>
  formWidgetSigned: (widget: FormWidget) => boolean
  formWidgets: FormWidget[]
  handTool: boolean
  hasFillableForm: boolean
  highlightColor: [number, number, number]
  highlightColorOpen: boolean
  highlightWrapRef: RefObject<HTMLDivElement | null>
  imagePick: {
    kind: 'image'
    image: string
    width: number
    height: number
    sealWidthMm?: number
  } | null
  insertBlankPage: (
    afterOrigIdx: number | null,
  ) => { ok: true; pageIndex: number } | { ok: false; error: string }
  insertPdf: (afterOrigIdx: number) => Promise<void | undefined>
  keepMeasureRecalibrateRef: RefObject<boolean>
  measureRecalibrateRef: RefObject<boolean>
  mergePdf: () => Promise<void | undefined>
  nightMode: boolean
  ocrRunning: boolean
  openCertSignDialog: () => void
  openExtractDlg: () => void
  openMergePagesDlg: () => void
  openPageCrop: (origIdx: number) => Promise<void>
  openReplaceDlg: () => void
  openSearch: () => void
  openSignatureDialog: (target: FormWidget | null, seal?: boolean) => void
  openSplitDlg: () => void
  outline: OutlineNode[] | null
  pageCount: number
  pageInput: string
  pendingSign: SignatureData | null
  pendingStaticFill: StaticFormFillKind | null
  pendingTextInsert: Omit<TextInsertInput, 'pageIndex' | 'origin'> | null
  pickInsertImage: () => void
  print: ReturnType<typeof usePrintJob>
  protectionEditable: boolean
  readOnly: boolean
  recomputeFit: () => number | null
  redactFindOpen: boolean
  redactFindWrapRef: RefObject<HTMLDivElement | null>
  redactionCopyInFlight: boolean
  redactions: LocalRedaction[]
  redo: () => undefined
  redoStack: EditSnapshot[]
  reduceFileSize: () => Promise<void>
  requestRedactionSaveAs: () => void
  reversePages: () => void
  ribbonTab: RibbonTab
  rotateAllPages: (dir: 90 | -90) => string | null
  rotatePage: (origIdx: number, dir: 90 | -90) => string | null
  runAiPreset: (text: string) => void
  runRedactFind: (patterns: readonly RedactPattern[]) => void
  save: (autosave?: boolean, flushAll?: boolean) => Promise<boolean>
  saveByUser: () => void
  saveError: string
  saveState: 'error' | 'idle' | 'saving' | 'saved'
  scale: number
  searchOpen: boolean
  selectedFormFieldIds: string[]
  setAiCollapsed: Dispatch<SetStateAction<boolean>>
  setAiRegionMode: Dispatch<SetStateAction<boolean>>
  setArrangeOpen: Dispatch<SetStateAction<boolean>>
  setBatesDlg: Dispatch<SetStateAction<boolean>>
  setColorOpen: Dispatch<SetStateAction<boolean>>
  setConvertOpen: Dispatch<SetStateAction<boolean>>
  setDrawColor: Dispatch<SetStateAction<DrawRgb>>
  setDrawTool: Dispatch<SetStateAction<DrawTool | null>>
  setDrawWidth: Dispatch<SetStateAction<number>>
  setEditImageMode: Dispatch<SetStateAction<boolean>>
  setEditTextMode: Dispatch<SetStateAction<boolean>>
  setFormDesignKeepTool: Dispatch<SetStateAction<boolean>>
  setFormDesignPreview: Dispatch<SetStateAction<boolean>>
  setFormDesignTool: Dispatch<SetStateAction<FormDesignTool | null>>
  setFreshFormFieldId: Dispatch<SetStateAction<string | null>>
  setHandTool: Dispatch<SetStateAction<boolean>>
  setHighlightColor: Dispatch<SetStateAction<[number, number, number]>>
  setHighlightColorOpen: Dispatch<SetStateAction<boolean>>
  setImagePick: Dispatch<
    SetStateAction<{
      kind: 'image'
      image: string
      width: number
      height: number
      sealWidthMm?: number
    } | null>
  >
  setPageInput: Dispatch<SetStateAction<string>>
  setPageSizeDlg: Dispatch<SetStateAction<boolean>>
  setPendingSign: Dispatch<SetStateAction<SignatureData | null>>
  setPendingStaticFill: Dispatch<SetStateAction<StaticFormFillKind | null>>
  setPendingTextInsert: Dispatch<
    SetStateAction<Omit<TextInsertInput, 'pageIndex' | 'origin'> | null>
  >
  setPropsDlg: Dispatch<SetStateAction<boolean>>
  setProtectionDlg: Dispatch<SetStateAction<boolean>>
  setRedactFindOpen: Dispatch<SetStateAction<boolean>>
  setRedactions: Dispatch<SetStateAction<LocalRedaction[]>>
  setRibbonTab: Dispatch<SetStateAction<RibbonTab>>
  setSelectedFormFieldId: (id: string | null) => void
  setSidebar: Dispatch<
    SetStateAction<'thumbs' | 'outline' | 'comments' | 'compare' | 'attachments' | null>
  >
  setSignatureTarget: Dispatch<SetStateAction<FormWidget | null>>
  setSignaturesDlg: Dispatch<SetStateAction<boolean>>
  setSplitPagesDlg: Dispatch<SetStateAction<boolean>>
  setSpread: Dispatch<SetStateAction<2 | 1>>
  setStampDlg: Dispatch<SetStateAction<boolean>>
  setStaticText: Dispatch<SetStateAction<string>>
  setStaticTextDialog: Dispatch<SetStateAction<boolean>>
  setStaticTextEditTarget: Dispatch<
    SetStateAction<
      | { kind: 'saved'; ref: PageImageRef; record: StaticFormFillRecord }
      | { kind: 'pending'; editId: string; record: StaticFormFillRecord }
      | null
    >
  >
  setStaticTextPurpose: Dispatch<SetStateAction<'form' | 'insert'>>
  setTextDraft: Dispatch<SetStateAction<TextDraft | null>>
  setTextInsertEditId: Dispatch<SetStateAction<string | null>>
  setWidthOpen: Dispatch<SetStateAction<boolean>>
  sidebar: 'thumbs' | 'outline' | 'comments' | 'compare' | 'attachments' | null
  spread: 2 | 1
  startFormDesignTool: (kind: FormDesignTool) => void
  startOcrPass: (pending: number[] | null, doneBefore?: number, manualLimit?: number) => void
  startStaticFormMark: (kind: 'check' | 'cross') => void
  status: 'loading' | 'error' | 'empty' | 'password' | 'ready'
  stepFormWidget: (direction: 1 | -1) => void
  t: TFunc
  toggleNightMode: () => void
  undo: () => undefined
  undoStack: EditSnapshot[]
  widthOpen: boolean
  written: { undo: number; redo: number }
  zoomIn: () => void
  zoomOut: () => void
}
