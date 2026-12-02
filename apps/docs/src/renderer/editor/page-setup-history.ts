import type { Editor } from '@tiptap/core'
import type { Node as PMNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { Step, StepResult } from '@tiptap/pm/transform'
import type {
  KinsokuCustom,
  NoteProps,
  PageNumberChapter,
  PictureWatermarkSpec,
  SectionInfo,
  SectionSettings,
  Watermark,
  WatermarkSpec,
} from '@genoffice/docx-engine'
import type { SpacingControl } from './cjk-punct-shrink'
import type { HyphenationSettings } from './hyphenation'
import { TRACK_IGNORE } from './revisions'

type NoteKind = 'footnote' | 'endnote'
export type NotePropsByKind = Record<NoteKind, NoteProps>

/**
 * Page setup lives in app state, not in the editor document. A change to it
 * enters the editor's undo history as a step that leaves the content alone and
 * carries what to put back, so Undo and Redo replay it in order with text edits.
 */
export interface PageSetupState {
  /** the last section's settings, as the save writes them */
  section: SectionSettings | null
  sections: SectionInfo[]
  trailingStartType: SectionInfo['startType'] | null
  mirrorMargins: boolean
  gutterAtTop: boolean
  titlePg: boolean
  evenOddHf: boolean
  /** the document-wide note properties in effect: settings.xml under this session's edit */
  notes: NotePropsByKind
  /** the note properties in effect in each section */
  sectionNotes: NotePropsByKind[]
  autoHyphenation: boolean
  hyphenation: HyphenationSettings
  pageColor: string | null
  watermark: WatermarkState
  typography: Typography
}

export interface WatermarkState {
  text: string | null
  style: Omit<WatermarkSpec, 'text'> | null
  picture: PictureWatermarkSpec | null
  /** false: the watermark is the file's own, which the save leaves alone */
  dirty: boolean
}

export interface WatermarkSide {
  state: WatermarkState
  /** the reading of the file `state` was held on */
  parsed?: object
  /** the file's own watermark said in full, for when a save has since written another */
  stated?: Promise<Watermark | null>
}

/** a watermark the save is to write (null: none) */
export function watermarkStateOf(spec: Watermark | null): WatermarkState {
  const wm = typeof spec === 'string' ? { text: spec } : spec
  if (wm && 'image' in wm) return { text: null, style: null, picture: wm, dirty: true }
  if (!wm) return { text: null, style: null, picture: null, dirty: true }
  const { text, ...style } = wm
  return { text, style: Object.keys(style).length > 0 ? style : null, picture: null, dirty: true }
}

/** the document-wide East Asian line rules in effect */
export interface Typography {
  spacingControl: SpacingControl
  strictKinsoku: boolean
  kinsokuCustom: KinsokuCustom | null
}

export interface PageNumberPatch {
  fmt?: string
  start?: number
  chapter: PageNumberChapter | null
}

type SettingsPatch = Partial<SectionSettings>

export interface SectionPatch {
  settings?: SettingsPatch
  startType?: SectionInfo['startType']
  titlePg?: boolean
  pgNum?: PageNumberPatch
  /** a section behind an unsaved break: the sectPr its break paragraph holds */
  sectPrXml?: string
}

/** an unsaved section break the change made: redoing it models the break's section again */
export interface MadeBreak {
  /** where the section the break closes stands in the list */
  index: number
  sectPrXml: string
  lastBlockIndex: number
}

/** the values one side of a change holds, only where the two sides differ */
export interface PageSetupPatch {
  section?: SettingsPatch
  /** by the section's place in the list that holds `madeBreak`'s section */
  sections?: Record<number, SectionPatch>
  /** redo side only; undoing takes the break paragraph out, and its section follows it */
  madeBreak?: MadeBreak
  trailingStartType?: SectionInfo['startType'] | null
  mirrorMargins?: boolean
  gutterAtTop?: boolean
  titlePg?: boolean
  evenOddHf?: boolean
  notes?: Partial<NotePropsByKind>
  autoHyphenation?: boolean
  hyphenation?: Partial<HyphenationSettings>
  pageColor?: string | null
  watermark?: WatermarkSide
  typography?: Partial<Typography>
}

const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b)

// absent settings the save reads as "what the file has": a save may have come
// in between, so putting one back has to say the value
const WRITTEN_WHEN_ABSENT: Record<string, unknown> = { gutter: 0, colEqualWidth: true }

function settingsDiff(
  before: SectionSettings,
  after: SectionSettings,
): [SettingsPatch, SettingsPatch] | null {
  const undo: Record<string, unknown> = {}
  const redo: Record<string, unknown> = {}
  const a = before as unknown as Record<string, unknown>
  const b = after as unknown as Record<string, unknown>
  for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
    if (same(a[key], b[key])) continue
    undo[key] = a[key] ?? WRITTEN_WHEN_ABSENT[key]
    redo[key] = b[key] ?? WRITTEN_WHEN_ABSENT[key]
  }
  return Object.keys(undo).length > 0 ? [undo as SettingsPatch, redo as SettingsPatch] : null
}

const SCALARS = [
  'trailingStartType',
  'mirrorMargins',
  'gutterAtTop',
  'titlePg',
  'evenOddHf',
  'autoHyphenation',
  'pageColor',
] as const

const NOTE_KINDS = ['footnote', 'endnote'] as const
const NOTE_FIELDS = ['pos', 'numFmt', 'numStart', 'numRestart'] as const
const NOTE_DEFAULTS: Record<NoteKind, Required<NoteProps>> = {
  footnote: { pos: 'pageBottom', numFmt: 'decimal', numStart: 1, numRestart: 'continuous' },
  endnote: { pos: 'docEnd', numFmt: 'lowerRoman', numStart: 1, numRestart: 'continuous' },
}

// a note field the save is not told keeps what the file has, so a patch states
// every field its change touched, with the value in effect where none was set
function statedNoteProps(
  kind: NoteKind,
  fields: readonly (typeof NOTE_FIELDS)[number][],
  own: NoteProps | undefined,
  inEffect: NoteProps | undefined,
): NoteProps {
  return Object.fromEntries(
    fields.map((f) => [f, own?.[f] ?? inEffect?.[f] ?? NOTE_DEFAULTS[kind][f]]),
  )
}

function stateSectionNotes(
  undo: SettingsPatch,
  redo: SettingsPatch,
  before: NotePropsByKind | undefined,
  after: NotePropsByKind | undefined,
): void {
  for (const kind of NOTE_KINDS) {
    const key = `${kind}Pr` as const
    if (!(key in undo)) continue
    const fields = NOTE_FIELDS.filter(
      (f) => undo[key]?.[f] !== undefined || redo[key]?.[f] !== undefined,
    )
    undo[key] = statedNoteProps(kind, fields, undo[key], before?.[kind])
    redo[key] = statedNoteProps(kind, fields, redo[key], after?.[kind])
  }
}

const pgNumOf = (s: SectionInfo): PageNumberPatch => ({
  ...(s.pageNumberFmt !== undefined ? { fmt: s.pageNumberFmt } : {}),
  ...(s.pageNumberStart !== undefined ? { start: s.pageNumberStart } : {}),
  chapter: s.pageNumberChapter ?? null,
})

/**
 * What undoing and redoing a change put back; null when nothing changed, or
 * when sections were added or removed (their settings follow the break
 * paragraph in the document, not a patch by index). `made`: the command put
 * one unsaved break in, whose section stands there in `after`.
 */
export function pageSetupChange(
  before: PageSetupState,
  after: PageSetupState,
  made = -1,
): { undo: PageSetupPatch; redo: PageSetupPatch } | null {
  const added = after.sections.length - before.sections.length
  if (made >= 0 ? added !== 1 || !after.sections[made]?.pendingBreak : added !== 0) return null
  const undo: PageSetupPatch = {}
  const redo: PageSetupPatch = {}
  if (made >= 0) {
    const { sectPrXml, lastBlockIndex } = after.sections[made]!
    redo.madeBreak = { index: made, sectPrXml, lastBlockIndex }
  }
  if (before.section && after.section) {
    const diff = settingsDiff(before.section, after.section)
    if (diff) {
      ;[undo.section, redo.section] = diff
      stateSectionNotes(diff[0], diff[1], before.sectionNotes.at(-1), after.sectionNotes.at(-1))
    }
  }
  after.sections.forEach((now, i) => {
    // the break's section and the one after it are the two parts of one section of `before`
    const was = made >= 0 && i > made ? i - 1 : i
    const prev = before.sections[was]!
    const u: SectionPatch = {}
    const r: SectionPatch = {}
    const diff = prev.settings === now.settings ? null : settingsDiff(prev.settings, now.settings)
    if (diff) {
      ;[u.settings, r.settings] = diff
      stateSectionNotes(diff[0], diff[1], before.sectionNotes[was], after.sectionNotes[i])
    }
    if (prev.startType !== now.startType) {
      u.startType = prev.startType
      r.startType = now.startType
    }
    if (prev.titlePg !== now.titlePg) {
      u.titlePg = prev.titlePg
      r.titlePg = now.titlePg
    }
    if (!same(pgNumOf(prev), pgNumOf(now))) {
      u.pgNum = pgNumOf(prev)
      r.pgNum = pgNumOf(now)
    }
    if (prev.pendingBreak && now.pendingBreak && prev.sectPrXml !== now.sectPrXml) {
      u.sectPrXml = prev.sectPrXml
      r.sectPrXml = now.sectPrXml
    }
    // the break's own section leaves with the break: only redoing has values to give it
    if (i === made) for (const key of Object.keys(u)) delete u[key as keyof SectionPatch]
    if (Object.keys(r).length === 0) return
    if (Object.keys(u).length > 0) (undo.sections ??= {})[i] = u
    ;(redo.sections ??= {})[i] = r
  })
  for (const key of SCALARS) {
    if (before[key] === after[key]) continue
    Object.assign(undo, { [key]: before[key] })
    Object.assign(redo, { [key]: after[key] })
  }
  for (const kind of NOTE_KINDS) {
    const fields = NOTE_FIELDS.filter((f) => before.notes[kind][f] !== after.notes[kind][f])
    if (fields.length === 0) continue
    ;(undo.notes ??= {})[kind] = statedNoteProps(kind, fields, before.notes[kind], undefined)
    ;(redo.notes ??= {})[kind] = statedNoteProps(kind, fields, after.notes[kind], undefined)
  }
  for (const key of ['caps', 'limit', 'zoneTwips'] as const) {
    if (before.hyphenation[key] === after.hyphenation[key]) continue
    undo.hyphenation = { ...undo.hyphenation, [key]: before.hyphenation[key] }
    redo.hyphenation = { ...redo.hyphenation, [key]: after.hyphenation[key] }
  }
  if (!same(before.watermark, after.watermark)) {
    undo.watermark = { state: before.watermark }
    redo.watermark = { state: after.watermark }
  }
  for (const key of ['spacingControl', 'strictKinsoku', 'kinsokuCustom'] as const) {
    if (same(before.typography[key], after.typography[key])) continue
    undo.typography = { ...undo.typography, [key]: before.typography[key] }
    redo.typography = { ...redo.typography, [key]: after.typography[key] }
  }
  return Object.keys(undo).length > 0 || redo.madeBreak ? { undo, redo } : null
}

/** the list with the section of a break that is back in the document: the part of its owner up to the break */
function withMadeBreak(sections: SectionInfo[], made: MadeBreak): SectionInfo[] {
  const owner = sections[made.index]
  if (!owner) return sections
  const next = [...sections]
  next.splice(
    made.index,
    1,
    {
      ...owner,
      pendingBreak: true,
      sectPrXml: made.sectPrXml,
      lastBlockIndex: made.lastBlockIndex,
    },
    { ...owner, firstBlockIndex: made.lastBlockIndex + 1 },
  )
  return next
}

/** the section list with a patch's values put back; sections the patch names that are gone are skipped */
export function patchSections(all: SectionInfo[], patch: PageSetupPatch): SectionInfo[] {
  const sections = patch.madeBreak ? withMadeBreak(all, patch.madeBreak) : all
  const byIndex = patch.sections
  if (!byIndex) return sections
  return sections.map((s, i) => {
    const p = byIndex[i]
    if (!p) return s
    return {
      ...s,
      ...(p.settings && { settings: { ...s.settings, ...p.settings } }),
      ...(p.startType && { startType: p.startType }),
      ...(p.titlePg !== undefined && { titlePg: p.titlePg }),
      ...(p.pgNum && {
        pageNumberFmt: p.pgNum.fmt,
        pageNumberStart: p.pgNum.start,
        pageNumberChapter: p.pgNum.chapter ?? undefined,
      }),
      ...(p.sectPrXml !== undefined && s.pendingBreak && { sectPrXml: p.sectPrXml }),
    }
  })
}

export class PageSetupStep extends Step {
  constructor(
    /** what applying this step puts in place, and what undoing it puts back */
    readonly put: PageSetupPatch,
    readonly back: PageSetupPatch,
  ) {
    super()
  }

  // a new document object over the same content: the change counts as an edit
  // for everything that watches the document's identity (Repeat, a save in flight)
  apply(doc: PMNode): StepResult {
    return StepResult.ok(doc.type.create(doc.attrs, doc.content, doc.marks))
  }

  invert(): Step {
    return new PageSetupStep(this.back, this.put)
  }

  map(): Step {
    return this
  }

  toJSON(): { stepType: string } {
    return { stepType: 'pageSetup' }
  }
}

const RECORDING = 'pageSetupRecording'

/**
 * Puts a change that app state already holds into the undo history as its own
 * step. `joinPrevious`: the command also edited the document (a break
 * paragraph's sectPr), and the two undo together.
 */
export function recordPageSetupChange(
  editor: Editor,
  change: { undo: PageSetupPatch; redo: PageSetupPatch },
  joinPrevious: boolean,
): void {
  const tr = editor.state.tr
    .step(new PageSetupStep(change.redo, change.undo))
    .setMeta(RECORDING, true)
    .setMeta(TRACK_IGNORE, true)
  if (joinPrevious) tr.setMeta('appendedTransaction', editor.state.tr)
  editor.view.dispatch(tr)
}

/** the patches an undo or redo transaction asks app state to take, in order */
export function replayedPageSetup(tr: Transaction): PageSetupPatch[] {
  if (tr.getMeta(RECORDING)) return []
  return tr.steps.flatMap((step) => (step instanceof PageSetupStep ? [step.put] : []))
}
