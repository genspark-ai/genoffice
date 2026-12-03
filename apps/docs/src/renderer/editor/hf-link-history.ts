/**
 * A change Edit > Links made to a header or footer is kept with the strip, in app state.
 * This puts it into the undo history as its own step, so Undo takes it back like a change
 * to a link of the document's text.
 */
import type { Editor } from '@tiptap/core'
import type { HeaderFooter } from '@genoffice/docx-engine'
import type { Node as PMNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { Step, StepResult } from '@tiptap/pm/transform'
import {
  hfFieldLinkRows,
  withHfFieldLink,
  type HfFieldLinkRow,
  type HfSectionState,
} from '../hf-sections'
import { TRACK_IGNORE } from './revisions'

type FieldLook = Pick<HfFieldLinkRow, 'instr' | 'locked'>

/** a change to one link field: what it showed and what it shows after; null where it is broken */
export interface HfFieldChange {
  row: Pick<HfFieldLinkRow, 'si' | 'kind' | 'variant' | 'index'>
  was: FieldLook | null
  becomes: FieldLook | null
}

/** the pending content of one strip (HfSectionState.edits) before and after a change */
export interface HfEditSwap {
  key: string
  from: HeaderFooter | undefined
  to: HeaderFooter | undefined
  /** the change itself, for a strip a save has written since */
  field?: HfFieldChange
  /** the parts the file held when the change was made (HfSectionState.parsed): what `from` and `to` were read from */
  era?: object | null
}

export class HfEditStep extends Step {
  constructor(readonly swaps: readonly HfEditSwap[]) {
    super()
  }

  // a new document object over the same content: the change counts as an edit
  apply(doc: PMNode): StepResult {
    return StepResult.ok(doc.type.create(doc.attrs, doc.content, doc.marks))
  }

  invert(): Step {
    return new HfEditStep(
      this.swaps.map(({ field, ...swap }) => ({
        ...swap,
        from: swap.to,
        to: swap.from,
        ...(field ? { field: { row: field.row, was: field.becomes, becomes: field.was } } : {}),
      })),
    )
  }

  map(): Step {
    return this
  }

  toJSON(): { stepType: string } {
    return { stepType: 'hfEdit' }
  }
}

const RECORDING = 'hfEditRecording'

/** the strips whose pending content differs between two maps */
export function hfEditSwaps(
  before: Readonly<Record<string, HeaderFooter>>,
  after: Readonly<Record<string, HeaderFooter>>,
  made: Pick<HfEditSwap, 'field' | 'era'> = {},
): HfEditSwap[] {
  return [...new Set([...Object.keys(before), ...Object.keys(after)])]
    .filter((key) => before[key] !== after[key])
    .map((key) => ({ key, from: before[key], to: after[key], ...made }))
}

/** `joinPrevious`: the change belongs to the action that made the last history entry */
export function recordHfEdit(editor: Editor, swaps: HfEditSwap[], joinPrevious: boolean): void {
  if (swaps.length === 0) return
  const tr = editor.state.tr
    .step(new HfEditStep(swaps))
    .setMeta(RECORDING, true)
    .setMeta(TRACK_IGNORE, true)
  if (joinPrevious) tr.setMeta('appendedTransaction', editor.state.tr)
  editor.view.dispatch(tr)
}

/** what an undo or redo transaction asks the strips to take, in order */
export function replayedHfEdits(tr: Transaction): HfEditSwap[] {
  if (tr.getMeta(RECORDING)) return []
  return tr.steps.flatMap((step) => (step instanceof HfEditStep ? step.swaps : []))
}

/**
 * The pending map with the swaps put in. A swap stands for the strip as the file had it
 * when the change was made: once a save has written the strips, a change to a link field
 * is made again on the field as the file now has it, when that is the field the step left
 * (a broken link is not made again, and a picture's link is left). A strip that changed
 * since the step was made (typed into, a picture moved) keeps what it has.
 */
export function replayHfEditSwaps(
  state: HfSectionState,
  swaps: readonly HfEditSwap[],
): Record<string, HeaderFooter> {
  let edits = { ...state.edits }
  for (const { key, from, to, field, era } of swaps) {
    if ((era === undefined || era === (state.parsed ?? null)) && edits[key] === from) {
      if (to === undefined) delete edits[key]
      else edits[key] = to
      continue
    }
    if (!field?.was) continue
    const now = { ...state, edits }
    const { row, was, becomes } = field
    const stands = hfFieldLinkRows(now).find(
      (r) =>
        r.si === row.si &&
        r.kind === row.kind &&
        r.variant === row.variant &&
        r.index === row.index,
    )
    if (stands?.instr !== was.instr || stands.locked !== was.locked) continue
    edits = withHfFieldLink(now, row, becomes ?? { broken: true })?.edits ?? edits
  }
  return edits
}
