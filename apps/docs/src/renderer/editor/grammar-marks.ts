/**
 * Grammar findings shown on the page as Word shows them: a blue double
 * underline. They are drawn with the CSS Custom Highlight API, so the page's
 * DOM is not touched: nothing reaches a saved file, the layout does not move
 * and Chromium keeps its spelling markers.
 */
import { Extension } from '@tiptap/core'
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { liveTextPieces, type GrammarFinding } from '../ai/grammar'
import { grammarHidden } from '../grammar-pref'
import { pageHighlight } from './page-highlight'

export interface GrammarMarksState {
  findings: readonly GrammarFinding[]
  hidden: boolean
  ignored: ReadonlySet<string>
}

type GrammarMeta =
  | { set: readonly GrammarFinding[]; ignored?: ReadonlySet<string> }
  | { remove: string; ignore?: boolean }
  | { hidden: boolean }
  | { resetIgnored: true }
  | { accept: string }

export const grammarKey = new PluginKey<GrammarMarksState>('grammarMarks')
export const GRAMMAR_HIGHLIGHT = 'docs-grammar'

/** the editors that hold findings: the body, an open header or footer, the text boxes */
const holders = new Set<Editor>()
/** Hide Grammar Errors as the window has it now; an editor made later starts from it */
let hiddenNow: boolean | null = null

const quoteAt = (doc: PmNode, from: number, to: number) =>
  liveTextPieces(doc, from, to)
    .map((p) => p.text)
    .join('')

const blockText = (block: PmNode) => block.textBetween(0, block.content.size, undefined, '￼')

/** an edited paragraph loses its marks; accepting one suggestion keeps the paragraph's other marks that still read the same */
function carryFindings(
  findings: readonly GrammarFinding[],
  tr: Transaction,
  oldDoc: PmNode,
  accepted: string | null,
): GrammarFinding[] {
  const out: GrammarFinding[] = []
  for (const finding of findings) {
    if (finding.id === accepted) continue
    const from = tr.mapping.map(finding.from, 1)
    const to = tr.mapping.map(finding.to, -1)
    if (from >= to) continue
    const before = oldDoc.resolve(finding.from).parent
    const after = tr.doc.resolve(from).parent
    const same =
      before === after ||
      (accepted !== null
        ? quoteAt(tr.doc, from, to) === finding.quote
        : blockText(before) === blockText(after))
    if (same)
      out.push(from === finding.from && to === finding.to ? finding : { ...finding, from, to })
  }
  return out
}

function metaOf(tr: Transaction): GrammarMeta | undefined {
  const own = tr.getMeta(grammarKey) as GrammarMeta | undefined
  if (own) return own
  // Track Changes rewrites an accepted suggestion in a follow-up transaction
  const source = tr.getMeta('appendedTransaction') as Transaction | undefined
  const inherited = source?.getMeta(grammarKey) as GrammarMeta | undefined
  return inherited && 'accept' in inherited ? inherited : undefined
}

function apply(tr: Transaction, prev: GrammarMarksState, oldState: EditorState): GrammarMarksState {
  const meta = metaOf(tr)
  let next = prev
  if (tr.docChanged && prev.findings.length > 0) {
    const accepted = meta && 'accept' in meta ? meta.accept : null
    next = { ...next, findings: carryFindings(prev.findings, tr, oldState.doc, accepted) }
  }
  if (!meta) return next
  if ('set' in meta)
    return {
      ...next,
      // the document may have moved on while the model was answering
      findings: meta.set.filter(
        (f) => f.to <= tr.doc.content.size && quoteAt(tr.doc, f.from, f.to) === f.quote,
      ),
      ignored: meta.ignored ?? next.ignored,
    }
  if ('remove' in meta) {
    const gone = next.findings.find((f) => f.id === meta.remove)
    if (!gone) return next
    return {
      ...next,
      findings: next.findings.filter((f) => f !== gone),
      ignored: meta.ignore ? new Set([...next.ignored, gone.key]) : next.ignored,
    }
  }
  if ('hidden' in meta) return { ...next, hidden: meta.hidden }
  if ('resetIgnored' in meta) return { ...next, ignored: new Set() }
  return next
}

interface DrawnRange {
  range: Range
  /** where the range was put: the browser moves a boundary whose text node is changed or taken away */
  ends: [Node, number, Node, number]
}

interface Drawn {
  ranges: DrawnRange[]
  /** the findings the ranges were made from: a change of text or of the list replaces the array */
  findings: readonly GrammarFinding[]
}

const NONE: readonly GrammarFinding[] = []

// the view re-renders text without a state change of ours
const intact = ({ range, ends }: DrawnRange) =>
  range.startContainer === ends[0] &&
  range.startOffset === ends[1] &&
  range.endContainer === ends[2] &&
  range.endOffset === ends[3] &&
  ends[0].isConnected &&
  ends[2].isConnected

/** the ranges of the findings to show; an update that changed neither them nor their text nodes makes none */
function drawMarks(view: EditorView, drawn: Drawn, textModeOnly: boolean): Drawn {
  const highlight = pageHighlight(GRAMMAR_HIGHLIGHT)
  if (!highlight) return drawn
  const state = grammarKey.getState(view.state)
  const findings =
    state && !state.hidden && (view.editable || !textModeOnly) ? state.findings : NONE
  if (
    findings === drawn.findings &&
    findings.length === drawn.ranges.length &&
    drawn.ranges.every(intact)
  )
    return drawn
  for (const { range } of drawn.ranges) highlight.delete(range)
  const ranges: DrawnRange[] = []
  for (const finding of findings) {
    try {
      const start = view.domAtPos(finding.from, 1)
      const end = view.domAtPos(finding.to, -1)
      const range = document.createRange()
      range.setStart(start.node, start.offset)
      range.setEnd(end.node, end.offset)
      highlight.add(range)
      ranges.push({ range, ends: [start.node, start.offset, end.node, end.offset] })
    } catch {
      // a position the view has no DOM for yet is drawn on the next update
    }
  }
  return { ranges, findings }
}

export const GrammarMarksExtension = Extension.create<{ textModeOnly: boolean }>({
  name: 'grammarMarks',

  addOptions() {
    // a text box shows its marks while its text is being edited
    return { textModeOnly: false }
  },

  addProseMirrorPlugins() {
    const { editor } = this
    const { textModeOnly } = this.options
    return [
      new Plugin<GrammarMarksState>({
        key: grammarKey,
        state: {
          init: () => ({
            findings: [],
            hidden: hiddenNow ?? grammarHidden(),
            ignored: new Set<string>(),
          }),
          apply,
        },
        view(view) {
          holders.add(editor)
          let drawn = drawMarks(view, { ranges: [], findings: NONE }, textModeOnly)
          return {
            update(updated) {
              drawn = drawMarks(updated, drawn, textModeOnly)
            },
            destroy() {
              holders.delete(editor)
              const highlight = pageHighlight(GRAMMAR_HIGHLIGHT)
              for (const { range } of drawn.ranges) highlight?.delete(range)
            },
          }
        },
      }),
    ]
  },
})

const send = (editor: Editor, meta: GrammarMeta) =>
  editor.view.dispatch(editor.state.tr.setMeta(grammarKey, meta).setMeta('addToHistory', false))

export const grammarState = (state: EditorState): GrammarMarksState | undefined =>
  grammarKey.getState(state)

/** the findings of a check; `ignored` also puts back what Ignore Once had set aside in this text */
export function setGrammarFindings(
  editor: Editor,
  findings: readonly GrammarFinding[],
  ignored?: ReadonlySet<string>,
): void {
  send(editor, ignored ? { set: findings, ignored } : { set: findings })
}

export function setGrammarMarksHidden(editor: Editor, hidden: boolean): void {
  if (grammarState(editor.state)?.hidden !== hidden) send(editor, { hidden })
}

const live = () => [...holders].filter((editor) => !editor.isDestroyed)

/** Hide Grammar Errors in the body and in every header, footer and text box that has an editor */
export function setGrammarHiddenEverywhere(hidden: boolean): void {
  hiddenNow = hidden
  for (const editor of live()) setGrammarMarksHidden(editor, hidden)
}

export function resetIgnoredGrammarEverywhere(): void {
  for (const editor of live()) resetIgnoredGrammar(editor)
}

/** the editor whose text the finding is in: `first` when it is there, else a header, footer or text box */
export const grammarEditorOf = (id: string, first?: Editor | null): Editor | null =>
  [...(first ? [first] : []), ...live()].find((editor) =>
    grammarState(editor.state)?.findings.some((f) => f.id === id),
  ) ?? null

/** Ignore Once: the finding goes, and the next check does not bring it back */
export function ignoreGrammarFinding(editor: Editor, id: string): void {
  send(editor, { remove: id, ignore: true })
}

export function resetIgnoredGrammar(editor: Editor): void {
  if (grammarState(editor.state)?.ignored.size) send(editor, { resetIgnored: true })
}

/** the finding whose mark is under a position; none while the marks are hidden */
export function grammarFindingAt(state: EditorState, pos: number): GrammarFinding | null {
  const marks = grammarState(state)
  if (!marks || marks.hidden) return null
  return marks.findings.find((f) => f.from <= pos && pos <= f.to) ?? null
}

/** Replaces the finding's words with a suggestion as one undo step; inline objects and deleted text inside it stay. */
export function applyGrammarSuggestion(
  editor: Editor,
  id: string,
  replacement: string,
  focus = true,
): boolean {
  const finding = grammarState(editor.state)?.findings.find((f) => f.id === id)
  if (!finding || !editor.isEditable) return false
  const pieces = liveTextPieces(editor.state.doc, finding.from, finding.to)
  if (pieces.map((p) => p.text).join('') !== finding.quote) {
    send(editor, { remove: id })
    return false
  }
  return (focus ? editor.chain().focus() : editor.chain())
    .command(({ tr }) => {
      for (const piece of pieces.slice(1).reverse()) tr.delete(piece.from, piece.to)
      tr.insertText(replacement, pieces[0].from, pieces[0].to)
      tr.setMeta(grammarKey, { accept: id })
      return true
    })
    .run()
}
