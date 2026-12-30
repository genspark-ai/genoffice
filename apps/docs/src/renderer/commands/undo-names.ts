import type { Editor } from '@tiptap/core'
import { redoDepth, undoDepth } from '@tiptap/pm/history'
import type { Transaction } from '@tiptap/pm/state'
import { AddMarkStep, ReplaceStep } from '@tiptap/pm/transform'
import type { ActionCommandId } from '../../shared/commands'
import { PageSetupStep } from '../editor/page-setup-history'
import type { StringKey } from '../i18n/locale'

/**
 * Edit > Undo and Edit > Redo name the step they would take, as Word's do
 * ("Undo Typing", "Redo Bold"). The editor's history keeps no names, so a name
 * is held here for each of its steps, in the same order.
 */
export type UndoName =
  | 'typing'
  | 'delete'
  | 'paste'
  | 'cut'
  | ActionCommandId
  /** a dialog's own Apply, which is no command: named by the label the dialog goes by */
  | `label:${StringKey}`

/** how each named step reads: the label its command already has */
const NAME_KEYS: Partial<Record<UndoName, StringKey>> = {
  typing: 'appUndoTyping',
  delete: 'appNavDelete',
  paste: 'appPaste',
  cut: 'appCut',
  'paste-as': 'appPaste',
  'edit-clear-contents': 'appNavDelete',
  bold: 'appFontBold',
  italic: 'appFontItalic',
  underline: 'appUnderline',
  strikethrough: 'appStrikethrough',
  subscript: 'appSubscript',
  superscript: 'appSuperscript',
  'font-family': 'ribbonFontFamilyTip',
  'font-size': 'ribbonFontSizeTip',
  'font-grow': 'ribbonGrowFont',
  'font-shrink': 'ribbonShrinkFont',
  'font-color': 'ribbonFontColor',
  'font-dialog': 'appFontDialogTitle',
  highlight: 'ribbonTextHighlightColor',
  'change-case': 'ribbonChangeCase',
  'format-change-case': 'ribbonChangeCase',
  'clear-formatting': 'ribbonClearFormatting',
  'text-effects-preset': 'ribbonTextEffects',
  bullets: 'ribbonBullets',
  numbering: 'ribbonNumbering',
  'list-preset': 'ribbonMultilevel',
  'indent-decrease': 'ribbonDecreaseIndent',
  'indent-increase': 'ribbonIncreaseIndent',
  'align-left': 'appScAlignLeft',
  'align-center': 'appScAlignCenter',
  'align-right': 'appScAlignRight',
  'align-justify': 'appScJustify',
  'align-distributed': 'ribbonDistributed',
  'line-spacing': 'ribbonLineSpacing',
  'paragraph-shading': 'ribbonParagraphShading',
  'paragraph-borders': 'ribbonParagraphBorders',
  'paragraph-dialog': 'appParagraph',
  sort: 'ribbonSort',
  'apply-style': 'ribbonGroupStyles',
  'style-normal': 'ribbonGroupStyles',
  'insert-table': 'ribbonTable',
  'insert-table-grid': 'ribbonTable',
  'insert-image': 'ribbonPicture',
  'insert-chart': 'ribbonChart',
  'insert-page-break': 'ribbonPageBreak',
  'insert-blank-page': 'ribbonBlankPage',
  'insert-column-break': 'appScColumnBreak',
  'insert-section-break': 'ribbonSectionBreak',
  'insert-text-box': 'ribbonTextBox',
  'insert-wordart': 'ribbonWordArt',
  'insert-cover-page': 'ribbonCoverPage',
  'header-footer': 'ribbonGroupHeaderFooter',
  'header-footer-design': 'ribbonGroupHeaderFooter',
  'insert-footnote': 'ribbonFootnote',
  'insert-endnote': 'ribbonEndnote',
  'insert-toc': 'ribbonToc',
  'insert-link': 'ribbonLink',
  'insert-bookmark': 'ribbonBookmark',
  'insert-comment': 'ribbonNewComment',
  'insert-date-time': 'ribbonDateTime',
  'insert-icons': 'ribbonIcons',
  'drop-cap': 'ribbonDropCap',
  'page-setup': 'ribbonGroupPageSetup',
  'page-margins': 'ribbonMargins',
  'page-orientation': 'ribbonOrientation',
  'page-size': 'ribbonPaperSize',
  'page-columns': 'ribbonColumns',
  'page-color': 'ribbonPageColor',
  'page-border': 'ribbonPageBorders',
  watermark: 'ribbonWatermark',
  'document-theme': 'ribbonThemes',
  'theme-fonts': 'ribbonFonts',
  'theme-colors': 'ribbonColors',
  'design-paragraph-spacing': 'ribbonParagraphSpacing',
  'picture-wrap': 'ribbonWrapText',
  'shape-fill-gradient': 'ribbonShapeFill',
  'shape-fill-picture': 'ribbonShapeFill',
  'shape-outline-dash': 'ribbonShapeOutline',
  'shape-outline-arrows': 'ribbonShapeOutline',
  'picture-rotate': 'ribbonArrangeRotate',
  'picture-geometry': 'appSizeAndPosition',
  'picture-reset-size': 'ribbonResetSize',
  'picture-set-alt': 'ribbonTabAltText',
  'arrange-group': 'ribbonArrangeGroup',
  'table-insert-rows-above': 'ribbonInsertAbove',
  'table-insert-rows-below': 'ribbonInsertBelow',
  'table-insert-cols-left': 'ribbonInsertLeft',
  'table-insert-cols-right': 'ribbonInsertRight',
  'table-delete-table': 'ribbonDeleteTable',
  'table-delete-rows': 'ribbonDeleteRow',
  'table-delete-columns': 'ribbonDeleteColumn',
  'table-delete-cells': 'ribbonDeleteCells',
  'table-merge-cells': 'ribbonMergeCells',
  'table-split-cells': 'ribbonSplitCells',
  'table-split-table': 'ribbonSplitTable',
  'table-distribute-rows': 'ribbonDistributeRows',
  'table-distribute-columns': 'ribbonDistributeColumns',
  'table-text-direction': 'ribbonTextDirection',
}

export const undoNameKey = (name: UndoName | null): StringKey | null => {
  if (!name) return null
  if (name.startsWith('label:')) return name.slice('label:'.length) as StringKey
  return NAME_KEYS[name] ?? null
}

/** a command's label as the name of a step: without the dots of a dialog opener */
export const stepLabel = (label: string): string => label.replace(/\s*(?:\u2026|\.\.\.)$/, '')

let running: UndoName | null = null

/** the edits made while `run` runs take this name */
export function withStepName<T>(name: UndoName, run: () => T): T {
  const outer = running
  running = name
  try {
    return run()
  } finally {
    running = outer
  }
}

/** the edits a command's handler makes take the command's name */
export const withCommandName = (command: ActionCommandId, run: () => void): void =>
  withStepName(command, run)

/** a dialog's Apply handler whose edits are named by the dialog's label */
export const namedApply =
  <A extends unknown[], R>(key: StringKey, apply: (...args: A) => R) =>
  (...args: A): R =>
    withStepName(`label:${key}`, () => apply(...args))

interface StepName {
  name: UndoName | null
  /** said by the command or the clipboard; a guess from the steps is not */
  certain: boolean
}

/** one character, or nothing but a paragraph boundary: what a key press removes */
const KEY_SIZED = 2

function guessed(tr: Transaction): UndoName | null {
  if (!tr.steps.length) return null
  let removed = 0
  let added = false
  for (const [i, step] of tr.steps.entries()) {
    if (step instanceof AddMarkStep && step.mark.type.name === 'del') {
      removed += step.to - step.from
    } else if (step instanceof ReplaceStep) {
      let plain = true
      step.slice.content.descendants((node) => {
        if (node.isLeaf && !node.isText) plain = false
        return plain
      })
      if (!plain) return null
      if (step.slice.size > 0) added = true
      else removed += tr.docs[i]!.textBetween(step.from, step.to, ' ', ' ').length
    } else return null
  }
  return added || removed <= KEY_SIZED ? 'typing' : 'delete'
}

function stepName(tr: Transaction): StepName {
  if (running) return { name: running, certain: true }
  const ui = tr.getMeta('uiEvent') as string | undefined
  if (ui === 'paste' || ui === 'cut') return { name: ui, certain: true }
  if (tr.steps.some((step) => step instanceof PageSetupStep))
    return { name: 'page-setup', certain: true }
  return { name: tr.docChanged ? guessed(tr) : null, certain: false }
}

interface Names {
  undo: (UndoName | null)[]
  redo: (UndoName | null)[]
}

const stacks = new WeakMap<Editor, Names>()

/** the history dropped its oldest steps, or was emptied: the names follow */
function fit(names: (UndoName | null)[], depth: number): void {
  if (names.length > depth) names.splice(0, names.length - depth)
  while (names.length < depth) names.push(null)
}

/** the names of one history, kept in step with its depth after every transaction */
export function recordUndoName(names: Names, tr: Transaction, undo: number, redo: number): void {
  const history = tr.getMeta('history$') as { redo?: boolean } | undefined
  if (history) {
    const [from, to] = history.redo ? [names.redo, names.undo] : [names.undo, names.redo]
    to.push(from.pop() ?? null)
  } else if (tr.steps.length && tr.getMeta('addToHistory') !== false) {
    const { name, certain } = stepName(tr)
    // a new step; fewer than before means the history also dropped its oldest ones
    if (undo !== names.undo.length) names.undo.push(name)
    // an edit that joined the step before it renames the step only when it says what it is
    else if (certain && undo > 0) names.undo[undo - 1] = name
  }
  fit(names.undo, undo)
  fit(names.redo, redo)
}

/** starts naming the editor's history steps; returns the detach */
export function trackUndoNames(editor: Editor): () => void {
  const names: Names = { undo: [], redo: [] }
  stacks.set(editor, names)
  const onTransaction = ({ transaction }: { transaction: Transaction }) =>
    recordUndoName(names, transaction, undoDepth(editor.state), redoDepth(editor.state))
  editor.on('transaction', onTransaction)
  return () => {
    editor.off('transaction', onTransaction)
    stacks.delete(editor)
  }
}

/** what Undo and Redo would take back or put back now */
export function undoRedoNames(editor: Editor): { undo: UndoName | null; redo: UndoName | null } {
  const names = stacks.get(editor)
  if (!names || editor.isDestroyed) return { undo: null, redo: null }
  fit(names.undo, undoDepth(editor.state))
  fit(names.redo, redoDepth(editor.state))
  return { undo: names.undo.at(-1) ?? null, redo: names.redo.at(-1) ?? null }
}
