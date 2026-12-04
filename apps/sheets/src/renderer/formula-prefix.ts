/**
 * Excel-parity `+` and `-` formula prefix support.
 *
 * Desktop Excel lets users start a formula with `+` or `-` (for example
 * `+20*20`, `-10+5`, `+A1*2`, `-SUM(A1:A3)`) and enter point-and-click
 * reference mode right after typing `+` or `-`. Univer's editor, cell-input
 * parser, and formula-selecting hook only treat `=` as a formula prefix.
 *
 * Two layers bridge the gap without touching upstream packages:
 * 1. An `AFTER_CELL_EDIT` interceptor normalizes non-numeric `+`/`-` formulas
 *    to `=...` on commit (skipping text-formatted cells, force-string `'`,
 *    and pure signed numbers such as `+42`, `-12.5`, `+1.5e3`, `-10%`).
 * 2. A click-to-reference watcher arms Univer's `RefSelectionsRenderService`
 *    when the focused cell or formula-bar editor is at a valid `+`/`-`
 *    ref-picking position, updates the expression live during pointer drags,
 *    and normalizes to `=...` on pointer release so Univer's native formula
 *    editor handles subsequent operators, highlights, and calculation.
 */
import {
  CellValueType,
  DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  EDITOR_ACTIVATED,
  FOCUSING_FX_BAR_EDITOR,
  ICommandService,
  IContextService,
  IUniverInstanceService,
  Quantity,
  UniverInstanceType,
  getNumfmtParseValueFilter,
  isTextFormat,
  type IRange,
  type Workbook,
} from '@univerjs/core'
import { DocSelectionManagerService } from '@univerjs/docs'
import { CoverContentCommand, IEditorService } from '@univerjs/docs-ui'
import {
  IDefinedNamesService,
  LexerTreeBuilder,
  isFormulaLexerToken,
  matchRefDrawToken,
  matchToken,
  sequenceNodeType,
  serializeRange,
  serializeRangeWithSheet,
} from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  AFTER_CELL_EDIT,
  INumfmtService,
  IRefSelectionsService,
  REF_SELECTIONS_ENABLED,
  SheetInterceptorService,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import { RefSelectionsRenderService } from '@univerjs/sheets-formula-ui'

import { fixSequenceNodes, type SequenceEntry } from './formula-lexer-fix'
import {
  formulaToCanonical,
  getNumberSeparators,
  usesDecimalComma,
  type NumberSeparators,
} from './number-separators'
import type { UniverRuntime } from './univer-state'

/// Univer's `getNumfmtParseValueFilter` rejects leading `+` on grouped `#,##0`
/// numbers (e.g. `+1,234.56`), even though `-1,234.56` parses as a number.
const PLUS_GROUPED_NUMBER_RE = /^\+\s*(?:\p{Sc}\s*)?\d{1,3}(?:,\d{3})+(?:\.\d+)?%?$/u

const LEADING_PREFIX_OP_RE = /^([-+@\s]+)(.+)$/

export type PlusMinusRefSelection =
  | { readonly mode: 'adding'; readonly insertAt: number }
  | { readonly mode: 'editing'; readonly refStart: number; readonly refEnd: number }

export interface NormalizeFormulaOptions {
  readonly definedNameExists?: (name: string) => boolean
  readonly separators?: NumberSeparators
}

/** True when `text` starts with `+` or `-` and parses as a plain number literal. */
export function isPlainSignedNumberInput(text: string): boolean {
  if (!text.startsWith('+') && !text.startsWith('-')) return false
  if (text.length <= 1) return false
  if (getNumfmtParseValueFilter(text) !== null) return true
  return PLUS_GROUPED_NUMBER_RE.test(text)
}

function isInsideQuotes(text: string, offset: number): boolean {
  let inDouble = false
  let inSingle = false
  let bracketDepth = 0
  const limit = Math.min(offset, text.length)
  for (let i = 0; i < limit; i += 1) {
    const ch = text[i]
    if (inDouble) {
      if (ch === '"') {
        if (text[i + 1] === '"') i += 1
        else inDouble = false
      }
    } else if (inSingle) {
      if (ch === "'") {
        if (text[i + 1] === "'") i += 1
        else inSingle = false
      }
    } else if (ch === '"' && bracketDepth === 0) {
      inDouble = true
    } else if (ch === "'") {
      inSingle = true
    } else if (ch === '[') {
      bracketDepth += 1
    } else if (ch === ']' && bracketDepth > 0) {
      bracketDepth -= 1
    }
  }
  return inDouble || inSingle
}

function stripLeadingPrefixOperators(token: string): { prefix: string; name: string } {
  const match = LEADING_PREFIX_OP_RE.exec(token)
  if (!match) return { prefix: '', name: token }
  return { prefix: match[1]!, name: match[2]! }
}

function hasFormulaStructure(
  nodes: readonly SequenceEntry[],
  definedNameExists?: (name: string) => boolean,
): boolean {
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes[i]
    if (!node) continue
    if (typeof node === 'string') {
      if (node === matchToken.OPEN_BRACKET) return true
      continue
    }
    if (
      node.nodeType === sequenceNodeType.NUMBER ||
      node.nodeType === sequenceNodeType.REFERENCE ||
      node.nodeType === sequenceNodeType.ARRAY ||
      node.nodeType === sequenceNodeType.DEFINED_NAME ||
      node.nodeType === sequenceNodeType.TABLE
    ) {
      return true
    }
    if (node.nodeType === sequenceNodeType.FUNCTION) {
      const { name } = stripLeadingPrefixOperators(node.token.trim())
      if (nodes[i + 1] === matchToken.OPEN_BRACKET) return true
      const upper = name.toUpperCase()
      if (upper === 'TRUE' || upper === 'FALSE') return true
      if (definedNameExists?.(name)) return true
    }
  }
  return false
}

function normalizeNodeCasing(candidate: string, nodes: readonly SequenceEntry[]): string {
  let out = '='
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes[i]
    if (!node) continue
    if (typeof node === 'string') {
      out += node
      continue
    }
    if (node.nodeType === sequenceNodeType.FUNCTION && nodes[i + 1] === matchToken.OPEN_BRACKET) {
      const { prefix, name } = stripLeadingPrefixOperators(node.token)
      out += `${prefix}${name.toUpperCase()}`
      continue
    }
    if (node.nodeType === sequenceNodeType.REFERENCE) {
      const bang = node.token.indexOf('!')
      if (bang > -1) {
        out += `${node.token.slice(0, bang + 1)}${node.token.slice(bang + 1).toUpperCase()}`
      } else {
        out += node.token.toUpperCase()
      }
      continue
    }
    out += node.token
  }
  return out === '=' ? candidate : out
}

/**
 * Normalizes a `+` or `-` prefixed cell input into a `=...` formula string when
 * it represents an evaluable expression, or returns `null` for plain numbers,
 * bare signs, invalid syntax, and ordinary prose (such as `- item` or `---`).
 */
export function normalizePlusMinusFormula(
  text: string,
  lexer: LexerTreeBuilder,
  options?: NormalizeFormulaOptions,
): string | null {
  if (!text.startsWith('+') && !text.startsWith('-')) return null
  if (text.length <= 1) return null
  if (isPlainSignedNumberInput(text)) return null

  let candidate = `=${text}`
  if (options?.separators && usesDecimalComma(options.separators)) {
    candidate = formulaToCanonical(candidate, options.separators)
  }
  const bracketCount = lexer.checkIfAddBracket(candidate)
  if (bracketCount > 0) candidate += matchToken.CLOSE_BRACKET.repeat(bracketCount)

  const tree = lexer.treeBuilder(candidate)
  if (!tree || tree === '#VALUE!') return null

  const nodes = fixSequenceNodes(
    candidate,
    lexer.sequenceNodesBuilder(candidate) as SequenceEntry[] | undefined | null,
  )
  if (!nodes || nodes.length === 0) return null
  if (!hasFormulaStructure(nodes, options?.definedNameExists)) return null

  return normalizeNodeCasing(candidate, nodes)
}

/**
 * Determines whether the open editor holding a `+`/`-`-prefixed expression is
 * currently positioned for click-to-reference insertion or replacement.
 */
export function analyzePlusMinusRefSelection(
  text: string,
  caretOffset: number,
  lexer: LexerTreeBuilder,
): PlusMinusRefSelection | null {
  if (!text.startsWith('+') && !text.startsWith('-')) return null
  if (caretOffset < 1 || caretOffset > text.length) return null
  if (isInsideQuotes(text, caretOffset)) return null

  const candidate = `=${text}`
  const nodes = fixSequenceNodes(
    candidate,
    lexer.sequenceNodesBuilder(candidate) as SequenceEntry[] | undefined | null,
  )
  if (nodes) {
    for (const node of nodes) {
      if (
        typeof node !== 'string' &&
        node.nodeType === sequenceNodeType.REFERENCE &&
        caretOffset === node.endIndex + 1
      ) {
        return {
          mode: 'editing',
          refStart: node.startIndex,
          refEnd: node.endIndex + 1,
        }
      }
    }
  }

  const prevChar = text[caretOffset - 1]
  const nextChar = text[caretOffset]
  const canAdd =
    Boolean(prevChar) &&
    matchRefDrawToken(prevChar!) &&
    (!nextChar || (isFormulaLexerToken(nextChar) && nextChar !== matchToken.OPEN_BRACKET))
  return canAdd ? { mode: 'adding', insertAt: caretOffset } : null
}

/** Applies a picked cell/range reference into a `+`/`-` editor expression. */
export function applyPlusMinusRefPick(
  text: string,
  selection: PlusMinusRefSelection,
  refText: string,
  includeEquals: boolean,
): { text: string; caretOffset: number } {
  const start = selection.mode === 'adding' ? selection.insertAt : selection.refStart
  const end = selection.mode === 'adding' ? selection.insertAt : selection.refEnd
  const body = `${text.slice(0, start)}${refText}${text.slice(end)}`
  const prefix = includeEquals ? '=' : ''
  return {
    text: `${prefix}${body}`,
    caretOffset: prefix.length + start + refText.length,
  }
}

function formatPickedRange(
  range: IRange,
  originSheetId: string,
  activeSheetId: string,
  activeSheetName: string,
): string {
  if (activeSheetId !== originSheetId && activeSheetName) {
    return serializeRangeWithSheet(activeSheetName, range)
  }
  return serializeRange(range)
}

function editorPlainText(dataStream: string | undefined): string {
  return (dataStream ?? '').replace(/\r?\n$/, '')
}

export function installPlusMinusFormulaSupport(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  const numfmtService = injector.get(INumfmtService)
  const definedNamesService = injector.get(IDefinedNamesService)
  const lexer = injector.get(LexerTreeBuilder)
  const commandService = injector.get(ICommandService)
  const contextService = injector.get(IContextService)
  const univerInstanceService = injector.get(IUniverInstanceService)
  const editorService = injector.get(IEditorService, Quantity.OPTIONAL)
  const editorBridgeService = injector.get(IEditorBridgeService, Quantity.OPTIONAL)
  const docSelectionManagerService = injector.get(DocSelectionManagerService, Quantity.OPTIONAL)
  const renderManagerService = injector.get(IRenderManagerService, Quantity.OPTIONAL)
  const refSelectionsService = injector.get(IRefSelectionsService, Quantity.OPTIONAL)
  const sheetsSelectionsService = injector.get(SheetsSelectionsService, Quantity.OPTIONAL)

  // Priority 50: runs after number-separators-runtime (100, which already
  // canonicalized plain decimal-comma numbers such as `+12,5` -> `+12.5`)
  // and before sheets-numfmt-ui (0, which parses canonical numbers).
  const afterEdit = interceptorService.writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
    priority: 50,
    handler: (value, context, next) => {
      if (!value || typeof value.v !== 'string' || value.f || value.p != null) {
        return next(value)
      }
      if (value.t === CellValueType.STRING || value.t === CellValueType.FORCE_STRING) {
        return next(value)
      }
      const numfmtValue = numfmtService.getValue(
        context.unitId,
        context.subUnitId,
        context.row,
        context.col,
      )
      if (isTextFormat(numfmtValue?.pattern)) {
        return next(value)
      }
      const normalized = normalizePlusMinusFormula(value.v, lexer, {
        separators: getNumberSeparators(),
        definedNameExists: (name) =>
          definedNamesService.getValueByName(context.unitId, name) != null,
      })
      if (!normalized) return next(value)
      return next({
        ...value,
        f: normalized,
        si: null,
        v: null,
        p: null,
        t: undefined,
      })
    },
  })

  if (
    !editorService ||
    !editorBridgeService ||
    !docSelectionManagerService ||
    !renderManagerService ||
    !refSelectionsService ||
    !sheetsSelectionsService
  ) {
    return {
      dispose() {
        afterEdit()
      },
    }
  }

  interface ActiveDrag {
    readonly editorId: string
    readonly baseText: string
    readonly selection: PlusMinusRefSelection
    readonly originSheetId: string
  }

  let armed = false
  let armedUnitId: string | null = null
  let armedDisableChanging: (() => void) | null = null
  let dragSubDisposables: Array<{ unsubscribe(): void }> = []
  let activeDrag: ActiveDrag | null = null

  const clearDragSubs = () => {
    for (const sub of dragSubDisposables) sub.unsubscribe()
    dragSubDisposables = []
  }

  const getRefSelectionsRender = (unitId: string): RefSelectionsRenderService | null => {
    const render = renderManagerService.getRenderById(unitId)
    return render ? render.with(RefSelectionsRenderService) : null
  }

  const writeEditorContent = (editorId: string, nextText: string, caretOffset: number) => {
    const textRanges = [{ startOffset: caretOffset, endOffset: caretOffset, collapsed: true }]
    commandService.syncExecuteCommand(CoverContentCommand.id, {
      unitId: editorId,
      body: { dataStream: nextText },
      segmentId: '',
      textRanges,
    })
    const editor = editorService.getEditor(editorId)
    editor?.setSelectionRanges(textRanges)
  }

  const disarm = (restoreGridSelection: boolean) => {
    clearDragSubs()
    activeDrag = null
    if (!armed) return
    armed = false
    const previousUnitId = armedUnitId
    armedUnitId = null
    const renderService = previousUnitId ? getRefSelectionsRender(previousUnitId) : null
    renderService?.setSkipLastEnabled(false)
    armedDisableChanging?.()
    armedDisableChanging = null
    contextService.setContextValue(REF_SELECTIONS_ENABLED, false)
    editorBridgeService.disableForceKeepVisible()
    if (restoreGridSelection) {
      refSelectionsService.clear()
      const editState = editorBridgeService.getEditLocation()
      if (editState) {
        const workbookSelections = sheetsSelectionsService.getWorkbookSelections(editState.unitId)
        const selections = workbookSelections.getSelectionsOfWorksheet(editState.sheetId)
        if (selections.length > 0) {
          sheetsSelectionsService.setSelections([...selections])
        }
      }
    }
  }

  const activeEditorInfo = (): {
    editorId: string
    text: string
    caretOffset: number
    unitId: string
    sheetId: string
  } | null => {
    if (!editorBridgeService.isVisible().visible) return null
    if (!contextService.getContextValue(EDITOR_ACTIVATED)) return null
    const editState = editorBridgeService.getEditLocation()
    if (!editState) return null
    const numfmtValue = numfmtService.getValue(
      editState.unitId,
      editState.sheetId,
      editState.row,
      editState.column,
    )
    if (isTextFormat(numfmtValue?.pattern)) return null

    const editorId = contextService.getContextValue(FOCUSING_FX_BAR_EDITOR)
      ? DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY
      : DOCS_NORMAL_EDITOR_UNIT_ID_KEY
    const doc = univerInstanceService.getUnit(editorId, UniverInstanceType.UNIVER_DOC) as
      { getBody(): { dataStream?: string } | undefined } | undefined
    const body = doc?.getBody()
    if (!body) return null
    const text = editorPlainText(body.dataStream)
    const activeRange =
      editorService.getEditor(editorId)?.getSelectionRanges()[0] ??
      docSelectionManagerService.getActiveTextRange()
    if (activeRange && activeRange.collapsed === false) return null
    const caretOffset = activeRange?.startOffset ?? text.length
    return {
      editorId,
      text,
      caretOffset,
      unitId: editState.unitId,
      sheetId: editState.sheetId,
    }
  }

  const armFor = (
    info: NonNullable<ReturnType<typeof activeEditorInfo>>,
    analysis: PlusMinusRefSelection,
  ) => {
    const currentWorkbook = univerInstanceService.getCurrentUnitOfType(
      UniverInstanceType.UNIVER_SHEET,
    )
    const renderUnitId = currentWorkbook?.getUnitId() ?? info.unitId
    const refRender = getRefSelectionsRender(renderUnitId)
    if (!refRender) return

    if (!armed || armedUnitId !== renderUnitId) {
      if (armed) disarm(false)
      armed = true
      armedUnitId = renderUnitId
      const changingHandle = refRender.enableSelectionChanging()
      armedDisableChanging = () => changingHandle.dispose()
      dragSubDisposables.push(
        refRender.selectionMoveStart$.subscribe((selections) => {
          const latest = activeEditorInfo()
          if (!latest) return
          const latestAnalysis = analyzePlusMinusRefSelection(
            latest.text,
            latest.caretOffset,
            lexer,
          )
          if (!latestAnalysis) return
          const last = selections[selections.length - 1]
          if (!last) return
          const wb = univerInstanceService.getCurrentUnitOfType<Workbook>(
            UniverInstanceType.UNIVER_SHEET,
          )
          const sheet = wb?.getActiveSheet()
          if (!sheet) return
          activeDrag = {
            editorId: latest.editorId,
            baseText: latest.text,
            selection: latestAnalysis,
            originSheetId: latest.sheetId,
          }
          const refText = formatPickedRange(
            last.rangeWithCoord,
            latest.sheetId,
            sheet.getSheetId(),
            sheet.getName(),
          )
          const next = applyPlusMinusRefPick(latest.text, latestAnalysis, refText, false)
          writeEditorContent(latest.editorId, next.text, next.caretOffset)
        }),
        refRender.selectionMoving$.subscribe((selections) => {
          if (!activeDrag) return
          const last = selections[selections.length - 1]
          if (!last) return
          const wb = univerInstanceService.getCurrentUnitOfType<Workbook>(
            UniverInstanceType.UNIVER_SHEET,
          )
          const sheet = wb?.getActiveSheet()
          if (!sheet) return
          const refText = formatPickedRange(
            last.rangeWithCoord,
            activeDrag.originSheetId,
            sheet.getSheetId(),
            sheet.getName(),
          )
          const next = applyPlusMinusRefPick(
            activeDrag.baseText,
            activeDrag.selection,
            refText,
            false,
          )
          writeEditorContent(activeDrag.editorId, next.text, next.caretOffset)
        }),
        refRender.selectionMoveEnd$.subscribe((selections) => {
          if (!activeDrag) return
          const drag = activeDrag
          activeDrag = null
          const last = selections[selections.length - 1]
          const wb = univerInstanceService.getCurrentUnitOfType<Workbook>(
            UniverInstanceType.UNIVER_SHEET,
          )
          const sheet = wb?.getActiveSheet()
          if (last && sheet) {
            const refText = formatPickedRange(
              last.rangeWithCoord,
              drag.originSheetId,
              sheet.getSheetId(),
              sheet.getName(),
            )
            const next = applyPlusMinusRefPick(drag.baseText, drag.selection, refText, true)
            // Release our ref-selection listeners before writing `=...` so
            // FormulaEditor mounts cleanly for subsequent operators and highlights.
            disarm(false)
            writeEditorContent(drag.editorId, next.text, next.caretOffset)
            editorService.focus(drag.editorId)
            docSelectionManagerService.replaceDocRanges(
              [{ startOffset: next.caretOffset, endOffset: next.caretOffset }],
              { unitId: drag.editorId, subUnitId: drag.editorId },
            )
            return
          }
          disarm(true)
        }),
      )
    }

    refRender.setSkipLastEnabled(analysis.mode === 'adding')
    contextService.setContextValue(REF_SELECTIONS_ENABLED, true)
    editorBridgeService.enableForceKeepVisible()
  }

  const syncState = () => {
    if (activeDrag) return
    const info = activeEditorInfo()
    if (!info) {
      disarm(false)
      return
    }
    const analysis = analyzePlusMinusRefSelection(info.text, info.caretOffset, lexer)
    if (!analysis) {
      if (armed) disarm(!info.text.startsWith('='))
      return
    }
    armFor(info, analysis)
  }

  const textSub = docSelectionManagerService.textSelection$.subscribe((param) => {
    if (
      param.unitId !== DOCS_NORMAL_EDITOR_UNIT_ID_KEY &&
      param.unitId !== DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY
    ) {
      return
    }
    syncState()
  })

  const visibleSub = editorBridgeService.visible$.subscribe((param) => {
    if (!param.visible) disarm(false)
  })

  const unitSub = univerInstanceService
    .getCurrentTypeOfUnit$(UniverInstanceType.UNIVER_SHEET)
    .subscribe(() => {
      if (armed && !activeDrag) syncState()
    })

  return {
    dispose() {
      disarm(false)
      textSub.unsubscribe()
      visibleSub.unsubscribe()
      unitSub.unsubscribe()
      afterEdit()
    },
  }
}
