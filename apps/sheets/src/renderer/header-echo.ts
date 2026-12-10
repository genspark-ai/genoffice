import { ColumnHeaderLayout, IRenderManagerService, RowHeaderLayout } from '@univerjs/engine-render'
import { SHEET_VIEW_KEY } from '@univerjs/sheets-ui'
import type { UniverRuntime } from './univer-state'

/// Excel's row and column headers: small grey labels, and the rows / columns
/// the selection covers labelled in the app's green, bold. Canvas UI chrome,
/// not document content, so the colors live in this table. Univer's canvas
/// color service inverts them for the dark page, so both themes start from
/// the same light values.
export const HEADER_ECHO_CANVAS_COLORS = {
  light: { text: '#5F5F5F', active: '#107C41' },
  dark: { text: '#5F5F5F', active: '#107C41' },
} as const

export type HeaderEchoTheme = keyof typeof HEADER_ECHO_CANVAS_COLORS

/// Header label size in canvas px before zoom (Univer draws 13).
export const HEADER_FONT_SIZE = 12

type Span = readonly [start: number, end: number]

interface HeaderEchoState {
  workbookId: string
  sheetId: string
  rows: readonly Span[]
  columns: readonly Span[]
  theme: HeaderEchoTheme
}

const state: HeaderEchoState = {
  workbookId: '',
  sheetId: '',
  rows: [],
  columns: [],
  theme: 'light',
}

/// Sheet whose headers are being drawn right now (set around each draw).
let drawing: { unitId: string; sheetId: string } | null = null

export function inSpans(spans: readonly Span[], index: number): boolean {
  return spans.some(([start, end]) => index >= start && index <= end)
}

/// Merge the selection's row (or column) intervals into sorted spans.
export function spansOf(ranges: readonly Span[]): Span[] {
  const sorted = [...ranges].sort((a, b) => a[0] - b[0])
  const out: [number, number][] = []
  for (const [start, end] of sorted) {
    const last = out[out.length - 1]
    if (last && start <= last[1] + 1) last[1] = Math.max(last[1], end)
    else out.push([start, end])
  }
  return out
}

interface HeaderCfg {
  text: string
  fontColor?: string
  fontSize?: number
  fontWeight?: 'bold'
}

interface HeaderSkeleton {
  readonly worksheet?: { readonly unitId?: string; getSheetId(): string }
}

function isActive(axis: 'rows' | 'columns', index: number): boolean {
  return drawing !== null && echoesHeader(axis, index, drawing.unitId, drawing.sheetId)
}

function echoesHeader(
  axis: 'rows' | 'columns',
  index: number,
  unitId: string,
  sheetId: string,
): boolean {
  return unitId === state.workbookId && sheetId === state.sheetId && inSpans(state[axis], index)
}

/// For code that paints column labels itself (the outline gutter's header
/// band): the color of a column the selection covers, or null for the rest.
export function echoedColumnColor(unitId: string, sheetId: string, column: number): string | null {
  return echoesHeader('columns', column, unitId, sheetId)
    ? HEADER_ECHO_CANVAS_COLORS[state.theme].active
    : null
}

let patched = false

/* Prototype patches on Univer's header layouts, the approach rtl-grid-mirror.ts takes. */
function patchLayout(proto: any, cfgMethod: string, axis: 'rows' | 'columns'): void {
  const origDraw = proto.draw
  proto.draw = function (ctx: unknown, parentScale: unknown, skeleton: HeaderSkeleton) {
    const sheet = skeleton?.worksheet
    drawing = sheet ? { unitId: sheet.unitId ?? '', sheetId: sheet.getSheetId() } : null
    try {
      return origDraw.call(this, ctx, parentScale, skeleton)
    } finally {
      drawing = null
    }
  }
  const origStyle = proto.getHeaderStyle
  proto.getHeaderStyle = function (sheetId: string) {
    const colors = HEADER_ECHO_CANVAS_COLORS[state.theme]
    return { ...origStyle.call(this, sheetId), fontColor: colors.text, fontSize: HEADER_FONT_SIZE }
  }
  const origCfg = proto[cfgMethod]
  proto[cfgMethod] = function (cfg: unknown, headerStyle: unknown, index: number) {
    const [merged, specStyle] = origCfg.call(this, cfg, headerStyle, index) as [HeaderCfg, boolean]
    if (!isActive(axis, index)) return [merged, specStyle]
    const colors = HEADER_ECHO_CANVAS_COLORS[state.theme]
    return [{ ...merged, fontColor: colors.active, fontWeight: 'bold' }, true]
  }
  const origSetStyle = proto.setStyleToCtx
  proto.setStyleToCtx = function (ctx: { font: string }, style: HeaderCfg) {
    origSetStyle.call(this, ctx, style)
    if (style.fontWeight === 'bold' && !ctx.font.startsWith('bold')) ctx.font = `bold ${ctx.font}`
  }
}

function patchHeaders(): void {
  if (patched) return
  patched = true
  patchLayout(ColumnHeaderLayout.prototype, 'getCfgOfCurrentColumn', 'columns')
  patchLayout(RowHeaderLayout.prototype, 'getCfgOfCurrentRow', 'rows')
}

function markHeadersDirty(runtime: UniverRuntime, workbookId: string): void {
  if (!workbookId) return
  try {
    const render = runtime.univer
      .__getInjector()
      .get(IRenderManagerService)
      .getRenderById(workbookId)
    for (const key of [SHEET_VIEW_KEY.ROW, SHEET_VIEW_KEY.COLUMN]) {
      render?.components?.get(key)?.makeDirty(true)
    }
    render?.scene?.makeDirty(true)
  } catch {
    // Render modules may not exist yet during workbook replacement.
  }
}

interface RangeLike {
  getRow(): number
  getColumn(): number
  getLastRow(): number
  getLastColumn(): number
}

/// Keep the header echo on the active selection; repaints only the headers.
export function installHeaderEcho(
  runtime: UniverRuntime,
  theme: () => HeaderEchoTheme,
): { refresh: () => void; dispose: () => void } {
  patchHeaders()
  const sync = (): void => {
    const previous = state.workbookId
    try {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      const ranges = ((): RangeLike[] => {
        const list = sheet?.getSelection()?.getActiveRangeList() as RangeLike[] | undefined
        if (list?.length) return list
        const one = sheet?.getActiveRange() as RangeLike | null | undefined
        return one ? [one] : []
      })()
      state.workbookId = workbook?.getId() ?? ''
      state.sheetId = sheet?.getSheetId() ?? ''
      state.rows = spansOf(ranges.map((r) => [r.getRow(), r.getLastRow()] as const))
      state.columns = spansOf(ranges.map((r) => [r.getColumn(), r.getLastColumn()] as const))
      state.theme = theme()
    } catch {
      state.rows = []
      state.columns = []
    }
    if (previous && previous !== state.workbookId) markHeadersDirty(runtime, previous)
    markHeadersDirty(runtime, state.workbookId)
  }
  const disposables = [
    runtime.univerAPI.addEvent(runtime.univerAPI.Event.SelectionChanged, sync),
    runtime.univerAPI.addEvent(runtime.univerAPI.Event.ActiveSheetChanged, sync),
  ]
  sync()
  return {
    refresh: sync,
    dispose(): void {
      for (const disposable of disposables) disposable.dispose()
      state.rows = []
      state.columns = []
    },
  }
}
