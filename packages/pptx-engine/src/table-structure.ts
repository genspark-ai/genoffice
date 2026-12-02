/**
 * Insert or delete one table row or column, merged cells included, the way
 * PowerPoint does: a new row or column inside a merged area joins it (the span
 * grows and the new cells are continuations); deleting the row or column that
 * holds an area's anchor hands the anchor to the next one. Only the cells that
 * change are rewritten.
 */

export type TableStructureOp =
  | { kind: 'insert-row'; index: number; before?: boolean }
  | { kind: 'delete-row'; index: number }
  | { kind: 'insert-col'; index: number; before?: boolean }
  | { kind: 'delete-col'; index: number }

interface Span {
  start: number
  end: number
  xml: string
}
interface Row extends Span {
  tcs: Span[]
}
interface Area {
  r0: number
  c0: number
  rs: number
  gs: number
}
interface Edit {
  start: number
  end: number
  text: string
}

const TC_OPEN = /^<a:tc(\s[^>]*?)?\/?>/

const num = (tc: string, name: string): number => {
  const m = new RegExp(`\\s${name}="(\\d+)"`).exec(TC_OPEN.exec(tc)?.[0] ?? '')
  return m ? Number(m[1]) : 0
}
const flag = (tc: string, name: string): boolean =>
  new RegExp(`\\s${name}="(?:1|true)"`).test(TC_OPEN.exec(tc)?.[0] ?? '')

function setAttr(tc: string, name: string, val: number | null): string {
  return tc.replace(TC_OPEN, (open) => {
    const re = new RegExp(`\\s${name}="[^"]*"`)
    if (val == null) return open.replace(re, '')
    return re.test(open)
      ? open.replace(re, ` ${name}="${val}"`)
      : open.replace(/^<a:tc/, `<a:tc ${name}="${val}"`)
  })
}

const bare = (tc: string): string =>
  ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'].reduce((x, name) => setAttr(x, name, null), tc)

/** Clear the text of every tc in a table XML fragment (keeping tcPr formatting). */
export function clearTcText(xml: string): string {
  return xml.replace(
    /<a:txBody(\s[^>]*)?>[\s\S]*?<\/a:txBody>/g,
    '<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>',
  )
}

function spans(xml: string, re: RegExp, base = 0): Span[] {
  return [...xml.matchAll(re)].map((m) => ({
    start: base + m.index,
    end: base + m.index + m[0].length,
    xml: m[0],
  }))
}

const sizeOf = (open: string, attr: 'w' | 'h'): number =>
  Number(new RegExp(`^<[^>]*\\s${attr}="(\\d+)"`).exec(open)?.[1] ?? 0)

/**
 * The table XML after `op`, and how much the frame grows along the op's axis (EMU).
 * Null when the index is off the table, the last row or column would go, or a
 * table with merged cells does not carry one tc per grid column in every row.
 */
export function tableStructureXml(
  xml: string,
  op: TableStructureOp,
): { xml: string; delta: number } | null {
  const rows: Row[] = spans(xml, /<a:tr(?:\s[^>]*)?>[\s\S]*?<\/a:tr>/g).map((tr) => ({
    ...tr,
    tcs: spans(tr.xml, /<a:tc(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/a:tc>)/g, tr.start),
  }))
  const gridCols = spans(xml, /<a:gridCol\b[^>]*?(?:\/>|>[\s\S]*?<\/a:gridCol>)/g)
  const nRows = rows.length
  const nCols = gridCols.length
  if (!nRows || !nCols) return null
  const byCol = op.kind === 'insert-col' || op.kind === 'delete-col'
  const merges = /\s(?:gridSpan|rowSpan|hMerge|vMerge)="/.test(xml)
  if ((byCol || merges) && rows.some((row) => row.tcs.length !== nCols)) return null

  const areas: Area[] = []
  if (merges) {
    rows.forEach((row, r0) =>
      row.tcs.forEach(({ xml: tc }, c0) => {
        if (flag(tc, 'hMerge') || flag(tc, 'vMerge')) return
        const rs = Math.min(num(tc, 'rowSpan') || 1, nRows - r0)
        const gs = Math.min(num(tc, 'gridSpan') || 1, nCols - c0)
        if (rs > 1 || gs > 1) areas.push({ r0, c0, rs, gs })
      }),
    )
  }

  const edits: Edit[] = []
  const replace = (cell: Span, text: string) => {
    if (text !== cell.xml) edits.push({ start: cell.start, end: cell.end, text })
  }
  /** rowSpan lives on the area's first row, gridSpan on its first column; the anchor always has both */
  const respan = (a: Area, name: 'rowSpan' | 'gridSpan', span: number) => {
    const val = span > 1 ? span : null
    const along = name === 'rowSpan' ? a.gs : a.rs
    for (let i = 0; i < along; i++) {
      const cell = name === 'rowSpan' ? rows[a.r0]!.tcs[a.c0 + i]! : rows[a.r0 + i]!.tcs[a.c0]!
      if (!i || num(cell.xml, name)) replace(cell, setAttr(cell.xml, name, val))
    }
  }

  /** a new cell outside every merge takes its look from the cell drawn there, not from a covered one */
  const plain = (r: number, c: number): string => {
    const a = areas.find((x) => r >= x.r0 && r < x.r0 + x.rs && c >= x.c0 && c < x.c0 + x.gs)
    return bare(clearTcText(rows[a ? a.r0 : r]!.tcs[a ? a.c0 : c]!.xml))
  }

  const at = op.index
  let delta: number

  if (op.kind === 'insert-row') {
    const ref = rows[at]
    if (!ref) return null
    const p = op.before ? at : at + 1
    const crossing = areas.filter((a) => a.r0 < p && p < a.r0 + a.rs)
    let row = ref.xml
    for (let c = ref.tcs.length - 1; c >= 0; c--) {
      const cell = ref.tcs[c]!
      const inside = crossing.some((a) => c >= a.c0 && c < a.c0 + a.gs)
      const tc = inside
        ? setAttr(setAttr(clearTcText(cell.xml), 'rowSpan', null), 'vMerge', 1)
        : plain(at, c)
      row = row.slice(0, cell.start - ref.start) + tc + row.slice(cell.end - ref.start)
    }
    const where = op.before ? ref.start : ref.end
    edits.push({ start: where, end: where, text: row })
    for (const a of crossing) respan(a, 'rowSpan', a.rs + 1)
    delta = sizeOf(ref.xml, 'h')
  } else if (op.kind === 'delete-row') {
    const gone = rows[at]
    if (!gone || nRows <= 1) return null
    edits.push({ start: gone.start, end: gone.end, text: '' })
    for (const a of areas) {
      if (a.rs < 2 || at < a.r0 || at >= a.r0 + a.rs) continue
      if (at !== a.r0) {
        respan(a, 'rowSpan', a.rs - 1)
        continue
      }
      for (let c = a.c0; c < a.c0 + a.gs; c++) {
        const top = gone.tcs[c]!.xml
        const keeps = c === a.c0 || num(top, 'rowSpan') > 0
        replace(
          rows[at + 1]!.tcs[c]!,
          keeps ? setAttr(top, 'rowSpan', a.rs > 2 ? a.rs - 1 : null) : top,
        )
      }
    }
    delta = -sizeOf(gone.xml, 'h')
  } else if (op.kind === 'insert-col') {
    const refCol = gridCols[at]
    if (!refCol) return null
    const p = op.before ? at : at + 1
    const crossing = areas.filter((a) => a.c0 < p && p < a.c0 + a.gs)
    rows.forEach((row, r) => {
      const cell = row.tcs[at]!
      const inside = crossing.some((a) => r >= a.r0 && r < a.r0 + a.rs)
      const tc = inside
        ? setAttr(setAttr(clearTcText(cell.xml), 'gridSpan', null), 'hMerge', 1)
        : plain(r, at)
      const where = op.before ? cell.start : cell.end
      edits.push({ start: where, end: where, text: tc })
    })
    for (const a of crossing) respan(a, 'gridSpan', a.gs + 1)
    delta = sizeOf(refCol.xml, 'w')
    // a fresh gridCol: a copy would repeat the reference column's a16:colId
    const where = op.before ? refCol.start : refCol.end
    edits.push({ start: where, end: where, text: `<a:gridCol w="${delta}"/>` })
  } else {
    const goneCol = gridCols[at]
    if (!goneCol || nCols <= 1) return null
    edits.push({ start: goneCol.start, end: goneCol.end, text: '' })
    for (const row of rows) {
      const cell = row.tcs[at]!
      edits.push({ start: cell.start, end: cell.end, text: '' })
    }
    for (const a of areas) {
      if (a.gs < 2 || at < a.c0 || at >= a.c0 + a.gs) continue
      if (at !== a.c0) {
        respan(a, 'gridSpan', a.gs - 1)
        continue
      }
      for (let r = a.r0; r < a.r0 + a.rs; r++) {
        const first = rows[r]!.tcs[at]!.xml
        const keeps = r === a.r0 || num(first, 'gridSpan') > 0
        replace(
          rows[r]!.tcs[at + 1]!,
          keeps ? setAttr(first, 'gridSpan', a.gs > 2 ? a.gs - 1 : null) : first,
        )
      }
    }
    delta = -sizeOf(goneCol.xml, 'w')
  }

  // back to front; at one offset the replacement of what follows goes before the insertion
  edits.sort((a, b) => b.start - a.start || b.end - a.end)
  let out = xml
  for (const e of edits) out = out.slice(0, e.start) + e.text + out.slice(e.end)
  return { xml: out, delta }
}
