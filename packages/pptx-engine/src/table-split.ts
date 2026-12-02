/**
 * Split Cells: divide table cells into a grid of columns and rows, the way
 * PowerPoint writes it. A column the cell cannot give from its own span is made
 * by dividing a grid column, and every other cell crossing that column spans
 * the pieces (gridSpan + hMerge); rows likewise (rowSpan + vMerge). The table
 * keeps its size.
 */

interface Row {
  open: string
  tcs: string[]
  tail: string
}

export interface SplitCellRef {
  row: number
  col: number
}

/** PowerPoint's table limit */
const MAX_GRID = 75

const MERGE_ATTRS = ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'] as const
const TC_OPEN = /^<a:tc(\s[^>]*)?>/

const num = (tc: string, name: string): number => {
  const m = new RegExp(`\\s${name}="(\\d+)"`).exec(TC_OPEN.exec(tc)?.[0] ?? '')
  return m ? Number(m[1]) : 0
}
const flag = (tc: string, name: string): boolean =>
  new RegExp(`\\s${name}="(?:1|true)"`).test(TC_OPEN.exec(tc)?.[0] ?? '')

function setAttr(tc: string, name: string, val: number | null): string {
  return tc.replace(TC_OPEN, (open) => {
    const cleaned = open.replace(new RegExp(`\\s${name}="[^"]*"`), '')
    return val == null ? cleaned : cleaned.replace(/^<a:tc/, `<a:tc ${name}="${val}"`)
  })
}

const bare = (tc: string): string => MERGE_ATTRS.reduce((x, name) => setAttr(x, name, null), tc)

const TX_BODY = /<a:txBody(\s[^>]*)?>([\s\S]*?)<\/a:txBody>/

/** The cell with no text, keeping the font and paragraph settings its text had. */
function emptied(tc: string): string {
  return tc.replace(TX_BODY, (_m, attrs: string | undefined, body: string) => {
    const head = /^([\s\S]*?)(?=<a:p[\s>/])/.exec(body)?.[1] ?? '<a:bodyPr/><a:lstStyle/>'
    const p = /<a:p>([\s\S]*?)<\/a:p>/.exec(body)?.[1] ?? ''
    const pPr = /^<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/.exec(p)?.[0] ?? ''
    const rPr = /<a:rPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:rPr>)/.exec(p)
    const end = /<a:endParaRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:endParaRPr>)/.exec(p)?.[0] ?? ''
    const inner = (rPr?.[2] ?? '').replace(
      /<a:hlink(?:Click|MouseOver)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:hlink(?:Click|MouseOver)>)/g,
      '',
    )
    const endXml = rPr
      ? inner
        ? `<a:endParaRPr${rPr[1]}>${inner}</a:endParaRPr>`
        : `<a:endParaRPr${rPr[1]}/>`
      : end
    return `<a:txBody${attrs ?? ''}>${head}<a:p>${pPr}${endXml}</a:p></a:txBody>`
  })
}

/** `total` shared among `parts`, the first ones taking what is left over. */
function spread(total: number, parts: number): number[] {
  const base = Math.floor(total / parts)
  const rem = total % parts
  return Array.from({ length: parts }, (_x, i) => base + (i < rem ? 1 : 0))
}

const setSize = (open: string, attr: 'w' | 'h', val: number): string =>
  new RegExp(`\\s${attr}="[^"]*"`).test(open)
    ? open.replace(new RegExp(`(\\s${attr}=")[^"]*"`), `$1${val}"`)
    : open.replace(/^<a:(gridCol|tr)/, `<a:$1 ${attr}="${val}"`)

const sizeOf = (open: string, attr: 'w' | 'h'): number =>
  Number(new RegExp(`\\s${attr}="(\\d+)"`).exec(open)?.[1] ?? 0)

/**
 * Split each cell given into `cols` × `rows` cells; the text stays in the first.
 * Null when the table is not a full grid, a cell given is covered by a merge,
 * nothing would change, or the table would pass PowerPoint's size limit.
 */
export function splitTableCellsXml(
  xml: string,
  cells: readonly SplitCellRef[],
  cols: number,
  rows: number,
): string | null {
  if (!Number.isInteger(cols) || !Number.isInteger(rows) || cols < 1 || rows < 1) return null
  const gridM = /<a:tblGrid(?:\s[^>]*)?>([\s\S]*?)<\/a:tblGrid>/.exec(xml)
  const firstTr = xml.search(/<a:tr[\s>]/)
  const lastTr = xml.lastIndexOf('</a:tr>')
  if (!gridM || firstTr < 0 || lastTr < firstTr) return null
  const gridCols = gridM[1]!.match(/<a:gridCol\b[^>]*?(?:\/>|>[\s\S]*?<\/a:gridCol>)/g) ?? []
  const table: Row[] = []
  const rowsEnd = lastTr + '</a:tr>'.length
  for (const m of xml.slice(firstTr, rowsEnd).matchAll(/<a:tr(?:\s[^>]*)?>([\s\S]*?)<\/a:tr>/g)) {
    const inner = m[1]!
    const tcs = inner.match(/<a:tc(?:\s[^>]*)?>[\s\S]*?<\/a:tc>/g) ?? []
    if (tcs.length !== gridCols.length) return null
    const lastTc = inner.lastIndexOf('</a:tc>')
    table.push({
      open: /^<a:tr(?:\s[^>]*)?>/.exec(m[0])![0],
      tcs,
      tail: lastTc < 0 ? '' : inner.slice(lastTc + '</a:tc>'.length),
    })
  }
  if (!table.length || !gridCols.length) return null

  const seen = new Set<string>()
  const targets = cells
    .filter((c) => !seen.has(`${c.row},${c.col}`) && !!seen.add(`${c.row},${c.col}`))
    .map((c) => ({ ...c }))
    .sort((a, b) => a.row - b.row || a.col - b.col)
  if (!targets.length) return null
  let changed = false

  for (let t = 0; t < targets.length; t++) {
    const { row: r0, col: c0 } = targets[t]!
    const origin = table[r0]?.tcs[c0]
    if (!origin || flag(origin, 'hMerge') || flag(origin, 'vMerge')) return null
    let g = num(origin, 'gridSpan') || 1
    let v = num(origin, 'rowSpan') || 1
    if (cols === g && rows === v && g === 1 && v === 1) continue
    changed = true

    if (cols > g) {
      const parts = spread(cols, g)
      for (let i = g - 1; i >= 0; i--) {
        const extra = parts[i]! - 1
        if (!extra) continue
        const c = c0 + i
        const w = sizeOf(gridCols[c]!, 'w')
        const each = Math.floor(w / parts[i]!)
        gridCols[c] = setSize(gridCols[c]!, 'w', w - each * extra)
        gridCols.splice(c + 1, 0, ...Array<string>(extra).fill(`<a:gridCol w="${each}"/>`))
        for (const row of table) {
          const here = row.tcs[c]!
          let oc = c
          while (oc > 0 && flag(row.tcs[oc]!, 'hMerge')) oc--
          row.tcs[oc] = setAttr(
            row.tcs[oc]!,
            'gridSpan',
            (num(row.tcs[oc]!, 'gridSpan') || 1) + extra,
          )
          let covered = setAttr(bare(emptied(here)), 'hMerge', 1)
          if (flag(here, 'vMerge')) covered = setAttr(covered, 'vMerge', 1)
          if (num(here, 'rowSpan') > 1) covered = setAttr(covered, 'rowSpan', num(here, 'rowSpan'))
          row.tcs.splice(c + 1, 0, ...Array<string>(extra).fill(covered))
        }
        for (let u = t + 1; u < targets.length; u++) {
          if (targets[u]!.col > c) targets[u]!.col += extra
        }
      }
      g = cols
    }

    if (rows > v) {
      const parts = spread(rows, v)
      for (let j = v - 1; j >= 0; j--) {
        const extra = parts[j]! - 1
        if (!extra) continue
        const r = r0 + j
        const row = table[r]!
        const h = sizeOf(row.open, 'h')
        const each = Math.floor(h / parts[j]!)
        row.open = setSize(row.open, 'h', h - each * extra)
        const below = row.tcs.map((here, c) => {
          let or = r
          while (or > 0 && flag(table[or]!.tcs[c]!, 'vMerge')) or--
          const top = table[or]!.tcs[c]!
          table[or]!.tcs[c] = setAttr(top, 'rowSpan', (num(top, 'rowSpan') || 1) + extra)
          let covered = setAttr(bare(emptied(here)), 'vMerge', 1)
          if (flag(here, 'hMerge')) covered = setAttr(covered, 'hMerge', 1)
          if (num(here, 'gridSpan') > 1)
            covered = setAttr(covered, 'gridSpan', num(here, 'gridSpan'))
          return covered
        })
        const added = Array.from({ length: extra }, () => ({
          open: `<a:tr h="${each}">`,
          tcs: [...below],
          tail: '',
        }))
        table.splice(r + 1, 0, ...added)
        for (let u = t + 1; u < targets.length; u++) {
          if (targets[u]!.row > r) targets[u]!.row += extra
        }
      }
      v = rows
    }

    // the cell's block of grid cells, now cols or more wide and rows or more tall, is shared out
    const body = TX_BODY.exec(emptied(table[r0]!.tcs[c0]!))?.[0]
    const colSpans = spread(g, cols)
    const rowSpans = spread(v, rows)
    let rr = r0
    for (const rs of rowSpans) {
      let cc = c0
      for (const cs of colSpans) {
        for (let dr = 0; dr < rs; dr++) {
          for (let dc = 0; dc < cs; dc++) {
            let tc = bare(table[rr + dr]!.tcs[cc + dc]!)
            if (!dr && !dc) {
              if (cs > 1) tc = setAttr(tc, 'gridSpan', cs)
              if (rs > 1) tc = setAttr(tc, 'rowSpan', rs)
              if (body && (rr !== r0 || cc !== c0)) tc = tc.replace(TX_BODY, () => body)
            } else {
              if (dc) tc = setAttr(tc, 'hMerge', 1)
              if (dr) tc = setAttr(tc, 'vMerge', 1)
              if (!dr && rs > 1) tc = setAttr(tc, 'rowSpan', rs)
              if (!dc && cs > 1) tc = setAttr(tc, 'gridSpan', cs)
            }
            table[rr + dr]!.tcs[cc + dc] = tc
          }
        }
        cc += cs
      }
      rr += rs
    }
  }

  if (!changed || gridCols.length > MAX_GRID || table.length > MAX_GRID) return null
  const gridStart = gridM.index + gridM[0].indexOf('>') + 1
  const gridEnd = gridM.index + gridM[0].length - '</a:tblGrid>'.length
  return (
    xml.slice(0, gridStart) +
    gridCols.join('') +
    xml.slice(gridEnd, firstTr) +
    table.map((row) => `${row.open}${row.tcs.join('')}${row.tail}</a:tr>`).join('') +
    xml.slice(rowsEnd)
  )
}
