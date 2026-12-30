import { child, childrenNamed, type XmlNode } from './xml'

export interface CellValue {
  v: string
  f: string
}

export interface GeometryRow {
  type: string
  cells: Map<string, string>
}

export interface GeometrySection {
  noFill: boolean
  noLine: boolean
  noShow: boolean
  /** the instance wrote rows of its own, so the path is sized for it and not for its master */
  own: boolean
  rows: GeometryRow[]
}

type StyleKind = 'line' | 'fill' | 'text'

const STYLE_ATTR: Record<StyleKind, string> = {
  line: 'LineStyle',
  fill: 'FillStyle',
  text: 'TextStyle',
}

const FILL_CELLS = new Set([
  'FillForegnd',
  'FillBkgnd',
  'FillPattern',
  'FillForegndTrans',
  'FillBkgndTrans',
  'ShdwForegnd',
  'ShdwPattern',
])

const TEXT_CELLS = new Set([
  'VerticalAlign',
  'TextBkgnd',
  'TextDirection',
  'LeftMargin',
  'RightMargin',
  'TopMargin',
  'BottomMargin',
])

const cellCache = new WeakMap<XmlNode, Map<string, CellValue>>()

function cellsOf(node: XmlNode): Map<string, CellValue> {
  let cells = cellCache.get(node)
  if (!cells) {
    cells = new Map()
    for (const cell of node.children) {
      if (cell.name !== 'Cell' || cell.attrs.N === undefined || cell.attrs.V === undefined) continue
      cells.set(cell.attrs.N, { v: cell.attrs.V, f: cell.attrs.F ?? '' })
    }
    cellCache.set(node, cells)
  }
  return cells
}

function firstRow(node: XmlNode, section: string): XmlNode | undefined {
  for (const candidate of node.children) {
    if (candidate.name === 'Section' && candidate.attrs.N === section) {
      if (candidate.attrs.Del === '1') return undefined
      return child(candidate, 'Row')
    }
  }
  return undefined
}

const isDeleted = (node: XmlNode): boolean => node.attrs.Del === '1'

function rowCellAt(
  node: XmlNode,
  section: string,
  ix: string,
  name: string,
): CellValue | undefined {
  const rows = node.children.find(
    (candidate) => candidate.name === 'Section' && candidate.attrs.N === section,
  )
  if (!rows || rows.attrs.Del === '1') return undefined
  const row = rows.children.find(
    (candidate) => candidate.name === 'Row' && (candidate.attrs.IX ?? '0') === ix,
  )
  return row ? cellsOf(row).get(name) : undefined
}

/** One shape's cells seen through instance, then master shape, then stylesheets. */
export class Sheet {
  constructor(
    readonly inst: XmlNode | undefined,
    readonly master: XmlNode | undefined,
    private readonly styles: Map<string, XmlNode>,
  ) {}

  attr(name: string): string | undefined {
    return this.inst?.attrs[name] ?? this.master?.attrs[name]
  }

  private local<T>(pick: (node: XmlNode) => T | undefined): T | undefined {
    const own = this.inst ? pick(this.inst) : undefined
    if (own !== undefined) return own
    return this.master ? pick(this.master) : undefined
  }

  private fromStyle<T>(kind: StyleKind, pick: (node: XmlNode) => T | undefined): T | undefined {
    let id = this.attr(STYLE_ATTR[kind]) ?? '0'
    for (let hops = 0; hops < 32; hops++) {
      const style = this.styles.get(id)
      if (!style) return undefined
      const found = pick(style)
      if (found !== undefined) return found
      const next = style.attrs[STYLE_ATTR[kind]]
      if (next === undefined || next === id) return undefined
      id = next
    }
    return undefined
  }

  /** Set on the instance itself, not taken from its master. */
  hasOwn(name: string): boolean {
    return this.inst !== undefined && cellsOf(this.inst).get(name) !== undefined
  }

  hasLocal(name: string): boolean {
    return this.local((node) => cellsOf(node).get(name)) !== undefined
  }

  entry(name: string): CellValue | undefined {
    const pick = (node: XmlNode): CellValue | undefined => cellsOf(node).get(name)
    const local = this.local(pick)
    if (local !== undefined) return local
    if (FILL_CELLS.has(name)) return this.fromStyle('fill', pick)
    if (TEXT_CELLS.has(name)) return this.fromStyle('text', pick)
    return this.fromStyle('line', pick) ?? this.fromStyle('fill', pick)
  }

  cell(name: string): string | undefined {
    return this.entry(name)?.v
  }

  rowEntry(section: string, name: string): CellValue | undefined {
    const pick = (node: XmlNode): CellValue | undefined => {
      const row = firstRow(node, section)
      return row ? cellsOf(row).get(name) : undefined
    }
    return this.local(pick) ?? this.fromStyle('text', pick)
  }

  /** A cell of the row numbered `ix` set on the shape or its master, not taken from a stylesheet. */
  localRowEntryAt(section: string, ix: string, name: string): CellValue | undefined {
    return this.local((node) => rowCellAt(node, section, ix, name))
  }

  /** A cell of the row numbered `ix`, from the shape or else the stylesheet's row of that number. */
  rowEntryAt(section: string, ix: string, name: string): CellValue | undefined {
    const at = (node: XmlNode): CellValue | undefined => rowCellAt(node, section, ix, name)
    const first = (node: XmlNode): CellValue | undefined => {
      const row = firstRow(node, section)
      return row ? cellsOf(row).get(name) : undefined
    }
    return this.local(at) ?? this.fromStyle('text', at) ?? this.fromStyle('text', first)
  }

  /** The rows of a fill section, from the shape or else the stylesheet that has it. */
  fillRows(section: string): Map<string, CellValue>[] | undefined {
    const pick = (node: XmlNode): Map<string, CellValue>[] | undefined => {
      const rows = node.children.find(
        (candidate) => candidate.name === 'Section' && candidate.attrs.N === section,
      )
      if (!rows || isDeleted(rows)) return undefined
      return childrenNamed(rows, 'Row')
        .filter((row) => !isDeleted(row))
        .map(cellsOf)
    }
    return this.local(pick) ?? this.fromStyle('fill', pick)
  }

  user(rowName: string): string | undefined {
    return this.local((node) => {
      for (const section of node.children) {
        if (section.name !== 'Section' || section.attrs.N !== 'User') continue
        const row = section.children.find((r) => r.name === 'Row' && r.attrs.N === rowName)
        if (row) return cellsOf(row).get('Value')?.v
      }
      return undefined
    })
  }

  element(name: string): { node: XmlNode; fromMaster: boolean } | undefined {
    const own = child(this.inst, name)
    if (own) return { node: own, fromMaster: false }
    const inherited = child(this.master, name)
    return inherited ? { node: inherited, fromMaster: true } : undefined
  }

  geometry(): GeometrySection[] {
    const sections = new Map<
      string,
      { cells: Map<string, string>; rows: Map<string, GeometryRow>; own: boolean }
    >()
    // a master row sized by formula follows the instance; Visio writes such a row out, others may not
    const sized = (value: CellValue): string => {
      const text = value.f
        .trim()
        .replace(/^GUARD\((.*)\)$/i, '$1')
        .replace(/\s+/g, '')
      const number = '(-?[\\d.]+(?:E-?\\d+)?)'
      const after = new RegExp(`^(Width|Height)(?:([*/])${number})?$`, 'i').exec(text)
      const before = new RegExp(`^${number}\\*(Width|Height)$`, 'i').exec(text)
      if (!after && !before) return value.v
      const size = Number(this.cell(after ? after[1] : before![2]))
      const factor = Number(after ? (after[3] ?? 1) : before![1])
      const result = after?.[2] === '/' ? size / factor : size * factor
      return Number.isFinite(result) ? String(result) : value.v
    }
    for (const source of [this.master, this.inst]) {
      const follow = source === this.master && this.inst !== undefined
      for (const section of childrenNamed(source, 'Section')) {
        if (section.attrs.N !== 'Geometry') continue
        const ix = section.attrs.IX ?? '0'
        if (isDeleted(section)) {
          sections.delete(ix)
          continue
        }
        let merged = sections.get(ix)
        if (!merged) {
          merged = { cells: new Map(), rows: new Map(), own: false }
          sections.set(ix, merged)
        }
        for (const [name, value] of cellsOf(section)) merged.cells.set(name, value.v)
        for (const row of childrenNamed(section, 'Row')) {
          if (source === this.inst) merged.own = true
          const rowIx = row.attrs.IX ?? String(merged.rows.size + 1)
          if (isDeleted(row)) {
            merged.rows.delete(rowIx)
            continue
          }
          let target = merged.rows.get(rowIx)
          if (!target) {
            target = { type: row.attrs.T ?? '', cells: new Map() }
            merged.rows.set(rowIx, target)
          } else if (row.attrs.T) {
            target.type = row.attrs.T
          }
          for (const [name, value] of cellsOf(row))
            target.cells.set(name, follow ? sized(value) : value.v)
        }
      }
    }
    const byIndex = <T>(entries: Map<string, T>): T[] =>
      [...entries.entries()].sort((a, b) => Number(a[0]) - Number(b[0])).map((entry) => entry[1])
    return byIndex(sections).map((section) => ({
      noFill: section.cells.get('NoFill') === '1',
      noLine: section.cells.get('NoLine') === '1',
      noShow: section.cells.get('NoShow') === '1',
      own: section.own,
      rows: byIndex(section.rows),
    }))
  }
}
