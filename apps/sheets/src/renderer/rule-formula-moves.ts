/**
 * What becomes of the ranges and formulas of a conditional format or of a
 * validation rule when rows or columns are inserted or removed.
 *
 * A formula is written for the first cell of its rule, so a relative reference
 * means a distance. Within the rule's own table it stays the same: `A3<>A2` goes
 * on comparing with the row above. A reference to another table or another sheet
 * stays with the cells that it had. The distance changes for a part of the rule
 * then, and the rule is split there. A fixed reference ($B$2) follows its cell.
 */
import { columnIndex, columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitFormulaForRewrite } from '@genoffice/xlsx-gateway/domain/formula-shift'
import { FORMULA_REFERENCE_PATTERN } from '@genoffice/xlsx-gateway/gateway/xlsx-structure'
import { MAX_GRID_COLUMNS, MAX_GRID_ROWS } from '@genoffice/xlsx-gateway/shared/grid-bounds'

export type Axis = 'row' | 'column'
export type Cell = Readonly<Record<Axis, number>>
export interface Span {
  readonly start: number
  readonly end: number
}

export const SIZE: Cell = { row: MAX_GRID_ROWS, column: MAX_GRID_COLUMNS }

/** More pieces than this aren't worth it: then all cells get the formula of the first one. */
const MAX_PIECES = 100

/** Rows or columns that are inserted or removed. */
export interface LineChange {
  readonly axis: Axis
  readonly inserting: boolean
  /** By their place before the change, in order. `before` counts the lines in earlier blocks. */
  readonly blocks: readonly (Span & { readonly before: number })[]
}

export function lineChange(axis: Axis, inserting: boolean, spans: readonly Span[]): LineChange {
  let before = 0
  const blocks = [...spans]
    .sort((a, b) => a.start - b.start)
    .map(({ start, end }) => {
      const block = { start, end, before }
      before += end - start + 1
      return block
    })
  return { axis, inserting, blocks }
}

/** Where the start or the end of a span goes. A span that is removed ends before it starts. */
export function placeAfter(
  position: number,
  { inserting, blocks }: LineChange,
  side: 'start' | 'end',
): number {
  let [low, high] = [0, blocks.length]
  while (low < high) {
    const middle = (low + high) >> 1
    if (blocks[middle]!.start <= position) low = middle + 1
    else high = middle
  }
  const block = blocks[low - 1]
  if (!block) return position
  const lines = block.before + block.end - block.start + 1
  if (inserting) return position + lines
  if (position > block.end) return position - lines
  return block.start - block.before - (side === 'start' ? 0 : 1)
}

interface Part {
  readonly axis: Axis
  readonly position: number
  readonly fixed: boolean
}

const PART = /(\$?)(?:([A-Z]+)|([0-9]+))/gi

const partsOf = (reference: string): Part[] =>
  [...reference.matchAll(PART)].map(([, mark, letters, digits]) => ({
    axis: letters ? 'column' : 'row',
    position: letters ? columnIndex(letters.toUpperCase()) : Number(digits) - 1,
    fixed: mark === '$',
  }))

/** `write` gives the new positions of the parts, or null for #REF!. */
function writeReference(reference: string, positions: readonly number[] | null): string {
  if (!positions) return '#REF!'
  let part = 0
  return reference.replace(PART, (_part, mark: string, letters: string | undefined) => {
    const position = positions[part++]!
    return `${mark}${letters ? columnLabel(position) : position + 1}`
  })
}

const REFERENCE = new RegExp(FORMULA_REFERENCE_PATTERN.source, 'giu')

function replaceReferences(
  formula: string,
  replace: (reference: string, qualifier: string | undefined) => string,
): string {
  return splitFormulaForRewrite(formula)
    .map((segment, index) =>
      index % 2 === 1
        ? segment
        : segment.replace(
            REFERENCE,
            (_full, lead: string, qualifier: string | undefined, reference: string) => {
              const moved = replace(reference, qualifier)
              const plain = qualifier === undefined || moved === '#REF!'
              return `${lead}${plain ? '' : `${qualifier}!`}${moved}`
            },
          ),
    )
    .join('')
}

/** New positions for the ends of a reference on the axis, or null if all its cells are gone. */
function moveEnds(positions: readonly number[], change: LineChange): number[] | null {
  const last = SIZE[change.axis] - 1
  const [first = 0, end = first] = positions
  const start = placeAfter(first, change, 'start')
  const stop = placeAfter(end, change, 'end')
  if (first <= end ? start > stop || start > last : stop < 0) return null
  return positions.length === 1 ? [start] : [start, Math.min(stop, last)]
}

/**
 * A formula that is the same for all cells of its rule, like the source of a list.
 * It is also what the save makes of the formula of any rule in the file.
 */
export function moveWholeFormula(
  formula: string,
  change: LineChange,
  changesSheet: (qualifier: string | undefined) => boolean,
): string {
  return replaceReferences(formula, (reference, qualifier) => {
    if (!changesSheet(qualifier)) return reference
    const parts = partsOf(reference)
    const ends = parts.filter(({ axis }) => axis === change.axis).map(({ position }) => position)
    if (ends.length === 0) return reference
    const moved = moveEnds(ends, change)
    return writeReference(
      reference,
      moved &&
        parts.map(({ axis, position }) => (axis === change.axis ? moved.shift()! : position)),
    )
  })
}

/** A part of one of the rule's ranges, on the axis of the change. */
export interface PieceSpan extends Span {
  /** Index of the range. */
  readonly range: number
}
export interface RulePiece {
  readonly spans: readonly PieceSpan[]
  readonly formulas: readonly string[]
}

export interface RuleArea {
  readonly from: Readonly<Record<Axis, Span>>
  /** The rows or columns after the change, with new ones at the edge if they belong to it. */
  readonly to: Span
}

/** A reference goes around the end of the sheet: A1048576 is the cell above A1. */
const around = (position: number, size: number): number => ((position % size) + size) % size

/**
 * Moves a rule and splits it if it has to be. `first` picks the area whose first cell
 * the formulas are written for.
 */
export function moveRule(
  areas: readonly RuleArea[],
  formulas: readonly string[],
  change: LineChange,
  changesSheet: (qualifier: string | undefined) => boolean,
  first: (cells: readonly Cell[]) => number,
): RulePiece[] {
  const { axis, blocks } = change
  const other = axis === 'row' ? 'column' : 'row'
  const size = SIZE[axis]
  const starts = areas.map(({ from }) => ({
    row: from.row.start,
    column: from.column.start,
  }))
  const anchor = starts[first(starts)]!
  const lines =
    Math.max(...areas.map(({ from }) => from[axis].end)) -
    Math.min(...areas.map(({ from }) => from[axis].start)) +
    1
  /** False if only another sheet changes. */
  const onSheet = changesSheet(undefined)
  const lineAfter = (line: number, side: 'start' | 'end'): number =>
    onSheet ? placeAfter(line, change, side) : line

  /** The distance to the first cell, over the end of the sheet if that is shorter. */
  const distanceOf = ({ position }: Part): number => {
    const distance = position - anchor[axis]
    return distance > size / 2 ? distance - size : distance
  }
  /** References that don't keep their distance. */
  const far: { parts: Part[]; moves: boolean }[] = []
  /** Lines at the top of the sheet that would refer to a line above it. */
  let above = 0
  const isFar = (parts: Part[], moves: boolean): boolean =>
    parts.some((part) => !part.fixed && (!moves || !onSheet || Math.abs(distanceOf(part)) >= lines))
  for (const formula of formulas) {
    replaceReferences(formula, (reference, qualifier) => {
      const parts = partsOf(reference).filter((part) => part.axis === axis)
      const moves = changesSheet(qualifier)
      if (isFar(parts, moves)) far.push({ parts, moves })
      else
        for (const part of parts)
          if (!part.fixed && anchor[axis] + distanceOf(part) >= 0)
            above = Math.max(above, -distanceOf(part))
      return reference
    })
  }

  /** What a far reference is for the cell in a line: positions if fixed, else distances. */
  const answer = ({ parts, moves }: (typeof far)[number], line: number): number[] | null => {
    const positions = parts.map((part) => (part.fixed ? part.position : line + distanceOf(part)))
    const outside = positions.some((position) => position < 0 || position >= size)
    const moved = moves && !outside ? moveEnds(positions, change) : positions
    const at = outside ? line : lineAfter(line, 'start')
    return moved && moved.map((position, i) => (parts[i]!.fixed ? position : position - at))
  }

  // The answers change where the cell or its reference passes a block.
  const edges = far.length > 0 ? blocks.flatMap(({ start, end }) => [start, end + 1]) : []
  const cuts = [
    ...new Set(
      [0, ...far.flatMap(({ parts, moves }) => (moves ? parts.map(distanceOf) : []))].flatMap(
        (distance) => edges.map((edge) => edge - distance),
      ),
    ),
  ].sort((a, b) => a - b)

  const pieces = new Map<string, { spans: PieceSpan[]; answers: (number[] | null)[] }>()
  areas.forEach(({ from, to }, range) => {
    if (to.start > to.end) return
    const { start, end } = from[axis]
    const inside = cuts.filter((cut) => cut > start && cut <= end)
    const parts = [start, ...inside]
      .map((line, i) => ({ line, end: (inside[i] ?? end + 1) - 1 }))
      .filter(({ line, end }) => lineAfter(line, 'start') <= lineAfter(end, 'end'))
    parts.forEach(({ line }, i) => {
      const answers = far.map((reference) => answer(reference, line))
      let key = JSON.stringify(answers)
      if (!pieces.has(key) && pieces.size >= MAX_PIECES) key = [...pieces.keys()][0]!
      const piece = pieces.get(key) ?? { spans: [], answers }
      pieces.set(key, piece)
      // New lines belong to the piece above them. At the edge of the sheet, those that would
      // refer to a line outside are left out.
      const next = parts[i + 1]
      const outside = far.flatMap(({ parts }, n) =>
        parts.map(({ fixed }, k) => (fixed ? 0 : -(piece.answers[n]?.[k] ?? 0))),
      )
      const first = lineAfter(line, 'start')
      const span = {
        range,
        start: Math.max(i === 0 ? Math.min(first, Math.max(to.start, ...outside)) : first, above),
        end: next ? lineAfter(next.line, 'start') - 1 : to.end,
      }
      const previous = piece.spans.at(-1)
      if (previous?.range === range && previous.end + 1 === span.start) {
        piece.spans[piece.spans.length - 1] = { ...previous, end: span.end }
      } else if (span.start <= span.end) piece.spans.push(span)
    })
  })

  return [...pieces.values()]
    .filter(({ spans }) => spans.length > 0)
    .map(({ spans, answers }) => {
      const cells = spans.map(({ range, start }) =>
        axis === 'row'
          ? { row: start, column: starts[range]!.column }
          : { row: starts[range]!.row, column: start },
      )
      const cell = cells[first(cells)]!
      let at = 0
      const written = formulas.map((formula) =>
        replaceReferences(formula, (reference, qualifier) => {
          const parts = partsOf(reference)
          const ends = parts.filter((part) => part.axis === axis)
          const moves = changesSheet(qualifier)
          let moved: number[] | null
          if (isFar(ends, moves)) {
            const known = answers[at++]!
            moved =
              known &&
              known.map((value, i) => (ends[i]!.fixed ? value : around(value + cell[axis], size)))
          } else {
            const fixed = ends.every((part) => part.fixed)
            const place = ({ position }: Part, i: number): number =>
              moves ? placeAfter(position, change, i === 0 ? 'start' : 'end') : position
            moved =
              fixed && ends.length > 0 && moves
                ? moveEnds(
                    ends.map(({ position }) => position),
                    change,
                  )
                : ends.map((part, i) =>
                    part.fixed ? place(part, i) : around(cell[axis] + distanceOf(part), size),
                  )
          }
          return writeReference(
            reference,
            moved &&
              parts.map((part) =>
                part.axis === axis
                  ? moved.shift()!
                  : part.fixed
                    ? part.position
                    : around(part.position + cell[other] - anchor[other], SIZE[other]),
              ),
          )
        }),
      )
      return { spans, formulas: written }
    })
}
