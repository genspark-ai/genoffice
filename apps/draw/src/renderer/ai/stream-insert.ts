import type { ExcalidrawElement } from '../../shared/convert'
import { normalizeAiElements } from './draw-assistant'

export interface StreamCounts {
  shapes: number
  edges: number
  skipped: number
}

const ZERO: StreamCounts = { shapes: 0, edges: 0, skipped: 0 }

export function newStreamRunId(): string {
  return `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`
}

/* ------------------------------------------------------------------ draw.io */

interface ParsedCell {
  raw: string
  attrs: Record<string, string>
}

interface PendingEdge {
  raw: string
  source?: string
  target?: string
}

export interface DrawioStreamState {
  runId: string
  cursor: number
  idMap: Map<string, string>
  seen: Set<string>
  used: Set<string>
  pending: PendingEdge[]
  counts: StreamCounts
}

export function createDrawioStream(options: { runId: string }): DrawioStreamState {
  return {
    runId: options.runId,
    cursor: 0,
    idMap: new Map(),
    seen: new Set(),
    used: new Set(),
    pending: [],
    counts: { ...ZERO },
  }
}

function findTagEnd(text: string, start: number): number {
  let quote = ''
  for (let index = start; index < text.length; index++) {
    const character = text[index]
    if (quote) {
      if (character === quote) quote = ''
    } else if (character === '"' || character === "'") {
      quote = character
    } else if (character === '>') {
      return index
    }
  }
  return -1
}

function decodeAttribute(value: string): string {
  return value
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(Number(dec)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

function parseAttributes(tag: string): Record<string, string> {
  const attributes: Record<string, string> = {}
  const pattern = /([A-Za-z_:][\w:.-]*)\s*=\s*"([^"]*)"/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(tag))) attributes[match[1]] = decodeAttribute(match[2])
  return attributes
}

/**
 * Reads complete `<mxCell>` elements from cumulative streaming text. An
 * unfinished element keeps the cursor at its start so the next delta rescans
 * it; the tail is also rescanned because `<mxCell` itself may be split.
 */
function takeCompleteCells(
  text: string,
  from: number,
): { cells: ParsedCell[]; cursor: number } {
  const cells: ParsedCell[] = []
  let cursor = from
  while (cursor < text.length) {
    const start = text.indexOf('<mxCell', cursor)
    if (start < 0) {
      cursor = Math.max(cursor, text.length - 7)
      break
    }
    const next = text[start + '<mxCell'.length]
    if (next && /[A-Za-z0-9_:.-]/.test(next)) {
      cursor = start + '<mxCell'.length
      continue
    }
    const tagEnd = findTagEnd(text, start)
    if (tagEnd < 0) return { cells, cursor: start }
    const startTag = text.slice(start, tagEnd + 1)
    if (startTag.endsWith('/>')) {
      cells.push({ raw: startTag, attrs: parseAttributes(startTag) })
      cursor = tagEnd + 1
      continue
    }
    const close = text.indexOf('</mxCell>', tagEnd + 1)
    if (close < 0) return { cells, cursor: start }
    cells.push({
      raw: text.slice(start, close + '</mxCell>'.length),
      attrs: parseAttributes(startTag),
    })
    cursor = close + '</mxCell>'.length
  }
  return { cells, cursor }
}

function replaceStartTag(raw: string, values: Record<string, string>): string {
  const end = findTagEnd(raw, 0)
  if (end < 0) return raw
  let tag = raw.slice(0, end + 1)
  for (const [name, value] of Object.entries(values)) {
    if (value === undefined) continue
    const escaped = value.replace(/&/g, '&amp;').replace(/"/g, '&quot;')
    const pattern = new RegExp(`(\\b${name}\\s*=\\s*)"[^"]*"`)
    if (pattern.test(tag)) tag = tag.replace(pattern, `$1"${escaped}"`)
    else tag = tag.replace(/\s*(\/?>)$/, ` ${name}="${escaped}"$1`)
  }
  return tag + raw.slice(end + 1)
}

function allocateId(state: DrawioStreamState, original: string): string {
  const base = `ai-${state.runId}-${original.replace(/[^A-Za-z0-9_-]/g, '-') || 'cell'}`
  let id = base
  let suffix = 2
  while (state.used.has(id)) id = `${base}-${suffix++}`
  state.used.add(id)
  state.idMap.set(original, id)
  state.seen.add(original)
  return id
}

function cellValues(state: DrawioStreamState, attrs: Record<string, string>, id: string) {
  const parent = attrs.parent && attrs.parent !== '0' && attrs.parent !== '1'
    ? (state.idMap.get(attrs.parent) ?? '1')
    : '1'
  return {
    id,
    parent,
    ...(attrs.source ? { source: state.idMap.get(attrs.source) ?? attrs.source } : {}),
    ...(attrs.target ? { target: state.idMap.get(attrs.target) ?? attrs.target } : {}),
  }
}

function edgeReady(state: DrawioStreamState, edge: PendingEdge): boolean {
  return (
    (!edge.source || state.idMap.has(edge.source)) &&
    (!edge.target || state.idMap.has(edge.target))
  )
}

function wrapModel(fragments: readonly string[]): string {
  return (
    '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>' +
    fragments.join('') +
    '</root></mxGraphModel>'
  )
}

/**
 * Parses cells that finished in this delta and returns one importable model.
 * Vertices and text arrive first; an edge waits until both endpoint ids have
 * been imported, so a stream never draws an arrow to a missing shape.
 */
export function pushDrawioStream(
  state: DrawioStreamState,
  text: string,
): { xml: string; counts: StreamCounts } {
  const scanned = takeCompleteCells(text, state.cursor)
  state.cursor = scanned.cursor
  const fragments: string[] = []
  let shapes = 0
  let edges = 0

  for (const cell of scanned.cells) {
    const attrs = cell.attrs
    const original = attrs.id
    if (!original || original === '0' || original === '1') continue
    if (state.seen.has(original)) continue
    state.seen.add(original)
    const isVertex = attrs.vertex === '1'
    const isEdge = attrs.edge === '1'
    if (!isVertex && !isEdge) continue
    if (isVertex) {
      const id = allocateId(state, original)
      fragments.push(replaceStartTag(cell.raw, cellValues(state, attrs, id)))
      shapes++
      continue
    }
    const edge: PendingEdge = {
      raw: cell.raw,
      source: attrs.source || undefined,
      target: attrs.target || undefined,
    }
    if (edgeReady(state, edge)) {
      const id = allocateId(state, original)
      fragments.push(replaceStartTag(cell.raw, cellValues(state, attrs, id)))
      edges++
    } else {
      state.pending.push(edge)
    }
  }

  const stillPending: PendingEdge[] = []
  for (const edge of state.pending) {
    if (!edgeReady(state, edge)) {
      stillPending.push(edge)
      continue
    }
    const original = parseAttributes(edge.raw.slice(0, findTagEnd(edge.raw, 0) + 1)).id
    const id = allocateId(state, original || `edge-${edges + 1}`)
    fragments.push(
      replaceStartTag(edge.raw, cellValues(state, parseAttributes(edge.raw), id)),
    )
    edges++
  }
  state.pending = stillPending

  state.counts.shapes += shapes
  state.counts.edges += edges
  state.counts.skipped = state.pending.length
  return {
    xml: fragments.length ? wrapModel(fragments) : '',
    counts: { shapes, edges, skipped: state.pending.length },
  }
}

/** Emits any edges whose endpoints arrived in the final delta. */
export function flushDrawioStream(state: DrawioStreamState): {
  xml: string
  counts: StreamCounts
} {
  const fragments: string[] = []
  let edges = 0
  const stillPending: PendingEdge[] = []
  for (const edge of state.pending) {
    if (!edgeReady(state, edge)) {
      stillPending.push(edge)
      continue
    }
    const attrs = parseAttributes(edge.raw)
    const id = allocateId(state, attrs.id || `edge-${edges + 1}`)
    fragments.push(replaceStartTag(edge.raw, cellValues(state, attrs, id)))
    edges++
  }
  state.pending = stillPending
  state.counts.edges += edges
  state.counts.skipped = state.pending.length
  return {
    xml: fragments.length ? wrapModel(fragments) : '',
    counts: { shapes: 0, edges, skipped: state.pending.length },
  }
}

/* --------------------------------------------------------------- Excalidraw */

interface PendingElement {
  original: string
  source: Record<string, unknown>
}

export interface ExcalidrawStreamState {
  runId: string
  cursor: number
  used: Set<string>
  seen: Set<string>
  map: Map<string, string>
  imported: Set<string>
  pending: PendingElement[]
  counts: StreamCounts
}

const ALLOWED_TYPES = new Set(['rectangle', 'ellipse', 'diamond', 'text', 'arrow', 'line'])

export function createExcalidrawStream(options: {
  runId: string
  existingIds?: Iterable<string>
}): ExcalidrawStreamState {
  return {
    runId: options.runId,
    cursor: 0,
    used: new Set(options.existingIds ?? []),
    seen: new Set(),
    map: new Map(),
    imported: new Set(),
    pending: [],
    counts: { ...ZERO },
  }
}

function takeJsonObjects(
  text: string,
  from: number,
): { objects: string[]; cursor: number } {
  const objects: string[] = []
  let depth = 0
  let start = -1
  let inString = false
  let escaped = false
  let index = from
  for (; index < text.length; index++) {
    const character = text[index]
    if (inString) {
      if (escaped) escaped = false
      else if (character === '\\') escaped = true
      else if (character === '"') inString = false
      continue
    }
    if (character === '"') {
      inString = true
      continue
    }
    if (character === '{') {
      if (depth === 0) {
        // Prose rarely opens with `{` followed by a JSON key; requiring one
        // keeps a stray brace in the answer from swallowing the diagram.
        let look = index + 1
        while (look < text.length && /\s/.test(text[look])) look++
        if (text[look] !== '"' && text[look] !== '}') continue
        start = index
      }
      depth++
    } else if (character === '}' && depth > 0) {
      depth--
      if (depth === 0 && start !== -1) {
        objects.push(text.slice(start, index + 1))
        start = -1
      }
    }
  }
  return { objects, cursor: start === -1 ? text.length : start }
}

function allocateElementId(state: ExcalidrawStreamState, original: string): string {
  const base = `ai-${state.runId}-${original.replace(/[^A-Za-z0-9_-]/g, '-') || 'el'}`
  let id = base
  let suffix = 2
  while (state.used.has(id) || state.used.has(`${id}-text`)) id = `${base}-${suffix++}`
  state.used.add(id)
  state.used.add(`${id}-text`)
  state.map.set(original, id)
  return id
}

function mappedBinding(state: ExcalidrawStreamState, value: unknown): unknown {
  if (typeof value !== 'string') return value
  return state.map.get(value) ?? value
}

function readiness(
  state: ExcalidrawStreamState,
  source: Record<string, unknown>,
): boolean {
  const start = source.startBinding as { elementId?: unknown } | undefined
  const end = source.endBinding as { elementId?: unknown } | undefined
  const container = source.containerId
  const ids: unknown[] = [
    start?.elementId,
    end?.elementId,
    container,
  ]
  return ids.every((value) => {
    if (typeof value !== 'string' || !value) return true
    return state.imported.has(value) || state.used.has(value)
  })
}

function remapSource(
  state: ExcalidrawStreamState,
  source: Record<string, unknown>,
  id: string,
): Record<string, unknown> {
  const next: Record<string, unknown> = { ...source, id }
  for (const key of ['startBinding', 'endBinding'] as const) {
    const binding = source[key] as { elementId?: unknown } | undefined
    if (binding && typeof binding === 'object') {
      next[key] = {
        ...binding,
        ...(typeof binding.elementId === 'string'
          ? { elementId: mappedBinding(state, binding.elementId) }
          : {}),
      }
    }
  }
  if (typeof source.containerId === 'string') {
    next.containerId = mappedBinding(state, source.containerId)
  }
  return next
}

function emitObject(
  state: ExcalidrawStreamState,
  original: string,
  source: Record<string, unknown>,
  elements: ExcalidrawElement[],
): { shapes: number; edges: number } {
  if (state.imported.has(original)) return { shapes: 0, edges: 0 }
  const mapped = state.map.get(original) ?? allocateElementId(state, original)
  const normalized = normalizeAiElements([remapSource(state, source, mapped)])
  state.imported.add(original)
  elements.push(...normalized)
  const type = typeof source.type === 'string' ? source.type : ''
  return type === 'arrow' || type === 'line'
    ? { shapes: 0, edges: 1 }
    : { shapes: 1, edges: 0 }
}

export function pushExcalidrawStream(
  state: ExcalidrawStreamState,
  text: string,
): { elements: ExcalidrawElement[]; counts: StreamCounts } {
  const scanned = takeJsonObjects(text, state.cursor)
  state.cursor = scanned.cursor
  const elements: ExcalidrawElement[] = []
  let shapes = 0
  let edges = 0

  const consider = (source: Record<string, unknown>) => {
    const type = typeof source.type === 'string' ? source.type : ''
    if (!ALLOWED_TYPES.has(type)) return
    const original =
      typeof source.id === 'string' && source.id ? source.id : `el-${state.seen.size + 1}`
    if (state.seen.has(original)) return
    state.seen.add(original)
    if (!readiness(state, source)) {
      state.pending.push({ original, source })
      return
    }
    const added = emitObject(state, original, source, elements)
    shapes += added.shapes
    edges += added.edges
  }

  for (const object of scanned.objects) {
    try {
      const parsed = JSON.parse(object) as unknown
      if (Array.isArray(parsed)) {
        for (const item of parsed) {
          if (item && typeof item === 'object') consider(item as Record<string, unknown>)
        }
      } else if (parsed && typeof parsed === 'object') {
        consider(parsed as Record<string, unknown>)
      }
    } catch {
      // An unfinished object stays for the next delta.
    }
  }

  const stillPending: PendingElement[] = []
  for (const pending of state.pending) {
    if (!readiness(state, pending.source)) {
      stillPending.push(pending)
      continue
    }
    const added = emitObject(state, pending.original, pending.source, elements)
    shapes += added.shapes
    edges += added.edges
  }
  state.pending = stillPending

  state.counts.shapes += shapes
  state.counts.edges += edges
  state.counts.skipped = state.pending.length
  return { elements, counts: { shapes, edges, skipped: state.pending.length } }
}

export function flushExcalidrawStream(state: ExcalidrawStreamState): {
  elements: ExcalidrawElement[]
  counts: StreamCounts
} {
  const elements: ExcalidrawElement[] = []
  let shapes = 0
  let edges = 0
  const stillPending: PendingElement[] = []
  for (const pending of state.pending) {
    if (!readiness(state, pending.source)) {
      stillPending.push(pending)
      continue
    }
    const added = emitObject(state, pending.original, pending.source, elements)
    shapes += added.shapes
    edges += added.edges
  }
  state.pending = stillPending
  state.counts.shapes += shapes
  state.counts.edges += edges
  state.counts.skipped = state.pending.length
  return { elements, counts: { shapes, edges, skipped: state.pending.length } }
}
