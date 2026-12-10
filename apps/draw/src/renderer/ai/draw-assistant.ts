import type { DrawDoc, DrawEditor } from '../../shared/doc'
import { diagramPageCount, extractDiagramXml } from '../../shared/mxfile'
import { summarizeCells } from '../../shared/drawio-edit'
import { newBaseElement, type ExcalidrawElement } from '../../shared/convert'

export type DrawAiReply =
  | { kind: 'drawio'; xml: string; answer: string }
  | { kind: 'excalidraw'; elements: ExcalidrawElement[]; answer: string }

export const DRAWIO_SYSTEM_PROMPT = [
  'You are a draw.io diagram assistant. Draw clear flowcharts, architecture, mind maps, and process diagrams.',
  'Start with one short plain-text sentence describing the diagram, then return one complete <mxGraphModel>...</mxGraphModel> element. Do not use markdown fences.',
  'The model must contain <root><mxCell id="0"/><mxCell id="1" parent="0"/> then your cells with parent="1".',
  'Emit vertices and their text before the edges that use them, so a streamed diagram can be drawn shape-first.',
  'Use vertex="1" cells with <mxGeometry x y width height as="geometry"/> and edge="1" cells with source/target ids.',
  'Use short unique ids (letters and digits). Put labels in value with plain text only; no HTML, images, links, or scripts.',
  'Style shapes with fillColor, strokeColor, fontColor, fontSize, rounded=1, dashed=1 where useful.',
  'Lay the diagram out starting near x=40 y=40; the app places it beside existing content.',
].join(' ')

export const EXCALIDRAW_SYSTEM_PROMPT = [
  'You are an Excalidraw diagram assistant. Draw clear flowcharts, architecture, mind maps, and process diagrams.',
  'Start with one short plain-text sentence describing the diagram, then return only JSON objects, one per line, with no markdown fences.',
  'Each object is an Excalidraw element skeleton:',
  '{"id":"a1","type":"rectangle","x":0,"y":0,"width":160,"height":80,"text":"Start","strokeColor":"#1e1e1e","backgroundColor":"#ffffff"}',
  'Allowed types: rectangle, ellipse, diamond, text, arrow, line.',
  'Emit shapes and text before arrows that bind to them, so a streamed diagram can be drawn shape-first.',
  'For arrows use {"id":"b1","type":"arrow","x":...,"y":...,"width":...,"height":...,"points":[[0,0],[120,40]],"startBinding":{"elementId":"a1"},"endBinding":{"elementId":"a2"},"endArrowhead":"arrow"}.',
  'Text elements need {"type":"text","text":"...","fontSize":16}. Scores and coordinates must be finite numbers.',
  'Place the diagram near the origin given in the request. Use readable spacing and avoid overlapping shapes.',
].join(' ')

function stripFences(text: string): string {
  return text
    .trim()
    .replace(/^```(?:json|xml)?\s*/i, '')
    .replace(/\s*```$/, '')
    .trim()
}

export function parseDrawioReply(raw: string): DrawAiReply {
  const text = stripFences(raw)
  const xml = extractDiagramXml(text)
  if (!xml) throw new Error('The model did not return a draw.io diagram.')
  return { kind: 'drawio', xml, answer: streamNarrative(raw, 'drawio') || 'Diagram generated' }
}

function scanJsonObjects(text: string): string[] {
  const objects: string[] = []
  let depth = 0
  let start = -1
  let inString = false
  let escaped = false
  for (let index = 0; index < text.length; index++) {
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
      if (depth === 0) start = index
      depth++
    } else if (character === '}') {
      depth--
      if (depth === 0 && start !== -1) {
        objects.push(text.slice(start, index + 1))
        start = -1
      }
    }
  }
  return objects
}

function finite(value: unknown, fallback: number): number {
  const parsed = typeof value === 'number' ? value : Number.parseFloat(String(value ?? ''))
  return Number.isFinite(parsed) ? parsed : fallback
}

function textValue(value: unknown): string {
  return typeof value === 'string' ? value.slice(0, 4000) : ''
}

const ALLOWED_TYPES = new Set(['rectangle', 'ellipse', 'diamond', 'text', 'arrow', 'line'])

export function normalizeAiElements(raw: unknown[]): ExcalidrawElement[] {
  const elements: ExcalidrawElement[] = []
  const used = new Set<string>()
  for (const [index, item] of raw.entries()) {
    if (!item || typeof item !== 'object') continue
    const source = item as Record<string, unknown>
    const type = typeof source.type === 'string' ? source.type : ''
    if (!ALLOWED_TYPES.has(type)) continue
    const providedId = typeof source.id === 'string' && source.id ? source.id : `ai-${index + 1}`
    let id = providedId
    let suffix = 2
    while (used.has(id)) id = `${providedId}-${suffix++}`
    used.add(id)

    const text = textValue(source.text)
    const x = finite(source.x, 40)
    const y = finite(source.y, 40)
    const width = Math.max(1, finite(source.width, type === 'text' ? 240 : 160))
    const height = Math.max(1, finite(source.height, type === 'text' ? 40 : 80))
    const base = newBaseElement(type, id, x, y, width, height)
    base.strokeColor = typeof source.strokeColor === 'string' ? source.strokeColor : '#1e1e1e'
    base.backgroundColor =
      typeof source.backgroundColor === 'string'
        ? source.backgroundColor
        : type === 'text'
          ? 'transparent'
          : '#ffffff'
    base.strokeStyle = source.strokeStyle === 'dashed' ? 'dashed' : 'solid'

    if (type === 'text') {
      const fontSize = Math.max(8, finite(source.fontSize, 16))
      Object.assign(base, {
        text,
        originalText: text,
        fontSize,
        fontFamily: 2,
        textAlign: 'left',
        verticalAlign: 'top',
        containerId: null,
        lineHeight: 1.25,
        baseline: fontSize,
        autoResize: true,
      })
    } else if (type === 'arrow' || type === 'line') {
      const points: [number, number][] = Array.isArray(source.points)
        ? source.points.slice(0, 200).map((point): [number, number] => {
            if (Array.isArray(point)) {
              return [finite(point[0], 0), finite(point[1], 0)]
            }
            const value = point as { x?: unknown; y?: unknown }
            return [finite(value.x, 0), finite(value.y, 0)]
          })
        : []
      if (points.length < 2) points.push([width, 0])
      const startBinding = source.startBinding as { elementId?: unknown } | undefined
      const endBinding = source.endBinding as { elementId?: unknown } | undefined
      Object.assign(base, {
        points,
        startBinding:
          startBinding && typeof startBinding.elementId === 'string'
            ? { elementId: startBinding.elementId, focus: 0, gap: 4 }
            : null,
        endBinding:
          endBinding && typeof endBinding.elementId === 'string'
            ? { elementId: endBinding.elementId, focus: 0, gap: 4 }
            : null,
        startArrowhead: null,
        endArrowhead: type === 'arrow' ? 'arrow' : null,
        lastCommittedPoint: null,
        elbowed: false,
      })
    } else if (type === 'rectangle' && source.roundness) {
      base.roundness = { type: 3 }
    }

    if (text && (type === 'rectangle' || type === 'ellipse' || type === 'diamond')) {
      const fontSize = Math.max(8, finite(source.fontSize, 14))
      const textId = `${id}-text`
      const label: ExcalidrawElement = {
        ...newBaseElement(
          'text',
          textId,
          x + 8,
          y + height / 2 - fontSize * 0.75,
          Math.max(20, width - 16),
          fontSize * 1.3,
        ),
        text,
        originalText: text,
        fontSize,
        fontFamily: 2,
        textAlign: 'center',
        verticalAlign: 'middle',
        containerId: id,
        lineHeight: 1.25,
        baseline: fontSize,
        autoResize: false,
      }
      base.boundElements = [{ type: 'text', id: textId }]
      elements.push(base, label)
      continue
    }
    elements.push(base)
  }
  return elements
}

export function parseExcalidrawReply(raw: string): DrawAiReply {
  const text = stripFences(raw)
  const parsed: unknown[] = []
  try {
    const direct = JSON.parse(text) as unknown
    if (Array.isArray(direct)) parsed.push(...direct)
    else if (direct && typeof direct === 'object') parsed.push(direct)
  } catch {
    for (const object of scanJsonObjects(text)) {
      try {
        parsed.push(JSON.parse(object))
      } catch {
        // Ignore an unfinished trailing object from a streamed reply.
      }
    }
  }
  const elements = normalizeAiElements(parsed)
  if (!elements.length) throw new Error('The model did not return Excalidraw elements.')
  return {
    kind: 'excalidraw',
    elements,
    answer: streamNarrative(raw, 'excalidraw') || `${elements.length} elements generated`,
  }
}

export function parseDrawReply(raw: string, editor: DrawEditor): DrawAiReply {
  return editor === 'drawio' ? parseDrawioReply(raw) : parseExcalidrawReply(raw)
}

/** Prose that arrived before the first markup token, for streaming display. */
export function streamNarrative(raw: string, editor: DrawEditor): string {
  const marker = editor === 'drawio' ? /<[A-Za-z!/]/ : /\{/
  const cut = raw.search(marker)
  const head = (cut < 0 ? raw : raw.slice(0, cut))
    .replace(/```[A-Za-z]*/g, '')
    .trim()
  return head.slice(0, 600)
}

/** Parses whatever is complete so far; null means there is no artifact yet. */
export function tryParseDrawReply(raw: string, editor: DrawEditor): DrawAiReply | null {
  try {
    return parseDrawReply(raw, editor)
  } catch {
    return null
  }
}

export function replyDescription(reply: DrawAiReply): string {
  return reply.kind === 'drawio'
    ? 'draw.io diagram'
    : `${reply.elements.length} Excalidraw elements`
}

function sceneElements(doc: DrawDoc, limit: number) {
  return doc.excalidraw.elements
    .filter((element) => !element.isDeleted)
    .slice(0, limit)
    .map((element) => ({
      type: element.type,
      text: typeof element.text === 'string' ? element.text.slice(0, 200) : '',
      x: element.x,
      y: element.y,
      width: element.width,
      height: element.height,
    }))
}

function sceneRight(doc: DrawDoc): number {
  let right = 0
  for (const element of doc.excalidraw.elements) {
    if (element.isDeleted) continue
    const x = Number(element.x)
    const width = Number(element.width)
    if (Number.isFinite(x) && Number.isFinite(width)) right = Math.max(right, x + width)
  }
  return right ? right + 120 : 40
}

export function buildDrawPrompt(
  doc: DrawDoc,
  editor: DrawEditor,
  prompt: string,
  history: readonly { prompt: string; reply: DrawAiReply }[],
  includeCanvas: boolean,
): string {
  const canvas = !includeCanvas
    ? undefined
    : editor === 'drawio'
      ? {
          editor,
          pages: diagramPageCount(doc.drawio.xml),
          cells: summarizeCells(doc.drawio.xml),
          origin: { x: 40, y: 40 },
        }
      : {
          editor,
          elements: sceneElements(doc, 120),
          origin: { x: sceneRight(doc), y: 40 },
        }
  const turns = history.slice(-3).map(({ prompt: question, reply }) => ({
    question: question.slice(0, 500),
    answer: replyDescription(reply),
  }))
  const payload: Record<string, unknown> = {
    request: prompt.slice(0, 2000),
    ...(canvas ? { canvas } : {}),
    history: turns,
  }
  let encoded = JSON.stringify(payload)
  while (encoded.length > 32000) {
    const value = payload.canvas as { cells?: unknown[]; elements?: unknown[] } | undefined
    if (value?.cells?.length) value.cells.pop()
    else if (value?.elements?.length) value.elements.pop()
    else if ((payload.history as unknown[]).length) (payload.history as unknown[]).shift()
    else break
    encoded = JSON.stringify(payload)
  }
  return encoded
}
