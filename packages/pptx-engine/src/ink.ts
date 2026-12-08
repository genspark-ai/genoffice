/**
 * Ink as PowerPoint stores it: a p:contentPart (in an mc:Choice) pointing at an InkML part,
 * with a picture of the strokes as the Fallback. Reads the traces so the editor can treat
 * them as ink, and writes new ink in the form PowerPoint's own show writes it.
 */
import type { EmuRect, InkTrace, PictureInk, Transform } from './types'
import { creationIdXml, escapeXmlAttr } from './xml-utils'

export const INK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml'
export const INKML_CONTENT_TYPE = 'application/inkml+xml'
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

const EMU_PER_CM = 360000
/** PowerPoint's trace unit: 1000 per cm */
export const INK_UNIT = 360
const EMU_PER: Record<string, number> = {
  cm: EMU_PER_CM,
  mm: 36000,
  in: 914400,
  pt: 12700,
  himetric: 360,
  emu: 1,
}

const MAX_INKML_CHARS = 8_000_000
const MAX_TRACES = 5000
const MAX_TRACE_POINTS = 20_000

/** cm per brush dimension, as PowerPoint's show writes its tools */
export const INK_BRUSHES = {
  pen: { width: 0.05292, height: 0.05292 },
  highlighter: { width: 0.08819, height: 0.35278 },
} as const

const attr = (tag: string, name: string): string | undefined =>
  new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)
    .exec(tag)
    ?.slice(1)
    .find((v) => v != null)

/**
 * The elements of one name as [attributes, body], in one pass: a tag that never closes is
 * looked for once, and no more than MAX_TRACES elements are handed out.
 */
function* el(xml: string, name: string): Generator<[string, string]> {
  const open = new RegExp(`<(?:\\w+:)?${name}\\b`, 'g')
  const close = new RegExp(`</(?:\\w+:)?${name}>`, 'g')
  let unclosed = false
  for (let n = 0; n < MAX_TRACES && open.exec(xml); n++) {
    const at = open.lastIndex
    const gt = xml.indexOf('>', at)
    if (gt < 0) return
    open.lastIndex = gt + 1
    if (xml[gt - 1] === '/') {
      yield [xml.slice(at, gt - 1), '']
      continue
    }
    if (unclosed) continue
    close.lastIndex = gt + 1
    const end = close.exec(xml)
    if (!end) {
      unclosed = true
      continue
    }
    yield [xml.slice(at, gt), xml.slice(gt + 1, end.index)]
    open.lastIndex = close.lastIndex
  }
}

interface TraceFormat {
  xAt: number
  yAt: number
  /** EMU per trace unit */
  ux: number
  uy: number
}

const DEFAULT_FORMAT: TraceFormat = { xAt: 0, yAt: 1, ux: INK_UNIT, uy: INK_UNIT }

function readFormat(context: string): TraceFormat {
  const channels = [...el(context, 'channel')].map(([tag]) => ({
    name: attr(tag, 'name') ?? '',
    units: attr(tag, 'units'),
  }))
  const xAt = channels.findIndex((c) => c.name === 'X')
  const yAt = channels.findIndex((c) => c.name === 'Y')
  if (xAt < 0 || yAt < 0) return DEFAULT_FORMAT
  const unit = (name: string, at: number): number => {
    for (const [tag] of el(context, 'channelProperty')) {
      if (attr(tag, 'channel') !== name || attr(tag, 'name') !== 'resolution') continue
      const per = EMU_PER[(attr(tag, 'units') ?? '').replace(/^1\//, '')]
      const value = Number(attr(tag, 'value'))
      if (per && value > 0) return per / value
    }
    const per = EMU_PER[channels[at]!.units ?? '']
    // a bare cm channel is PowerPoint's 1000 per cm
    return per && per !== EMU_PER_CM ? per : INK_UNIT
  }
  return { xAt, yAt, ux: unit('X', xAt), uy: unit('Y', yAt) }
}

interface Brush {
  color: string
  width: number
  height: number
  highlighter: boolean
}

const DEFAULT_BRUSH: Brush = {
  color: '000000',
  width: INK_BRUSHES.pen.width * EMU_PER_CM,
  height: INK_BRUSHES.pen.height * EMU_PER_CM,
  highlighter: false,
}

function readBrush(body: string): Brush {
  const brush = { ...DEFAULT_BRUSH }
  let height: number | undefined
  for (const [tag] of el(body, 'brushProperty')) {
    const name = attr(tag, 'name')
    const value = attr(tag, 'value') ?? ''
    if (name === 'width' || name === 'height') {
      const emu = Number(value) * (EMU_PER[attr(tag, 'units') ?? 'cm'] ?? EMU_PER_CM)
      if (!(emu > 0) || !Number.isFinite(emu)) continue
      if (name === 'width') brush.width = emu
      else height = emu
    } else if (name === 'color' && /^#[0-9a-fA-F]{6}$/.test(value)) {
      brush.color = value.slice(1).toUpperCase()
    } else if (name === 'rasterOp' && value === 'maskPen') {
      brush.highlighter = true
    } else if (name === 'transparency' && Number(value) > 0) {
      brush.highlighter = true
    }
  }
  brush.height = height ?? brush.width
  return brush
}

const TOKEN = /([!'"])|(-?(?:\d+\.?\d*|\.\d+))|([*?])/g

/**
 * One trace's points in trace units, alternating x, y. Values are explicit (`!`), first
 * differences (`'`) or second differences (`"`); a prefix holds for its channel until the next.
 */
export function decodeInkTrace(text: string, xAt = 0, yAt = 1): number[] {
  const out: number[] = []
  const mode: string[] = []
  const last: number[] = []
  const vel: number[] = []
  for (const point of text.split(',')) {
    if (out.length >= MAX_TRACE_POINTS * 2) break
    let channel = 0
    for (const m of point.matchAll(TOKEN)) {
      if (m[1]) {
        mode[channel] = m[1]
        continue
      }
      const first = last[channel] === undefined
      const prev = last[channel] ?? 0
      let next = prev
      if (m[2] !== undefined) {
        const v = Number(m[2])
        const kind = first ? '!' : (mode[channel] ?? '!')
        if (kind === '!') {
          vel[channel] = v - prev
          next = v
        } else if (kind === "'") {
          vel[channel] = v
          next = prev + v
        } else {
          vel[channel] = (vel[channel] ?? 0) + v
          next = prev + vel[channel]!
        }
      }
      last[channel] = next
      channel++
    }
    if (channel === 0) continue
    const x = last[xAt]
    const y = last[yAt]
    if (x === undefined || y === undefined || !Number.isFinite(x) || !Number.isFinite(y)) continue
    out.push(x, y)
  }
  return out
}

/** half a brush dimension as PowerPoint pads the Fallback picture with it: whole trace units */
const padOf = (emu: number): number => Math.round(emu / 2 / INK_UNIT) * INK_UNIT

export function inkPad(traces: readonly Pick<InkTrace, 'width' | 'height'>[]): {
  x: number
  y: number
} {
  return {
    x: Math.max(0, ...traces.map((t) => padOf(t.width))),
    y: Math.max(0, ...traces.map((t) => padOf(t.height))),
  }
}

/**
 * The traces of an InkML part, placed on the slide by the content part's frame: the points'
 * own bounding box is that frame until the object is moved or resized. null when there is
 * nothing this reader can draw.
 */
export function parseInkml(xml: string, frame: EmuRect): PictureInk | null {
  try {
    if (xml.length > MAX_INKML_CHARS || !/<(?:\w+:)?ink\b/.test(xml)) return null
    const formats = new Map<string, TraceFormat>()
    let firstFormat: TraceFormat | undefined
    for (const [tag, body] of el(xml, 'context')) {
      const format = readFormat(body)
      firstFormat ??= format
      const id = attr(tag, 'xml:id')
      if (id) formats.set(`#${id}`, format)
    }
    const brushes = new Map<string, Brush>()
    for (const [tag, body] of el(xml, 'brush')) {
      const id = attr(tag, 'xml:id')
      if (id) brushes.set(`#${id}`, readBrush(body))
    }
    const traces: InkTrace[] = []
    let minX = Infinity
    let minY = Infinity
    let maxX = -Infinity
    let maxY = -Infinity
    let unit = { x: INK_UNIT, y: INK_UNIT }
    for (const [tag, body] of el(xml, 'trace')) {
      const format = formats.get(attr(tag, 'contextRef') ?? '') ?? firstFormat ?? DEFAULT_FORMAT
      const raw = decodeInkTrace(body, format.xAt, format.yAt)
      if (!raw.length) continue
      const points = raw.map((v, i) => v * (i % 2 ? format.uy : format.ux))
      for (let i = 0; i < points.length; i += 2) {
        minX = Math.min(minX, points[i]!)
        maxX = Math.max(maxX, points[i]!)
        minY = Math.min(minY, points[i + 1]!)
        maxY = Math.max(maxY, points[i + 1]!)
      }
      unit = { x: format.ux, y: format.uy }
      const brush = brushes.get(attr(tag, 'brushRef') ?? '') ?? DEFAULT_BRUSH
      traces.push({
        color: brush.color,
        width: brush.width,
        height: brush.height,
        ...(brush.highlighter ? { highlighter: true as const } : {}),
        points,
      })
    }
    if (!traces.length) return null
    // the frame is one unit wider than the points' range
    const sx = maxX > minX ? Math.max(0, frame.cx - unit.x) / (maxX - minX) : 1
    const sy = maxY > minY ? Math.max(0, frame.cy - unit.y) / (maxY - minY) : 1
    for (const t of traces) {
      t.points = t.points.map((v, i) =>
        i % 2 ? frame.y + (v - minY) * sy : frame.x + (v - minX) * sx,
      )
    }
    return { frame: { ...frame }, pad: inkPad(traces), traces }
  } catch {
    return null
  }
}

export interface InkStrokeInput {
  tool: 'pen' | 'highlighter'
  /** RRGGBB */
  color: string
  /** slide EMU, alternating x, y */
  points: number[]
  /** EMU; PowerPoint's own brush for the tool when omitted */
  brush?: { width: number; height: number }
  /** ms after the first stroke of its part began */
  timeOffset?: number
}

const cm = (emu: number): string => String(Number((emu / EMU_PER_CM).toFixed(5)))

const brushOf = (stroke: InkStrokeInput): { width: number; height: number } =>
  stroke.brush ?? {
    width: INK_BRUSHES[stroke.tool].width * EMU_PER_CM,
    height: INK_BRUSHES[stroke.tool].height * EMU_PER_CM,
  }

/** The strokes of one ink object in trace units, and the frame PowerPoint gives them. */
export function inkPartGeometry(strokes: readonly InkStrokeInput[]): {
  units: number[][]
  frame: EmuRect
  fallback: EmuRect
} {
  const units = strokes.map((stroke) => stroke.points.map((v) => Math.round(v / INK_UNIT)))
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const u of units) {
    for (let i = 0; i + 1 < u.length; i += 2) {
      minX = Math.min(minX, u[i]!)
      maxX = Math.max(maxX, u[i]!)
      minY = Math.min(minY, u[i + 1]!)
      maxY = Math.max(maxY, u[i + 1]!)
    }
  }
  const frame = {
    x: minX * INK_UNIT,
    y: minY * INK_UNIT,
    cx: (maxX - minX + 1) * INK_UNIT,
    cy: (maxY - minY + 1) * INK_UNIT,
  }
  const pad = inkPad(strokes.map(brushOf))
  return {
    units,
    frame,
    fallback: {
      x: frame.x - pad.x,
      y: frame.y - pad.y,
      cx: frame.cx + pad.x * 2,
      cy: frame.cy + pad.y * 2,
    },
  }
}

/** The stroke's points in trace units, and the frame PowerPoint gives them. */
export function inkGeometry(stroke: InkStrokeInput): {
  units: number[]
  frame: EmuRect
  fallback: EmuRect
} {
  const { units, frame, fallback } = inkPartGeometry([stroke])
  return { units: units[0]!, frame, fallback }
}

/**
 * The InkML part of one ink object: a trace per stroke, later ones with their `timeOffset`,
 * as PowerPoint's show writes what was drawn on a slide. The pen carries a pressure
 * channel, the highlighter does not; strokes with the same brush share it.
 */
export function inkPartXml(
  strokes: readonly InkStrokeInput[],
  units: readonly number[][],
  now = new Date(),
): string {
  const channel = (name: string) =>
    `<inkml:channel name="${name}" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>`
  const resolution = (name: string, value: number, units: string) =>
    `<inkml:channelProperty channel="${name}" name="resolution" value="${value}" units="${units}"/>`
  const prop = (name: string, value: string, units?: string) =>
    `<inkml:brushProperty name="${name}" value="${value}"${units ? ` units="${units}"` : ''}/>`
  const stamp = now.toISOString().slice(0, 23)
  const contexts: boolean[] = []
  const brushes: string[] = []
  const traces = strokes.map((stroke, n) => {
    const pen = stroke.tool === 'pen'
    if (!contexts.includes(pen)) contexts.push(pen)
    const brush = brushOf(stroke)
    const brushXml =
      prop('width', cm(brush.width), 'cm') +
      prop('height', cm(brush.height), 'cm') +
      prop('color', `#${stroke.color.toUpperCase()}`) +
      (pen ? '' : prop('tip', 'rectangle') + prop('rasterOp', 'maskPen'))
    if (!brushes.includes(brushXml)) brushes.push(brushXml)
    const u = units[n]!
    const points: string[] = []
    for (let i = 0; i + 1 < u.length; i += 2) {
      points.push(
        i === 0
          ? `${u[0]} ${u[1]}${pen ? ' 24575' : ''}`
          : `'${u[i]! - u[i - 2]!}'${u[i + 1]! - u[i - 1]!}${pen ? "'0" : ''}`,
      )
    }
    // a tap is two points on the same spot
    if (points.length === 1) points.push(pen ? "'0'0'0" : "'0'0")
    const offset = Math.round(stroke.timeOffset ?? 0)
    return (
      `<inkml:trace contextRef="#ctx${contexts.indexOf(pen)}" brushRef="#br${brushes.indexOf(brushXml)}"` +
      `${n > 0 && offset > 0 ? ` timeOffset="${offset}"` : ''}>${points.join(',')}</inkml:trace>`
    )
  })
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions>' +
    contexts
      .map(
        (pen, i) =>
          `<inkml:context xml:id="ctx${i}"><inkml:inkSource xml:id="inkSrc${i}"><inkml:traceFormat>` +
          channel('X') +
          channel('Y') +
          (pen ? '<inkml:channel name="F" type="integer" max="32767" units="dev"/>' : '') +
          '</inkml:traceFormat><inkml:channelProperties>' +
          resolution('X', 1000, '1/cm') +
          resolution('Y', 1000, '1/cm') +
          (pen ? resolution('F', 0, '1/dev') : '') +
          '</inkml:channelProperties></inkml:inkSource>' +
          `<inkml:timestamp xml:id="ts${i}" timeString="${stamp}"/></inkml:context>`,
      )
      .join('') +
    brushes.map((xml, i) => `<inkml:brush xml:id="br${i}">${xml}</inkml:brush>`).join('') +
    `</inkml:definitions>${traces.join('')}</inkml:ink>`
  )
}

const rectXml = (r: EmuRect) => `<a:off x="${r.x}" y="${r.y}"/><a:ext cx="${r.cx}" cy="${r.cy}"/>`

/** The slide's mc:AlternateContent for new ink. */
export function inkBlockXml(o: {
  id: number
  name: string
  inkRId: string
  imageRId: string
  frame: EmuRect
  fallback: EmuRect
}): string {
  const name = escapeXmlAttr(o.name)
  const creationId = creationIdXml()
  return (
    `<mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice xmlns:p14="${P14_NS}" Requires="p14">` +
    `<p:contentPart p14:bwMode="auto" r:id="${o.inkRId}"><p14:nvContentPartPr>` +
    `<p14:cNvPr id="${o.id}" name="${name}">${creationId}</p14:cNvPr>` +
    '<p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr>' +
    `<p14:xfrm>${rectXml(o.frame)}</p14:xfrm></p:contentPart></mc:Choice><mc:Fallback>` +
    `<p:pic><p:nvPicPr><p:cNvPr id="${o.id}" name="${name}">${creationId}</p:cNvPr>` +
    '<p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${o.imageRId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm>${rectXml(o.fallback)}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' +
    '</mc:Fallback></mc:AlternateContent>'
  )
}

const CHOICE_XFRM = /(<p14:xfrm\b[^>]*>)[\s\S]*?(<\/p14:xfrm>)/

/**
 * The editor moves and resizes the Fallback picture; PowerPoint shows the content part, whose
 * frame is that box without the brush's padding.
 */
export function syncInkFrame(xml: string, t: Transform, pad: { x: number; y: number }): string {
  const box = t.offset
  const frame = {
    x: box.x + pad.x,
    y: box.y + pad.y,
    cx: Math.max(INK_UNIT, box.cx - pad.x * 2),
    cy: Math.max(INK_UNIT, box.cy - pad.y * 2),
  }
  const turn =
    (t.rot ? ` rot="${Math.round(t.rot)}"` : '') +
    (t.flipH ? ' flipH="1"' : '') +
    (t.flipV ? ' flipV="1"' : '')
  return xml.replace(
    CHOICE_XFRM,
    (_m, _open: string, close: string) => `<p14:xfrm${turn}>` + rectXml(frame) + close,
  )
}
