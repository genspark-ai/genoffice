/**
 * What a narrated slide adds over its frames in the exported video: the sentence being said
 * as a subtitle, and a pointer at what that sentence is about.
 */
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { NarrationView } from '../../shared/ipc'

export type NarrationPointer = 'box' | 'spotlight' | 'cursor' | 'none'

export interface Rect {
  x: number
  y: number
  w: number
  h: number
}

export interface NarrationCue {
  startMs: number
  endMs: number
  text: string
  /** The objects the sentence is about, in slide px; the first is the one it names first */
  rects: Rect[]
}

export type Rgb = readonly [number, number, number]

const POINTER_IN_MS = 300
const POINTER_OUT_MS = 250
const DIM = 'rgba(0, 0, 0, 0.38)'
const CURSOR_HALO = 'rgba(245, 158, 11, 0.28)'
const SUBTITLE_BG = 'rgba(0, 0, 0, 0.62)'
const SUBTITLE_FG = '#ffffff'
const SUBTITLE_FONT = '"PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", system-ui, sans-serif'

/** Bounds on the slide of the box turned about its centre. */
function turned(r: Rect, deg: number): Rect {
  const a = (deg * Math.PI) / 180
  const c = Math.abs(Math.cos(a))
  const s = Math.abs(Math.sin(a))
  const w = r.w * c + r.h * s
  const h = r.w * s + r.h * c
  return { x: r.x + r.w / 2 - w / 2, y: r.y + r.h / 2 - h / 2, w, h }
}

/** Where an object (or one paragraph of its text) is on the slide; null when it is not there. */
export function targetRect(slide: RenderSlide, sourceId: string, paragraph?: number): Rect | null {
  const find = (nodes: RenderNode[], dx: number, dy: number): Rect | null => {
    for (const n of nodes) {
      const box = { x: n.box.x + dx, y: n.box.y + dy, w: n.box.w, h: n.box.h }
      if (n.sourceId === sourceId) {
        const lines = 'text' in n && n.text ? n.text.lines : []
        if (paragraph != null && lines.length) {
          let p = -1
          const mine = lines.filter((l, i) => {
            if (i === 0 || l.paraStart) p++
            return p === paragraph
          })
          if (mine.length) {
            const top = Math.min(...mine.map((l) => l.top))
            const bottom = Math.max(...mine.map((l) => l.top + l.height))
            return turned({ x: box.x, y: box.y + top, w: box.w, h: bottom - top }, 0)
          }
        }
        return turned(box, n.box.rotationDeg)
      }
      if (n.type === 'group') {
        const below = find(n.children, box.x, box.y)
        if (below) return below
      }
    }
    return null
  }
  return find(slide.nodes, 0, 0)
}

/** The voiced sentences of a slide as cues, on the narration's own clock. */
export function narrationCues(slide: RenderSlide, view: NarrationView | null): NarrationCue[] {
  if (!view || view.audioMs == null) return []
  return view.sentences.flatMap((s): NarrationCue[] => {
    if (s.stale || s.startMs == null || s.endMs == null) return []
    const about: Array<{ sourceId: string; paragraph?: number }> = s.sourceId
      ? [{ sourceId: s.sourceId, paragraph: s.paragraph }, ...(s.also ?? [])]
      : []
    const rects = about.flatMap((t) => targetRect(slide, t.sourceId, t.paragraph) ?? [])
    return [{ startMs: s.startMs, endMs: s.endMs, text: s.text, rects }]
  })
}

/**
 * The colour a deck leans on: the strong colour most of its frames' pixels share, so what
 * points at an object is in the deck's own colour. Null for a deck with none to speak of.
 */
export function deckColour(frames: { data: ArrayLike<number> }[]): Rgb | null {
  const bins = new Map<number, [number, number, number, number]>()
  let seen = 0
  for (const { data } of frames) {
    for (let i = 0; i + 2 < data.length; i += 4) {
      seen++
      const r = data[i]!
      const g = data[i + 1]!
      const b = data[i + 2]!
      const top = Math.max(r, g, b)
      if (top - Math.min(r, g, b) < 90 || top < 110) continue
      const key = ((r >> 4) << 8) | ((g >> 4) << 4) | (b >> 4)
      const bin = bins.get(key) ?? [0, 0, 0, 0]
      bin[0]++
      bin[1] += r
      bin[2] += g
      bin[3] += b
      bins.set(key, bin)
    }
  }
  let best: [number, number, number, number] | null = null
  for (const bin of bins.values()) if (!best || bin[0] > best[0]) best = bin
  // a few stray pixels of a picture are not the deck's colour
  if (!best || best[0] < seen / 1000) return null
  return [
    Math.round(best[1] / best[0]),
    Math.round(best[2] / best[0]),
    Math.round(best[3] / best[0]),
  ]
}

const sameRects = (a: Rect[], b: Rect[]): boolean =>
  a.length === b.length &&
  a.every((r, i) => r.x === b[i]!.x && r.y === b[i]!.y && r.w === b[i]!.w && r.h === b[i]!.h)

/** How much of the pointer shows: it comes in, and goes out unless the next sentence keeps it. */
export function pointerAlpha(cues: NarrationCue[], index: number, tMs: number): number {
  const cue = cues[index]!
  const holds = (other: NarrationCue | undefined, gapMs: number): boolean =>
    !!other && gapMs < POINTER_OUT_MS && sameRects(other.rects, cue.rects)
  const before = cues[index - 1]
  const after = cues[index + 1]
  const coming = holds(before, cue.startMs - (before?.endMs ?? 0))
    ? 1
    : ease((tMs - cue.startMs) / POINTER_IN_MS)
  const going = holds(after, (after?.startMs ?? 0) - cue.endMs)
    ? 1
    : 1 - ease((tMs - (cue.endMs - POINTER_OUT_MS)) / POINTER_OUT_MS)
  return Math.min(coming, going)
}

export function cueAt(
  cues: NarrationCue[],
  tMs: number,
): { cue: NarrationCue; index: number } | null {
  const index = cues.findIndex((c) => tMs >= c.startMs && tMs < c.endMs)
  return index < 0 ? null : { cue: cues[index]!, index }
}

/** Breaks a sentence into lines no wider than `max`; words stay whole, CJK breaks anywhere. */
export function wrapSubtitle(text: string, max: number, measure: (s: string) => number): string[] {
  const units = text.match(
    /[\u2e80-\u9fff\uac00-\ud7af\uff00-\uffef]|[^\s\u2e80-\u9fff\uac00-\ud7af\uff00-\uffef]+|\s+/g,
  )
  const lines: string[] = []
  let line = ''
  for (const u of units ?? []) {
    if (line && measure((line + u).trimEnd()) > max) {
      lines.push(line.trimEnd())
      line = u.trimStart()
    } else line += u
  }
  if (line.trim()) lines.push(line.trimEnd())
  // closing punctuation never starts a line
  for (let i = 1; i < lines.length; i++) {
    const m = /^[，。！？；：、）》」』”’,.!?;:)\]]+/.exec(lines[i]!)
    if (!m) continue
    lines[i - 1] += m[0]
    lines[i] = lines[i]!.slice(m[0].length).trimStart()
  }
  return lines.filter(Boolean)
}

const SUBTITLE_LINES = 2

function roundRect(ctx: CanvasRenderingContext2D, r: Rect, radius: number): void {
  const k = Math.min(radius, r.w / 2, r.h / 2)
  ctx.beginPath()
  ctx.moveTo(r.x + k, r.y)
  ctx.arcTo(r.x + r.w, r.y, r.x + r.w, r.y + r.h, k)
  ctx.arcTo(r.x + r.w, r.y + r.h, r.x, r.y + r.h, k)
  ctx.arcTo(r.x, r.y + r.h, r.x, r.y, k)
  ctx.arcTo(r.x, r.y, r.x + r.w, r.y, k)
  ctx.closePath()
}

function drawSubtitle(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
  cue: NarrationCue,
  tMs: number,
): void {
  const size = Math.round(height * 0.04)
  ctx.font = `500 ${size}px ${SUBTITLE_FONT}`
  ctx.textBaseline = 'middle'
  ctx.textAlign = 'center'
  const lines = wrapSubtitle(cue.text, width * 0.8, (s) => ctx.measureText(s).width)
  if (!lines.length) return
  // a sentence too long for the block is shown a block at a time, each for its share of the words
  const pages: string[][] = []
  for (let i = 0; i < lines.length; i += SUBTITLE_LINES)
    pages.push(lines.slice(i, i + SUBTITLE_LINES))
  const chars = pages.map((p) => p.join('').length)
  const total = chars.reduce((a, b) => a + b, 0)
  const at = ((tMs - cue.startMs) / Math.max(1, cue.endMs - cue.startMs)) * total
  let page = 0
  for (let seen = chars[0]!; page < pages.length - 1 && at >= seen; seen += chars[++page]!);
  const shown = pages[page]!
  const lineH = size * 1.4
  const padX = size * 0.7
  const padY = size * 0.35
  const w = Math.max(...shown.map((l) => ctx.measureText(l).width)) + padX * 2
  const h = shown.length * lineH + padY * 2
  const y = height - h - height * 0.045
  ctx.fillStyle = SUBTITLE_BG
  roundRect(ctx, { x: (width - w) / 2, y, w, h }, size * 0.3)
  ctx.fill()
  ctx.fillStyle = SUBTITLE_FG
  shown.forEach((l, i) => ctx.fillText(l, width / 2, y + padY + lineH * (i + 0.5)))
}

const ease = (u: number): number => 1 - (1 - Math.min(1, Math.max(0, u))) ** 3

function drawCursor(ctx: CanvasRenderingContext2D, x: number, y: number, k: number): void {
  ctx.save()
  ctx.translate(x, y)
  ctx.scale(k, k)
  // a disc under the arrow: the arrow alone is lost on a dark or busy slide
  ctx.beginPath()
  ctx.arc(4, 7, 14, 0, Math.PI * 2)
  ctx.fillStyle = CURSOR_HALO
  ctx.fill()
  ctx.beginPath()
  ctx.moveTo(0, 0)
  ctx.lineTo(0, 17)
  ctx.lineTo(4.2, 13.2)
  ctx.lineTo(7, 19.6)
  ctx.lineTo(9.6, 18.5)
  ctx.lineTo(6.9, 12.2)
  ctx.lineTo(12.4, 12.2)
  ctx.closePath()
  ctx.shadowColor = 'rgba(0, 0, 0, 0.35)'
  ctx.shadowBlur = 3
  ctx.shadowOffsetY = 1
  ctx.fillStyle = '#111111'
  ctx.fill()
  ctx.shadowColor = 'transparent'
  ctx.lineWidth = 1.8
  ctx.lineJoin = 'round'
  ctx.strokeStyle = '#ffffff'
  ctx.stroke()
  ctx.restore()
}

export interface BoxTint {
  rgb: string
  line: number
}

/**
 * What a box is drawn in over a slide that is `under` it: the deck's colour, unless the
 * slide there is about that colour itself or the deck has none; then white on a dark slide
 * and near black on a light one.
 */
export function boxTint(under: Rgb, colour: Rgb | null): BoxTint {
  if (colour && Math.hypot(...colour.map((v, k) => v - under[k]!)) >= 90)
    return { rgb: colour.join(', '), line: 0.5 }
  return 0.2126 * under[0] + 0.7152 * under[1] + 0.0722 * under[2] < 128
    ? { rgb: '255, 255, 255', line: 0.55 }
    : { rgb: '17, 17, 17', line: 0.4 }
}

const tintsOf = new WeakMap<NarrationCue, BoxTint[]>()

/** The tint of each box, from the frame under its line; read once a sentence. */
function boxTints(
  ctx: CanvasRenderingContext2D,
  cue: NarrationCue,
  boxes: Rect[],
  colour: Rgb | null,
): BoxTint[] {
  let tints = tintsOf.get(cue)
  if (!tints) {
    tints = boxes.map((r) => {
      // the part of the box that is on the frame
      const x = Math.min(ctx.canvas.width - 1, Math.max(0, Math.round(r.x)))
      const y = Math.min(ctx.canvas.height - 1, Math.max(0, Math.round(r.y)))
      const w = Math.max(1, Math.min(ctx.canvas.width, Math.round(r.x + r.w)) - x)
      const h = Math.max(1, Math.min(ctx.canvas.height, Math.round(r.y + r.h)) - y)
      // the slide where the line runs, not what the box holds
      const band = Math.max(1, Math.min(3, w, h))
      const sum = [0, 0, 0]
      let n = 0
      for (const [sx, sy, sw, sh] of [
        [x, y, w, band],
        [x, y + h - band, w, band],
        [x, y, band, h],
        [x + w - band, y, band, h],
      ] as const) {
        const { data } = ctx.getImageData(sx, sy, sw, sh)
        for (let i = 0; i + 2 < data.length; i += 4 * 5) {
          sum[0]! += data[i]!
          sum[1]! += data[i + 1]!
          sum[2]! += data[i + 2]!
          n++
        }
      }
      const under = sum.map((v) => v / Math.max(1, n)) as unknown as Rgb
      return boxTint(under, colour)
    })
    tintsOf.set(cue, tints)
  }
  return tints
}

const masks = new WeakMap<NarrationCue, HTMLCanvasElement>()

/** The slide dimmed but for what the sentence is about, the lit part's edge soft. */
function spotlightMask(
  cue: NarrationCue,
  boxes: Rect[],
  width: number,
  height: number,
): HTMLCanvasElement {
  let mask = masks.get(cue)
  if (mask && mask.width === width && mask.height === height) return mask
  mask = document.createElement('canvas')
  mask.width = width
  mask.height = height
  const m = mask.getContext('2d')!
  m.fillStyle = DIM
  m.fillRect(0, 0, width, height)
  m.globalCompositeOperation = 'destination-out'
  m.filter = `blur(${height / 60}px)`
  m.fillStyle = '#000000'
  for (const r of boxes) {
    roundRect(m, r, height / 40)
    m.fill()
  }
  masks.set(cue, mask)
  return mask
}

/** Where the cursor rests on an object: inside its lower right, clear of the text's start. */
const cursorSpot = (r: Rect): { x: number; y: number } => ({
  x: r.x + r.w * 0.82,
  y: r.y + r.h * 0.6,
})

/**
 * Draws the subtitle and the pointer for narration time `tMs` over a frame. `scale` takes
 * slide px to canvas px.
 */
export function drawNarrationOverlay(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
  scale: number,
  cues: NarrationCue[],
  tMs: number,
  opts: { subtitles: boolean; pointer: NarrationPointer; colour?: Rgb | null },
): void {
  const hit = cueAt(cues, tMs)
  if (!hit) return
  const { cue, index } = hit
  const u = ease((tMs - cue.startMs) / POINTER_IN_MS)
  // room between the object and what is drawn around it
  const pad = height / 60
  const boxes = cue.rects.map((b) => ({
    x: b.x * scale - pad,
    y: b.y * scale - pad,
    w: b.w * scale + pad * 2,
    h: b.h * scale + pad * 2,
  }))
  const pointsAt = (i: number): Rect | undefined => cues[i]!.rects[0]
  if (boxes.length && opts.pointer === 'box') {
    const tints = boxTints(ctx, cue, boxes, opts.colour ?? null)
    ctx.save()
    ctx.globalAlpha = pointerAlpha(cues, index, tMs)
    ctx.lineWidth = Math.max(1.5, height / 400)
    for (const [i, r] of boxes.entries()) {
      const tint = tints[i]!
      roundRect(ctx, r, height / 54)
      ctx.strokeStyle = `rgba(${tint.rgb}, ${tint.line})`
      ctx.stroke()
    }
    ctx.restore()
  } else if (boxes.length && opts.pointer === 'spotlight') {
    ctx.save()
    ctx.globalAlpha = pointerAlpha(cues, index, tMs)
    ctx.drawImage(spotlightMask(cue, boxes, width, height), 0, 0)
    ctx.restore()
  } else if (opts.pointer === 'cursor') {
    const here = pointsAt(index)
    let before: Rect | undefined
    for (let i = index - 1; i >= 0 && !before; i--) before = pointsAt(i)
    // between two objects the cursor stays where it last pointed
    const to = here ?? before
    if (to) {
      const from = here && before ? cursorSpot(before) : null
      const spot = cursorSpot(to)
      ctx.save()
      if (here && !before) ctx.globalAlpha = u
      drawCursor(
        ctx,
        (from ? from.x + (spot.x - from.x) * u : spot.x) * scale,
        (from ? from.y + (spot.y - from.y) * u : spot.y) * scale,
        height / 540,
      )
      ctx.restore()
    }
  }
  if (opts.subtitles) drawSubtitle(ctx, width, height, cue, tMs)
}
