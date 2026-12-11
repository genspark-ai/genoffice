import { z } from 'zod'
import { BLANK_MXFILE } from './mxfile'

export const DRAW_EXTENSION = 'draw'
export const MAX_DRAW_BYTES = 48 * 1024 * 1024
export const MAX_EXCALIDRAW_ELEMENTS = 20_000
export const MAX_DRAWIO_XML_CHARS = 24_000_000

const revision = z.number().int().min(0).max(1_000_000_000)

const drawioSide = z.object({
  xml: z.string().max(MAX_DRAWIO_XML_CHARS),
  revision,
  /** revision of the other side this content was converted from; null = never converted */
  derivedFrom: revision.nullable(),
})

const excalidrawSide = z.object({
  elements: z.array(z.record(z.string(), z.unknown())).max(MAX_EXCALIDRAW_ELEMENTS),
  appState: z.record(z.string(), z.unknown()),
  files: z.record(z.string(), z.unknown()),
  revision,
  derivedFrom: revision.nullable(),
})

export const drawDocSchema = z.object({
  format: z.literal('genoffice-draw'),
  version: z.literal(1),
  title: z.string().max(200),
  activeEditor: z.enum(['drawio', 'excalidraw']),
  drawio: drawioSide,
  excalidraw: excalidrawSide,
})

export type DrawDoc = z.infer<typeof drawDocSchema>
export type DrawioSide = z.infer<typeof drawioSide>
export type ExcalidrawSide = z.infer<typeof excalidrawSide>
export type DrawEditor = DrawDoc['activeEditor']

export function blankDrawDoc(title: string): DrawDoc {
  return {
    format: 'genoffice-draw',
    version: 1,
    title,
    activeEditor: 'drawio',
    drawio: { xml: BLANK_MXFILE, revision: 0, derivedFrom: null },
    excalidraw: { elements: [], appState: {}, files: {}, revision: 0, derivedFrom: null },
  }
}

export function encodeDrawDoc(value: unknown): string {
  const json = JSON.stringify(drawDocSchema.parse(value))
  if (json.length > MAX_DRAW_BYTES || new TextEncoder().encode(json).length > MAX_DRAW_BYTES) {
    throw new Error('The draw document is too large to save.')
  }
  return json
}

export function hasExcalidrawContent(side: ExcalidrawSide): boolean {
  return side.elements.length > 0
}

/** The target is stale when the other side changed since the last conversion. */
export function isStale(source: { revision: number }, target: { derivedFrom: number | null }) {
  return target.derivedFrom !== null && source.revision > target.derivedFrom
}

export function isUnconverted(target: { derivedFrom: number | null }, hasContent: boolean) {
  return !hasContent || target.derivedFrom === null
}
