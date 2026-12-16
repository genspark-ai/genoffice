import { PPT_MEDIA_TYPES, pptPicture } from '../../core-wasm/src/ppt'

/**
 * The presentation model `parsePptPresentation` returns. The reader itself
 * runs in the wasm core (packages/core-wasm/rust/src/ppt); these are the
 * shapes of what it hands back.
 */

/** a PP9 auto-numbered bullet: TextAutoNumberSchemeEnum and the first number */
export interface AutoNumber {
  scheme: number
  startAt: number
}

/** a tab stop: position in master units; 0 left, 1 centre, 2 right, 3 decimal */
export interface TabStop {
  position: number
  type: number
}

export interface ResolvedRun {
  text: string
  bold: boolean
  italic: boolean
  underline: boolean
  /** points */
  size: number
  /** RRGGBB */
  color: string
  /** RRGGBB of the text shadow, when the run casts one */
  shadow?: string
  font?: string
  eaFont?: string
  /** percent baseline shift */
  position: number
  /** a dynamic field the text stands for (slide number, date, header, footer) */
  field?: 'slidenum' | 'datetime1' | 'header' | 'footer'
}

export interface ResolvedParagraph {
  level: number
  align: number
  bullet: boolean
  bulletChar: string
  bulletFont?: string
  bulletColor?: string
  bulletSize?: number
  lineSpacing?: number
  spaceBefore?: number
  spaceAfter?: number
  leftMargin: number
  indent: number
  tabs?: TabStop[]
  /** runs; a '\u000b' run boundary is a soft line break */
  runs: ResolvedRun[]
  /** points: the size of the paragraph mark (what an empty paragraph measures) */
  endSize: number
  autoNumber?: AutoNumber
}

export interface PathCommand {
  kind: 'move' | 'line' | 'curve' | 'close'
  points: Array<[number, number]>
}

export interface CustomPath {
  width: number
  height: number
  commands: PathCommand[]
}

export interface PptSlideText {
  /** the TextHeaderEnum of the sequence (0 title, 1 body, 2 notes, 4 other…) */
  kind: number
  text: string
}

export type PptFill =
  | { kind: 'solid'; color: string; alpha?: number }
  | {
      kind: 'gradient'
      stops: Array<{ pos: number; color: string }>
      angle: number
      /** a shade from the focus rectangle out (shadeCenter / shadeShape) instead of linear */
      radial?: { path: 'rect' | 'shape'; l: number; t: number; r: number; b: number }
    }
  | { kind: 'picture'; pib: number; tile?: boolean }
  | { kind: 'pattern'; preset: string; fg: string; bg: string }
  | { kind: 'background' }

export interface PptLine {
  color: string
  /** EMU */
  width: number
  dash?: string
  compound?: string
}

export interface PptTextBody {
  kind: number
  paragraphs: ResolvedParagraph[]
  /** EMU: left, top, right, bottom */
  insets: [number, number, number, number]
  anchor: 't' | 'ctr' | 'b'
  anchorCenter: boolean
  wrap: boolean
  autofit: boolean
  vertical?: 'vert' | 'eaVert'
}

interface PptShapeBase {
  /** EMU */
  x: number
  y: number
  cx: number
  cy: number
  /** degrees clockwise */
  rotation: number
  flipH: boolean
  flipV: boolean
}

export interface PptShape extends PptShapeBase {
  type: 'shape'
  preset?: string
  path?: CustomPath
  /** preset adjust values (adj1 → 60000ths of a degree for an arc) */
  adjust?: Record<string, number>
  fill?: PptFill
  line?: PptLine
  text?: PptTextBody
}

export interface PptPicture extends PptShapeBase {
  type: 'picture'
  pib: number
  line?: PptLine
  /** thousandths of a percent cropped from each side */
  crop?: { l: number; t: number; r: number; b: number }
  /** RRGGBB the picture shows through (pictureTransparent) */
  transparent?: string
}

export type PptAnyShape = PptShape | PptPicture

export interface PptSlide {
  textSequences: PptSlideText[]
  shapes: PptAnyShape[]
  background?: PptFill
}

export interface PptPresentation {
  slides: PptSlide[]
  /** slide surface in master units (576 per inch) */
  slideWidth: number
  slideHeight: number
  pictures: PictureStore
}

export type PictureMediaType = (typeof PPT_MEDIA_TYPES)[number]

export const PICTURE_EXTENSIONS: Record<PictureMediaType, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpeg',
  'image/x-emf': 'emf',
  'image/x-wmf': 'wmf',
  'image/bmp': 'bmp',
  'image/tiff': 'tiff',
}

export interface PictureMedia {
  mediaType: PictureMediaType
  extension: string
  bytes: Uint8Array
}

/**
 * The picture store: a shape's `pib` is the 1-based index into the blip
 * offsets the reader found (the FBSE list, or the blips in stream order).
 * Each picture is decoded on first use.
 */
export class PictureStore {
  private readonly cache = new Map<number, PictureMedia | null>()

  constructor(
    private readonly pictures: Uint8Array | null,
    private readonly offsets: readonly number[],
  ) {}

  get size(): number {
    return this.offsets.length
  }

  /** the picture a `pib` names (1-based), decoded once */
  get(pib: number): PictureMedia | null {
    if (!this.pictures || pib <= 0 || pib > this.offsets.length) return null
    const cached = this.cache.get(pib)
    if (cached !== undefined) return cached
    const media = this.decode(this.offsets[pib - 1]!)
    this.cache.set(pib, media)
    return media
  }

  private decode(offset: number): PictureMedia | null {
    const pictures = this.pictures!
    if (offset < 0 || offset + 8 > pictures.length) return null
    const length = new DataView(pictures.buffer, pictures.byteOffset + offset + 4, 4).getUint32(
      0,
      true,
    )
    const blip = pptPicture(
      pictures.subarray(offset, Math.min(offset + 8 + length, pictures.length)),
    )
    if (!blip) return null
    return {
      mediaType: blip.mediaType,
      extension: PICTURE_EXTENSIONS[blip.mediaType],
      bytes: blip.bytes,
    }
  }
}

/**
 * The model from the core's JSON: `null` stands for a key the reader set to
 * undefined (the key stays, as it did on the object), `{ $n: … }` for a
 * number JSON cannot carry (NaN, ±Infinity).
 */
export function reviveModel(json: string): unknown {
  return revive(JSON.parse(json))
}

function revive(value: unknown): unknown {
  if (typeof value !== 'object' || value === null) return value
  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i++) value[i] = revive(value[i])
    return value
  }
  const record = value as Record<string, unknown>
  if (typeof record.$n === 'string' && Object.keys(record).length === 1) return Number(record.$n)
  for (const key in record) {
    const entry = record[key]
    record[key] = entry === null ? undefined : revive(entry)
  }
  return record
}
