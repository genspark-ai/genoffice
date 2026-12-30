import { normalizeHex, parseColor } from './color'
import { VsdxError } from './errors'
import { kindFromGeometry, kindFromName, localPath, type LocalPath } from './kind'
import { VsdxPackage } from './package'
import { sectionPath } from './path'
import { Sheet, type CellValue, type GeometrySection } from './sheet'
import {
  readTheme,
  themeColor,
  themeLineExtras,
  themeLineWeight,
  themeUnfilled,
  type QuickStyle,
  type ThemeRole,
  type VisioTheme,
} from './theme'
import {
  DEFAULT_VSDX_LIMITS,
  type ReadVsdxOptions,
  type VisioArrowHead,
  type VisioConnector,
  type VisioDocument,
  type VisioFill,
  type VisioGradient,
  type VisioGradientStop,
  type VisioJump,
  type VisioJumpStyle,
  type VisioImage,
  type VisioLine,
  type VisioPage,
  type VisioPath,
  type VisioPoint,
  type VisioRouting,
  type VisioShape,
  type VisioShapeKind,
  type VisioTextAlign,
  type VisioTextRun,
  type VisioTextStyle,
  type VisioTextVertical,
  type VsdxLimits,
  type VsdxWarning,
  type VsdxWarningCode,
} from './types'
import { child, childrenNamed, TEXT_NODE, type XmlNode } from './xml'

const PX_PER_INCH = 96
const MAX_MAGNITUDE = 1e5

type ColorRole = ThemeRole

const FALLBACK_COLOR: Record<ColorRole, string> = {
  fill: '#ffffff',
  line: '#000000',
  text: '#000000',
}

interface MasterContents {
  nameU: string
  part: string
  top: XmlNode | undefined
  byId: Map<string, XmlNode>
}

interface DocContext {
  pkg: VsdxPackage
  limits: VsdxLimits
  warnings: VsdxWarning[]
  styles: Map<string, XmlNode>
  palette: Map<number, string>
  theme: VisioTheme | null
  masterParts: Map<string, { nameU: string; part: string }>
  masters: Map<string, Promise<MasterContents | null>>
  imageBytes: number
  // a picture part shown by many shapes is one array, which what reads it later can tell
  pictures: Map<string, Promise<Uint8Array | null>>
}

interface Transform {
  a: number
  b: number
  c: number
  d: number
  e: number
  f: number
  angle: number
  flipX: boolean
  flipY: boolean
}

const IDENTITY: Transform = {
  a: 1,
  b: 0,
  c: 0,
  d: 1,
  e: 0,
  f: 0,
  angle: 0,
  flipX: false,
  flipY: false,
}

interface PageContext {
  doc: DocContext
  part: string
  name: string
  scale: number
  heightIn: number
  routeStyle: number
  // the page's line jumps: which connectors hop (LineJumpCode) and how (LineJumpStyle)
  jumpCode: number
  jumpStyle: number
  variationColor: number
  variationStyle: number
  layers: Map<string, { name: string; visible: boolean }>
  glue: Map<string, { begin?: string; end?: string }>
  ids: Set<string>
  warned: Set<VsdxWarningCode>
  count: number
  shapes: VisioShape[]
  connectors: VisioConnector[]
}

interface Item {
  inst: XmlNode | undefined
  master: XmlNode | undefined
  contents: MasterContents | null
  id: string
  masterName: string | null
  /** sub-shapes of the master that an instance above this one deleted */
  gone?: ReadonlySet<string>
}

function num(raw: string | undefined, fallback: number): number {
  if (raw === undefined || raw.trim() === '') return fallback
  const value = Number(raw)
  if (!Number.isFinite(value)) return fallback
  return Math.max(-MAX_MAGNITUDE, Math.min(MAX_MAGNITUDE, value))
}

const int = (raw: string | undefined, fallback: number): number => Math.trunc(num(raw, fallback))
const flag = (raw: string | undefined): boolean => num(raw, 0) !== 0
const round = (value: number): number => Math.round(value * 1000) / 1000 + 0

function warn(ctx: PageContext, code: VsdxWarningCode, message: string): void {
  if (ctx.warned.has(code)) return
  ctx.warned.add(code)
  ctx.doc.warnings.push({ code, message, page: ctx.name })
}

function apply(t: Transform, x: number, y: number): [number, number] {
  return [t.a * x + t.c * y + t.e, t.b * x + t.d * y + t.f]
}

function localTransform(sheet: Sheet): Transform {
  const angle = num(sheet.cell('Angle'), 0)
  const flipX = flag(sheet.cell('FlipX'))
  const flipY = flag(sheet.cell('FlipY'))
  const locX = num(sheet.cell('LocPinX'), 0)
  const locY = num(sheet.cell('LocPinY'), 0)
  const cos = Math.cos(angle)
  const sin = Math.sin(angle)
  const a = flipX ? -cos : cos
  const b = flipX ? -sin : sin
  const c = flipY ? sin : -sin
  const d = flipY ? -cos : cos
  return {
    a,
    b,
    c,
    d,
    e: num(sheet.cell('PinX'), 0) - a * locX - c * locY,
    f: num(sheet.cell('PinY'), 0) - b * locX - d * locY,
    angle,
    flipX,
    flipY,
  }
}

function compose(parent: Transform, local: Transform): Transform {
  return {
    a: parent.a * local.a + parent.c * local.b,
    b: parent.b * local.a + parent.d * local.b,
    c: parent.a * local.c + parent.c * local.d,
    d: parent.b * local.c + parent.d * local.d,
    e: parent.a * local.e + parent.c * local.f + parent.e,
    f: parent.b * local.e + parent.d * local.f + parent.f,
    // A mirrored parent reverses the direction its children turn in.
    angle: parent.angle + (parent.flipX !== parent.flipY ? -local.angle : local.angle),
    flipX: parent.flipX !== local.flipX,
    flipY: parent.flipY !== local.flipY,
  }
}

function toPage(ctx: PageContext, [x, y]: [number, number]): VisioPoint {
  return { x: round(x * ctx.scale), y: round((ctx.heightIn - y) * ctx.scale) }
}

function degreesClockwise(angle: number): number {
  const degrees = round((((-angle * 180) / Math.PI) % 360) + 360) % 360
  return round(degrees)
}

const QUICK_COLOR: Record<ColorRole, string> = {
  fill: 'QuickStyleFillColor',
  line: 'QuickStyleLineColor',
  text: 'QuickStyleFontColor',
}
const QUICK_MATRIX: Record<ColorRole, string> = {
  fill: 'QuickStyleFillMatrix',
  line: 'QuickStyleLineMatrix',
  text: 'QuickStyleFontMatrix',
}

function quickStyle(ctx: PageContext, sheet: Sheet, role: ColorRole): QuickStyle | null {
  const matrix = sheet.cell(QUICK_MATRIX[role])
  const color = sheet.cell(QUICK_COLOR[role])
  if (matrix === undefined && color === undefined) return null
  return {
    matrix: int(matrix, 0),
    color: int(color, role === 'fill' ? 1 : 0),
    variationColor: ctx.variationColor,
    variationStyle: ctx.variationStyle,
    connector: sheet.hasLocal('BeginX') && sheet.hasLocal('EndX'),
  }
}

function colorOf(
  ctx: PageContext,
  sheet: Sheet,
  entry: CellValue | undefined,
  role: ColorRole,
): { color: string; themed: boolean } {
  const { doc } = ctx
  const parsed = parseColor(entry?.v, doc.palette)
  if (parsed === 'themed') {
    const quick = doc.theme && quickStyle(ctx, sheet, role)
    const color =
      (quick && themeColor(doc.theme!, role, quick)) ??
      doc.theme?.slots.get(role === 'text' ? 'dk1' : 'accent1') ??
      FALLBACK_COLOR[role]
    return { color, themed: true }
  }
  if (parsed) return { color: parsed.hex, themed: /THEME/i.test(entry?.f ?? '') }
  return { color: FALLBACK_COLOR[role], themed: false }
}

function textOf(node: XmlNode): string {
  let out = ''
  for (const part of node.children) {
    if (part.name === TEXT_NODE) out += part.text
    else if (part.name === 'fld') out += textOf(part)
  }
  return out
}

interface TextPiece {
  // the Character row a `cp` mark switched to
  row: string
  text: string
}

const RAISED = '⁰¹²³⁴⁵⁶⁷⁸⁹'
const LOWERED = '₀₁₂₃₄₅₆₇₈₉'

// Text is kept plain, so raised or lowered digits become the characters drawn that way.
function positioned(text: string, position: number): string {
  const digits = position === 1 ? RAISED : position === 2 ? LOWERED : null
  return digits && /^[0-9\s]+$/.test(text) ? text.replace(/[0-9]/g, (d) => digits[Number(d)]) : text
}

function readText(ctx: PageContext, sheet: Sheet): { text: string; pieces: TextPiece[] } {
  const node = sheet.element('Text')?.node
  if (!node || flag(sheet.cell('HideText'))) return { text: '', pieces: [] }
  const pieces: TextPiece[] = []
  let row = '0'
  for (const part of node.children) {
    if (part.name === 'cp') row = part.attrs.IX ?? '0'
    const piece = part.name === TEXT_NODE ? part.text : part.name === 'fld' ? textOf(part) : ''
    // U+2028 is Visio's soft line break inside one paragraph.
    if (piece) {
      const position = int(sheet.rowEntryAt('Character', row, 'Pos')?.v, 0)
      const plain = piece.replace(/\r\n?|[\u2028\u2029\v]/g, '\n')
      pieces.push({ row, text: positioned(plain, position) })
    }
  }
  const whole = pieces
    .map((piece) => piece.text)
    .join('')
    .replace(/\n+$/, '')
  const max = ctx.doc.limits.maxTextLength
  if (whole.length > max) warn(ctx, 'text-truncated', `Text longer than ${max} characters was cut`)
  const text = whole.slice(0, max)
  let room = text.length
  for (const piece of pieces) {
    piece.text = piece.text.slice(0, room)
    room -= piece.text.length
  }
  return { text, pieces: pieces.filter((piece) => piece.text) }
}

const ALIGNS: VisioTextAlign[] = ['left', 'center', 'right', 'justify']
const VERTICALS: VisioTextVertical[] = ['top', 'middle', 'bottom']

function characterOf(ctx: PageContext, sheet: Sheet, row: string) {
  const style = int(sheet.rowEntryAt('Character', row, 'Style')?.v, 0)
  const size = num(sheet.rowEntryAt('Character', row, 'Size')?.v, 8 / 72)
  const color = colorOf(ctx, sheet, sheet.rowEntryAt('Character', row, 'Color'), 'text')
  // a family named on the shape itself: a stylesheet's is the document's default, a number is an
  // index into a face table and "Themed" is the theme's font
  const font = sheet.localRowEntryAt('Character', row, 'Font')?.v?.trim()
  return {
    ...(font && !/^(-?\d+|themed)$/i.test(font) ? { font } : {}),
    size: round((size > 0 ? size : 8 / 72) * PX_PER_INCH),
    bold: (style & 1) !== 0,
    italic: (style & 2) !== 0,
    ...(style & 4 ? { underline: true } : {}),
    color: color.color,
    colorThemed: color.themed,
  }
}

function letteringOf(ctx: PageContext, sheet: Sheet) {
  const { text, pieces } = readText(ctx, sheet)
  const looks = new Map<string, ReturnType<typeof characterOf>>()
  const look = (row: string) => {
    if (!looks.has(row)) looks.set(row, characterOf(ctx, sheet, row))
    return looks.get(row)!
  }
  // the shape's lettering is that of its first words
  const lead = pieces.find((piece) => piece.text.trim())?.row ?? '0'
  const textStyle: VisioTextStyle = {
    ...look(lead),
    align: ALIGNS[int(sheet.rowEntry('Paragraph', 'HorzAlign')?.v, 1)] ?? 'center',
    vertical: VERTICALS[int(sheet.cell('VerticalAlign'), 1)] ?? 'middle',
  }
  const ways = new Set(
    pieces
      .filter((piece) => piece.text.trim())
      .map(({ row }) => {
        const { size, bold, italic, underline, color } = look(row)
        return [size, bold, italic, underline, color].join()
      }),
  )
  if (ways.size < 2) return { text, textStyle }
  const textRuns = pieces.map(({ row, text }): VisioTextRun => {
    const { size, bold, italic, underline, color } = look(row)
    return { text, size, bold, italic, ...(underline ? { underline } : {}), color }
  })
  return { text, textStyle, textRuns }
}

function lineOf(ctx: PageContext, sheet: Sheet, drawn: boolean): VisioLine {
  const quick = ctx.doc.theme && quickStyle(ctx, sheet, 'line')
  const themed = (name: string): boolean => /^themed$/i.test(sheet.cell(name) ?? '')
  const pattern = themed('LinePattern')
    ? ((quick && themeLineExtras(ctx.doc.theme!, quick)?.pattern) ?? 1)
    : int(sheet.cell('LinePattern'), 1)
  const weight = themed('LineWeight')
    ? ((quick && themeLineWeight(ctx.doc.theme!, quick)) ?? 0.01)
    : Math.abs(num(sheet.cell('LineWeight'), 0.01))
  const color = colorOf(ctx, sheet, sheet.entry('LineColor'), 'line')
  const dash =
    pattern === 0 || !drawn || num(sheet.cell('LineColorTrans'), 0) >= 1
      ? 'none'
      : pattern === 1
        ? 'solid'
        : pattern === 3
          ? 'dot'
          : pattern === 4
            ? 'dashDot'
            : 'dash'
  return {
    color: dash === 'none' ? null : color.color,
    themed: color.themed,
    weight: round(weight * PX_PER_INCH),
    dash,
    pattern,
  }
}

function fillOf(ctx: PageContext, sheet: Sheet, filled: boolean): VisioFill {
  const color = colorOf(ctx, sheet, sheet.entry('FillForegnd'), 'fill')
  const quick = ctx.doc.theme && quickStyle(ctx, sheet, 'fill')
  const pattern = sheet.cell('FillPattern')
  const unfilled = /^themed$/i.test(pattern ?? '')
    ? quick !== null && themeUnfilled(ctx.doc.theme!, quick)
    : int(pattern, 1) === 0
  const clear = num(sheet.cell('FillForegndTrans'), 0)
  if (!filled || unfilled) return { color: null, themed: color.themed }
  const gradient = gradientOf(ctx, sheet, int(pattern, 1), color.color)
  return {
    color: color.color,
    themed: color.themed,
    ...(clear > 0 ? { opacity: round(1 - Math.min(clear, 1)) } : {}),
    ...(gradient ? { gradient } : {}),
  }
}

// FillPattern 25 to 40 are Visio's gradients; the way each runs is libvisio's reading of them.
const LINEAR_PATTERN: Record<number, number> = {
  25: 0,
  26: 0,
  27: 180,
  28: 90,
  29: 90,
  30: 270,
  31: 45,
  32: 135,
  33: 315,
  34: 225,
}
const RADIAL_PATTERN: Record<number, [number, number]> = {
  35: [0.5, 0.5],
  36: [0, 0],
  37: [1, 0],
  38: [0, 1],
  39: [1, 1],
  40: [0.5, 0.5],
}
// FillGradientDir of a radial or rectangular gradient, by the corner its first stop is at.
const GRADIENT_CENTRE: Record<number, [number, number]> = {
  3: [1, 1],
  4: [0, 1],
  5: [0.5, 0.5],
  6: [1, 0],
  7: [0, 0],
  8: [1, 1],
  9: [0, 1],
  10: [0.5, 0.5],
  11: [1, 0],
  12: [0, 0],
  13: [0.5, 0.5],
}
const MAX_GRADIENT_STOPS = 10

function gradientOf(
  ctx: PageContext,
  sheet: Sheet,
  pattern: number,
  foreground: string,
): VisioGradient | undefined {
  const legacy = pattern in LINEAR_PATTERN || pattern in RADIAL_PATTERN
  const enabled = flag(sheet.cell('FillGradientEnabled'))
  let stops: VisioGradientStop[]
  if (enabled) {
    stops = (sheet.fillRows('FillGradient') ?? [])
      .filter((row) => row.has('GradientStopColor'))
      .map((row) => ({
        offset: round(Math.min(1, Math.max(0, num(row.get('GradientStopPosition')?.v, 0)))),
        color: colorOf(ctx, sheet, row.get('GradientStopColor'), 'fill').color,
      }))
      .sort((a, b) => a.offset - b.offset)
      .slice(0, MAX_GRADIENT_STOPS)
    if (stops.length < 2) return
  } else if (legacy) {
    const background = colorOf(ctx, sheet, sheet.entry('FillBkgnd'), 'fill').color
    // 26 and 29 run from the middle out to both sides
    stops =
      pattern === 26 || pattern === 29
        ? [
            { offset: 0, color: background },
            { offset: 0.5, color: foreground },
            { offset: 1, color: background },
          ]
        : [
            { offset: 0, color: foreground },
            { offset: 1, color: background },
          ]
  } else return
  if (new Set(stops.map((stop) => stop.color)).size < 2) return
  const dir = enabled ? int(sheet.cell('FillGradientDir'), 0) : 0
  // a direction other than 0 is never linear; one the table lacks runs from the middle
  const centre = enabled
    ? dir === 0
      ? undefined
      : (GRADIENT_CENTRE[dir] ?? RADIAL_PATTERN[pattern] ?? [0.5, 0.5])
    : RADIAL_PATTERN[pattern]
  if (centre) return { kind: 'radial', cx: centre[0], cy: centre[1], stops }
  if (!enabled) return { kind: 'linear', angle: LINEAR_PATTERN[pattern], stops }
  const degrees = (num(sheet.cell('FillGradientAngle'), Math.PI / 2) * 180) / Math.PI
  return { kind: 'linear', angle: round(((degrees % 360) + 360) % 360), stops }
}

function layersOf(ctx: PageContext, sheet: Sheet): { layers: string[]; visible: boolean } {
  const members = (sheet.cell('LayerMember') ?? '')
    .split(';')
    .map((ix) => ctx.layers.get(ix.trim()))
    .filter((layer) => layer !== undefined)
  return {
    layers: members.map((layer) => layer.name),
    visible: members.length === 0 || members.some((layer) => layer.visible),
  }
}

function sniffMime(bytes: Uint8Array, path: string): string {
  const starts = (...magic: number[]): boolean => magic.every((byte, i) => bytes[i] === byte)
  if (starts(0x89, 0x50, 0x4e, 0x47)) return 'image/png'
  if (starts(0xff, 0xd8, 0xff)) return 'image/jpeg'
  if (starts(0x47, 0x49, 0x46, 0x38)) return 'image/gif'
  if (starts(0x42, 0x4d)) return 'image/bmp'
  if (starts(0x49, 0x49, 0x2a, 0x00) || starts(0x4d, 0x4d, 0x00, 0x2a)) return 'image/tiff'
  if (bytes.length > 44 && starts(0x01, 0x00, 0x00, 0x00) && bytes[40] === 0x20) return 'image/emf'
  if (starts(0xd7, 0xcd, 0xc6, 0x9a)) return 'image/wmf'
  const extension = /\.([a-z0-9]+)$/i.exec(path)?.[1].toLowerCase()
  if (extension === 'svg') return 'image/svg+xml'
  if (extension === 'emf' || extension === 'wmf') return `image/${extension}`
  return 'application/octet-stream'
}

async function imageOf(ctx: PageContext, sheet: Sheet, item: Item): Promise<VisioImage | null> {
  const foreign = sheet.element('ForeignData')
  if (!foreign) return null
  const { pkg, limits } = ctx.doc
  const owner = foreign.fromMaster ? item.contents?.part : ctx.part
  const relId = child(foreign.node, 'Rel')?.attrs.id
  const named =
    owner === undefined ? undefined : (await pkg.rels(owner)).find((r) => r.id === relId)
  // an embedded object is shown as the picture it keeps of itself
  const rel = named?.type.endsWith('/oleObject')
    ? (await pkg.rels(named.target)).find((r) => r.type.endsWith('/image'))
    : named
  let read = rel && ctx.doc.pictures.get(rel.target)
  if (rel && !read) ctx.doc.pictures.set(rel.target, (read = pkg.bytes(rel.target)))
  const bytes = (await read) ?? null
  if (!rel || !bytes) {
    warn(ctx, 'image-skipped', 'A picture points at a part that is not in the file')
    return null
  }
  if (
    bytes.length > limits.maxImageBytes ||
    ctx.doc.imageBytes + bytes.length > limits.maxTotalImageBytes
  ) {
    warn(ctx, 'image-skipped', 'A picture over the size limit was left out')
    return null
  }
  ctx.doc.imageBytes += bytes.length
  const crop = cropOf(sheet)
  return { bytes, mime: sniffMime(bytes, rel.target), ...(crop ? { crop } : {}) }
}

// The shape is a window on its picture, which is laid out from the shape's lower left corner.
function cropOf(sheet: Sheet): VisioImage['crop'] {
  const [across, up] = [num(sheet.cell('ImgWidth'), 0), num(sheet.cell('ImgHeight'), 0)]
  if (!(across > 0 && up > 0)) return
  const width = num(sheet.cell('Width'), 0) / across
  const height = num(sheet.cell('Height'), 0) / up
  const left = -num(sheet.cell('ImgOffsetX'), 0) / across
  const top = 1 - height + num(sheet.cell('ImgOffsetY'), 0) / up
  const slack = 0.002
  const inside = [left, top, 1 - left - width, 1 - top - height].every((edge) => edge >= -slack)
  if (!inside || !(width > 0 && height > 0) || (width >= 1 - slack && height >= 1 - slack)) return
  const share = (value: number) => Math.max(0, Math.min(1, round(value)))
  return { left: share(left), top: share(top), width: share(width), height: share(height) }
}

function kindOf(
  sheet: Sheet,
  item: Item,
  path: LocalPath | null,
  width: number,
  height: number,
  shape: Pick<VisioShape, 'text' | 'fill' | 'line' | 'rounding'>,
): VisioShapeKind {
  const type = sheet.attr('Type')
  if (type === 'Foreign' && sheet.element('ForeignData')) return 'image'
  const named = item.masterName === null ? null : kindFromName(item.masterName)
  const structure = (sheet.user('msvStructureType') ?? '').toLowerCase()
  if (structure === 'container' || structure === 'list') {
    return named === 'swimlane' ? 'swimlane' : 'container'
  }
  if (named) return named
  if (type === 'Group') return 'group'
  const unfilled = shape.fill.color === null || shape.fill.opacity === 0
  const textOnly = shape.text !== '' && unfilled && shape.line.color === null
  if (textOnly) return 'text'
  return (path && kindFromGeometry(path, width, height, shape.rounding)) ?? 'unknown'
}

// Visio's arrowhead numbers by the head the reader reports for them; the rest are open.
const ARROW_HEADS = new Map<number, VisioArrowHead>([
  ...[2, 4, 5, 6, 8, 13].map((type): [number, VisioArrowHead] => [type, 'triangle']),
  ...[10, 20].map((type): [number, VisioArrowHead] => [type, 'oval']),
  [11, 'diamond'],
  ...[14, 16].map((type): [number, VisioArrowHead] => [type, 'hollowTriangle']),
  [22, 'hollowDiamond'],
  [24, 'one'],
  ...[25, 26].map((type): [number, VisioArrowHead] => [type, 'onlyOne']),
  [27, 'many'],
  [28, 'oneOrMany'],
  [29, 'zeroOrMany'],
  [30, 'zeroOrOne'],
])

function arrowOf(
  ctx: PageContext,
  sheet: Sheet,
  name: 'BeginArrow' | 'EndArrow',
): VisioArrowHead | undefined {
  const raw = sheet.cell(name)
  let type = int(raw, 0)
  if (/^themed$/i.test(raw ?? '')) {
    const quick = ctx.doc.theme && quickStyle(ctx, sheet, 'line')
    const extras = quick ? themeLineExtras(ctx.doc.theme!, quick) : undefined
    type = Math.trunc((name === 'BeginArrow' ? extras?.begin : extras?.end) ?? 0)
  }
  return type === 0 ? undefined : (ARROW_HEADS.get(type) ?? 'open')
}

function textBoxOf(ctx: PageContext, sheet: Sheet, own: Transform, width: number, height: number) {
  const blockWidth = num(sheet.cell('TxtWidth'), width)
  const blockHeight = num(sheet.cell('TxtHeight'), height)
  // the block turns about its pin, which need not be its middle
  const angle = num(sheet.cell('TxtAngle'), 0)
  const dx = blockWidth / 2 - num(sheet.cell('TxtLocPinX'), blockWidth / 2)
  const dy = blockHeight / 2 - num(sheet.cell('TxtLocPinY'), blockHeight / 2)
  const centre = toPage(
    ctx,
    apply(
      own,
      num(sheet.cell('TxtPinX'), width / 2) + dx * Math.cos(angle) - dy * Math.sin(angle),
      num(sheet.cell('TxtPinY'), height / 2) + dx * Math.sin(angle) + dy * Math.cos(angle),
    ),
  )
  // text turned a quarter stands in a block as tall as it was wide
  const turn = Math.round((own.angle + angle) / (Math.PI / 2))
  const [across, up] = turn % 2 === 0 ? [blockWidth, blockHeight] : [blockHeight, blockWidth]
  const boxWidth = round(Math.abs(across) * ctx.scale)
  const boxHeight = round(Math.abs(up) * ctx.scale)
  return {
    x: round(centre.x - boxWidth / 2),
    y: round(centre.y - boxHeight / 2),
    width: boxWidth,
    height: boxHeight,
  }
}

const MAX_PATH_SEGMENTS = 4000

function pathsOf(
  ctx: PageContext,
  own: Transform,
  geometry: GeometrySection[],
  width: number,
  height: number,
): VisioPath[] {
  const paths: VisioPath[] = []
  let room = MAX_PATH_SEGMENTS
  for (const section of geometry) {
    const local = sectionPath(section, width, height, num)
    if (local.length < 2 || local.length > room) continue
    room -= local.length
    paths.push({
      filled: !section.noFill,
      stroked: !section.noLine,
      segments: local.map((segment) => {
        if (segment[0] === 'Z') return segment
        const page: number[] = []
        for (let i = 1; i + 1 < segment.length; i += 2) {
          const point = toPage(ctx, apply(own, segment[i] as number, segment[i + 1] as number))
          page.push(point.x, point.y)
        }
        return [segment[0], ...page] as VisioPath['segments'][number]
      }),
    })
  }
  return paths
}

function uniqueId(ctx: PageContext, wanted: string): string {
  let id = wanted
  for (let n = 2; ctx.ids.has(id); n++) id = `${wanted}~${n}`
  if (id !== wanted) {
    warn(ctx, 'duplicate-shape-id', `Shape id ${wanted} is used more than once on the page`)
  }
  ctx.ids.add(id)
  return id
}

// Styles that keep a connector a single straight segment (straight, centre to centre).
const STRAIGHT_ROUTE_STYLES = new Set([2, 16])

function routingOf(
  ctx: PageContext,
  sheet: Sheet,
  item: Item,
  points: VisioPoint[],
  curved: boolean,
): VisioRouting {
  const extension = int(sheet.cell('ConLineRouteExt'), 0)
  if (extension === 2 || curved) return 'curved'
  if (points.length > 2) {
    const orthogonal = points.every((point, i) => {
      if (i === 0) return true
      const previous = points[i - 1]
      return Math.abs(point.x - previous.x) < 0.5 || Math.abs(point.y - previous.y) < 0.5
    })
    return orthogonal ? 'rightAngle' : 'straight'
  }
  const style = int(sheet.cell('ShapeRouteStyle'), 0) || ctx.routeStyle
  if (extension === 1 || STRAIGHT_ROUTE_STYLES.has(style)) return 'straight'
  const dynamic =
    int(sheet.cell('ObjType'), 0) === 2 || /dynamic connector/i.test(item.masterName ?? '')
  return dynamic || style !== 0 ? 'rightAngle' : 'straight'
}

// LineJumpStyle and ConLineJumpStyle: 0 and 1 an arc, 2 a gap, 3 a square, 4 two sides; three
// sides and more are drawn as the square they come closest to
function jumpStyleOf(value: number): VisioJumpStyle {
  return value === 2 ? 'gap' : value === 3 || value >= 5 ? 'square' : value === 4 ? 'sharp' : 'arc'
}

/**
 * The page's line jumps, from its LineJumpCode (0 none, 1 horizontal lines, 2 vertical lines,
 * 3 last routed, 4 last displayed, 5 first displayed) and LineJumpStyle. A line hops the lines
 * drawn below it unless an axis is named, so last routed and both display orders come in as that.
 */
function pageJumps(ctx: PageContext): { lineJumps?: VisioJump } {
  if (ctx.jumpCode === 0) return {}
  const on = ctx.jumpCode === 1 ? 'horizontal' : ctx.jumpCode === 2 ? 'vertical' : undefined
  return { lineJumps: { style: jumpStyleOf(ctx.jumpStyle), ...(on ? { on } : {}) } }
}

/**
 * A connector's own line jumps over the page's, from its ConLineJumpCode (0 as the page says,
 * 1 never, 2 always, 3 the other one jumps, 4 neither) and ConLineJumpStyle (0 as the page).
 */
function jumpOf(ctx: PageContext, sheet: Sheet): { jump?: VisioJumpStyle | 'never' } {
  const own = int(sheet.cell('ConLineJumpCode'), 0)
  const style = int(sheet.cell('ConLineJumpStyle'), 0)
  const hopping = ctx.jumpCode !== 0
  if (own === 1 || own === 3 || own === 4) return hopping ? { jump: 'never' } : {}
  if (own === 2) return { jump: jumpStyleOf(style || ctx.jumpStyle) }
  // as the page says, in a style of its own
  return hopping && style ? { jump: jumpStyleOf(style) } : {}
}

function connectorPath(
  ctx: PageContext,
  own: Transform,
  section: GeometrySection | undefined,
  width: number,
  height: number,
  begin: VisioPoint,
  end: VisioPoint,
): { points: VisioPoint[]; curved: boolean } {
  const straight = { points: [begin, end], curved: false }
  if (!section) return straight
  const path = localPath(section, width, height, num)
  const points: VisioPoint[] = []
  for (const local of path.points.slice(0, ctx.doc.limits.maxConnectorPoints)) {
    const point = toPage(ctx, apply(own, local.x, local.y))
    const previous = points[points.length - 1]
    if (
      !previous ||
      Math.abs(previous.x - point.x) > 0.01 ||
      Math.abs(previous.y - point.y) > 0.01
    ) {
      points.push(point)
    }
  }
  // Geometry inherited from the master is laid out for the master's own size.
  const close = (p: VisioPoint, q: VisioPoint): boolean =>
    Math.abs(p.x - q.x) <= 2 && Math.abs(p.y - q.y) <= 2
  if (points.length < 2) return straight
  if (!close(points[0], begin) || !close(points[points.length - 1], end)) {
    // Some writers leave Begin/End on the corners of the box; a path of the shape's own is the line.
    return section.own ? { points, curved: path.curved } : straight
  }
  points[0] = begin
  points[points.length - 1] = end
  return { points, curved: path.curved }
}

async function loadMaster(doc: DocContext, id: string): Promise<MasterContents | null> {
  const ref = doc.masterParts.get(id)
  if (!ref) return null
  let loading = doc.masters.get(id)
  if (!loading) {
    loading = (async () => {
      try {
        const root = await doc.pkg.xml(ref.part)
        const byId = new Map<string, XmlNode>()
        const index = (shapes: XmlNode | undefined): void => {
          for (const shape of childrenNamed(shapes, 'Shape')) {
            if (shape.attrs.ID !== undefined && !byId.has(shape.attrs.ID)) {
              byId.set(shape.attrs.ID, shape)
            }
            index(child(shape, 'Shapes'))
          }
        }
        const shapes = child(root ?? undefined, 'Shapes')
        index(shapes)
        return { nameU: ref.nameU, part: ref.part, top: child(shapes, 'Shape'), byId }
      } catch {
        doc.warnings.push({
          code: 'master-unreadable',
          message: `Master "${ref.nameU}" could not be read; its shapes use defaults`,
        })
        return null
      }
    })()
    doc.masters.set(id, loading)
  }
  return loading
}

async function itemFor(
  ctx: PageContext,
  inst: XmlNode,
  inherited: MasterContents | null,
  gone?: ReadonlySet<string>,
): Promise<Item> {
  const id = inst.attrs.ID ?? ''
  const subId = inst.attrs.MasterShape
  if (inst.attrs.Master !== undefined) {
    const contents = await loadMaster(ctx.doc, inst.attrs.Master)
    const master = subId === undefined ? contents?.top : contents?.byId.get(subId)
    return { inst, master, contents, id, masterName: contents?.nameU ?? null }
  }
  const master = subId === undefined ? undefined : inherited?.byId.get(subId)
  return { inst, master, contents: inherited, id, masterName: null, gone }
}

async function childItems(ctx: PageContext, item: Item, id: string): Promise<Item[]> {
  const own = child(item.inst, 'Shapes')
  if (own) {
    const listed = childrenNamed(own, 'Shape')
    // a sub-shape of the master that this instance deleted, however deep the master nests it
    const deleted = listed.filter((shape) => shape.attrs.Del === '1')
    const gone = new Set(item.gone)
    for (const shape of deleted) if (shape.attrs.MasterShape) gone.add(shape.attrs.MasterShape)
    const items: Item[] = []
    for (const shape of listed) {
      if (shape.attrs.Del === '1') continue
      items.push(await itemFor(ctx, shape, item.contents, gone.size > 0 ? gone : undefined))
    }
    return items
  }
  // An instance that lists no sub-shapes still shows the ones its master has.
  return childrenNamed(child(item.master, 'Shapes'), 'Shape')
    .filter((master) => !item.gone?.has(master.attrs.ID ?? ''))
    .map((master) => ({
      inst: undefined,
      master,
      contents: item.contents,
      id: `${id}.${master.attrs.ID ?? ''}`,
      masterName: null,
      gone: item.gone,
    }))
}

async function walk(
  ctx: PageContext,
  items: Item[],
  parent: Transform,
  parentId: string | null,
  depth: number,
): Promise<void> {
  const { limits } = ctx.doc
  for (const item of items) {
    const sheet = new Sheet(item.inst, item.master, ctx.doc.styles)
    if (sheet.attr('Type') === 'Guide') continue
    if (ctx.count >= limits.maxShapesPerPage) {
      warn(
        ctx,
        'shapes-truncated',
        `Only the first ${limits.maxShapesPerPage} shapes of the page were read`,
      )
      return
    }
    ctx.count++
    const id = uniqueId(ctx, item.id)
    const width = num(sheet.cell('Width'), 0)
    const height = num(sheet.cell('Height'), 0)
    const own = compose(parent, localTransform(sheet))
    const geometry = sheet.geometry().filter((section) => !section.noShow)
    const lettering = letteringOf(ctx, sheet)
    const common = {
      id,
      name: sheet.attr('NameU') ?? sheet.attr('Name') ?? '',
      masterName: item.masterName,
      parentId,
      text: lettering.text,
      textStyle: lettering.textStyle,
      order: ctx.count,
      ...layersOf(ctx, sheet),
    }

    // A master dropped on the page by its own pin, with no end of its own, is not where its
    // master's ends are: it is drawn as the shape it is, through its own placing. A part of a
    // group keeps the ends it inherits, which are measured in the group.
    const ends = ['BeginX', 'BeginY', 'EndX', 'EndY']
    const moved =
      item.inst?.attrs.Master !== undefined &&
      (sheet.hasOwn('PinX') || sheet.hasOwn('PinY')) &&
      !ends.some((name) => sheet.hasOwn(name))
    const line = sheet.hasLocal('BeginX') && sheet.hasLocal('EndX') && !moved
    if (line) {
      const begin = toPage(
        ctx,
        apply(parent, num(sheet.cell('BeginX'), 0), num(sheet.cell('BeginY'), 0)),
      )
      const end = toPage(ctx, apply(parent, num(sheet.cell('EndX'), 0), num(sheet.cell('EndY'), 0)))
      const path = connectorPath(ctx, own, geometry[0], width, height, begin, end)
      const glue = ctx.glue.get(item.id)
      const beginHead = arrowOf(ctx, sheet, 'BeginArrow')
      const endHead = arrowOf(ctx, sheet, 'EndArrow')
      ctx.connectors.push({
        ...common,
        begin: path.points[0],
        end: path.points[path.points.length - 1],
        points: path.points,
        beginShapeId: glue?.begin ?? null,
        endShapeId: glue?.end ?? null,
        routing: routingOf(ctx, sheet, item, path.points, path.curved),
        ...jumpOf(ctx, sheet),
        beginArrow: beginHead !== undefined,
        endArrow: endHead !== undefined,
        ...(beginHead ? { beginHead } : {}),
        ...(endHead ? { endHead } : {}),
        line: lineOf(ctx, sheet, true),
      })
    } else {
      const centre = toPage(ctx, apply(own, width / 2, height / 2))
      const boxWidth = round(Math.abs(width) * ctx.scale)
      const boxHeight = round(Math.abs(height) * ctx.scale)
      // several outlines together are not one of the plain kinds
      const path = geometry.length === 1 ? localPath(geometry[0], width, height, num) : null
      const drawn = geometry.length > 0
      const partial = {
        text: common.text,
        fill: fillOf(ctx, sheet, drawn && geometry.some((section) => !section.noFill)),
        line: lineOf(ctx, sheet, drawn && geometry.some((section) => !section.noLine)),
        rounding: round(Math.abs(num(sheet.cell('Rounding'), 0)) * ctx.scale),
      }
      const kind = kindOf(sheet, item, path, width, height, partial)
      const shape: VisioShape = {
        ...common,
        ...partial,
        ...(lettering.textRuns ? { textRuns: lettering.textRuns } : {}),
        textBox: textBoxOf(ctx, sheet, own, width, height),
        textRotation: degreesClockwise(own.angle + num(sheet.cell('TxtAngle'), 0)),
        paths: pathsOf(ctx, own, geometry, width, height),
        kind,
        box: {
          x: round(centre.x - boxWidth / 2),
          y: round(centre.y - boxHeight / 2),
          width: boxWidth,
          height: boxHeight,
        },
        rotation: degreesClockwise(own.angle),
        flipX: own.flipX,
        flipY: own.flipY,
        container: kind === 'container' || kind === 'swimlane' ? { header: common.text } : null,
        image: await imageOf(ctx, sheet, item),
      }
      ctx.shapes.push(shape)
    }

    const firstChild = ctx.shapes.length
    const children = await childItems(ctx, item, id)
    if (children.length > 0) {
      if (depth >= limits.maxDepth) {
        warn(ctx, 'depth-truncated', `Groups nested deeper than ${limits.maxDepth} were left out`)
      } else {
        await walk(ctx, children, own, id, depth + 1)
      }
    }
    const container = ctx.shapes[firstChild - 1]?.id === id ? ctx.shapes[firstChild - 1] : null
    if (container?.container && container.container.header === '') {
      const titled = ctx.shapes.slice(firstChild).find((shape) => shape.text !== '')
      if (titled) container.container.header = titled.text
    }
  }
}

function readGlue(contents: XmlNode): PageContext['glue'] {
  const glue: PageContext['glue'] = new Map()
  for (const connect of childrenNamed(child(contents, 'Connects'), 'Connect')) {
    const { FromSheet: from, ToSheet: to, FromCell: cell = '', FromPart: part } = connect.attrs
    if (from === undefined || to === undefined) continue
    const ends = glue.get(from) ?? {}
    // FromPart 9 and 12 are the begin and end of a 1-D shape.
    if (cell.startsWith('Begin') || part === '9') ends.begin = to
    else if (cell.startsWith('End') || part === '12') ends.end = to
    glue.set(from, ends)
  }
  return glue
}

async function readPage(
  doc: DocContext,
  page: XmlNode,
  part: string,
  contents: XmlNode,
  index: number,
): Promise<VisioPage> {
  const sheet = new Sheet(child(page, 'PageSheet'), undefined, doc.styles)
  const positive = (raw: string | undefined, fallback: number): number => {
    const value = num(raw, fallback)
    return value > 0 ? value : fallback
  }
  const ratio = positive(sheet.cell('PageScale'), 1) / positive(sheet.cell('DrawingScale'), 1)
  const scale = PX_PER_INCH * Math.max(1e-4, Math.min(1e4, ratio))
  const heightIn = positive(sheet.cell('PageHeight'), 11)
  const layers: PageContext['layers'] = new Map()
  for (const section of childrenNamed(sheet.inst, 'Section')) {
    if (section.attrs.N !== 'Layer') continue
    for (const row of childrenNamed(section, 'Row')) {
      const cells = new Sheet(row, undefined, new Map())
      layers.set(row.attrs.IX ?? String(layers.size), {
        name: cells.cell('Name') ?? '',
        visible: cells.cell('Visible') !== '0',
      })
    }
  }
  const variation = (name: string): number => {
    const value = int(sheet.cell(name), 0)
    return value >= 0 && value < 16 ? value : 0
  }
  const ctx: PageContext = {
    doc,
    part,
    name: page.attrs.Name ?? page.attrs.NameU ?? `Page-${index + 1}`,
    scale,
    heightIn,
    routeStyle: int(sheet.cell('RouteStyle'), 0),
    // a page that names no line jumps has none, whatever Visio would set on a new page
    jumpCode: int(sheet.cell('LineJumpCode'), 0),
    jumpStyle: int(sheet.cell('LineJumpStyle'), 0),
    variationColor: variation('VariationColorIndex'),
    variationStyle: variation('VariationStyleIndex'),
    layers,
    glue: readGlue(contents),
    ids: new Set(),
    warned: new Set(),
    count: 0,
    shapes: [],
    connectors: [],
  }
  const items: Item[] = []
  for (const shape of childrenNamed(child(contents, 'Shapes'), 'Shape')) {
    items.push(await itemFor(ctx, shape, null))
  }
  await walk(ctx, items, IDENTITY, null, 0)
  for (const connector of ctx.connectors) {
    if (connector.beginShapeId !== null && !ctx.ids.has(connector.beginShapeId)) {
      connector.beginShapeId = null
    }
    if (connector.endShapeId !== null && !ctx.ids.has(connector.endShapeId)) {
      connector.endShapeId = null
    }
  }
  return {
    id: page.attrs.ID ?? String(index),
    name: ctx.name,
    width: round(positive(sheet.cell('PageWidth'), 8.5) * scale),
    height: round(heightIn * scale),
    shapes: ctx.shapes,
    connectors: ctx.connectors,
    backgroundPageId: page.attrs.BackPage ?? null,
    ...pageJumps(ctx),
  }
}

async function loadTheme(pkg: VsdxPackage, part: string): Promise<VisioTheme | null> {
  try {
    return readTheme((await pkg.xml(part)) ?? undefined)
  } catch {
    return null
  }
}

function resolveLimits(overrides: Partial<VsdxLimits> | undefined): VsdxLimits {
  const limits = { ...DEFAULT_VSDX_LIMITS }
  for (const name of Object.keys(limits) as (keyof VsdxLimits)[]) {
    const value = overrides?.[name]
    if (typeof value === 'number' && Number.isFinite(value) && value >= 0) limits[name] = value
  }
  return limits
}

const relType = (type: string, name: string): boolean => type.endsWith(`/relationships/${name}`)

export async function readVsdx(
  bytes: Uint8Array,
  options: ReadVsdxOptions = {},
): Promise<VisioDocument> {
  const limits = resolveLimits(options.limits)
  const pkg = await VsdxPackage.open(bytes, limits)
  const documentRel = (await pkg.rels('')).find(
    (rel) => rel.type.includes('schemas.microsoft.com/visio/') && relType(rel.type, 'document'),
  )
  if (!documentRel) {
    throw new VsdxError('not-vsdx', 'The file is a zip archive but not a Visio .vsdx drawing')
  }
  const documentPart = documentRel.target
  const documentXml = await pkg.xml(documentPart)
  if (!documentXml) {
    throw new VsdxError('missing-part', `The drawing is missing its ${documentPart} part`)
  }
  const documentRels = await pkg.rels(documentPart)
  const pagesPart = documentRels.find((rel) => relType(rel.type, 'pages'))?.target
  const pagesXml = pagesPart === undefined ? null : await pkg.xml(pagesPart)
  if (pagesPart === undefined || !pagesXml) {
    throw new VsdxError('missing-part', 'The drawing has no pages part')
  }

  const doc: DocContext = {
    pkg,
    limits,
    warnings: [],
    styles: new Map(),
    palette: new Map(),
    theme: null,
    masterParts: new Map(),
    masters: new Map(),
    imageBytes: 0,
    pictures: new Map(),
  }
  for (const style of childrenNamed(child(documentXml, 'StyleSheets'), 'StyleSheet')) {
    if (style.attrs.ID !== undefined && !doc.styles.has(style.attrs.ID)) {
      doc.styles.set(style.attrs.ID, style)
    }
  }
  for (const entry of childrenNamed(child(documentXml, 'Colors'), 'ColorEntry')) {
    const hex = normalizeHex(entry.attrs.RGB)
    const index = Number(entry.attrs.IX)
    if (hex && Number.isInteger(index)) doc.palette.set(index, hex)
  }
  const themePart = documentRels.find((rel) => relType(rel.type, 'theme'))?.target
  if (themePart !== undefined) doc.theme = await loadTheme(pkg, themePart)

  const mastersPart = documentRels.find((rel) => relType(rel.type, 'masters'))?.target
  if (mastersPart !== undefined) {
    try {
      const rels = await pkg.rels(mastersPart)
      for (const master of childrenNamed((await pkg.xml(mastersPart)) ?? undefined, 'Master')) {
        const relId = child(master, 'Rel')?.attrs.id
        const target = rels.find((rel) => rel.id === relId)?.target
        if (master.attrs.ID === undefined || target === undefined) continue
        doc.masterParts.set(master.attrs.ID, {
          nameU: master.attrs.NameU ?? master.attrs.Name ?? '',
          part: target,
        })
      }
    } catch {
      doc.warnings.push({
        code: 'master-unreadable',
        message: 'The master list could not be read; shapes use defaults',
      })
    }
  }

  const pages: VisioPage[] = []
  const backgrounds: VisioPage[] = []
  const pageRels = await pkg.rels(pagesPart)
  const listed = childrenNamed(pagesXml, 'Page')
  if (listed.length > limits.maxPages) {
    doc.warnings.push({
      code: 'pages-truncated',
      message: `Only the first ${limits.maxPages} of ${listed.length} pages were read`,
    })
  }
  for (const [index, page] of listed.slice(0, limits.maxPages).entries()) {
    const name = page.attrs.Name ?? page.attrs.NameU ?? `Page-${index + 1}`
    const relId = child(page, 'Rel')?.attrs.id
    const part = pageRels.find((rel) => rel.id === relId)?.target
    const contents =
      part === undefined ? null : await pkg.xml(part).catch((): XmlNode | null => null)
    if (part === undefined || !contents) {
      doc.warnings.push({
        code: 'page-unreadable',
        message: `Page "${name}" could not be read and was left out`,
        page: name,
      })
      continue
    }
    const read = await readPage(doc, page, part, contents, index)
    if (page.attrs.Background === '1') backgrounds.push(read)
    else pages.push(read)
  }
  for (const page of [...pages, ...backgrounds]) {
    if (!backgrounds.some((background) => background.id === page.backgroundPageId)) {
      page.backgroundPageId = null
    }
  }
  return { pages, backgrounds, warnings: doc.warnings }
}
