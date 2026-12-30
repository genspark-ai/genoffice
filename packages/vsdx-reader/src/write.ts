import JSZip from 'jszip'
import type {
  VisioArrowHead,
  VisioBox,
  VisioDash,
  VisioGradient,
  VisioImage,
  VisioPath,
  VisioPoint,
  VisioRouting,
  VisioTextAlign,
  VisioTextVertical,
  VisioJump,
  VisioJumpStyle,
} from './types'

export interface VsdxDrawLine {
  /** null when nothing is stroked */
  color: string | null
  /** px */
  weight: number
  dash?: VisioDash
}

export interface VsdxDrawText {
  value: string
  /** the family; the document's own when absent */
  font?: string
  /** px */
  size: number
  color: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** the height of a line as a share of the letter size; Visio's own when absent */
  lineHeight?: number
  align: VisioTextAlign
  vertical: VisioTextVertical
  /** the block the text is laid out in, in page px; the shape's box when absent */
  box?: VisioBox
  /** the lines run bottom to top, a quarter turn counter-clockwise */
  turned?: boolean
  /** a color painted behind the letters */
  background?: string
}

/** A shape to draw; every length is page px with the origin top-left, as the reader reports it. */
export interface VsdxDrawShape {
  /** lets a connector name this shape as an end */
  key?: string
  name?: string
  box: VisioBox
  /** degrees clockwise about the middle of the box; paths, text and children are given upright */
  rotation?: number
  paths?: VisioPath[]
  /** null or absent when nothing is filled */
  fill?: string | null
  /** below 1 when the fill lets what is under it show */
  fillOpacity?: number
  gradient?: VisioGradient
  line?: VsdxDrawLine
  text?: VsdxDrawText
  image?: VisioImage
  /** makes the shape a group; children are placed in page px like any other shape */
  children?: VsdxDrawShape[]
}

export interface VsdxDrawConnector {
  name?: string
  /** the whole path, both ends included */
  points: VisioPoint[]
  /** `key` of the shape each end is glued to */
  from?: string
  to?: string
  routing: VisioRouting
  /** its own line jumps over the page's: never, or always in one style; as the page when absent */
  jump?: VisioJumpStyle | 'never'
  beginArrow: boolean
  endArrow: boolean
  /** the head an arrow end is drawn with; open when absent */
  beginHead?: VisioArrowHead
  endHead?: VisioArrowHead
  line: VsdxDrawLine
  text?: VsdxDrawText
}

export interface VsdxDrawPage {
  name: string
  width: number
  height: number
  /** back to front */
  items: (VsdxDrawShape | VsdxDrawConnector)[]
  /** how the page's connectors hop the lines they cross; they cross them flat when absent */
  lineJumps?: VisioJump
}

export interface WriteVsdxOptions {
  title?: string
  creator?: string
}

const MAIN_NS = 'http://schemas.microsoft.com/office/visio/2012/main'
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const VISIO_REL = 'http://schemas.microsoft.com/visio/2010/relationships'
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const PX_PER_INCH = 96

// ConLineJumpStyle: 1 arc, 2 gap, 3 square, 4 two sides
const JUMP_STYLE: Record<VisioJumpStyle, number> = { arc: 1, gap: 2, square: 3, sharp: 4 }

// LineJumpCode for a page: 0 none, 1 horizontal lines, 2 vertical lines, 4 last displayed
function jumpCodeOf(jumps: VisioJump | undefined): number {
  if (!jumps) return 0
  return jumps.on === 'horizontal' ? 1 : jumps.on === 'vertical' ? 2 : 4
}

const IMAGE_TYPES: Record<string, { extension: string; compression: string }> = {
  'image/png': { extension: 'png', compression: 'PNG' },
  'image/jpeg': { extension: 'jpeg', compression: 'JPEG' },
  'image/gif': { extension: 'gif', compression: 'GIF' },
}

const DASH_PATTERN: Record<VisioDash, number> = { none: 0, solid: 1, dash: 2, dot: 3, dashDot: 4 }
const ARROW_TYPE: Record<VisioArrowHead, number> = {
  open: 1,
  triangle: 4,
  oval: 10,
  diamond: 11,
  hollowTriangle: 14,
  hollowDiamond: 22,
  one: 24,
  onlyOne: 25,
  many: 27,
  oneOrMany: 28,
  zeroOrMany: 29,
  zeroOrOne: 30,
}
const ALIGN: Record<VisioTextAlign, number> = { left: 0, center: 1, right: 2, justify: 3 }
const VERTICAL: Record<VisioTextVertical, number> = { top: 0, middle: 1, bottom: 2 }

type CellValue = string | number
type Cells = [name: string, value: CellValue, formula?: string][]

const escape = (value: string): string =>
  value
    // what XML 1.0 cannot carry at all
    .replace(/[^\t\n\r\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')

function number(value: number): string {
  if (!Number.isFinite(value)) return '0'
  const rounded = Math.round(value * 1e6) / 1e6
  return String(rounded === 0 ? 0 : rounded)
}

const inches = (px: number): number => px / PX_PER_INCH

const cell = (name: string, value: CellValue, formula?: string): string =>
  `<Cell N="${name}" V="${typeof value === 'number' ? number(value) : escape(value)}"${
    formula ? ` F="${escape(formula)}"` : ''
  }/>`

const cells = (list: Cells): string => list.map((entry) => cell(...entry)).join('')

const row = (index: number, list: Cells, type?: string): string =>
  `<Row${type ? ` T="${type}"` : ''} IX="${index}">${cells(list)}</Row>`

const color = (value: string | null | undefined): string | null =>
  value && /^#[0-9a-f]{6}$/i.test(value) ? value.toLowerCase() : null

interface PageBuild {
  height: number
  nextId: number
  ids: Map<string, number>
  connects: string[]
  media: { name: string; bytes: Uint8Array }[]
  extensions: Set<string>
}

const corner = (gradient: Extract<VisioGradient, { kind: 'radial' }>): number | undefined =>
  gradient.cx !== 0.5 || gradient.cy !== 0.5
    ? (gradient.cx > 0.5 ? 1 : 0) + (gradient.cy > 0.5 ? 2 : 0)
    : undefined

function gradientCells(gradient: VisioGradient): Cells {
  if (gradient.kind === 'linear') {
    return [
      ['FillGradientEnabled', 1],
      ['FillGradientDir', 0],
      ['FillGradientAngle', (gradient.angle * Math.PI) / 180],
    ]
  }
  const at = corner(gradient)
  return [
    ['FillGradientEnabled', 1],
    ['FillGradientDir', at === undefined ? 5 : [7, 6, 4, 3][at]],
  ]
}

// the two-colour patterns of Visio before 2013, by the angle each runs at
const LINEAR_PATTERN = [25, 31, 28, 32, 27, 34, 30, 33]

// What a reader that knows no gradient stops draws instead: the nearest two-colour pattern,
// from the shape's own fill to the last stop.
function legacyFill(gradient: VisioGradient): Cells {
  const to = color(gradient.stops.at(-1)?.color)
  if (to === null) return [['FillPattern', 1]]
  const at = gradient.kind === 'radial' ? corner(gradient) : undefined
  const pattern =
    gradient.kind === 'linear'
      ? LINEAR_PATTERN[Math.round(gradient.angle / 45) % 8]
      : at === undefined
        ? 40
        : 36 + at
  return [
    ['FillBkgnd', to],
    ['FillPattern', pattern],
  ]
}

function gradientStops(gradient: VisioGradient): string {
  const rows = gradient.stops
    .map((stop, index) => {
      const hex = color(stop.color)
      return hex === null
        ? ''
        : row(index, [
            ['GradientStopColor', hex],
            ['GradientStopColorTrans', 0],
            ['GradientStopPosition', Math.min(1, Math.max(0, stop.offset))],
          ])
    })
    .join('')
  return `<Section N="FillGradient">${rows}</Section>`
}

function lineCells(line: VsdxDrawLine | undefined): Cells {
  const stroke = color(line?.color)
  if (!line || stroke === null) return [['LinePattern', 0]]
  return [
    ['LineWeight', inches(Math.max(0, line.weight))],
    ['LineColor', stroke],
    ['LinePattern', DASH_PATTERN[line.dash ?? 'solid'] || 1],
  ]
}

// The text block of a shape whose local origin is `origin` in page px, Y growing upward from it.
function textCells(text: VsdxDrawText, block: VisioBox, origin: VisioPoint): Cells {
  const across = text.turned ? block.height : block.width
  const up = text.turned ? block.width : block.height
  const background = color(text.background)
  return [
    ['TxtPinX', inches(block.x + block.width / 2 - origin.x)],
    ['TxtPinY', inches(origin.y - (block.y + block.height / 2))],
    ['TxtWidth', inches(across)],
    ['TxtHeight', inches(up)],
    ['TxtLocPinX', inches(across / 2)],
    ['TxtLocPinY', inches(up / 2)],
    ['TxtAngle', text.turned ? Math.PI / 2 : 0],
    ['LeftMargin', 0],
    ['RightMargin', 0],
    ['TopMargin', 0],
    ['BottomMargin', 0],
    ['VerticalAlign', VERTICAL[text.vertical]],
    ...(background ? ([['TextBkgnd', background]] as Cells) : []),
  ]
}

function textSections(text: VsdxDrawText): string {
  const character: Cells = [
    ...(text.font ? ([['Font', text.font]] as Cells) : []),
    ['Color', color(text.color) ?? '#000000'],
    ['Style', (text.bold ? 1 : 0) | (text.italic ? 2 : 0) | (text.underline ? 4 : 0)],
    ['Size', inches(Math.max(1, text.size))],
  ]
  return (
    `<Section N="Character">${row(0, character)}</Section>` +
    `<Section N="Paragraph">${row(0, [
      ['HorzAlign', ALIGN[text.align]],
      // a negative spacing is a share of the letter size
      ...(text.lineHeight ? ([['SpLine', -text.lineHeight]] as Cells) : []),
    ])}</Section>`
  )
}

const textElement = (text: VsdxDrawText): string =>
  `<Text>${escape(text.value.replace(/\r\n?/g, '\n'))}</Text>`

// Outlines as rows relative to the box, so they follow the shape when it is resized.
function geometry(paths: VisioPath[], box: VisioBox): string {
  const width = box.width || 1
  const height = box.height || 1
  const u = (x: number): number => (x - box.x) / width
  const v = (y: number): number => 1 - (y - box.y) / height
  return paths
    .map((path, index) => {
      const rows: string[] = []
      let start: [number, number] = [0, 0]
      let at: [number, number] = [0, 0]
      const add = (type: string, list: Cells): number => rows.push(row(rows.length + 1, list, type))
      for (const segment of path.segments) {
        if (segment[0] === 'Z') {
          if (Math.abs(at[0] - start[0]) > 1e-9 || Math.abs(at[1] - start[1]) > 1e-9) {
            add('RelLineTo', [
              ['X', start[0]],
              ['Y', start[1]],
            ])
          }
          at = start
          continue
        }
        const values = segment.slice(1) as number[]
        const to: [number, number] = [u(values[values.length - 2]), v(values[values.length - 1])]
        if (segment[0] === 'C' && values.length >= 6) {
          add('RelCubBezTo', [
            ['X', to[0]],
            ['Y', to[1]],
            ['A', u(values[0])],
            ['B', v(values[1])],
            ['C', u(values[2])],
            ['D', v(values[3])],
          ])
        } else {
          add(segment[0] === 'M' ? 'RelMoveTo' : 'RelLineTo', [
            ['X', to[0]],
            ['Y', to[1]],
          ])
          if (segment[0] === 'M') start = to
        }
        at = to
      }
      const flags: Cells = [
        ['NoFill', path.filled ? 0 : 1],
        ['NoLine', path.stroked ? 0 : 1],
        ['NoShow', 0],
        ['NoSnap', 0],
      ]
      return `<Section N="Geometry" IX="${index}">${cells(flags)}${rows.join('')}</Section>`
    })
    .join('')
}

const attrs = (id: number, type: string, name: string | undefined): string => {
  const named = name ? ` NameU="${escape(name)}" Name="${escape(name)}"` : ''
  return `ID="${id}"${named} Type="${type}" LineStyle="0" FillStyle="0" TextStyle="0"`
}

function shapeXml(page: PageBuild, shape: VsdxDrawShape, parent: VisioPoint): string {
  const id = page.nextId++
  if (shape.key !== undefined && !page.ids.has(shape.key)) page.ids.set(shape.key, id)
  const { box } = shape
  const origin = { x: box.x, y: box.y + box.height }
  const picture = shape.image && IMAGE_TYPES[shape.image.mime] ? shape.image : undefined
  const paths = picture ? [] : (shape.paths ?? [])
  const fill = color(shape.fill)
  const list: Cells = [
    ['PinX', inches(box.x + box.width / 2 - parent.x)],
    ['PinY', inches(parent.y - (box.y + box.height / 2))],
    ['Width', inches(box.width)],
    ['Height', inches(box.height)],
    ['LocPinX', inches(box.width / 2), 'Width*0.5'],
    ['LocPinY', inches(box.height / 2), 'Height*0.5'],
    ['Angle', shape.rotation ? (-shape.rotation * Math.PI) / 180 : 0],
    ['FlipX', 0],
    ['FlipY', 0],
    ['ResizeMode', 0],
  ]
  if (picture) {
    list.push(
      ['ImgOffsetX', 0],
      ['ImgOffsetY', 0],
      ['ImgWidth', inches(box.width), 'Width*1'],
      ['ImgHeight', inches(box.height), 'Height*1'],
      ['LinePattern', 0],
      ['FillPattern', 0],
    )
  } else if (!shape.children) {
    if (fill) {
      list.push(['FillForegnd', fill])
      list.push(...(shape.gradient ? legacyFill(shape.gradient) : ([['FillPattern', 1]] as Cells)))
      const opacity = shape.fillOpacity
      if (opacity !== undefined && opacity >= 0 && opacity < 1)
        list.push(['FillForegndTrans', 1 - opacity])
      if (shape.gradient) list.push(...gradientCells(shape.gradient))
    } else list.push(['FillPattern', 0])
    list.push(...lineCells(shape.line))
  }
  if (shape.text) list.push(...textCells(shape.text, shape.text.box ?? box, origin))
  let body = cells(list)
  if (shape.text) body += textSections(shape.text)
  if (fill && shape.gradient && !picture && !shape.children) body += gradientStops(shape.gradient)
  body += geometry(paths, box)
  if (shape.text) body += textElement(shape.text)
  if (picture) {
    const type = IMAGE_TYPES[picture.mime]
    const name = `image${page.media.length + 1}.${type.extension}`
    page.media.push({ name, bytes: picture.bytes })
    page.extensions.add(type.extension)
    body +=
      `<ForeignData ForeignType="Bitmap" CompressionType="${type.compression}">` +
      `<Rel r:id="rId${page.media.length}"/></ForeignData>`
  }
  if (shape.children) {
    body += `<Shapes>${shape.children.map((item) => shapeXml(page, item, origin)).join('')}</Shapes>`
  }
  const type = picture ? 'Foreign' : shape.children ? 'Group' : 'Shape'
  return `<Shape ${attrs(id, type, shape.name)}>${body}</Shape>`
}

interface PendingGlue {
  id: number
  from?: string
  to?: string
}

// A 1-D shape laid out the way Visio's dynamic connector is: its local origin is its begin point.
function connectorXml(page: PageBuild, connector: VsdxDrawConnector, glue: PendingGlue[]): string {
  const points = connector.points
  if (points.length < 2) return ''
  const id = page.nextId++
  const begin = points[0]
  const end = points[points.length - 1]
  const x = (point: VisioPoint): number => inches(point.x)
  const y = (point: VisioPoint): number => inches(page.height - point.y)
  const attached = connector.from !== undefined || connector.to !== undefined
  const list: Cells = [
    ['PinX', (x(begin) + x(end)) / 2, 'GUARD((BeginX+EndX)/2)'],
    ['PinY', (y(begin) + y(end)) / 2, 'GUARD((BeginY+EndY)/2)'],
    ['Width', x(end) - x(begin), 'GUARD(EndX-BeginX)'],
    ['Height', y(end) - y(begin), 'GUARD(EndY-BeginY)'],
    ['LocPinX', (x(end) - x(begin)) / 2, 'GUARD(Width*0.5)'],
    ['LocPinY', (y(end) - y(begin)) / 2, 'GUARD(Height*0.5)'],
    ['Angle', 0, 'GUARD(0)'],
    ['FlipX', 0, 'GUARD(FALSE)'],
    ['FlipY', 0, 'GUARD(FALSE)'],
    ['BeginX', x(begin)],
    ['BeginY', y(begin)],
    ['EndX', x(end)],
    ['EndY', y(end)],
    ...(attached ? ([['ObjType', 2]] as Cells) : []),
    ...(connector.routing === 'straight'
      ? ([['ConLineRouteExt', 1]] as Cells)
      : connector.routing === 'curved'
        ? ([['ConLineRouteExt', 2]] as Cells)
        : attached
          ? ([['ShapeRouteStyle', 1]] as Cells)
          : []),
    ['FillPattern', 0],
    ...lineCells(connector.line),
    // a connector's own line jumps over the page's: never, or always in its own style
    ...(connector.jump === 'never'
      ? ([['ConLineJumpCode', 1]] as Cells)
      : connector.jump
        ? ([
            ['ConLineJumpCode', 2],
            ['ConLineJumpStyle', JUMP_STYLE[connector.jump]],
          ] as Cells)
        : []),
    ['BeginArrow', connector.beginArrow ? ARROW_TYPE[connector.beginHead ?? 'open'] : 0],
    ['EndArrow', connector.endArrow ? ARROW_TYPE[connector.endHead ?? 'open'] : 0],
    ['BeginArrowSize', 2],
    ['EndArrowSize', 2],
  ]
  if (connector.text) {
    const block = connector.text.box ?? {
      x: Math.min(begin.x, end.x),
      y: Math.min(begin.y, end.y),
      width: Math.abs(end.x - begin.x),
      height: Math.abs(end.y - begin.y),
    }
    list.push(...textCells(connector.text, block, begin))
  }
  const rows = points
    .map((point, index) =>
      row(
        index + 1,
        [
          ['X', x(point) - x(begin)],
          ['Y', y(point) - y(begin)],
        ],
        index === 0 ? 'MoveTo' : 'LineTo',
      ),
    )
    .join('')
  const flags: Cells = [
    ['NoFill', 1],
    ['NoLine', 0],
    ['NoShow', 0],
    ['NoSnap', 0],
  ]
  glue.push({ id, from: connector.from, to: connector.to })
  return (
    `<Shape ${attrs(id, 'Shape', connector.name)}>${cells(list)}` +
    (connector.text ? textSections(connector.text) : '') +
    `<Section N="Geometry" IX="0">${cells(flags)}${rows}</Section>` +
    (connector.text ? textElement(connector.text) : '') +
    '</Shape>'
  )
}

const rel = (id: string, type: string, target: string): string =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`

const rels = (items: string[]): string =>
  `${XML}<Relationships xmlns="${PKG_REL_NS}">${items.join('')}</Relationships>`

// Visio's "No Style": what a cell falls back to when a shape leaves it out.
const NO_STYLE =
  '<StyleSheet ID="0" NameU="No Style" IsCustomNameU="1" Name="No Style" IsCustomName="1">' +
  cells([
    ['EnableLineProps', 1],
    ['EnableFillProps', 1],
    ['EnableTextProps', 1],
    ['HideForApply', 0],
    ['LineWeight', 0.01041666666666667],
    ['LineColor', 0],
    ['LinePattern', 1],
    ['Rounding', 0],
    ['EndArrowSize', 2],
    ['BeginArrow', 0],
    ['EndArrow', 0],
    ['LineCap', 0],
    ['BeginArrowSize', 2],
    ['LineColorTrans', 0],
    ['CompoundType', 0],
    ['FillForegnd', 1],
    ['FillBkgnd', 0],
    ['FillPattern', 1],
    ['ShdwForegnd', 0],
    ['ShdwPattern', 0],
    ['FillForegndTrans', 0],
    ['FillBkgndTrans', 0],
    ['ShdwForegndTrans', 0],
    ['ShapeShdwType', 0],
    ['ShapeShdwOffsetX', 0],
    ['ShapeShdwOffsetY', 0],
    ['ShapeShdwObliqueAngle', 0],
    ['ShapeShdwScaleFactor', 1],
    ['ShapeShdwBlur', 0],
    ['ShapeShdwShow', 0],
    ['LeftMargin', 0],
    ['RightMargin', 0],
    ['TopMargin', 0],
    ['BottomMargin', 0],
    ['VerticalAlign', 1],
    ['TextBkgnd', 0],
    ['DefaultTabStop', 0.5],
    ['TextDirection', 0],
    ['TextBkgndTrans', 0],
  ]) +
  `<Section N="Character">${row(0, [
    ['Font', 'Calibri'],
    ['Color', 0],
    ['Style', 0],
    ['Case', 0],
    ['Pos', 0],
    ['FontScale', 1],
    ['Size', 0.1666666666666667],
    ['DblUnderline', 0],
    ['Overline', 0],
    ['Strikethru', 0],
    ['DoubleStrikethrough', 0],
    ['Letterspace', 0],
    ['ColorTrans', 0],
    ['AsianFont', 0],
    ['ComplexScriptFont', 0],
    ['ComplexScriptSize', -1],
    ['LangID', 'en-US'],
  ])}</Section>` +
  `<Section N="Paragraph">${row(0, [
    ['IndFirst', 0],
    ['IndLeft', 0],
    ['IndRight', 0],
    ['SpLine', -1.2],
    ['SpBefore', 0],
    ['SpAfter', 0],
    ['HorzAlign', 1],
    ['Bullet', 0],
    ['BulletStr', ''],
    ['BulletFont', 0],
    ['BulletFontSize', -1],
    ['TextPosAfterBullet', 0],
    ['Flags', 0],
  ])}</Section>` +
  '</StyleSheet>'

const DOCUMENT_SETTINGS =
  '<DocumentSettings TopPage="0" DefaultTextStyle="0" DefaultLineStyle="0" DefaultFillStyle="0" DefaultGuideStyle="0">' +
  '<GlueSettings>9</GlueSettings><SnapSettings>295</SnapSettings><SnapExtensions>34</SnapExtensions>' +
  '<SnapAngles/><DynamicGridEnabled>1</DynamicGridEnabled><ProtectStyles>0</ProtectStyles>' +
  '<ProtectShapes>0</ProtectShapes><ProtectMasters>0</ProtectMasters><ProtectBkgnds>0</ProtectBkgnds>' +
  '</DocumentSettings>'

const CONTENT = 'application/vnd.ms-visio'

/** The pages as a Visio drawing; shapes carry their own cells, so no masters or theme are written. */
export async function writeVsdx(
  pages: VsdxDrawPage[],
  options: WriteVsdxOptions = {},
): Promise<Uint8Array> {
  const parts: Record<string, string | Uint8Array> = {}
  const extensions = new Set<string>()
  let media = 0
  const sheets: string[] = []
  const drawn = pages.length > 0 ? pages : [{ name: 'Page-1', width: 816, height: 1056, items: [] }]

  drawn.forEach((source, index) => {
    const page: PageBuild = {
      height: source.height,
      nextId: 1,
      ids: new Map(),
      connects: [],
      media: [],
      extensions,
    }
    const glue: PendingGlue[] = []
    const origin = { x: 0, y: source.height }
    const shapes = source.items
      .map((item) =>
        'points' in item ? connectorXml(page, item, glue) : shapeXml(page, item, origin),
      )
      .join('')
    // every shape has its id by now, so a connector may name one drawn after it
    for (const { id, from, to } of glue) {
      const ends = [
        ['BeginX', 9, from],
        ['EndX', 12, to],
      ] as const
      for (const [name, part, key] of ends) {
        const target = key === undefined ? undefined : page.ids.get(key)
        if (target === undefined) continue
        page.connects.push(
          `<Connect FromSheet="${id}" FromCell="${name}" FromPart="${part}" ToSheet="${target}" ToCell="PinX" ToPart="3"/>`,
        )
      }
    }
    parts[`visio/pages/page${index + 1}.xml`] =
      `${XML}<PageContents xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
      `<Shapes>${shapes}</Shapes>` +
      (page.connects.length > 0 ? `<Connects>${page.connects.join('')}</Connects>` : '') +
      '</PageContents>'
    if (page.media.length > 0) {
      parts[`visio/pages/_rels/page${index + 1}.xml.rels`] = rels(
        page.media.map((item, at) => {
          // image names are per page; the parts are numbered across the whole drawing
          const extension = item.name.slice(item.name.lastIndexOf('.') + 1)
          const name = `image${++media}.${extension}`
          parts[`visio/media/${name}`] = item.bytes
          return rel(`rId${at + 1}`, `${REL_NS}/image`, `../media/${name}`)
        }),
      )
    }
    const name = escape(source.name || `Page-${index + 1}`)
    sheets.push(
      `<Page ID="${index}" NameU="${name}" Name="${name}" ViewScale="-1" ` +
        `ViewCenterX="${number(inches(source.width) / 2)}" ViewCenterY="${number(inches(source.height) / 2)}">` +
        '<PageSheet LineStyle="0" FillStyle="0" TextStyle="0">' +
        cells([
          ['PageWidth', inches(source.width)],
          ['PageHeight', inches(source.height)],
          ['ShdwOffsetX', 0.125],
          ['ShdwOffsetY', -0.125],
          ['PageScale', 1],
          ['DrawingScale', 1],
          ['DrawingSizeType', 3],
          ['DrawingScaleType', 0],
          ['InhibitSnap', 0],
          ['UIVisibility', 0],
          ['ShdwType', 0],
          ['ShdwObliqueAngle', 0],
          ['ShdwScaleFactor', 1],
          ['DrawingResizeType', 1],
          // the page's line jumps, written out so Visio's own default for a new page does not
          // add jumps the page did not have
          ['LineJumpCode', jumpCodeOf(source.lineJumps)],
          ['LineJumpStyle', source.lineJumps ? JUMP_STYLE[source.lineJumps.style] : 0],
        ]) +
        `</PageSheet><Rel r:id="rId${index + 1}"/></Page>`,
    )
  })

  parts['[Content_Types].xml'] =
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    [...extensions]
      .map((extension) => `<Default Extension="${extension}" ContentType="image/${extension}"/>`)
      .join('') +
    `<Override PartName="/visio/document.xml" ContentType="${CONTENT}.drawing.main+xml"/>` +
    `<Override PartName="/visio/pages/pages.xml" ContentType="${CONTENT}.pages+xml"/>` +
    drawn
      .map(
        (_, index) =>
          `<Override PartName="/visio/pages/page${index + 1}.xml" ContentType="${CONTENT}.page+xml"/>`,
      )
      .join('') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>'
  parts['_rels/.rels'] = rels([
    rel('rId1', `${VISIO_REL}/document`, 'visio/document.xml'),
    rel(
      'rId2',
      'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
      'docProps/core.xml',
    ),
    rel('rId3', `${REL_NS}/extended-properties`, 'docProps/app.xml'),
  ])
  parts['docProps/core.xml'] =
    `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    `<dc:title>${escape(options.title ?? '')}</dc:title>` +
    `<dc:creator>${escape(options.creator ?? '')}</dc:creator></cp:coreProperties>`
  parts['docProps/app.xml'] =
    `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
    '<Application>Microsoft Visio</Application></Properties>'
  parts['visio/document.xml'] =
    `${XML}<VisioDocument xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
    DOCUMENT_SETTINGS +
    '<Colors><ColorEntry IX="0" RGB="#000000"/><ColorEntry IX="1" RGB="#FFFFFF"/></Colors>' +
    `<StyleSheets>${NO_STYLE}</StyleSheets>` +
    '</VisioDocument>'
  parts['visio/_rels/document.xml.rels'] = rels([
    rel('rId1', `${VISIO_REL}/pages`, 'pages/pages.xml'),
  ])
  parts['visio/pages/pages.xml'] =
    `${XML}<Pages xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">${sheets.join('')}</Pages>`
  parts['visio/pages/_rels/pages.xml.rels'] = rels(
    drawn.map((_, index) => rel(`rId${index + 1}`, `${VISIO_REL}/page`, `page${index + 1}.xml`)),
  )

  const zip = new JSZip()
  // a fixed date keeps the same drawing the same bytes; implied folder entries would carry today's
  const date = new Date(Date.UTC(1980, 0, 1))
  for (const [name, content] of Object.entries(parts))
    zip.file(name, content, { date, createFolders: false })
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
