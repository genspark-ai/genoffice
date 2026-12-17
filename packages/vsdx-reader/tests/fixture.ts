import JSZip from 'jszip'

const MAIN_NS = 'http://schemas.microsoft.com/office/visio/2012/main'
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const VISIO_REL = 'http://schemas.microsoft.com/visio/2010/relationships'
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

type Cells = Record<string, string | number>

export function cells(values: Cells = {}): string {
  return Object.entries(values)
    .map(([name, value]) => `<Cell N="${name}" V="${value}"/>`)
    .join('')
}

export function geometry(
  rows: [type: string, values: Cells][],
  options: { ix?: number; cells?: Cells } = {},
): string {
  const body = rows
    .map(([type, values], i) => `<Row T="${type}" IX="${i + 1}">${cells(values)}</Row>`)
    .join('')
  return `<Section N="Geometry" IX="${options.ix ?? 0}">${cells(options.cells)}${body}</Section>`
}

export function rectangle(width: number, height: number): string {
  return geometry([
    ['MoveTo', { X: 0, Y: 0 }],
    ['LineTo', { X: width, Y: 0 }],
    ['LineTo', { X: width, Y: height }],
    ['LineTo', { X: 0, Y: height }],
    ['LineTo', { X: 0, Y: 0 }],
  ])
}

export interface ShapeSpec {
  id: number | string
  type?: string
  attrs?: Record<string, string | number>
  cells?: Cells
  body?: string
  text?: string
  children?: string[]
}

export function shape(spec: ShapeSpec): string {
  const attrs = Object.entries({ ID: spec.id, Type: spec.type ?? 'Shape', ...spec.attrs })
    .map(([name, value]) => ` ${name}="${value}"`)
    .join('')
  const text = spec.text === undefined ? '' : `<Text>${spec.text}</Text>`
  const children = spec.children ? `<Shapes>${spec.children.join('')}</Shapes>` : ''
  const { Width: width, Height: height } = spec.cells ?? {}
  const centred: Cells =
    typeof width === 'number' && typeof height === 'number'
      ? { LocPinX: width / 2, LocPinY: height / 2 }
      : {}
  return `<Shape${attrs}>${cells({ ...centred, ...spec.cells })}${spec.body ?? ''}${text}${children}</Shape>`
}

export function box(
  id: number,
  pinX: number,
  pinY: number,
  width = 2,
  height = 1,
  extra: Partial<ShapeSpec> = {},
): string {
  return shape({
    id,
    ...extra,
    cells: { PinX: pinX, PinY: pinY, Width: width, Height: height, ...extra.cells },
    body: extra.body ?? rectangle(width, height),
  })
}

export function connect(from: number, cell: 'BeginX' | 'EndX', to: number): string {
  return `<Connect FromSheet="${from}" FromCell="${cell}" FromPart="${cell === 'BeginX' ? 9 : 12}" ToSheet="${to}" ToCell="PinX" ToPart="3"/>`
}

export interface PageSpec {
  id?: number
  name?: string
  cells?: Cells
  sheetBody?: string
  shapes?: string[]
  connects?: string[]
  background?: boolean
  backPage?: number
  rels?: string[]
  contents?: string
}

export interface MasterSpec {
  id: number
  nameU: string
  shapes: string[]
  rels?: string[]
}

export interface DrawingSpec {
  pages?: PageSpec[]
  masters?: MasterSpec[]
  styleSheets?: string
  colors?: string
  theme?: string
  media?: Record<string, Uint8Array>
  omit?: string[]
  replace?: Record<string, string | Uint8Array>
}

export function rel(id: string, type: string, target: string, external = false): string {
  return `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`
}

export const imageRel = (id: string, target: string, external = false): string =>
  rel(id, `${REL_NS}/image`, target, external)

const rels = (items: string[]): string =>
  `${XML}<Relationships xmlns="${PKG_REL_NS}">${items.join('')}</Relationships>`

export const DEFAULT_STYLES =
  '<StyleSheet ID="0" NameU="No Style" Name="No Style">' +
  cells({
    LineWeight: 0.01041666666666667,
    LineColor: 0,
    LinePattern: 1,
    FillForegnd: 1,
    FillPattern: 1,
  }) +
  `<Section N="Character"><Row IX="0">${cells({ Color: 0, Style: 0, Size: 0.1666666666666667 })}</Row></Section>` +
  `<Section N="Paragraph"><Row IX="0">${cells({ HorzAlign: 1 })}</Row></Section>` +
  '</StyleSheet>'

export function buildParts(spec: DrawingSpec): Record<string, string | Uint8Array> {
  const pages = spec.pages ?? [{}]
  const masters = spec.masters ?? []
  const parts: Record<string, string | Uint8Array> = {}

  parts['[Content_Types].xml'] =
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>' +
    '<Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/>' +
    pages
      .map(
        (_, i) =>
          `<Override PartName="/visio/pages/page${i + 1}.xml" ContentType="application/vnd.ms-visio.page+xml"/>`,
      )
      .join('') +
    (masters.length > 0
      ? '<Override PartName="/visio/masters/masters.xml" ContentType="application/vnd.ms-visio.masters+xml"/>'
      : '') +
    masters
      .map(
        (_, i) =>
          `<Override PartName="/visio/masters/master${i + 1}.xml" ContentType="application/vnd.ms-visio.master+xml"/>`,
      )
      .join('') +
    (spec.theme
      ? '<Override PartName="/visio/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
      : '') +
    '</Types>'

  parts['_rels/.rels'] = rels([rel('rId1', `${VISIO_REL}/document`, 'visio/document.xml')])

  parts['visio/document.xml'] =
    `${XML}<VisioDocument xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
    (spec.colors ? `<Colors>${spec.colors}</Colors>` : '') +
    `<StyleSheets>${spec.styleSheets ?? DEFAULT_STYLES}</StyleSheets>` +
    '</VisioDocument>'

  parts['visio/_rels/document.xml.rels'] = rels([
    rel('rId1', `${VISIO_REL}/pages`, 'pages/pages.xml'),
    ...(masters.length > 0 ? [rel('rId2', `${VISIO_REL}/masters`, 'masters/masters.xml')] : []),
    ...(spec.theme ? [rel('rId3', `${REL_NS}/theme`, 'theme/theme1.xml')] : []),
  ])

  if (spec.theme) parts['visio/theme/theme1.xml'] = spec.theme

  parts['visio/pages/pages.xml'] =
    `${XML}<Pages xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
    pages
      .map((page, i) => {
        const name = page.name ?? `Page-${i + 1}`
        const attrs =
          `ID="${page.id ?? i}" NameU="${name}" Name="${name}"` +
          (page.background ? ' Background="1"' : '') +
          (page.backPage === undefined ? '' : ` BackPage="${page.backPage}"`)
        const sheet = cells({ PageWidth: 8.5, PageHeight: 11, ...page.cells })
        return (
          `<Page ${attrs}><PageSheet LineStyle="0" FillStyle="0" TextStyle="0">` +
          `${sheet}${page.sheetBody ?? ''}</PageSheet><Rel r:id="rId${i + 1}"/></Page>`
        )
      })
      .join('') +
    '</Pages>'

  parts['visio/pages/_rels/pages.xml.rels'] = rels(
    pages.map((_, i) => rel(`rId${i + 1}`, `${VISIO_REL}/page`, `page${i + 1}.xml`)),
  )

  pages.forEach((page, i) => {
    parts[`visio/pages/page${i + 1}.xml`] =
      page.contents ??
      `${XML}<PageContents xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
        `<Shapes>${(page.shapes ?? []).join('')}</Shapes>` +
        (page.connects ? `<Connects>${page.connects.join('')}</Connects>` : '') +
        '</PageContents>'
    parts[`visio/pages/_rels/page${i + 1}.xml.rels`] = rels([
      ...masters.map((_, m) =>
        rel(`rIdM${m + 1}`, `${VISIO_REL}/master`, `../masters/master${m + 1}.xml`),
      ),
      ...(page.rels ?? []),
    ])
  })

  if (masters.length > 0) {
    parts['visio/masters/masters.xml'] =
      `${XML}<Masters xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
      masters
        .map(
          (master, i) =>
            `<Master ID="${master.id}" NameU="${master.nameU}" Name="${master.nameU}">` +
            `<PageSheet LineStyle="0" FillStyle="0" TextStyle="0"/><Rel r:id="rId${i + 1}"/></Master>`,
        )
        .join('') +
      '</Masters>'
    parts['visio/masters/_rels/masters.xml.rels'] = rels(
      masters.map((_, i) => rel(`rId${i + 1}`, `${VISIO_REL}/master`, `master${i + 1}.xml`)),
    )
    masters.forEach((master, i) => {
      parts[`visio/masters/master${i + 1}.xml`] =
        `${XML}<MasterContents xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xml:space="preserve">` +
        `<Shapes>${master.shapes.join('')}</Shapes></MasterContents>`
      if (master.rels) {
        parts[`visio/masters/_rels/master${i + 1}.xml.rels`] = rels(master.rels)
      }
    })
  }

  for (const [name, bytes] of Object.entries(spec.media ?? {})) {
    parts[`visio/media/${name}`] = bytes
  }
  for (const name of spec.omit ?? []) delete parts[name]
  Object.assign(parts, spec.replace)
  return parts
}

export async function zipParts(parts: Record<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new JSZip()
  for (const [name, content] of Object.entries(parts)) zip.file(name, content)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

export function buildVsdx(spec: DrawingSpec = {}): Promise<Uint8Array> {
  return zipParts(buildParts(spec))
}

export const PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0xf8, 0xcf, 0xc0, 0xf0,
  0x1f, 0x00, 0x05, 0x00, 0x01, 0xff, 0x56, 0xc7, 0x2f, 0x0d, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
  0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
])

export const THEME =
  `${XML}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">` +
  '<a:themeElements><a:clrScheme name="Office">' +
  '<a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>' +
  '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
  '<a:accent1><a:srgbClr val="5B9BD5"/></a:accent1>' +
  '</a:clrScheme></a:themeElements></a:theme>'
