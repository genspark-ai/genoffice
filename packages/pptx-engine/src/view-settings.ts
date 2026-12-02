/**
 * Grid and guides, where PowerPoint keeps them: the drawing guides in
 * presentation.xml's `p15:sldGuideLst` extension and, in step with it, in the
 * `p:guideLst` of viewProps' slide view; Snap to Grid on the slide view's
 * `p:cSldViewPr`; the grid spacing in viewProps' `p:gridSpacing`. Whether the
 * guides are shown is not the file's to say: PowerPoint keeps that per app.
 */
import type { OpenedPptx } from './index'
import { addContentTypeOverride, appendRelationship } from './part-registry'
import { resolveTarget } from './zip'

/** master units: guide positions are eighths of a point */
const EMU_PER_GUIDE_UNIT = 1587.5
const PRES_PATH = 'ppt/presentation.xml'
const VIEW_PROPS_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps'
const VIEW_PROPS_CT = 'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml'
const GUIDE_EXT_URI = '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}'
const NS_P15 = 'http://schemas.microsoft.com/office/powerpoint/2012/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
/** a twelfth of an inch, the spacing of a new presentation */
export const DEFAULT_GRID_SPACING = 76200

export interface DeckGuide {
  orient: 'horz' | 'vert'
  /** EMU from the slide's top (horz) or left (vert) edge */
  pos: number
  /** the guide's own child XML (its colour), kept as the file has it */
  inner?: string
  /** false for a guide the file does not mark as drawn by hand (the two centre lines) */
  userDrawn?: boolean
}

/** the colour PowerPoint gives a guide; it asks to repair a file whose guide has none */
const GUIDE_COLOUR = '<p15:clr><a:srgbClr val="A4A3A4"/></p15:clr>'

export interface ViewSettings {
  /** what a file written with the flag says; null when it has none, as PowerPoint's files do */
  showGuides: boolean | null
  snapToGrid: boolean
  /** EMU */
  gridSpacing: number
  /** null when the file lists no guides at all */
  guides: DeckGuide[] | null
}

const GUIDE_EXT = new RegExp(`<p:ext\\b[^>]*uri="${GUIDE_EXT_URI}"[^>]*>[\\s\\S]*?<\\/p:ext>`)
const SLIDE_VIEW = /<p:slideViewPr\b[^>]*>[\s\S]*?<\/p:slideViewPr>/
const C_SLD_VIEW_OPEN = /<p:cSldViewPr\b([^>]*?)(\/?)>/
const LEGACY_LIST = /<p:guideLst\b[^>]*?(?:\/>|>[\s\S]*?<\/p:guideLst>)/
const GRID_SPACING = /<p:gridSpacing\b[^>]*\/>/

function attr(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]
}

const isOn = (value: string | undefined, fallback: boolean): boolean =>
  value === undefined ? fallback : value === '1' || value === 'true'

function parseGuides(listXml: string, prefix: 'p15' | 'p'): DeckGuide[] {
  const out: DeckGuide[] = []
  const re = new RegExp(
    `<${prefix}:guide\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${prefix}:guide>)`,
    'g',
  )
  for (const m of listXml.matchAll(re)) {
    const tag = ` ${m[1] ?? ''}`
    const pos = Number(attr(tag, 'pos') ?? '0')
    out.push({
      orient: attr(tag, 'orient') === 'horz' ? 'horz' : 'vert',
      pos: (Number.isFinite(pos) ? pos : 0) * EMU_PER_GUIDE_UNIT,
      ...(m[2]?.trim() ? { inner: m[2] } : {}),
      ...(prefix === 'p15' && !isOn(attr(tag, 'userDrawn'), false) ? { userDrawn: false } : {}),
    })
  }
  return out
}

export function viewPropsPath(opened: OpenedPptx): string | null {
  for (const rel of opened.archive.readRels(PRES_PATH).values()) {
    if (rel.type === VIEW_PROPS_REL) return resolveTarget(PRES_PATH, rel.target)
  }
  return null
}

export function parseViewSettings(
  presentationXml: string | null | undefined,
  viewPropsXml: string | null | undefined,
): ViewSettings {
  const slideView = viewPropsXml ? (SLIDE_VIEW.exec(viewPropsXml)?.[0] ?? '') : ''
  const open = C_SLD_VIEW_OPEN.exec(slideView)
  const attrs = open ? ` ${open[1] ?? ''}` : ''
  const spacingTag = viewPropsXml ? GRID_SPACING.exec(viewPropsXml)?.[0] : undefined
  const spacing = Number(spacingTag ? attr(spacingTag, 'cx') : undefined)
  const ext = presentationXml ? GUIDE_EXT.exec(presentationXml)?.[0] : undefined
  const legacy = LEGACY_LIST.exec(slideView)?.[0]
  const legacyGuides = legacy ? parseGuides(legacy, 'p') : []
  return {
    showGuides:
      attr(attrs, 'showGuides') === undefined ? null : isOn(attr(attrs, 'showGuides'), false),
    // the schema default is on; a deck with no slide view at all was never set up for it
    snapToGrid: open ? isOn(attr(attrs, 'snapToGrid'), true) : false,
    gridSpacing: spacing > 0 ? spacing : DEFAULT_GRID_SPACING,
    guides: ext ? parseGuides(ext, 'p15') : legacyGuides.length ? legacyGuides : null,
  }
}

export function readViewSettings(opened: OpenedPptx): ViewSettings {
  const path = viewPropsPath(opened)
  return parseViewSettings(
    opened.archive.readText(PRES_PATH),
    path ? opened.archive.readText(path) : null,
  )
}

/** presentation.xml with the guide list replaced; the other extensions stay. */
export function writeGuidesXml(presentationXml: string, guides: readonly DeckGuide[]): string {
  const needsA = !/<p:presentation\b[^>]*\sxmlns:a=/.test(presentationXml)
  const items = guides
    .map((g, i) => {
      const head = `<p15:guide id="${i + 1}"${g.orient === 'horz' ? ' orient="horz"' : ''} pos="${Math.round(g.pos / EMU_PER_GUIDE_UNIT)}"${g.userDrawn === false ? '' : ' userDrawn="1"'}`
      return `${head}>${g.inner ?? GUIDE_COLOUR}</p15:guide>`
    })
    .join('')
  const list = `<p15:sldGuideLst xmlns:p15="${NS_P15}"${needsA ? ` xmlns:a="${NS_A}"` : ''}>${items}</p15:sldGuideLst>`
  const ext = `<p:ext uri="${GUIDE_EXT_URI}">${list}</p:ext>`
  if (GUIDE_EXT.test(presentationXml)) return presentationXml.replace(GUIDE_EXT, () => ext)
  if (presentationXml.includes('</p:extLst>')) {
    const at = presentationXml.lastIndexOf('</p:extLst>')
    return presentationXml.slice(0, at) + ext + presentationXml.slice(at)
  }
  if (/<p:extLst\/>/.test(presentationXml)) {
    return presentationXml.replace(/<p:extLst\/>/, () => `<p:extLst>${ext}</p:extLst>`)
  }
  return presentationXml.replace(
    '</p:presentation>',
    () => `<p:extLst>${ext}</p:extLst></p:presentation>`,
  )
}

const NEW_C_VIEW =
  '<p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale>' +
  '<p:origin x="0" y="0"/></p:cViewPr>'

const emptyViewProps = (): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  `<p:viewPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`

/** what follows the slide view inside `p:viewPr`, in schema order */
const SLIDE_VIEW_FOLLOWERS =
  /<p:(?:outlineViewPr|notesTextViewPr|sorterViewPr|notesViewPr|gridSpacing|extLst)\b|<\/p:viewPr>/
const GRID_SPACING_FOLLOWERS = /<p:extLst\b|<\/p:viewPr>/

function setFlag(attrs: string, name: string, on: boolean): string {
  const value = ` ${name}="${on ? '1' : '0'}"`
  const existing = new RegExp(`\\s${name}="[^"]*"`)
  return existing.test(attrs) ? attrs.replace(existing, value) : attrs.trimEnd() + value
}

/** viewProps XML with the slide view's flags and the grid spacing written in. */
export function writeViewPropsXml(
  viewPropsXml: string,
  patch: { snapToGrid?: boolean; gridSpacing?: number },
  /** the guides just written to presentation.xml: the slide view's own list says the same */
  guides?: readonly DeckGuide[],
): string {
  let xml = viewPropsXml.replace(
    /<p:viewPr\b([^>]*?)\/>/,
    (_all, rootAttrs: string) => `<p:viewPr${rootAttrs}></p:viewPr>`,
  )
  if (patch.snapToGrid !== undefined || guides) {
    const created = !SLIDE_VIEW.test(xml)
    if (created) {
      const view = `<p:slideViewPr><p:cSldViewPr>${NEW_C_VIEW}<p:guideLst/></p:cSldViewPr></p:slideViewPr>`
      const normal = /<p:normalViewPr\b[^>]*?(?:\/>|>[\s\S]*?<\/p:normalViewPr>)/.exec(xml)
      xml = normal
        ? xml.replace(normal[0], () => normal[0] + view)
        : xml.replace(SLIDE_VIEW_FOLLOWERS, (follower) => view + follower)
    }
    xml = xml.replace(SLIDE_VIEW, (slideView) => {
      let next = slideView.replace(C_SLD_VIEW_OPEN, (_all, attrs: string, slash: string) => {
        let out = attrs
        // a deck without a slide view reads as not snapping; the schema default would turn it on
        const snap = patch.snapToGrid ?? (created ? false : undefined)
        if (snap !== undefined) out = setFlag(out, 'snapToGrid', snap)
        return `<p:cSldViewPr${out}${slash}>`
      })
      if (guides) {
        const list = `<p:guideLst>${guides
          .map(
            (g) =>
              `<p:guide${g.orient === 'horz' ? ' orient="horz"' : ''} pos="${Math.round(g.pos / EMU_PER_GUIDE_UNIT)}"/>`,
          )
          .join('')}</p:guideLst>`
        next = LEGACY_LIST.test(next)
          ? next.replace(LEGACY_LIST, list)
          : next.replace(
              /<p:extLst\b[\s\S]*?<\/p:cSldViewPr>|<\/p:cSldViewPr>/,
              (rest) => list + rest,
            )
      }
      return next
    })
  }
  if (patch.gridSpacing !== undefined) {
    const size = Math.round(patch.gridSpacing)
    const tag = `<p:gridSpacing cx="${size}" cy="${size}"/>`
    xml = GRID_SPACING.test(xml)
      ? xml.replace(GRID_SPACING, tag)
      : xml.replace(GRID_SPACING_FOLLOWERS, (follower) => tag + follower)
  }
  return xml
}

function ensureViewProps(opened: OpenedPptx): string | null {
  const existing = viewPropsPath(opened)
  if (existing) return existing
  const { archive } = opened
  if (!archive.has(PRES_PATH)) return null
  const path = 'ppt/viewProps.xml'
  archive.entries.set(path, Buffer.from(emptyViewProps(), 'utf8'))
  addContentTypeOverride(archive, path, VIEW_PROPS_CT)
  appendRelationship(archive, PRES_PATH, VIEW_PROPS_REL, 'viewProps.xml')
  return path
}

const sameGuides = (a: readonly DeckGuide[] | null, b: readonly DeckGuide[]): boolean =>
  !!a &&
  a.length === b.length &&
  a.every(
    (g, i) =>
      g.orient === b[i]!.orient &&
      Math.round(g.pos / EMU_PER_GUIDE_UNIT) === Math.round(b[i]!.pos / EMU_PER_GUIDE_UNIT) &&
      (g.inner ?? '') === (b[i]!.inner ?? '') &&
      (g.userDrawn ?? true) === (b[i]!.userDrawn ?? true),
  )

/** Writes the given settings; false when the file already says exactly this. */
export function setViewSettings(
  opened: OpenedPptx,
  patch: Partial<Omit<ViewSettings, 'showGuides'>>,
): boolean {
  const now = readViewSettings(opened)
  const { archive } = opened
  let changed = false
  const guides = patch.guides
  const moveGuides = !!guides && !sameGuides(now.guides, guides)
  if (guides && moveGuides) {
    const pres = archive.readText(PRES_PATH)
    if (!pres) return false
    archive.entries.set(PRES_PATH, Buffer.from(writeGuidesXml(pres, guides), 'utf8'))
    changed = true
  }
  const props: { snapToGrid?: boolean; gridSpacing?: number } = {}
  if (patch.snapToGrid !== undefined && patch.snapToGrid !== now.snapToGrid) {
    props.snapToGrid = patch.snapToGrid
  }
  if (
    patch.gridSpacing !== undefined &&
    patch.gridSpacing > 0 &&
    Math.round(patch.gridSpacing) !== Math.round(now.gridSpacing)
  ) {
    props.gridSpacing = patch.gridSpacing
  }
  if (Object.keys(props).length > 0 || moveGuides) {
    const path = ensureViewProps(opened)
    const xml = path && archive.readText(path)
    if (path && xml) {
      const next = writeViewPropsXml(xml, props, moveGuides ? guides : undefined)
      if (next !== xml) {
        archive.entries.set(path, Buffer.from(next, 'utf8'))
        changed = true
      }
    }
  }
  return changed
}

export type GuidePartKind = 'master' | 'layout'

/** where a slide master and a slide layout keep their own guides, and the colour PowerPoint gives a new one */
const PART_GUIDES: Record<GuidePartKind, { uri: string; colour: string; root: string }> = {
  master: { uri: '{27BBF7A9-308A-43DC-89C8-2F10F3537804}', colour: 'F26B43', root: 'p:sldMaster' },
  layout: { uri: '{DCECCB84-F9BA-43D5-87BE-67443E8EF086}', colour: 'FBAE40', root: 'p:sldLayout' },
}
/** hex colours, no `#`: a slide's guides, and those of a master and a layout */
export const GUIDE_COLOURS = {
  slide: 'A4A3A4',
  master: PART_GUIDES.master.colour,
  layout: PART_GUIDES.layout.colour,
} as const

export const guidePartKind = (partPath: string): GuidePartKind | null =>
  /\/slideMasters\/[^/]+\.xml$/.test(partPath)
    ? 'master'
    : /\/slideLayouts\/[^/]+\.xml$/.test(partPath)
      ? 'layout'
      : null

const partGuideExt = (kind: GuidePartKind): RegExp =>
  new RegExp(`<p:ext\\b[^>]*uri="${PART_GUIDES[kind].uri}"[^>]*>[\\s\\S]*?<\\/p:ext>`)

export const guideColourXml = (hex: string): string =>
  `<p15:clr><a:srgbClr val="${hex.replace(/^#/, '').toUpperCase()}"/></p15:clr>`

/** the colour a guide's own XML names, when it is a plain sRGB one */
export const guideColour = (inner: string | undefined): string | null =>
  /<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/.exec(inner ?? '')?.[1]?.toUpperCase() ?? null

/** the guides a slide master or layout part carries; none when it has no list */
export function parsePartGuides(xml: string | null | undefined, kind: GuidePartKind): DeckGuide[] {
  const ext = xml ? partGuideExt(kind).exec(xml)?.[0] : undefined
  return ext ? parseGuides(ext, 'p15') : []
}

/**
 * The part's XML (or only what follows its shape tree) with its guide list
 * replaced. The list lives in the part's own `p:extLst`, the last child of the
 * root; its other extensions stay. An empty list takes the extension away.
 */
export function writePartGuidesXml(
  xml: string,
  kind: GuidePartKind,
  guides: readonly DeckGuide[],
): string {
  const { uri, colour, root } = PART_GUIDES[kind]
  const items = guides
    .map((g, i) => {
      const head = `<p15:guide id="${i + 1}"${g.orient === 'horz' ? ' orient="horz"' : ''} pos="${Math.round(g.pos / EMU_PER_GUIDE_UNIT)}"${g.userDrawn === false ? '' : ' userDrawn="1"'}`
      return `${head}>${g.inner ?? guideColourXml(colour)}</p15:guide>`
    })
    .join('')
  const ext = guides.length
    ? `<p:ext uri="${uri}"><p15:sldGuideLst xmlns:p15="${NS_P15}">${items}</p15:sldGuideLst></p:ext>`
    : ''
  const existing = partGuideExt(kind)
  if (existing.test(xml)) {
    const next = xml.replace(existing, () => ext)
    return ext
      ? next
      : next.replace(new RegExp(`<p:extLst>\\s*<\\/p:extLst>(\\s*<\\/${root}>)`), '$1')
  }
  if (!ext) return xml
  const ownList = new RegExp(`<\\/p:extLst>(\\s*<\\/${root}>\\s*)$`)
  if (ownList.test(xml))
    return xml.replace(ownList, (_all, tail: string) => `${ext}</p:extLst>${tail}`)
  const emptyList = new RegExp(`<p:extLst\\/>(\\s*<\\/${root}>\\s*)$`)
  if (emptyList.test(xml))
    return xml.replace(emptyList, (_all, tail: string) => `<p:extLst>${ext}</p:extLst>${tail}`)
  return xml.replace(
    new RegExp(`<\\/${root}>\\s*$`),
    (close) => `<p:extLst>${ext}</p:extLst>${close}`,
  )
}

/** a guide given without a colour is the same as one carrying the colour it would be written with */
export function samePartGuides(
  a: readonly DeckGuide[],
  b: readonly DeckGuide[],
  kind: GuidePartKind,
): boolean {
  const filled = (list: readonly DeckGuide[]) =>
    list.map((g) => ({ ...g, inner: g.inner ?? guideColourXml(PART_GUIDES[kind].colour) }))
  return sameGuides(filled(a), filled(b))
}
