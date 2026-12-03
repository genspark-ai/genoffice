/**
 * Real diagrams (SmartArt) in the package: the data, layout, quick style,
 * colours and cached drawing parts with their slide relationships and content
 * types, and the graphic frame that names them.
 */
import { clearFilledPlaceholders, dgmLayoutOf } from './dgm-foreign'
import { changedItemTexts, diagramParts, setForeignDiagramTexts } from './dgm-foreign-edit'
import { setDiagramNodeFormat } from './dgm-edit'
import { buildDgmLayoutXml } from './dgm-layouts'
import { buildDiagramDrawingXml } from './dgm-nodes'
import { isOwnDgmColors } from './dgm-palette'
import { completeDgmPresentation } from './dgm-foreign-pres'
import { readDgmPictures, syncDgmPictureRels, withDgmPictures } from './dgm-pictures'
import { dgmRecolorsPictures, recolorDgmPictures } from './dgm-recolor'
import {
  buildDgmColorsXml,
  buildDgmDataXml,
  buildDgmQuickStyleXml,
  dgmDrawingRelId,
  dgmNodeLabel,
  dgmPartId,
  patchDgmColorsXml,
  patchDgmDataText,
  readDgmItems,
  rewriteDgmDataXml,
  type DgmLayoutKey,
  type DgmTextPatch,
} from './dgm-model'
import {
  DGM_CONTENT_TYPES,
  DGM_NS,
  DGM_PART_KINDS,
  DGM_REL_TYPES,
  type DgmPartKind,
} from './dgm-parts'
import {
  appendRawElements,
  materializeSlide,
  patchedElementXml,
  slideMinorFace,
  syncDiagramFrames,
  type OpenedPptx,
} from './index'
import { deleteElement, nextCNvPrId } from './insert'
import { smartArtItemsFromParagraphs } from './smartart'
import { REAL_DIAGRAM_LAYOUTS, type SmartArtItem, type SmartArtNode } from './smartart-layout'
import type { EmuRect, PassthroughElement, Slide, SlideElement, TextElement } from './types'
import {
  creationIdXml,
  escapeXmlAttr,
  hasContentTypeOverride,
  maxRelationshipIdNumber,
} from './xml-utils'
import { relsPathFor, resolveTarget, type PackageArchive } from './zip'

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DIAGRAM_URI = DGM_NS
const EMPTY_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'

/** The diagram layout behind a layout of the shape-group builder, when it has one */
export const realDiagramLayout = (layout: string): DgmLayoutKey | null =>
  (REAL_DIAGRAM_LAYOUTS as Record<string, DgmLayoutKey | undefined>)[layout] ?? null

export interface NewDiagramOptions {
  layout: DgmLayoutKey
  /** One node per item, in order; nested items are shown under their node */
  items: SmartArtItem[]
  offset: EmuRect
}

const kindOfRelType = (type: string): DgmPartKind | null =>
  DGM_PART_KINDS.find((k) => DGM_REL_TYPES[k] === type) ?? null

/** The first number no part under ppt/diagrams/ uses yet */
function nextDiagramNumber(archive: PackageArchive): number {
  let max = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/diagrams\/[A-Za-z]+(\d+)\.xml$/.exec(path)
    if (m) max = Math.max(max, Number(m[1]))
  }
  return max + 1
}

function addOverride(archive: PackageArchive, partPath: string, contentType: string): void {
  const ct = archive.readText('[Content_Types].xml')
  if (!ct || hasContentTypeOverride(ct, partPath)) return
  const override = `<Override PartName="/${partPath}" ContentType="${contentType}"/>`
  archive.entries.set(
    '[Content_Types].xml',
    Buffer.from(
      ct.replace('</Types>', () => `${override}</Types>`),
      'utf8',
    ),
  )
}

/** Write the five parts of a new diagram beside the slide and relate them to it */
function addDiagramParts(
  archive: PackageArchive,
  slide: Slide,
  build: (drawingRelId: string) => Record<DgmPartKind, string>,
): Record<DgmPartKind, string> {
  const relsPath = relsPathFor(slide.path)
  const rels = archive.readText(relsPath) ?? EMPTY_RELS
  const first = maxRelationshipIdNumber(rels) + 1
  const rids = Object.fromEntries(
    DGM_PART_KINDS.map((kind, i) => [kind, `rId${first + i}`]),
  ) as Record<DgmPartKind, string>
  const parts = build(rids.drawing)
  const n = nextDiagramNumber(archive)
  let added = ''
  for (const kind of DGM_PART_KINDS) {
    const path = `ppt/diagrams/${kind}${n}.xml`
    archive.entries.set(path, Buffer.from(parts[kind], 'utf8'))
    addOverride(archive, path, DGM_CONTENT_TYPES[kind])
    added += `<Relationship Id="${rids[kind]}" Type="${DGM_REL_TYPES[kind]}" Target="../diagrams/${kind}${n}.xml"/>`
  }
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${added}</Relationships>`),
      'utf8',
    ),
  )
  return rids
}

function frameXml(id: number, rids: Record<DgmPartKind, string>, o: EmuRect): string {
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${escapeXmlAttr(`Diagram ${id}`)}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${Math.round(o.x)}" y="${Math.round(o.y)}"/><a:ext cx="${Math.round(o.cx)}" cy="${Math.round(o.cy)}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${DIAGRAM_URI}">` +
    `<dgm:relIds xmlns:dgm="${DGM_NS}" xmlns:r="${R_NS}" r:dm="${rids.data}" r:lo="${rids.layout}" r:qs="${rids.quickStyle}" r:cs="${rids.colors}"/>` +
    '</a:graphicData></a:graphic></p:graphicFrame>'
  )
}

function newDiagramFrame(opened: OpenedPptx, slide: Slide, opts: NewDiagramOptions): string {
  const rids = addDiagramParts(opened.archive, slide, (drawingRelId) => {
    const data = buildDgmDataXml(opts.items, { layout: opts.layout, drawingRelId })
    return {
      data,
      layout: buildDgmLayoutXml(opts.layout),
      quickStyle: buildDgmQuickStyleXml(),
      colors: buildDgmColorsXml(),
      drawing: buildDiagramDrawingXml(opts.layout, data, opts.offset.cx, opts.offset.cy, {
        face: slideMinorFace(opened.archive, slide.path),
      }),
    }
  })
  return frameXml(nextCNvPrId(slide), rids, opts.offset)
}

/** Insert a real diagram: its parts, then the graphic frame, appended and reparsed. */
export function addDiagram(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewDiagramOptions,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !opts.items.length || opts.offset.cx <= 0 || opts.offset.cy <= 0) return null
  const r = appendRawElements(opened, slideIndex, [newDiagramFrame(opened, slide, opts)])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

/** Convert to SmartArt as a real diagram */
export function convertTextToDiagram(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  layout: DgmLayoutKey,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  const idx = slide ? slide.elements.findIndex((e) => e.id === elementId) : -1
  const el = slide?.elements[idx]
  if (!slide || !el || (el.type !== 'text' && el.type !== 'shape') || !el.text) return null
  const items = smartArtItemsFromParagraphs(el.text.paragraphs)
  const { offset } = el.transform
  if (!items.length || offset.cx <= 0 || offset.cy <= 0) return null
  if (!deleteElement(opened, slide, el.id)) return null
  const xml = newDiagramFrame(opened, slide, { layout, items, offset })
  slide.elements.splice(idx, 0, {
    id: `rawnew_${idx}`,
    type: 'passthrough',
    kind: 'unknown',
    anchor: { spIndex: idx, originalXml: xml, range: [0, 0] },
    transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
  })
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const frame = fresh?.elements[idx]
  return fresh && frame?.type === 'passthrough' && frame.kind === 'smartart'
    ? { slide: fresh, elementId: frame.id }
    : null
}

interface DiagramPaths {
  data: string
  layout?: string
  quickStyle?: string
  colors?: string
  drawing?: string
}

/** The parts a diagram frame names through the slide's relationships */
export function diagramPaths(
  archive: PackageArchive,
  slide: Slide,
  frame: string,
): DiagramPaths | null {
  const rels = archive.readRels(slide.path)
  const target = (attr: string): string | undefined => {
    const rid = new RegExp(`\\br:${attr}="([^"]+)"`).exec(frame)?.[1]
    const rel = rid ? rels.get(rid) : undefined
    return rel ? resolveTarget(slide.path, rel.target) : undefined
  }
  const data = target('dm')
  if (!data) return null
  const dataXml = archive.readText(data)
  const drawingRel = dataXml ? rels.get(dgmDrawingRelId(dataXml) ?? '') : undefined
  const layout = target('lo')
  const quickStyle = target('qs')
  const colors = target('cs')
  return {
    data,
    ...(layout ? { layout } : {}),
    ...(quickStyle ? { quickStyle } : {}),
    ...(colors ? { colors } : {}),
    ...(drawingRel ? { drawing: resolveTarget(slide.path, drawingRel.target) } : {}),
  }
}

const isDiagramFrame = (el: SlideElement | undefined): el is PassthroughElement =>
  el?.type === 'passthrough' && el.kind === 'smartart'

/**
 * The diagram frame of one of this app's layouts, with its parts; null for anything else.
 * `foreign` when the layout part is another application's of the same name: it is laid
 * out as this app's, and its layout part is left as it is.
 */
export function ownDiagram(opened: OpenedPptx, slideIndex: number, elementId: string) {
  const slide = opened.deck.slides[slideIndex]
  const el = slide?.elements.find((e) => e.id === elementId)
  if (!slide || !isDiagramFrame(el)) return null
  const paths = diagramPaths(opened.archive, slide, patchedElementXml(el))
  const layoutXml = paths?.layout ? opened.archive.readText(paths.layout) : null
  // one this app keeps to its text is not laid out, whatever its layout
  const found = el.diagram?.textOnly ? null : dgmLayoutOf(layoutXml)
  const data = paths ? opened.archive.readText(paths.data) : null
  return paths && found && layoutXml != null && data != null
    ? { slide, el, paths, layout: found.layout, layoutXml, data, foreign: found.foreign }
    : null
}

/**
 * Whether an edit leaves another application's diagram with a picture a presentation that
 * still covers its items: that application drops the pictures of one that does not.
 */
export const keepsDgmPictures = (
  d: NonNullable<ReturnType<typeof ownDiagram>>,
  nextData: string,
): boolean =>
  !d.foreign ||
  !(/<a:blip\b/.test(nextData) || /<a:blip\b/.test(d.data)) ||
  completeDgmPresentation(nextData) != null

/**
 * An edit of a diagram's own parts is what brings a file of an older definition
 * up to the current one, whichever layout it is: the layout part then says what a
 * new diagram of that layout says, under the id the file has. A file that is only
 * read or resized keeps the definition it has. Then the drawing and the shapes
 * follow the parts.
 */
export function afterDiagramEdit(
  opened: OpenedPptx,
  d: NonNullable<ReturnType<typeof ownDiagram>>,
  /** the pictures the diagram is to have; those it had and has when left out */
  pictures?: ReadonlyMap<string, string>,
): void {
  // an edit writes the points again and a picture is on a presentation point: the pictures
  // the diagram had are laid on what the edit left, under the layout it has now. A diagram
  // under another application's definition keeps the presentation that definition made.
  const had = readDgmPictures(d.data)
  const now = opened.archive.readText(d.paths.data) ?? d.data
  const keep = pictures ?? new Map([...had, ...readDgmPictures(now)])
  if (!d.foreign && (had.size || keep.size)) {
    const next = withDgmPictures(now, d.layout, keep)
    if (next !== now) opened.archive.entries.set(d.paths.data, Buffer.from(next, 'utf8'))
    syncDgmPictureRels(opened.archive, d.paths.data, d.paths.drawing)
  }
  // under another application's definition the presentation is completed from what the
  // file's own points say, so that application keeps the pictures when it lays out again
  if (d.foreign && (/<a:blip\b/.test(now) || /<a:blip\b/.test(d.data))) {
    const whole = completeDgmPresentation(now)
    if (whole && whole !== now) opened.archive.entries.set(d.paths.data, Buffer.from(whole, 'utf8'))
    syncDgmPictureRels(opened.archive, d.paths.data, d.paths.drawing)
  }
  if (d.paths.layout && !d.foreign) {
    const current = buildDgmLayoutXml(d.layout, dgmPartId(d.layoutXml))
    if (opened.archive.readText(d.paths.layout) !== current)
      opened.archive.entries.set(d.paths.layout, Buffer.from(current, 'utf8'))
  }
  const data = opened.archive.readText(d.paths.data)
  const filled = data == null ? null : clearFilledPlaceholders(data)
  // pictures recoloured with the diagram follow the colours and the places it has now
  const colored =
    filled != null && dgmRecolorsPictures(filled)
      ? recolorDgmPictures(
          filled,
          d.paths.colors ? opened.archive.readText(d.paths.colors) : null,
          true,
        )
      : filled
  if (colored != null && colored !== data)
    opened.archive.entries.set(d.paths.data, Buffer.from(colored, 'utf8'))
  // an edited diagram is laid out by this app from then on, whoever made it
  if (d.el.diagram?.cached) {
    const { cached: _cached, ...live } = d.el.diagram
    d.el.diagram = { ...live, drawn: '' }
  }
  d.slide.structureDirty = true
  syncDiagramFrames(opened)
}

/**
 * Replace the items of a diagram in one of this app's layouts. The points of the
 * items that stay are kept as they are, formatting included; the element keeps
 * its id. Null when it is not such a diagram or already has these items.
 */
export function setDiagramItems(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  items: readonly SmartArtItem[],
): { slide: Slide; elementId: string } | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  if (!d) {
    // a layout this app does not lay out takes other text for the items it has
    const other = items.length ? diagramParts(opened, slideIndex, elementId) : null
    const texts = other ? changedItemTexts(other.data, items) : null
    return other && texts?.size && setForeignDiagramTexts(opened, other, texts)
      ? { slide: other.slide, elementId: other.el.id }
      : null
  }
  if (!items.length) return null
  const same = (a: readonly SmartArtItem[], b: readonly SmartArtNode[]): boolean =>
    a.length === b.length &&
    a.every((item, i) => {
      const node = typeof item === 'string' ? { text: item } : item
      return node.text === b[i]!.text && same(node.children ?? [], b[i]!.children ?? [])
    })
  if (same(items, readDgmItems(d.data))) return null
  const drawingRelId = d.paths.drawing ? dgmDrawingRelId(d.data) : undefined
  const partId = (path: string | undefined): string | undefined =>
    dgmPartId(path ? opened.archive.readText(path) : null)
  const ids = {
    layout: dgmPartId(d.layoutXml),
    quickStyle: partId(d.paths.quickStyle),
    colors: partId(d.paths.colors),
  }
  const data =
    rewriteDgmDataXml(d.data, items) ??
    buildDgmDataXml(items, { layout: d.layout, ids, ...(drawingRelId ? { drawingRelId } : {}) })
  if (!keepsDgmPictures(d, data)) return null
  opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/** What a diagram's steps show now, as resolved for drawing: what a pick is measured against */
export interface DiagramLook {
  fill?: string
  line?: { color?: string; widthEmu: number; dash: string }
  text: {
    bold: boolean
    italic: boolean
    underline: boolean
    color?: string
    fontFamily?: string
    fontSizePt?: number
  }
}

const solidColor = (fill: { type: string; color?: string } | undefined): string | undefined =>
  fill?.type === 'solid' ? fill.color : undefined

const NODE_PRESET: Record<DgmLayoutKey, string> = {
  basicProcess: 'roundRect',
  verticalBulletList: 'roundRect',
  basicCycle: 'ellipse',
  basicMatrix: 'roundRect',
  basicVenn: 'ellipse',
  basicPyramid: 'trapezoid',
  verticalBlockList: 'roundRect',
  horizontalBulletList: 'rect',
  chevronList: 'chevron',
  verticalChevronList: 'chevron',
  continuousBlockProcess: 'roundRect',
  pyramidList: 'roundRect',
  basicTimeline: 'ellipse',
  targetList: 'pie',
  basicTarget: 'ellipse',
  hierarchyList: 'roundRect',
  organizationChart: 'rect',
  radialList: 'ellipse',
  verticalPictureAccentList: 'homePlate',
  continuousPictureList: 'roundRect',
  bendingPictureAccentList: 'rect',
}

export function diagramLook(el: PassthroughElement): DiagramLook {
  const shapes = (el.previewShapes ?? []) as TextElement[]
  const node = NODE_PRESET[el.diagram?.layout ?? 'basicProcess']
  const step = shapes.find((s) => s.presetGeometry === node)
  const run = shapes
    .flatMap((s) => s.text?.paragraphs ?? [])
    .flatMap((p) => p.runs)
    .find((r) => r.text.trim())
  // an outline whose theme colour does not resolve is not on the shape: its weight is still the drawing's
  const drawnWidth = Number(/<a:ln w="(\d+)"/.exec(el.diagram?.drawn ?? '')?.[1])
  return {
    ...(solidColor(step?.fill) ? { fill: solidColor(step?.fill) } : {}),
    ...(step?.stroke
      ? {
          line: {
            ...(solidColor(step.stroke.fill) ? { color: solidColor(step.stroke.fill) } : {}),
            widthEmu: step.stroke.width,
            dash: step.stroke.dash ?? 'solid',
          },
        }
      : drawnWidth
        ? { line: { widthEmu: drawnWidth, dash: 'solid' } }
        : {}),
    text: {
      bold: !!run?.bold,
      italic: !!run?.italic,
      underline: !!run?.underline,
      ...(run?.color ? { color: run.color } : {}),
      ...(run?.fontFamily ? { fontFamily: run.fontFamily } : {}),
      ...(run?.fontSize ? { fontSizePt: run.fontSize } : {}),
    },
  }
}

/** #RRGGBB, with or without the hash or an opaque alpha, in either case */
export const sameColor = (a: string | undefined, b: string | undefined): boolean => {
  const norm = (c: string | undefined) => c?.replace(/^#/, '').slice(0, 6).toUpperCase()
  return a != null && b != null && norm(a) === norm(b)
}

/** A format pick on a whole diagram: what its parts can say of every step at once */
export interface DiagramFormatPatch {
  /** #RRGGBB fill of the steps */
  fill?: string
  /** #RRGGBB outline of the steps */
  lineColor?: string
  text?: DgmTextPatch
}

/**
 * Lay a format pick on a diagram in one of this app's layouts: the fill and the
 * outline colour of its steps go to its colours part, the text formatting to the
 * runs of its node points. False when it is not such a diagram or nothing changed.
 */
export function setDiagramFormat(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: DiagramFormatPatch,
): boolean {
  const d = ownDiagram(opened, slideIndex, elementId)
  if (!d) return false
  const { archive } = opened
  // Only what the pick changes is written: a value the steps already show, a theme colour
  // by its resolved value for one, stays as the file has it.
  const look = diagramLook(d.el)
  const fill = patch.fill && !sameColor(patch.fill, look.fill) ? patch.fill : undefined
  const line =
    patch.lineColor && !sameColor(patch.lineColor, look.line?.color) ? patch.lineColor : undefined
  const t = patch.text ?? {}
  const text: DgmTextPatch = {
    ...(t.bold !== undefined && t.bold !== look.text.bold ? { bold: t.bold } : {}),
    ...(t.italic !== undefined && t.italic !== look.text.italic ? { italic: t.italic } : {}),
    ...(t.underline !== undefined && t.underline !== look.text.underline
      ? { underline: t.underline }
      : {}),
    ...(t.color && !sameColor(t.color, look.text.color) ? { color: t.color } : {}),
    ...(t.fontFamily && t.fontFamily !== look.text.fontFamily ? { fontFamily: t.fontFamily } : {}),
  }
  let changed = false
  const colorsXml = d.paths.colors ? archive.readText(d.paths.colors) : null
  if ((fill || line) && colorsXml != null && !isOwnDgmColors(colorsXml)) {
    // another application's colours part stays whole, for Reset Graphic to come back to:
    // the pick goes to each node's own point
    const paths: number[][] = []
    const walk = (nodes: readonly SmartArtNode[], prefix: number[]): void =>
      nodes.forEach((n, i) => {
        paths.push([...prefix, i])
        walk(n.children ?? [], [...prefix, i])
      })
    walk(readDgmItems(d.data), [])
    const shape = { ...(fill ? { fill } : {}), ...(line ? { lineColor: line } : {}) }
    for (const path of paths)
      if (setDiagramNodeFormat(opened, slideIndex, elementId, path, shape)) changed = true
  } else if (d.paths.colors && colorsXml != null && (fill || line)) {
    const next = patchDgmColorsXml(
      colorsXml,
      { ...(fill ? { fill } : {}), ...(line ? { line } : {}) },
      dgmNodeLabel(d.layout),
    )
    if (next != null && next !== colorsXml) {
      archive.entries.set(d.paths.colors, Buffer.from(next, 'utf8'))
      changed = true
    }
  }
  if (Object.keys(text).length) {
    const data = archive.readText(d.paths.data) ?? d.data
    const next = patchDgmDataText(data, text)
    if (next !== data) {
      archive.entries.set(d.paths.data, Buffer.from(next, 'utf8'))
      changed = true
    }
  }
  if (changed) afterDiagramEdit(opened, d)
  return changed
}

/** A free path beside `path`, its trailing number replaced */
function freePathLike(archive: PackageArchive, path: string, n: number): string {
  const dot = path.lastIndexOf('.')
  const stem = path.slice(0, dot).replace(/\d+$/, '')
  let next = n
  while (archive.entries.has(`${stem}${next}${path.slice(dot)}`)) next++
  return `${stem}${next}${path.slice(dot)}`
}

function contentTypeOf(archive: PackageArchive, path: string): string | undefined {
  const ct = archive.readText('[Content_Types].xml') ?? ''
  for (const m of ct.matchAll(/<Override\b[^>]*>/g)) {
    if (/\bPartName\s*=\s*(["'])(.*?)\1/.exec(m[0])?.[2] !== `/${path}`) continue
    return /\bContentType\s*=\s*(["'])(.*?)\1/.exec(m[0])?.[2]
  }
  return undefined
}

/**
 * A copy of a diagram part under a free name, with the relationships of its own
 * and its content type: two frames never edit one part.
 */
export function cloneDiagramPart(
  archive: PackageArchive,
  path: string,
  kind: DgmPartKind,
  n: number,
): string | null {
  const bytes = archive.entries.get(path)
  if (!bytes) return null
  const copy = freePathLike(archive, path, n)
  archive.entries.set(copy, bytes)
  const ownRels = archive.entries.get(relsPathFor(path))
  if (ownRels) archive.entries.set(relsPathFor(copy), ownRels)
  addOverride(archive, copy, contentTypeOf(archive, path) ?? DGM_CONTENT_TYPES[kind])
  return copy
}

export const relTarget = (slidePath: string, partPath: string): string => {
  const from = slidePath.split('/').slice(0, -1)
  const to = partPath.split('/')
  let shared = 0
  while (shared < from.length && shared < to.length - 1 && from[shared] === to[shared]) shared++
  return [...from.slice(shared).map(() => '..'), ...to.slice(shared)].join('/')
}

/** Diagram parts of its own for a slide copied with its relationships; the ids stay, so the frames still hold */
export function cloneSlideDiagramParts(archive: PackageArchive, slidePath: string): void {
  const relsPath = relsPathFor(slidePath)
  let relsXml = archive.readText(relsPath)
  if (!relsXml) return
  const numbers = new Map<string, number>()
  let next = nextDiagramNumber(archive)
  for (const rel of archive.readRels(slidePath).values()) {
    const kind = kindOfRelType(rel.type)
    if (!kind || rel.targetMode === 'External') continue
    const source = resolveTarget(slidePath, rel.target)
    const sourceNumber = /(\d+)\.[^.]*$/.exec(source)?.[1] ?? ''
    const n = numbers.get(sourceNumber) ?? next++
    numbers.set(sourceNumber, n)
    const copy = cloneDiagramPart(archive, source, kind, n)
    if (!copy) continue
    const tag: string | undefined = new RegExp(
      `<Relationship\\b[^>]*\\bId\\s*=\\s*(["'])${rel.id}\\1[^>]*>`,
    ).exec(relsXml)?.[0]
    if (!tag) continue
    const retargeted = tag.replace(
      /\bTarget\s*=\s*(["'])(.*?)\1/,
      () => `Target="${escapeXmlAttr(relTarget(slidePath, copy))}"`,
    )
    relsXml = relsXml.replace(tag, () => retargeted)
  }
  archive.entries.set(relsPath, Buffer.from(relsXml, 'utf8'))
}
