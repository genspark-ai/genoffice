/**
 * Edits of a diagram another application made, in the package: text alone for a layout
 * this app has no geometry for, shown in the file's own cached drawing, and that drawing
 * taken to the slide when the diagram is converted to shapes.
 */
import { dgmRightToLeft, mirrorDgmDrawing, setDgmRightToLeft } from './dgm-direction'
import { hasUndrawnLook, patchDgmDrawingText, setDgmNodeTexts } from './dgm-foreign'
import { readDgmDataTree, readDgmItems, type DgmDataNode } from './dgm-model'
import { diagramPaths, relTarget } from './dgm-write'
import {
  parseSlideFromArchive,
  partMediaRels,
  patchedElementXml,
  slideThemeContext,
  type OpenedPptx,
} from './index'
import { cachedDiagramShapes } from './parse'
import type { SmartArtItem, SmartArtNode } from './smartart-layout'
import type { PassthroughElement, Slide } from './types'
import { escapeXmlAttr, maxRelationshipIdNumber } from './xml-utils'
import { relsPathFor, resolveTarget, type PackageArchive } from './zip'

export interface DiagramParts {
  slide: Slide
  el: PassthroughElement
  paths: NonNullable<ReturnType<typeof diagramPaths>>
  data: string
}

/** Any diagram this app reads the items of, whatever its layout, with its parts */
export function diagramParts(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): DiagramParts | null {
  const slide = opened.deck.slides[slideIndex]
  const el = slide?.elements.find((e) => e.id === elementId)
  if (!slide || el?.type !== 'passthrough' || el.kind !== 'smartart' || !el.diagram) return null
  const paths = diagramPaths(opened.archive, slide, patchedElementXml(el))
  const data = paths ? opened.archive.readText(paths.data) : null
  return paths && data != null ? { slide, el, paths, data } : null
}

/** The shapes of the cached drawing as the slide's own reading gives them, for the frame of these parts */
function cachedPreview(opened: OpenedPptx, d: DiagramParts, drawingXml: string) {
  const { archive } = opened
  const dm = /\br:dm="([^"]+)"/.exec(patchedElementXml(d.el))?.[1]
  const reread = parseSlideFromArchive(archive, d.slide.path)?.elements.find(
    (e) =>
      e.type === 'passthrough' &&
      e.kind === 'smartart' &&
      dm != null &&
      new RegExp(`\\br:dm="${dm}"`).test(e.anchor.originalXml),
  )
  if (reread?.type === 'passthrough' && reread.previewShapes?.length) return reread.previewShapes
  // a frame the archive's slide does not have yet: the drawing against the slide's theme
  const colors = d.paths.colors ? (archive.readText(d.paths.colors) ?? undefined) : undefined
  return cachedDiagramShapes(
    drawingXml,
    archive.readText(d.paths.data) ?? undefined,
    colors,
    slideThemeContext(archive, d.slide.path, archive.readText(d.slide.path) ?? ''),
    d.paths.drawing ? partMediaRels(archive, d.paths.drawing) : undefined,
    d.paths.layout ? (archive.readText(d.paths.layout) ?? undefined) : undefined,
  )
}

/**
 * How other text for some items reaches the picture of a diagram:
 * - `patch`: into the file's own cached drawing, which stays as it is. For a diagram this
 *   app keeps to its text, and for one in a layout it has while the file's drawing shows a
 *   look this app's layouts do not draw (a gradient, an effect, shapes placed by hand, a
 *   quick style that is not flat).
 * - `relay`: the diagram is laid out again by this app. For a plain diagram in a layout it
 *   has, and, deliberately, for one with such a look whose drawing has no paragraph that
 *   can be told to be the item's: the text must show, the data part keeps the look, and
 *   the application that made the diagram draws it again from there.
 * - `none`: nowhere. A diagram kept to its text whose drawing cannot show the change.
 */
export function diagramTextEditMode(
  opened: OpenedPptx,
  d: DiagramParts,
  texts: ReadonlyMap<string, string>,
): 'patch' | 'relay' | 'none' {
  const info = d.el.diagram
  const inPlace = info?.textOnly || (info?.cached && !!info.layout && hasUndrawnLook(d.data))
  if (!inPlace) return 'relay'
  const drawing = d.paths.drawing ? opened.archive.readText(d.paths.drawing) : null
  const after = setDgmNodeTexts(d.data, texts)
  const fits =
    drawing != null && after != null && !patchDgmDrawingText(drawing, d.data, after).stale.length
  return fits ? 'patch' : info?.textOnly ? 'none' : 'relay'
}

/**
 * Other text in items of a diagram whose layout this app does not lay out: the data part
 * says it, and the cached drawing shows it in the shapes it has, where they are. Null, and
 * nothing changed, when the drawing has no place it can be told to go.
 */
export function setForeignDiagramTexts(
  opened: OpenedPptx,
  d: DiagramParts,
  texts: ReadonlyMap<string, string>,
): boolean {
  const { archive } = opened
  const drawing = d.paths.drawing ? archive.readText(d.paths.drawing) : null
  const after = setDgmNodeTexts(d.data, texts)
  if (!d.paths.drawing || drawing == null || after == null || after === d.data) return false
  const patched = patchDgmDrawingText(drawing, d.data, after)
  if (patched.stale.length) return false
  archive.entries.set(d.paths.data, Buffer.from(after, 'utf8'))
  archive.entries.set(d.paths.drawing, Buffer.from(patched.xml, 'utf8'))
  const shapes = cachedPreview(opened, d, patched.xml)
  if (shapes.length) d.el.previewShapes = shapes
  d.el.diagram = { ...d.el.diagram!, items: readDgmItems(after), drawn: patched.xml }
  d.slide.structureDirty = true
  return true
}

/**
 * Right to Left for a diagram this app keeps to its text: the data part says the direction
 * as PowerPoint writes it. This app cannot lay the diagram out again, so where the file's
 * definition sets its nodes by the direction the cached drawing becomes its mirror image,
 * and where it does not the drawing stays, as in PowerPoint. False when nothing changes.
 */
export function setForeignDiagramRightToLeft(
  opened: OpenedPptx,
  d: DiagramParts,
  rtl: boolean,
): boolean {
  const { archive } = opened
  const layoutXml = d.paths.layout ? archive.readText(d.paths.layout) : null
  const data = layoutXml == null ? null : setDgmRightToLeft(d.data, layoutXml, rtl)
  if (data == null) return false
  archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  const { rtl: _was, ...info } = d.el.diagram!
  d.el.diagram = { ...info, ...(dgmRightToLeft(data) ? { rtl: true as const } : {}) }
  const drawing = d.paths.drawing ? archive.readText(d.paths.drawing) : null
  if (d.paths.drawing && drawing != null && layoutXml!.includes('func="var" arg="dir"')) {
    const turned = mirrorDgmDrawing(drawing, d.el.transform.offset.cx)
    archive.entries.set(d.paths.drawing, Buffer.from(turned, 'utf8'))
    const shapes = cachedPreview(opened, d, turned)
    if (shapes.length) d.el.previewShapes = shapes
    d.el.diagram.drawn = turned
  }
  d.slide.structureDirty = true
  return true
}

const sameShape = (a: readonly SmartArtNode[], b: readonly DgmDataNode[]): boolean =>
  a.length === b.length && a.every((n, i) => sameShape(n.children ?? [], b[i]!.children ?? []))

/** The texts that differ between new items and the tree they are for; null when the trees differ in shape */
export function changedItemTexts(
  dataXml: string,
  items: readonly SmartArtItem[],
): Map<string, string> | null {
  const toNode = (item: SmartArtItem): SmartArtNode =>
    typeof item === 'string' ? { text: item } : item
  const strip = (list: readonly SmartArtItem[]): SmartArtNode[] =>
    list.map(toNode).map((n) => ({ text: n.text, children: strip(n.children ?? []) }))
  const next = strip(items)
  const tree = readDgmDataTree(dataXml)
  if (!sameShape(next, tree)) return null
  const out = new Map<string, string>()
  const walk = (a: readonly SmartArtNode[], b: readonly DgmDataNode[]): void =>
    a.forEach((n, i) => {
      if (n.text !== b[i]!.text) out.set(b[i]!.modelId, n.text)
      walk(n.children ?? [], b[i]!.children ?? [])
    })
  walk(next, tree)
  return out
}

/**
 * A cached drawing's XML for the slide: the pictures its shapes are filled with are related
 * to the drawing part, so each gets a relationship of the slide's and the shape names that.
 */
export function drawingForSlide(
  archive: PackageArchive,
  slide: Slide,
  drawingPath: string | undefined,
  drawingXml: string,
): string {
  const rels = drawingPath ? archive.readRels(drawingPath) : new Map()
  const used = new Set(
    [...drawingXml.matchAll(/\br:(?:embed|link|id)="([^"]+)"/g)].map((m) => m[1]!),
  )
  if (!drawingPath || !used.size) return drawingXml
  const relsPath = relsPathFor(slide.path)
  let relsXml = archive.readText(relsPath)
  if (!relsXml) return drawingXml
  let next = maxRelationshipIdNumber(relsXml)
  const renamed = new Map<string, string>()
  let added = ''
  for (const id of used) {
    const rel = rels.get(id)
    if (!rel) continue
    const external = rel.targetMode === 'External'
    const target = external
      ? rel.target
      : relTarget(slide.path, resolveTarget(drawingPath, rel.target))
    const rid = `rId${++next}`
    renamed.set(id, rid)
    added += `<Relationship Id="${rid}" Type="${escapeXmlAttr(rel.type)}" Target="${escapeXmlAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`
  }
  if (!added) return drawingXml
  relsXml = relsXml.replace('</Relationships>', () => `${added}</Relationships>`)
  archive.entries.set(relsPath, Buffer.from(relsXml, 'utf8'))
  return drawingXml.replace(/\b(r:(?:embed|link|id))="([^"]+)"/g, (m, name: string, id: string) =>
    renamed.has(id) ? `${name}="${renamed.get(id)}"` : m,
  )
}
