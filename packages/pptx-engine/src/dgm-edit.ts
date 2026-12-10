/**
 * Edits of a diagram in one of this app's layouts, as PowerPoint's SmartArt Design tab
 * makes them: an action on one node, a look laid on one node, another layout for the same
 * data, the look taken off again, and the diagram turned into plain shapes or back into text.
 */
import {
  buildDgmChoiceColorsXml,
  dgmColorChoice,
  dgmColorChoiceOf,
  type DgmColorChoice,
} from './dgm-colors'
import { isOwnDgmColors } from './dgm-palette'
import { buildDgmChoiceQuickStyleXml, dgmQuickStyle } from './dgm-quick-styles'
import { setDgmHierBranch, type DgmBranchChoice } from './dgm-branch'
import { dgmRightToLeft, setDgmRightToLeft } from './dgm-direction'
import {
  diagramParts,
  diagramTextEditMode,
  drawingForSlide,
  setForeignDiagramRightToLeft,
  setForeignDiagramTexts,
} from './dgm-foreign-edit'
import { buildDgmDrawingXml, buildDgmLayoutXml } from './dgm-layouts'
import {
  buildDgmQuickStyleXml,
  buildDgmColorsXml,
  DGM_COLORS_ID,
  DGM_LAYOUT_VERSION,
  dgmLayoutSpec,
  dgmNodeLabel,
  dgmPartId,
  patchDgmColorsXml,
  patchDgmDataText,
  readDgmColors,
  readDgmDataTree,
  type DgmDataNode,
  type DgmLayoutKey,
  type DgmTextPatch,
  textParagraphs,
} from './dgm-model'
import {
  attrOf,
  colorsAccent,
  DGM_ACCENTS,
  editDgmDataNode,
  joinData,
  layDiagramOut,
  LINE,
  nodeAt,
  nodePaintedShapes,
  nodeShapeLooks,
  OWN_COLORS,
  PT_RE,
  setAttr,
  SOLID,
  SP_PR,
  splitData,
  srgb,
  type DataParts,
  type DgmAccent,
  type DgmNodeAction,
  type DgmNodePath,
} from './dgm-nodes'
import { dgmRecolorsPictures, recolorDgmPictures, withDgmRecolorFlag } from './dgm-recolor'
import {
  afterDiagramEdit,
  keepsDgmPictures,
  ownDiagram,
  type DiagramFormatPatch,
} from './dgm-write'
import { materializeSlide, patchedElementXml, type OpenedPptx } from './index'
import { deleteElement, nextCNvPrId } from './insert'
import type { Slide, SlideElement } from './types'
import { creationIdXml, escapeXmlAttr, escapeXmlText } from './xml-utils'

type Edited = { slide: Slide; elementId: string }

/**
 * One of the SmartArt Design tab's actions on a node of a diagram in one of this app's
 * layouts. The diagram keeps its element id; `path` is where the node acted on, or the one
 * added, is afterwards. Null when it is not such a diagram or the action does not apply.
 */
export function editDiagramNode(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  action: DgmNodeAction,
  path: DgmNodePath,
  opts: { text?: string; keepChildren?: boolean } = {},
): (Edited & { path: number[] }) | null {
  if (action === 'setText') {
    // text alone may go into the file's own drawing instead of a new layout
    const parts = diagramParts(opened, slideIndex, elementId)
    const node = parts ? nodeAt(readDgmDataTree(parts.data), path) : undefined
    if (!parts || !node || opts.text == null || opts.text === node.text) return null
    const texts = new Map([[node.modelId, opts.text]])
    const mode = diagramTextEditMode(opened, parts, texts)
    if (mode === 'none') return null
    if (mode === 'patch')
      return setForeignDiagramTexts(opened, parts, texts)
        ? { slide: parts.slide, elementId: parts.el.id, path: [...path] }
        : null
  }
  const d = ownDiagram(opened, slideIndex, elementId)
  if (!d) return null
  const edited = editDgmDataNode(d.data, action, path, opts)
  if (!edited || !keepsDgmPictures(d, edited.xml)) return null
  opened.archive.entries.set(d.paths.data, Buffer.from(edited.xml, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id, path: edited.path }
}

/** Whether the drawing paints a shape for the node: what a fill or an outline picked for it lands on */
function nodeHasShape(
  opened: OpenedPptx,
  d: NonNullable<ReturnType<typeof ownDiagram>>,
  nodeId: string,
): boolean {
  const colorsXml = (d.paths.colors && opened.archive.readText(d.paths.colors)) || undefined
  const nodeFill = readDgmColors(colorsXml, dgmNodeLabel(d.layout)).fill
  // asked of the drawing as the layout makes it, before a list of colours or a style is laid
  // on it (and whatever another application's drawing calls its shapes): there every shape
  // painted as a node has the first colour, as a plain fill
  const { cx, cy } = d.el.transform.offset
  const drawn = buildDgmDrawingXml(d.layout, d.data, cx, cy, {
    version: DGM_LAYOUT_VERSION,
    ...(colorsXml ? { colorsXml } : {}),
  })
  return nodePaintedShapes(drawn, nodeId, nodeFill).size > 0
}

/** The look a node's own point and runs state: what a pick on that node is measured against */
export function diagramNodeLook(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path: DgmNodePath,
): { fill?: string; line?: string; hasShape: boolean } | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const node = d ? nodeAt(readDgmDataTree(d.data), path) : undefined
  if (!d || !node) return null
  const look = nodeShapeLooks(d.data).get(node.modelId)
  const hex = (xml: string | undefined): string | undefined => {
    const v = /<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(xml ?? '')?.[1]
    return v ? `#${v.toUpperCase()}` : undefined
  }
  return {
    ...(hex(look?.fill) ? { fill: hex(look?.fill) } : {}),
    ...(hex(look?.line) ? { line: hex(look?.line) } : {}),
    hasShape: !!look?.fill || nodeHasShape(opened, d, node.modelId),
  }
}

/**
 * Lay a format pick on one node: its fill and outline colour go to the shape properties
 * of its own point, the text formatting to its runs and to those of the nodes under it,
 * which its shape shows. False when there is no such node, it has no shape of its own to
 * fill, or nothing changed.
 */
export function setDiagramNodeFormat(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path: DgmNodePath,
  patch: DiagramFormatPatch,
): boolean {
  const d = ownDiagram(opened, slideIndex, elementId)
  const node = d ? nodeAt(readDgmDataTree(d.data), path) : undefined
  if (!d || !node) return false
  const under = new Set<string>()
  const collect = (n: DgmDataNode): void => {
    under.add(n.modelId)
    n.children?.forEach(collect)
  }
  collect(node)
  const text: DgmTextPatch = patch.text ?? {}
  const shape = patch.fill || patch.lineColor
  if (
    shape &&
    !nodeShapeLooks(d.data).get(node.modelId)?.fill &&
    !nodeHasShape(opened, d, node.modelId)
  )
    return false
  const fill =
    patch.fill &&
    (d.layout === 'basicVenn'
      ? srgb(patch.fill).replace('/>', '><a:alpha val="50000"/></a:srgbClr>')
      : srgb(patch.fill))
  const next = d.data.replace(PT_RE, (pt, attrs: string) => {
    const type = attrOf(attrs, 'type')
    const id = attrOf(attrs, 'modelId')
    if ((type != null && type !== 'node' && type !== 'asst') || !id || !under.has(id)) return pt
    let out = Object.keys(text).length ? patchDgmDataText(pt, text) : pt
    if (shape && id === node.modelId) {
      out = out.replace(SP_PR, (_m, inner: string | undefined) => {
        let body = inner ?? ''
        const ln = LINE.exec(body)?.[0] ?? ''
        let rest = ln ? body.replace(ln, '') : body
        if (fill) {
          const solid = `<a:solidFill>${fill}</a:solidFill>`
          rest = SOLID.test(rest) ? rest.replace(SOLID, () => solid) : solid + rest
        }
        const line = patch.lineColor
          ? `<a:ln><a:solidFill>${srgb(patch.lineColor)}</a:solidFill></a:ln>`
          : ln
        body = rest + line
        return `<dgm:spPr>${body}</dgm:spPr>`
      })
    }
    return out
  })
  if (next === d.data) return false
  opened.archive.entries.set(d.paths.data, Buffer.from(next, 'utf8'))
  afterDiagramEdit(opened, d)
  return true
}

const withoutPres = (d: DataParts): { pts: string[]; cxns: string[] } => ({
  pts: d.pts.filter((p) => p.type !== 'pres').map((p) => p.xml),
  cxns: d.cxns.filter((c) => c.type !== 'presOf' && c.type !== 'presParOf').map((c) => c.xml),
})

const firstList = (colorsXml: string, label: string, list: string): string | undefined =>
  new RegExp(
    `<dgm:styleLbl\\b[^>]*\\bname="${label}"[^>]*>[\\s\\S]*?<dgm:${list}\\b[^>]*?(?:\\/>|>([\\s\\S]*?)<\\/dgm:${list}>)`,
  ).exec(colorsXml)?.[1]

const pickedHex = (list: string | undefined): string | undefined =>
  /^<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(list ?? '')?.[1]

const isOwnColors = (colorsXml: string): boolean => isOwnDgmColors(colorsXml)

/** This app's colours part in another accent of the theme */
const accentColorsXml = (accent: DgmAccent): string =>
  buildDgmColorsXml()
    .replaceAll('"accent1"', `"accent${accent}"`)
    .replace(`uniqueId="${DGM_COLORS_ID}"`, `uniqueId="${OWN_COLORS}${accent}"`)
    .replace('<dgm:title val="Accent 1"/>', `<dgm:title val="Accent ${accent}"/>`)

/** The accent a diagram of this app's is coloured in; null for any other element */
export function diagramAccent(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): DgmAccent | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  return d ? colorsAccent(d.paths.colors ? opened.archive.readText(d.paths.colors) : null) : null
}

/**
 * Change Colors: this app's colours part in another accent of the theme, named by the
 * document point. A colour picked for all the nodes goes; one picked for a single node
 * stays on its point. Null when it is not such a diagram or is in that accent as written.
 */
export function setDiagramAccent(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  accent: DgmAccent,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const colorsXml = d?.paths.colors ? opened.archive.readText(d.paths.colors) : null
  if (!d || !d.paths.colors || colorsXml == null) return null
  const next = accentColorsXml(accent)
  if (next === colorsXml) return null
  opened.archive.entries.set(d.paths.colors, Buffer.from(next, 'utf8'))
  const data = d.data.replace(/<dgm:pt\b[^>]*\btype="doc"[^>]*><dgm:prSet\b[^>]*>/, (tag) => {
    const at = tag.lastIndexOf('<dgm:prSet')
    const prSet = setAttr(
      setAttr(tag.slice(at), 'csTypeId', `${OWN_COLORS}${accent}`),
      'csCatId',
      `accent${accent}`,
    )
    return tag.slice(0, at) + prSet
  })
  opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/** The part a choice of Change Colors writes: the first this app wrote stays as it was written */
const choiceColorsXml = (c: DgmColorChoice): string =>
  c.kind === 'fill' ? accentColorsXml(c.group as DgmAccent) : buildDgmChoiceColorsXml(c)

/** A colours part of this app's as it is before any colour is picked on it */
const stockColorsXml = (colorsXml: string): string => {
  const c = dgmColorChoiceOf(colorsXml)
  return c ? choiceColorsXml(c) : accentColorsXml(colorsAccent(colorsXml))
}

const setDocAttrs = (dataXml: string, attrs: Record<string, string>): string =>
  dataXml.replace(/<dgm:pt\b[^>]*\btype="doc"[^>]*><dgm:prSet\b[^>]*>/, (tag) => {
    const at = tag.lastIndexOf('<dgm:prSet')
    let prSet = tag.slice(at)
    for (const [name, value] of Object.entries(attrs)) prSet = setAttr(prSet, name, value)
    return tag.slice(0, at) + prSet
  })

/**
 * Change Colors: the colours part of one of the gallery's choices, of this app's own, named
 * by the document point. A colour picked for all the nodes goes; one picked for a single
 * node stays on its point. Null when it is not such a diagram or has that part as written.
 */
export function setDiagramColors(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  key: string,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const choice = dgmColorChoice(key)
  const colorsXml = d?.paths.colors ? opened.archive.readText(d.paths.colors) : null
  if (!d || !choice || !d.paths.colors || colorsXml == null) return null
  const next = choiceColorsXml(choice)
  if (next === colorsXml) return null
  opened.archive.entries.set(d.paths.colors, Buffer.from(next, 'utf8'))
  opened.archive.entries.set(
    d.paths.data,
    Buffer.from(setDocAttrs(d.data, { csTypeId: choice.id, csCatId: choice.category }), 'utf8'),
  )
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/**
 * Recolor Pictures in SmartArt Graphic: on, every picture of the diagram is shown in two
 * tones of the colour its shape has, and stays so through other colours and other
 * pictures; off, the pictures are as they were put in. Null when it is not such a diagram,
 * is that way already, or has no picture to recolour.
 */
export function setDiagramRecolorPictures(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  on: boolean,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  if (!d || dgmRecolorsPictures(d.data) === on) return null
  if (on && !d.data.includes('<a:blip')) return null
  const flagged = withDgmRecolorFlag(d.data, on)
  const data = on ? flagged : recolorDgmPictures(flagged, null, false)
  opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/**
 * SmartArt Styles: the quick style part of one of the gallery's choices, of this app's own,
 * named by the document point. Null when it is not such a diagram or has that part as written.
 */
export function setDiagramQuickStyle(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  key: string,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const style = dgmQuickStyle(key)
  const now = d?.paths.quickStyle ? opened.archive.readText(d.paths.quickStyle) : null
  if (!d || !style || !d.paths.quickStyle || now == null) return null
  // the plain style is the part this app has always written
  const next = style.key === 'simple' ? buildDgmQuickStyleXml() : buildDgmChoiceQuickStyleXml(style)
  if (next === now) return null
  opened.archive.entries.set(d.paths.quickStyle, Buffer.from(next, 'utf8'))
  opened.archive.entries.set(
    d.paths.data,
    Buffer.from(setDocAttrs(d.data, { qsTypeId: style.id, qsCatId: style.category }), 'utf8'),
  )
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/**
 * Give a diagram another of this app's layouts: the same nodes with their text and
 * formatting, the other layout's definition, and the drawing that layout makes of them.
 * The presentation points, which are named after the old definition's nodes, are left to
 * the application that lays the diagram out. Null when it is not such a diagram or
 * already has the layout.
 */
export function setDiagramLayout(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  layout: DgmLayoutKey,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const parts = d ? splitData(d.data) : null
  if (!d || !parts || !d.paths.layout || d.layout === layout || !d.el.diagram) return null
  const { archive } = opened
  const spec = dgmLayoutSpec(layout)
  const { pts, cxns } = withoutPres(parts)
  const data = joinData(
    parts,
    pts.map((pt) =>
      /^<dgm:pt\b[^>]*\btype="doc"/.test(pt)
        ? pt.replace(/<dgm:prSet\b[^>]*>/, (tag) =>
            setAttr(setAttr(tag, 'loTypeId', escapeXmlAttr(spec.id)), 'loCatId', spec.category),
          )
        : pt,
    ),
    cxns,
  )
  archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  archive.entries.set(d.paths.layout, Buffer.from(buildDgmLayoutXml(layout), 'utf8'))
  // a colour picked for the nodes follows them to the label the new layout's nodes take
  const from = dgmNodeLabel(d.layout)
  const to = dgmNodeLabel(layout)
  const colorsXml = d.paths.colors ? archive.readText(d.paths.colors) : null
  if (d.paths.colors && colorsXml && from !== to && isOwnColors(colorsXml)) {
    const stock = stockColorsXml(colorsXml)
    const picked = (list: string): string | undefined => {
      const now = firstList(colorsXml, from, list)
      return now !== firstList(stock, from, list) ? pickedHex(now) : undefined
    }
    const fill = picked('fillClrLst')
    const line = picked('linClrLst')
    if (fill || line) {
      const moved = patchDgmColorsXml(
        colorsXml.replace(
          new RegExp(`<dgm:styleLbl\\b[^>]*\\bname="${from}"[^>]*>[\\s\\S]*?<\\/dgm:styleLbl>`),
          () =>
            new RegExp(
              `<dgm:styleLbl\\b[^>]*\\bname="${from}"[^>]*>[\\s\\S]*?<\\/dgm:styleLbl>`,
            ).exec(stock)![0],
        ),
        { ...(fill ? { fill } : {}), ...(line ? { line } : {}) },
        to,
      )
      if (moved) archive.entries.set(d.paths.colors, Buffer.from(moved, 'utf8'))
    }
  }
  // the direction was on a presentation point of the old layout: it goes to the new one's
  if (dgmRightToLeft(d.data)) {
    const turned = setDgmRightToLeft(data, buildDgmLayoutXml(layout), true)
    if (turned) archive.entries.set(d.paths.data, Buffer.from(turned, 'utf8'))
  }
  // the definition is this app's from here on, whoever wrote the one before
  const { foreign: _foreign, ...own } = d.el.diagram
  d.el.diagram = { ...own, layout }
  afterDiagramEdit(opened, {
    ...d,
    layout,
    layoutXml: buildDgmLayoutXml(layout),
    foreign: false,
  })
  return { slide: d.slide, elementId: d.el.id }
}

/**
 * Right to Left: the direction goes on the presentation point of the layout's root node,
 * and the drawing is the layout's mirror image; a layout that is the same both ways keeps
 * the direction and its drawing, as in PowerPoint. Null when it is not such a diagram or it
 * already runs that way.
 */
export function setDiagramRightToLeft(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  rtl: boolean,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  if (!d) {
    const kept = diagramParts(opened, slideIndex, elementId)
    return kept?.el.diagram?.textOnly && setForeignDiagramRightToLeft(opened, kept, rtl)
      ? { slide: kept.slide, elementId: kept.el.id }
      : null
  }
  // the point is named after the root node of the definition the file will have: this app's
  // current one, or the one another application wrote, which is left as it is
  const data = setDgmRightToLeft(
    d.data,
    d.foreign ? d.layoutXml : buildDgmLayoutXml(d.layout, dgmPartId(d.layoutXml)),
    rtl,
  )
  if (data == null) return null
  opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

/**
 * Layout of an Organization Chart: how the items under one item are set, kept on that
 * item's presentation point and drawn so. Null when it is not such a chart, has no such
 * item, or the item already says so.
 */
export function setDiagramNodeBranch(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path: DgmNodePath,
  choice: DgmBranchChoice,
): (Edited & { path: number[] }) | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const node = d?.layout === 'organizationChart' ? nodeAt(readDgmDataTree(d.data), path) : undefined
  if (!d || !node) return null
  const data = setDgmHierBranch(d.data, node.modelId, choice, {
    layoutXml: d.layoutXml,
    layoutId: dgmPartId(d.layoutXml) ?? '',
    kind: node.asst ? 'asst' : path.length === 1 ? 'top' : 'item',
  })
  if (data == null) return null
  opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id, path: [...path] }
}

/**
 * Reset Graphic: the colours this app writes, no shape properties and no run formatting on
 * the nodes, and no presentation points to carry a look of their own. Null when it is not
 * such a diagram or has nothing to take off.
 */
export function resetDiagram(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): Edited | null {
  const d = ownDiagram(opened, slideIndex, elementId)
  const parts = d ? splitData(d.data) : null
  if (!d || !parts) return null
  const { archive } = opened
  // the points another application presents the nodes with are named by what animates
  // the diagram: they stay, without the sizes, places and looks set on them by hand. Of
  // this app's own only those that say how the diagram is laid out stay: that it runs right
  // to left, and how an item of a chart sets what is under it. Neither is a look.
  const laid = new Set(
    parts.pts
      .filter(
        (p) =>
          p.type === 'pres' &&
          (/<dgm:dir\b[^>]*\bval="rev"/.test(p.xml) ||
            /<dgm:hierBranch\b(?![^>]*\bval="init")/.test(p.xml)),
      )
      .map((p) => p.id),
  )
  const { pts, cxns } = d.foreign
    ? { pts: parts.pts.map((p) => p.xml), cxns: parts.cxns.map((c) => c.xml) }
    : {
        pts: parts.pts.filter((p) => p.type !== 'pres' || laid.has(p.id)).map((p) => p.xml),
        cxns: parts.cxns
          .filter(
            (c) =>
              (c.type !== 'presOf' && c.type !== 'presParOf') ||
              (c.dest != null && laid.has(c.dest)),
          )
          .map((c) => c.xml),
      }
  const data = joinData(
    parts,
    pts.map((pt) => {
      const type = attrOf(/^<dgm:pt\b([^>]*)>/.exec(pt)?.[1] ?? '', 'type')
      if (type === 'pres')
        return pt
          .replace(/<dgm:prSet\b[^>]*>/, (tag) => tag.replace(/\scust\w+="[^"]*"/g, ''))
          .replace(SP_PR, () => '<dgm:spPr/>')
      if (type != null && type !== 'node' && type !== 'asst') return pt
      return pt
        .replace(SP_PR, () => '<dgm:spPr/>')
        .replace(/<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/g, '<a:rPr/>')
    }),
    cxns,
  )
  let changed = data !== d.data
  if (changed) archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
  const colorsXml = d.paths.colors ? archive.readText(d.paths.colors) : null
  const ownColors = dgmPartId(colorsXml)
  if (d.paths.colors && colorsXml && ownColors && isOwnColors(colorsXml)) {
    const stock = stockColorsXml(colorsXml).replace(
      /uniqueId="[^"]*"/,
      () => `uniqueId="${escapeXmlAttr(ownColors)}"`,
    )
    if (stock !== colorsXml) {
      archive.entries.set(d.paths.colors, Buffer.from(stock, 'utf8'))
      changed = true
    }
  }
  if (!changed) return null
  afterDiagramEdit(opened, d)
  return { slide: d.slide, elementId: d.el.id }
}

function replaceElement(
  opened: OpenedPptx,
  slideIndex: number,
  el: SlideElement,
  xml: (slide: Slide) => string,
): { slide: Slide; el: SlideElement } | null {
  const slide = opened.deck.slides[slideIndex]
  const idx = slide ? slide.elements.indexOf(el) : -1
  if (!slide || idx < 0) return null
  const next = xml(slide)
  if (!deleteElement(opened, slide, el.id)) return null
  slide.elements.splice(idx, 0, {
    id: `rawnew_${idx}`,
    type: 'passthrough',
    kind: 'unknown',
    anchor: { spIndex: idx, originalXml: next, range: [0, 0] },
    transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
  })
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const made = fresh?.elements[idx]
  return fresh && made ? { slide: fresh, el: made } : null
}

const frameXfrm = (frameXml: string): string =>
  /<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/.exec(frameXml)?.[1] ?? ''

const num = (xml: string, re: RegExp): number => Number(re.exec(xml)?.[1] ?? 0)

/** Whether the text frame a drawing states for a shape is the one the shape's own geometry gives it */
function textFrameIsShapes(sp: string): boolean {
  const tx = /<dsp:txXfrm\b([^>]*)>([\s\S]*?)<\/dsp:txXfrm>/.exec(sp)
  if (!tx) return true
  if (/\brot="-?[1-9]/.test(tx[1]!)) return false
  const box = /<dsp:spPr\b[^>]*>\s*<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(sp)?.[1] ?? ''
  const prst = /<a:prstGeom prst="([^"]+)"/.exec(sp)?.[1]
  const [x, y, cx, cy] = [/x="(-?\d+)"/, /y="(-?\d+)"/, /cx="(\d+)"/, /cy="(\d+)"/].map((re) =>
    num(box, re),
  ) as [number, number, number, number]
  const adj = Number(/<a:gd name="adj" fmla="val (\d+)"/.exec(sp)?.[1] ?? 16667)
  const inset =
    prst === 'rect'
      ? 0
      : prst === 'roundRect'
        ? (Math.min(cx, cy) * adj * (1 - Math.SQRT1_2)) / 100000
        : NaN
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= 2
  return (
    near(num(tx[2]!, /x="(-?\d+)"/), x + inset) &&
    near(num(tx[2]!, /y="(-?\d+)"/), y + inset) &&
    near(num(tx[2]!, /cx="(\d+)"/), cx - 2 * inset) &&
    near(num(tx[2]!, /cy="(\d+)"/), cy - 2 * inset)
  )
}

/** The shapes of a cached drawing as slide shapes in a group that has the frame's place */
function drawingAsGroupXml(drawingXml: string, frameXml: string, firstId: number): string {
  let id = firstId
  const nv = (name: string, textBox = false): string =>
    `<p:nvSpPr><p:cNvPr id="${++id}" name="${name} ${id}">${creationIdXml()}</p:cNvPr>` +
    `<p:cNvSpPr${textBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>`
  const shapes = (drawingXml.match(/<dsp:sp\b[\s\S]*?<\/dsp:sp>/g) ?? []).map((sp) => {
    const spPr = /<dsp:spPr\b[^>]*>([\s\S]*?)<\/dsp:spPr>/.exec(sp)?.[1] ?? ''
    const style = (/<dsp:style>[\s\S]*?<\/dsp:style>/.exec(sp)?.[0] ?? '').replace(
      /(<\/?)dsp:/g,
      '$1p:',
    )
    const body = (/<dsp:txBody>[\s\S]*?<\/dsp:txBody>/.exec(sp)?.[0] ?? '').replace(
      /(<\/?)dsp:/g,
      '$1p:',
    )
    if (!body || textFrameIsShapes(sp)) {
      return `<p:sp>${nv('Freeform')}<p:spPr>${spPr}</p:spPr>${style}${body}</p:sp>`
    }
    // text the layout sets in a frame of its own stays there, over its shape
    const tx = /<dsp:txXfrm\b([^>]*)>([\s\S]*?)<\/dsp:txXfrm>/.exec(sp)!
    const turned =
      Number(/\brot="(-?\d+)"/.exec(/<a:xfrm\b([^>]*)>/.exec(spPr)?.[1] ?? '')?.[1] ?? 0) +
      Number(/\brot="(-?\d+)"/.exec(tx[1]!)?.[1] ?? 0)
    const rot = turned ? ` rot="${turned}"` : ''
    return (
      `<p:sp>${nv('Freeform')}<p:spPr>${spPr}</p:spPr>${style}</p:sp>` +
      `<p:sp>${nv('TextBox', true)}<p:spPr><a:xfrm${rot}>${tx[2]}</a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>' +
      `${style}${body}</p:sp>`
    )
  })
  const xfrm = frameXfrm(frameXml)
  const ext = /<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xfrm)
  return (
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${firstId}" name="Group ${firstId}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm>${xfrm}<a:chOff x="0" y="0"/><a:chExt cx="${ext?.[1] ?? 0}" cy="${ext?.[2] ?? 0}"/></a:xfrm></p:grpSpPr>` +
    `${shapes.join('')}</p:grpSp>`
  )
}

/**
 * Convert to Shapes: the drawing of the diagram becomes an ordinary group in the frame's
 * place and z-order, and the diagram's parts leave with the frame. Null when it is not a
 * diagram in one of this app's layouts.
 */
export function convertDiagramToShapes(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): Edited | null {
  const d = diagramParts(opened, slideIndex, elementId)
  const info = d?.el.diagram
  const { cx, cy } = d?.el.transform.offset ?? { cx: 0, cy: 0 }
  // a diagram that came without a drawing is converted from the one this app lays out
  const drawn =
    info?.drawn ||
    (d && info?.layout
      ? layDiagramOut(info.layout, d.data, cx, cy, {
          version: DGM_LAYOUT_VERSION,
          colorsXml: (d.paths.colors && opened.archive.readText(d.paths.colors)) || undefined,
        }).drawing
      : '')
  if (!d || !drawn) return null
  const frame = patchedElementXml(d.el)
  // a picture of the diagram is named by the drawing part: the group names it from the slide
  const drawing =
    d.el.diagram?.cached || /\br:embed="/.test(drawn)
      ? drawingForSlide(opened.archive, d.slide, d.paths.drawing, drawn)
      : drawn
  const r = replaceElement(opened, slideIndex, d.el, (slide) =>
    drawingAsGroupXml(drawing, frame, nextCNvPrId(slide)),
  )
  return r?.el.type === 'group' ? { slide: r.slide, elementId: r.el.id } : null
}

const BULLET_INDENT = 285750
const LEVEL_INDENT = 457200

/**
 * Convert to Text: the nodes become the bulleted paragraphs of a text box in the frame's
 * place, a level deeper for each level of the tree, each with the look of its node's
 * first run. Null when it is not a diagram in one of this app's layouts.
 */
export function convertDiagramToText(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): Edited | null {
  const d = diagramParts(opened, slideIndex, elementId)
  if (!d) return null
  const paragraphs: string[] = []
  const walk = (nodes: readonly DgmDataNode[], level: number): void => {
    for (const n of nodes) {
      const props = n.runProps ?? { attrs: '', inner: '' }
      const rPr = props.inner
        ? `<a:rPr lang="en-US"${props.attrs}>${props.inner}</a:rPr>`
        : `<a:rPr lang="en-US"${props.attrs}/>`
      const lvl = Math.min(level, 8)
      for (const pieces of textParagraphs(n.text, n.softBreaks)) {
        const runs = pieces
          .map((line) => (line ? `<a:r>${rPr}<a:t>${escapeXmlText(line)}</a:t></a:r>` : ''))
          .join('<a:br/>')
        paragraphs.push(
          `<a:p><a:pPr marL="${BULLET_INDENT + LEVEL_INDENT * lvl}"${lvl ? ` lvl="${lvl}"` : ''} indent="-${BULLET_INDENT}">` +
            `<a:buFont typeface="Arial"/><a:buChar char="\u2022"/></a:pPr>${runs}</a:p>`,
        )
      }
      walk(n.children ?? [], level + 1)
    }
  }
  walk(readDgmDataTree(d.data), 0)
  if (!paragraphs.length) return null
  const frame = patchedElementXml(d.el)
  const r = replaceElement(opened, slideIndex, d.el, (slide) => {
    const id = nextCNvPrId(slide)
    return (
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}">${creationIdXml()}</p:cNvPr>` +
      '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      `<p:spPr><a:xfrm>${frameXfrm(frame)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
      `<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paragraphs.join('')}</p:txBody></p:sp>`
    )
  })
  return r && (r.el.type === 'text' || r.el.type === 'shape')
    ? { slide: r.slide, elementId: r.el.id }
    : null
}

export { DGM_ACCENTS, type DgmAccent }
