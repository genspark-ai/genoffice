/**
 * Diagrams another application made (PowerPoint's SmartArt): which of this app's layouts
 * one is laid out like, told from the id its layout part states. The definition itself is
 * never read: it stays in the file as it is.
 */
import {
  DGM_LAYOUT_VERSION,
  dgmBaseId,
  dgmPartId,
  nodeTextXml,
  ownDgmLayout,
  readDgmDataTree,
  readDgmItems,
  type DgmDataNode,
  type DgmLayoutKey,
  keptSoftBreaks,
} from './dgm-model'
import { dgmRightToLeft } from './dgm-direction'
import { canCompleteDgmPresentation, foreignPictureSlots } from './dgm-foreign-pres'
import { dgmGalleryKeys, layDiagramOut, type DiagramPictureSlot } from './dgm-nodes'
import { dgmRecolorsPictures } from './dgm-recolor'
import type { PassthroughElement } from './types'

const OFFICE = 'urn:microsoft.com/office/officeart/2005/8/layout/'

/** PowerPoint's id for the layout it calls by the name this app's layout has */
const OFFICE_LAYOUTS: Record<string, DgmLayoutKey> = {
  process1: 'basicProcess',
  vList2: 'verticalBulletList',
  cycle2: 'basicCycle',
  matrix3: 'basicMatrix',
  venn1: 'basicVenn',
  pyramid1: 'basicPyramid',
  vList5: 'verticalBlockList',
  hList1: 'horizontalBulletList',
  lProcess3: 'chevronList',
  chevron2: 'verticalChevronList',
  hProcess9: 'continuousBlockProcess',
  pyramid2: 'pyramidList',
  hProcess11: 'basicTimeline',
  target3: 'targetList',
  target1: 'basicTarget',
  hierarchy3: 'hierarchyList',
  orgChart1: 'organizationChart',
  // from the data part of the diagram PowerPoint itself makes for each name in Convert to SmartArt
  radial2: 'radialList',
  vList3: 'verticalPictureAccentList',
  hList7: 'continuousPictureList',
  bList2: 'bendingPictureAccentList',
}

/** Which of this app's layouts a layout id of PowerPoint's names; null for any other */
export function officeDgmLayout(layoutId: string | undefined): DgmLayoutKey | null {
  const base = dgmBaseId(layoutId ?? '')
  if (!base.startsWith(OFFICE)) return null
  return OFFICE_LAYOUTS[base.slice(OFFICE.length)] ?? null
}

/**
 * The layout a diagram is laid out as: one of this app's own definitions, or PowerPoint's
 * layout of the same name (`foreign`: its definition is not this app's to rewrite).
 */
export function dgmLayoutOf(
  layoutXml: string | null | undefined,
): { layout: DgmLayoutKey; foreign: boolean } | null {
  const own = ownDgmLayout(layoutXml ?? undefined)
  if (own) return { layout: own, foreign: false }
  const office = officeDgmLayout(dgmPartId(layoutXml))
  return office ? { layout: office, foreign: true } : null
}

const PT = /<dgm:pt\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dgm:pt>)/g
const CXN = /<dgm:cxn\b([^>]*?)\/?>/g
const PARAGRAPH = /<a:p\b[^>]*>[\s\S]*?<\/a:p>|<a:p\b[^>]*\/>/g
const SHAPE = /<dsp:sp\b[^>]*\bmodelId="([^"]*)"[^>]*>[\s\S]*?<\/dsp:sp>/g
const attr = (attrs: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)?.[1]

const paragraphsOf = (xml: string): string[] => xml.match(PARAGRAPH) ?? []

/** A paragraph's text as XML holds it: its runs in order, a break as a line feed */
const paragraphText = (p: string): string =>
  [...p.matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>|<a:br\b[^>]*?\/?>/g)]
    .map((m) => (m[0].startsWith('<a:br') ? '\n' : (m[1] ?? '')))
    .join('')

interface NodeText {
  /** the text of each paragraph of the node, escaped as the part has it */
  paragraphs: string[]
}

function nodeTexts(dataXml: string): Map<string, NodeText> {
  const out = new Map<string, NodeText>()
  for (const m of dataXml.matchAll(PT)) {
    const type = attr(m[1]!, 'type')
    const id = attr(m[1]!, 'modelId')
    if (id == null || (type != null && type !== 'node' && type !== 'asst')) continue
    const body = /<dgm:t\b[^>]*>([\s\S]*?)<\/dgm:t>/.exec(m[2] ?? '')?.[1] ?? ''
    const paragraphs = paragraphsOf(body).map(paragraphText)
    out.set(id, { paragraphs: paragraphs.length ? paragraphs : [''] })
  }
  return out
}

/** The nodes each shape of a drawing shows, in the order it shows them, by the shape's model id */
function shownNodes(dataXml: string, nodes: ReadonlyMap<string, NodeText>): Map<string, string[]> {
  const byPres = new Map<string, Array<{ id: string; order: number }>>()
  for (const m of dataXml.matchAll(CXN)) {
    if (attr(m[1]!, 'type') !== 'presOf') continue
    const src = attr(m[1]!, 'srcId')
    const dest = attr(m[1]!, 'destId')
    if (src == null || dest == null || !nodes.has(src)) continue
    const list = byPres.get(dest) ?? []
    list.push({ id: src, order: Number(attr(m[1]!, 'destOrd') ?? 0) })
    byPres.set(dest, list)
  }
  const out = new Map<string, string[]>()
  for (const [pres, list] of byPres)
    out.set(
      pres,
      list.sort((a, b) => a.order - b.order).map((n) => n.id),
    )
  // a drawing this app wrote names a shape after the node itself
  for (const id of nodes.keys()) if (!out.has(id)) out.set(id, [id])
  return out
}

const MIN_SIZE = 500
/** what a shape was sized for when it shows no text: the prompt of an empty item */
const PROMPT = '[Text]'

const longestWord = (text: string): number =>
  Math.max(1, ...text.split(/\s+/).map((w) => [...w].length))

/**
 * How much smaller longer text is set so that it still fits where the shorter text did:
 * the same area of glyphs, and a longest word no wider than the longest there was. The
 * shape is not laid out again, so this is the fit a reader sees until its maker opens it.
 */
function shrinkFor(was: string, now: string): number {
  // the texts are as the parts hold them: a character reference is one character
  const plain = (text: string): string => text.replace(/&[#\w]+;/g, '&')
  const before = plain(was).trim() || PROMPT
  const after = plain(now)
  const area = Math.sqrt([...before].length / Math.max(1, [...after].length))
  return Math.min(1, area, longestWord(before) / longestWord(after))
}

/**
 * A paragraph of a drawing with another text: its properties and the look of its first
 * run stay, at a size that lets longer text fit.
 */
function paragraphWithText(p: string, text: string): string {
  const open = /^<a:p\b[^>]*?(\/?)>/.exec(p)![0]
  const pPr = /<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/.exec(p)?.[0] ?? ''
  const by = shrinkFor(paragraphText(p), text)
  const sized = (props: string): string =>
    by >= 1
      ? props
      : props.replace(/^(<a:\w+\b[^>]*?\ssz=")(\d+)"/, (_m, head: string, sz: string) => {
          const next = Math.max(MIN_SIZE, Math.round((Number(sz) * by) / 100) * 100)
          return `${head}${Math.min(Number(sz), next)}"`
        })
  const end = sized(/<a:endParaRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:endParaRPr>)/.exec(p)?.[0] ?? '')
  const rPr = sized(
    /<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/.exec(p)?.[0] ??
      end.replace(/^<a:endParaRPr/, '<a:rPr').replace(/<\/a:endParaRPr>$/, '</a:rPr>'),
  )
  const runs = text
    .split('\n')
    .map((line) => (line ? `<a:r>${rPr}<a:t>${line}</a:t></a:r>` : ''))
    .join(rPr ? `<a:br>${rPr}</a:br>` : '<a:br/>')
  return `${open.replace(/\/>$/, '>')}${pPr}${runs}${end}</a:p>`
}

/**
 * How many of a shape's paragraphs belong to each of the nodes it shows, in their order: a
 * parent and the items under it are the paragraphs of one text body. A shape of one node is
 * all that node's. Else each node has as many as its text in the data part; where that does
 * not add up, the paragraphs are matched to the nodes by their text, and a node without
 * text may have none. Null when they cannot be told apart.
 */
function paragraphSpans(
  nodes: ReadonlyArray<readonly string[]>,
  paragraphs: readonly string[],
): number[] | null {
  if (!paragraphs.length) return null
  if (nodes.length === 1) return [paragraphs.length]
  if (nodes.reduce((sum, n) => sum + n.length, 0) === paragraphs.length)
    return nodes.map((n) => n.length)
  const texts = paragraphs.map(paragraphText)
  const spans: number[] = []
  let at = 0
  for (const node of nodes) {
    if (node.every((text, k) => texts[at + k] === text)) {
      spans.push(node.length)
      at += node.length
    } else if (node.every((text) => !text)) spans.push(0)
    else return null
  }
  return at === paragraphs.length ? spans : null
}

/**
 * A cached drawing brought up to the text of the data part after an edit of text alone:
 * each shape that shows a node whose text changed gets the new text in the paragraphs it
 * had for that node, which keep their properties and size; the geometry stays. `stale`
 * names the nodes whose paragraphs could not be told apart in the shape that shows them.
 */
export function patchDgmDrawingText(
  drawingXml: string,
  before: string,
  after: string,
): { xml: string; stale: string[] } {
  const was = nodeTexts(before)
  const now = nodeTexts(after)
  const changed = new Set(
    [...now].flatMap(([id, t]) =>
      was.has(id) && was.get(id)!.paragraphs.join('\r') !== t.paragraphs.join('\r') ? [id] : [],
    ),
  )
  const stale = new Set(changed)
  if (!changed.size) return { xml: drawingXml, stale: [] }
  const shown = shownNodes(before, was)
  const xml = drawingXml.replace(SHAPE, (sp, modelId: string) => {
    const ids = shown.get(modelId)
    if (!ids?.some((id) => changed.has(id))) return sp
    const body = /<dsp:txBody>[\s\S]*?<\/dsp:txBody>/.exec(sp)?.[0]
    if (!body) return sp
    const paragraphs = paragraphsOf(body)
    const spans = paragraphSpans(
      ids.map((id) => was.get(id)!.paragraphs),
      paragraphs,
    )
    if (!spans) return sp
    const out: string[] = []
    let at = 0
    ids.forEach((id, i) => {
      const own = paragraphs.slice(at, at + spans[i]!)
      at += spans[i]!
      if (!changed.has(id)) {
        out.push(...own)
        return
      }
      stale.delete(id)
      // an item that had no paragraph here takes the look of the one beside it
      const like = own.length ? own : [paragraphs[Math.min(at, paragraphs.length - 1)]!]
      now.get(id)!.paragraphs.forEach((text, k) => {
        out.push(paragraphWithText(like[Math.min(k, like.length - 1)]!, text))
      })
    })
    let k = 0
    const next = body.replace(PARAGRAPH, () => (k++ === 0 ? out.join('') : ''))
    return sp.replace(body, () => next)
  })
  return { xml, stale: [...stale] }
}

/** A point that has text is no placeholder: PowerPoint shows the prompt, not the text, while `phldr` is set */
export function clearFilledPlaceholders(dataXml: string): string {
  if (!dataXml.includes('phldr="1"')) return dataXml
  return dataXml.replace(PT, (pt, attrs: string, body: string | undefined) => {
    const type = attr(attrs, 'type')
    if ((type != null && type !== 'node' && type !== 'asst') || !body) return pt
    if (!/<a:t\b[^>]*>[^<]+<\/a:t>/.test(body)) return pt
    return pt.replace(/(<dgm:prSet\b[^>]*?)\sphldr="1"/, '$1')
  })
}

type Diagram = NonNullable<PassthroughElement['diagram']>

const outlineIds = (tree: readonly DgmDataNode[]): string[] =>
  tree.flatMap((n) => [n.modelId, ...outlineIds(n.children ?? [])])

/** Where a cached drawing of another application's shows each item: the shapes that hold its text */
function cachedDrawingNodes(
  drawingXml: string,
  dataXml: string,
  tree: readonly DgmDataNode[],
): NonNullable<Diagram['nodes']> {
  const paths = new Map<string, number[]>()
  const walk = (list: readonly DgmDataNode[], prefix: number[]): void =>
    list.forEach((n, i) => {
      paths.set(n.modelId, [...prefix, i])
      walk(n.children ?? [], [...prefix, i])
    })
  walk(tree, [])
  const shown = shownNodes(dataXml, nodeTexts(dataXml))
  const out: NonNullable<Diagram['nodes']> = []
  for (const m of drawingXml.matchAll(SHAPE)) {
    const path = paths.get(shown.get(m[1]!)?.[0] ?? '')
    const box =
      /<dsp:spPr\b[^>]*>\s*<a:xfrm\b([^>]*)>\s*<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(
        m[0],
      )
    if (!path || !box || !m[0].includes('<dsp:txBody>')) continue
    const rot = Number(/\brot="(-?\d+)"/.exec(box[1]!)?.[1] ?? 0)
    out.push({
      path,
      x: Number(box[2]),
      y: Number(box[3]),
      cx: Number(box[4]),
      cy: Number(box[5]),
      ...(rot ? { rot: rot / 60000 } : {}),
    })
  }
  return out
}

/**
 * What a diagram of another application's is to this app, from its parts. In a layout this
 * app has under the same name it is edited as this app's own are; until then it is shown
 * from its cached drawing (`cached`), unless that drawing is exactly what this app lays out
 * for the parts. In any other layout, or with a picture in a node, only its text can be
 * changed, and only when it has a drawing to show the change in. Undefined when it has no items or no layout id.
 */
export function readForeignDiagram(a: {
  layoutXml: string | undefined
  dataXml: string
  drawingXml: string | undefined
  colorsXml: string | undefined
  quickStyleXml?: string
  cx: number
  cy: number
  face: string | undefined
}): Diagram | undefined {
  const id = dgmPartId(a.layoutXml)
  if (!id || ownDgmLayout(a.layoutXml)) return undefined
  const tree = readDgmDataTree(a.dataXml)
  if (!tree.length) return undefined
  // PowerPoint drops a diagram's pictures when its presentation no longer covers its items.
  // A diagram with a picture is edited where this app can keep that presentation whole
  // through the edit; any other is kept to its text.
  const layout =
    /<a:blip\b/.test(a.dataXml) && !canCompleteDgmPresentation(a.dataXml)
      ? null
      : officeDgmLayout(id)
  if (!layout && !a.drawingXml) return undefined
  const items = readDgmItems(a.dataXml)
  // the places for pictures the other application's own presentation has a point for
  const slotsOf = (slots: DiagramPictureSlot[] | undefined) => {
    const mine = foreignPictureSlots(slots ?? [], a.dataXml)
    return mine.length ? { slots: mine } : {}
  }
  const keys = {
    ...dgmGalleryKeys(a.colorsXml, a.quickStyleXml),
    ...(dgmRecolorsPictures(a.dataXml) ? { recolor: true as const } : {}),
  }
  let places: ReturnType<typeof slotsOf> = {}
  if (layout && a.drawingXml) {
    const laid = layDiagramOut(layout, a.dataXml, a.cx, a.cy, {
      version: DGM_LAYOUT_VERSION,
      colorsXml: a.colorsXml,
      quickStyleXml: a.quickStyleXml,
      face: a.face,
    })
    if (laid.drawing === a.drawingXml) {
      return {
        layout,
        version: DGM_LAYOUT_VERSION,
        items,
        drawn: laid.drawing,
        nodes: laid.nodes,
        ids: laid.ids,
        foreign: true,
        ...keys,
        ...slotsOf(laid.slots),
      }
    }
    places = slotsOf(laid.slots)
  }
  return {
    layout,
    version: DGM_LAYOUT_VERSION,
    items,
    drawn: a.drawingXml ?? '',
    nodes: layout && a.drawingXml ? cachedDrawingNodes(a.drawingXml, a.dataXml, tree) : [],
    ids: outlineIds(tree),
    foreign: true,
    cached: true,
    ...(dgmRightToLeft(a.dataXml) ? { rtl: true as const } : {}),
    // the choices the two galleries mark, which the file's own drawing already shows
    ...keys,
    // where this app would lay the places out: close to where the file's own drawing has them
    ...places,
    ...(layout ? {} : { textOnly: true as const }),
  }
}

/**
 * The data part with other text in the points named, and nothing else moved: a point keeps
 * its properties, and its text the look of its first run. Null when a point is not a node.
 */
export function setDgmNodeTexts(
  dataXml: string,
  texts: ReadonlyMap<string, string>,
): string | null {
  const nodes = new Map<string, DgmDataNode>()
  const index = (list: readonly DgmDataNode[]): void =>
    list.forEach((n) => {
      nodes.set(n.modelId, n)
      index(n.children ?? [])
    })
  const tree = readDgmDataTree(dataXml)
  index(tree)
  if ([...texts.keys()].some((id) => !nodes.has(id))) return null
  const look = tree[0]?.runProps
  const next = dataXml.replace(PT, (pt, attrs: string) => {
    const id = attr(attrs, 'modelId')
    const text = id == null ? undefined : texts.get(id)
    const node = id == null ? undefined : nodes.get(id)
    const type = attr(attrs, 'type')
    if (text == null || !node || (type != null && type !== 'node' && type !== 'asst')) return pt
    const written = nodeTextXml(
      text,
      node.runProps ?? (node.text ? undefined : look),
      keptSoftBreaks(node, text),
    )
    if (/<dgm:t\b[^>]*>[\s\S]*<\/dgm:t>|<dgm:t\/>/.test(pt))
      return pt.replace(/<dgm:t\b[^>]*>[\s\S]*<\/dgm:t>|<dgm:t\/>/, () => written)
    return pt.endsWith('/>')
      ? `${pt.slice(0, -2)}>${written}</dgm:pt>`
      : pt.replace(/<\/dgm:pt>$/, () => `${written}</dgm:pt>`)
  })
  return clearFilledPlaceholders(next)
}

const PLAIN_FILL = /<a:solidFill>[\s\S]*?<\/a:solidFill>/g
const PLAIN_LINE = /<a:ln\b[^>]*?(?:\/>|>\s*(?:<a:solidFill>[\s\S]*?<\/a:solidFill>)?\s*<\/a:ln>)/g

/**
 * Whether the data part gives a shape a look this app's layouts do not draw: a picture, a
 * gradient, an effect or a place of its own on a node, or a size, place or look set by
 * hand on a point that presents one. The application that made the diagram draws these
 * from the data; a drawing this app lays out would show the diagram without them. So
 * does a quick style other than the flat one.
 */
export function hasUndrawnLook(dataXml: string): boolean {
  // a quick style with effects or 3-D: this app draws every style flat
  const style = dgmBaseId(/\bqsTypeId="([^"]*)"/.exec(dataXml)?.[1] ?? '')
  if (style && !/\/quickstyle\/simple1?$/.test(style)) return true
  for (const m of dataXml.matchAll(PT)) {
    const type = attr(m[1]!, 'type')
    const body = m[2] ?? ''
    const spPr = /<dgm:spPr\b[^>]*>([\s\S]*?)<\/dgm:spPr>/.exec(body)?.[1] ?? ''
    if (type === 'pres') {
      if (/<dgm:prSet\b[^>]*\scust\w+="/.test(body) || spPr.trim()) return true
    } else if (type == null || type === 'node' || type === 'asst') {
      if (spPr.replace(PLAIN_LINE, '').replace(PLAIN_FILL, '').trim()) return true
    }
  }
  return false
}
