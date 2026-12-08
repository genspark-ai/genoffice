/**
 * The nodes of a diagram's data part as the SmartArt Design tab edits them: added, moved,
 * promoted, demoted and removed by their place in the tree, the look a node's own point
 * states, and where the drawing shows each node. No package plumbing.
 */
import { dgmLayoutTakesDirection, dgmRightToLeft, mirrorDgmDrawing } from './dgm-direction'
import { besideId, buildDgmDrawingXml, dgmPictureSlots } from './dgm-layouts'
import { dgmColorChoiceOf } from './dgm-colors'
import { paletteDrawing } from './dgm-palette'
import { dgmQuickStyleOf, styledDgmDrawing } from './dgm-quick-styles'
import { dgmRecolorsPictures } from './dgm-recolor'
import {
  DGM_COLORS_ID,
  dgmBaseId,
  dgmNodeLabel,
  dgmPartId,
  nodeTextXml,
  readDgmColors,
  readDgmDataTree,
  type DgmDataNode,
  type DgmDrawingOptions,
  type DgmLayoutKey,
  keptSoftBreaks,
  textParagraphs,
} from './dgm-model'

/** A node's place in the tree: its index among the top-level nodes, then among each parent's children */
export type DgmNodePath = readonly number[]

export const DGM_NODE_ACTIONS = [
  'addAfter',
  'addBefore',
  'addAbove',
  'addBelow',
  'addBullet',
  'addAssistant',
  'promote',
  'demote',
  'moveBefore',
  'moveAfter',
  'delete',
  'setText',
] as const
export type DgmNodeAction = (typeof DGM_NODE_ACTIONS)[number]

export const DGM_MAX_DEPTH = 5

interface EditNode {
  /** the point this node already is; a new point when left out */
  id?: string
  text: string
  /** an assistant of the item it is under: an existing point keeps its kind, a new one is written so */
  asst?: true
  children: EditNode[]
}

const toEdit = (n: DgmDataNode): EditNode => ({
  id: n.modelId,
  text: n.text,
  ...(n.asst ? { asst: true as const } : {}),
  children: (n.children ?? []).map(toEdit),
})

const siblingsAt = (tree: EditNode[], path: DgmNodePath): EditNode[] | null => {
  let list = tree
  for (const i of path.slice(0, -1)) {
    const next = list[i]
    if (!next) return null
    list = next.children
  }
  return path.length && list[path[path.length - 1]!] ? list : null
}

interface FlatNode {
  node: EditNode
  level: number
}

const flatten = (tree: readonly EditNode[], level = 0): FlatNode[] =>
  tree.flatMap((node) => [{ node, level }, ...flatten(node.children, level + 1)])

/** An outline back to a tree: a line hangs under the nearest line above it that is shallower */
function unflatten(lines: readonly FlatNode[]): EditNode[] {
  const roots: EditNode[] = []
  const stack: EditNode[] = []
  for (const { node, level } of lines) {
    const depth = Math.min(level, stack.length)
    const copy: EditNode = { ...node, children: [] }
    stack.length = depth
    const parent = stack[depth - 1]
    if (parent) parent.children.push(copy)
    else roots.push(copy)
    stack.push(copy)
  }
  return roots
}

const depthUnder = (n: EditNode): number =>
  n.children.length ? 1 + Math.max(...n.children.map(depthUnder)) : 0

/**
 * The tree after an action on the node at `path`, and where that node (or the one added)
 * is then. Null when the action does not apply there: no such node, nothing above to go
 * under, the first or last of its siblings, the only node left.
 */
function editTree(
  tree: EditNode[],
  action: DgmNodeAction,
  path: DgmNodePath,
  opts: { text?: string; keepChildren?: boolean },
): { tree: EditNode[]; path: number[] } | null {
  const list = siblingsAt(tree, path)
  if (!list) return null
  const at = path[path.length - 1]!
  const node = list[at]!
  const up = path.slice(0, -1)
  // beside or above an assistant the shape added is an assistant too, as PowerPoint adds it
  const blank = (): EditNode => ({ text: opts.text ?? '', children: [] })
  const peer = (): EditNode => (node.asst && up.length ? { ...blank(), asst: true } : blank())
  switch (action) {
    case 'addAfter':
      list.splice(at + 1, 0, peer())
      return { tree, path: [...up, at + 1] }
    case 'addBefore':
      list.splice(at, 0, peer())
      return { tree, path: [...up, at] }
    case 'addAbove':
      if (path.length + depthUnder(node) >= DGM_MAX_DEPTH) return null
      list[at] = { ...peer(), children: [node] }
      return { tree, path: [...path] }
    case 'addAssistant':
      if (path.length >= DGM_MAX_DEPTH) return null
      node.children.push({ ...blank(), asst: true })
      return { tree, path: [...path, node.children.length - 1] }
    case 'addBelow':
    case 'addBullet':
      if (path.length >= DGM_MAX_DEPTH) return null
      node.children.push(blank())
      return { tree, path: [...path, node.children.length - 1] }
    case 'moveBefore':
    case 'moveAfter': {
      const to = action === 'moveBefore' ? at - 1 : at + 1
      if (to < 0 || to >= list.length) return null
      list[at] = list[to]!
      list[to] = node
      return { tree, path: [...up, to] }
    }
    case 'delete': {
      const kept = opts.keepChildren ? node.children : []
      if (!up.length && list.length + kept.length <= 1) return null
      list.splice(at, 1, ...kept)
      return { tree, path: [...up, Math.max(0, Math.min(at, list.length - 1))] }
    }
    case 'setText':
      if (opts.text == null || opts.text === node.text) return null
      node.text = opts.text
      return { tree, path: [...path] }
    case 'promote':
    case 'demote': {
      // as in an outline: the node moves a level with what is under it, and what follows it
      // at a deeper level is then under it
      const lines = flatten(tree)
      const first = lines.findIndex((l) => l.node === node)
      const level = lines[first]!.level
      let end = first + 1
      while (end < lines.length && lines[end]!.level > level) end++
      if (action === 'promote' && level === 0) return null
      if (action === 'demote') {
        if (at === 0 || path.length + depthUnder(node) >= DGM_MAX_DEPTH) return null
      }
      const by = action === 'promote' ? -1 : 1
      for (let i = first; i < end; i++) lines[i] = { ...lines[i]!, level: lines[i]!.level + by }
      const next = unflatten(lines)
      const found = pathOfLine(next, first)
      return found ? { tree: next, path: found } : null
    }
  }
}

function pathOfLine(tree: readonly EditNode[], line: number): number[] | null {
  let seen = 0
  const walk = (list: readonly EditNode[], prefix: number[]): number[] | null => {
    for (const [i, n] of list.entries()) {
      if (seen++ === line) return [...prefix, i]
      const deeper = walk(n.children, [...prefix, i])
      if (deeper) return deeper
    }
    return null
  }
  return walk(tree, [])
}

const newModelId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`
const EMPTY_TEXT = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t>'
export const PT_RE = /<dgm:pt\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:pt>)/g
const CXN_RE = /<dgm:cxn\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:cxn>)/g
export const attrOf = (attrs: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)?.[1]
export const setAttr = (tag: string, name: string, value: string): string =>
  new RegExp(`\\s${name}="[^"]*"`).test(tag)
    ? tag.replace(new RegExp(`(\\s${name}=")[^"]*"`), (_m, head: string) => `${head}${value}"`)
    : tag.replace(/^<([\w:]+)/, (_m, name0: string) => `<${name0} ${name}="${value}"`)

export interface DataParts {
  head: string
  tail: string
  pts: Array<{ xml: string; id: string; type?: string; assoc?: string }>
  cxns: Array<{
    xml: string
    id: string
    type?: string
    src?: string
    dest?: string
    par?: string
    sib?: string
  }>
}

export function splitData(dataXml: string): DataParts | null {
  const ptsAt = dataXml.indexOf('<dgm:ptLst>')
  const ptsEnd = dataXml.indexOf('</dgm:ptLst>')
  const cxnsAt = dataXml.indexOf('<dgm:cxnLst>')
  const cxnsEnd = dataXml.indexOf('</dgm:cxnLst>')
  if (ptsAt < 0 || ptsEnd < ptsAt || cxnsAt < ptsEnd || cxnsEnd < cxnsAt) return null
  return {
    head: dataXml.slice(0, ptsAt),
    tail: dataXml.slice(cxnsEnd),
    pts: [...dataXml.slice(ptsAt, ptsEnd).matchAll(PT_RE)].map((m) => ({
      xml: m[0],
      id: attrOf(m[1]!, 'modelId') ?? '',
      type: attrOf(m[1]!, 'type'),
      assoc: /\bpresAssocID="([^"]*)"/.exec(m[0])?.[1],
    })),
    cxns: [...dataXml.slice(cxnsAt, cxnsEnd).matchAll(CXN_RE)].map((m) => ({
      xml: m[0],
      id: attrOf(m[1]!, 'modelId') ?? '',
      type: attrOf(m[1]!, 'type'),
      src: attrOf(m[1]!, 'srcId'),
      dest: attrOf(m[1]!, 'destId'),
      par: attrOf(m[1]!, 'parTransId'),
      sib: attrOf(m[1]!, 'sibTransId'),
    })),
  }
}

export const joinData = (d: DataParts, pts: string[], cxns: string[]): string =>
  `${d.head}<dgm:ptLst>${pts.join('')}</dgm:ptLst><dgm:cxnLst>${cxns.join('')}${d.tail}`

/**
 * The data part with its nodes in a new tree. A node that stays keeps its point, with its
 * properties and text as written, its transitions and its connection, now under its new
 * parent at its new place; a new node is written with the look of the first. Presentation
 * points go with the points they present, unless `dropPres`: the application that lays the
 * diagram out makes the rest again.
 */
function writeTree(
  dataXml: string,
  tree: readonly EditNode[],
  opts: { dropPres?: boolean; newId?: () => string } = {},
): { xml: string; ids: Map<EditNode, string> } | null {
  const d = splitData(dataXml)
  const doc = d?.pts.find((p) => p.type === 'doc')
  if (!d || !doc) return null
  const newId = opts.newId ?? newModelId
  const ptById = new Map(d.pts.map((p) => [p.id, p]))
  const old = new Map<string, DgmDataNode>()
  const index = (nodes: readonly DgmDataNode[]): void => {
    for (const n of nodes) {
      old.set(n.modelId, n)
      index(n.children ?? [])
    }
  }
  const oldTree = readDgmDataTree(dataXml)
  index(oldTree)
  const cxnById = new Map(d.cxns.map((c) => [c.id, c]))
  const look = oldTree[0]?.runProps
  const outPts: string[] = [doc.xml]
  const outCxns: string[] = []
  const kept = new Set<string>([doc.id])
  const ids = new Map<EditNode, string>()
  // The kind of a point follows its place under an item. One that an edit leaves at the top
  // keeps the kind it has, as PowerPoint keeps a promoted assistant's: it is drawn as any
  // item there.
  const ofKind = (pt: string, asst: boolean, top: boolean): string => {
    const open = /^<dgm:pt\b[^>]*>/.exec(pt)![0]
    if (top || /\stype="asst"/.test(open) === asst) return pt
    const plain = open.replace(/\stype="(?:asst|node)"/, '')
    const next = asst ? plain.replace(/\/?>$/, (end) => ` type="asst"${end}`) : plain
    return next + pt.slice(open.length)
  }
  const add = (parentId: string, nodes: readonly EditNode[], top = true): void => {
    nodes.forEach((node, order) => {
      const asst = !top && !!node.asst
      const was = node.id ? old.get(node.id) : undefined
      const wasPt = was ? ptById.get(was.modelId) : undefined
      const wasCxn = was?.cxnId ? cxnById.get(was.cxnId) : undefined
      if (was && wasPt && wasCxn) {
        kept.add(was.modelId)
        ids.set(node, was.modelId)
        outPts.push(
          ofKind(
            was.text === node.text
              ? wasPt.xml
              : wasPt.xml.replace(/<dgm:t>[\s\S]*<\/dgm:t>|<dgm:t\/>/, () =>
                  // an item that had no text had no run to say how its text looks
                  nodeTextXml(
                    node.text,
                    was.runProps ?? (was.text ? undefined : look),
                    keptSoftBreaks(was, node.text),
                  ),
                ),
            asst,
            top,
          ),
        )
        for (const trans of [wasCxn.par, wasCxn.sib]) {
          const pt = trans ? ptById.get(trans) : undefined
          if (!pt) continue
          kept.add(pt.id)
          outPts.push(pt.xml)
        }
        const open = /^<dgm:cxn\b[^>]*>/.exec(wasCxn.xml)![0]
        const moved = setAttr(setAttr(open, 'srcId', parentId), 'srcOrd', String(order))
        outCxns.push(moved + wasCxn.xml.slice(open.length))
        add(was.modelId, node.children, false)
        return
      }
      const [nodeId, cxnId, parTrans, sibTrans] = [newId(), newId(), newId(), newId()]
      ids.set(node, nodeId)
      outPts.push(
        `<dgm:pt modelId="${nodeId}"${asst ? ' type="asst"' : ''}><dgm:prSet/><dgm:spPr/>${nodeTextXml(node.text, look)}</dgm:pt>`,
        `<dgm:pt modelId="${parTrans}" type="parTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
        `<dgm:pt modelId="${sibTrans}" type="sibTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
      )
      outCxns.push(
        `<dgm:cxn modelId="${cxnId}" srcId="${parentId}" destId="${nodeId}" srcOrd="${order}" destOrd="0" ` +
          `parTransId="${parTrans}" sibTransId="${sibTrans}"/>`,
      )
      add(nodeId, node.children, false)
    })
  }
  add(doc.id, tree)
  if (!opts.dropPres) {
    const pres = d.pts.filter((p) => p.type === 'pres' && p.assoc != null && kept.has(p.assoc))
    for (const p of pres) {
      kept.add(p.id)
      outPts.push(p.xml)
    }
    for (const c of d.cxns) {
      if (c.type !== 'presOf' && c.type !== 'presParOf') continue
      if (c.src != null && c.dest != null && kept.has(c.src) && kept.has(c.dest))
        outCxns.push(c.xml)
    }
  }
  return { xml: joinData(d, outPts, outCxns), ids }
}

/** The data part after an action on one node, and where that node is then; null when it does not apply. */
export function editDgmDataNode(
  dataXml: string,
  action: DgmNodeAction,
  path: DgmNodePath,
  opts: { text?: string; keepChildren?: boolean; newId?: () => string } = {},
): { xml: string; path: number[] } | null {
  const edited = editTree(readDgmDataTree(dataXml).map(toEdit), action, path, opts)
  if (!edited) return null
  const written = writeTree(dataXml, edited.tree, opts.newId ? { newId: opts.newId } : {})
  return written ? { xml: written.xml, path: edited.path } : null
}

/** Whether an action applies to the node at `path` of these items, for a control's enabled state */
export function canEditDgmNode(
  items: ReadonlyArray<{ text: string; children?: unknown[] }>,
  action: DgmNodeAction,
  path: DgmNodePath,
  /** the ids of the items in outline order, and which of them are assistants */
  kinds: { ids?: readonly string[]; assts?: readonly string[] } = {},
): boolean {
  // the same tree the edit works on: an item is told from an assistant here as it is there
  const assts = new Set(kinds.assts ?? [])
  let line = 0
  const copy = (n: { text: string; children?: unknown[] }): EditNode => {
    const id = kinds.ids?.[line++]
    return {
      text: n.text,
      ...(id != null && assts.has(id) ? { asst: true as const } : {}),
      children: ((n.children ?? []) as Array<{ text: string; children?: unknown[] }>).map(copy),
    }
  }
  const tree = items.map(copy)
  if (action === 'setText') return siblingsAt(tree, path) != null
  return editTree(tree, action, path, {}) != null
}

export const nodeAt = (
  tree: readonly DgmDataNode[],
  path: DgmNodePath,
): DgmDataNode | undefined => {
  let list = tree
  let node: DgmDataNode | undefined
  for (const i of path) {
    node = list[i]
    if (!node) return undefined
    list = node.children ?? []
  }
  return node
}

export const srgb = (hex: string): string =>
  `<a:srgbClr val="${hex.replace(/^#/, '').slice(0, 6).toUpperCase()}"/>`

export const SP_PR = /<dgm:spPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/dgm:spPr>)/
export const SOLID = /<a:solidFill>[\s\S]*?<\/a:solidFill>/
export const LINE = /<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/

/** What the points of the nodes say of their own shape: a fill and an outline colour, by model id */
export function nodeShapeLooks(dataXml: string): Map<string, { fill?: string; line?: string }> {
  const out = new Map<string, { fill?: string; line?: string }>()
  for (const m of dataXml.matchAll(PT_RE)) {
    const type = attrOf(m[1]!, 'type')
    if (type != null && type !== 'node' && type !== 'asst') continue
    const inner = SP_PR.exec(m[0])?.[1]
    if (!inner) continue
    const line = LINE.exec(inner)?.[0]
    const paint = line ? inner.replace(line, '') : inner
    // a picture a node is filled with is drawn as its fill is
    const fill = (SOLID.exec(paint) ?? /<a:blipFill\b[\s\S]*?<\/a:blipFill>/.exec(paint))?.[0]
    const stroke = line ? SOLID.exec(line)?.[0] : undefined
    const id = attrOf(m[1]!, 'modelId')
    if (id && (fill || stroke))
      out.set(id, { ...(fill ? { fill } : {}), ...(stroke ? { line: stroke } : {}) })
  }
  return out
}

export const OWN_COLORS = DGM_COLORS_ID.replace(/accent1$/, 'accent')
export const DGM_ACCENTS = [1, 2, 3, 4, 5, 6] as const
export type DgmAccent = (typeof DGM_ACCENTS)[number]

/** Which accent of the theme one of this app's colour parts colours the nodes in; 1 for any other part */
export const colorsAccent = (colorsXml: string | null | undefined): DgmAccent => {
  const n = Number(dgmBaseId(dgmPartId(colorsXml) ?? '').slice(OWN_COLORS.length))
  return (DGM_ACCENTS as readonly number[]).includes(n) ? (n as DgmAccent) : 1
}

const SHAPE = /(<dsp:sp modelId="([^"]*)">[\s\S]*?<dsp:spPr>)([\s\S]*?)(<\/dsp:spPr>)/g

const shapeFill = (spPr: string): string | undefined => {
  const ln = LINE.exec(spPr)?.[0]
  return SOLID.exec(ln ? spPr.replace(ln, '') : spPr)?.[0]
}

/**
 * The shapes of a drawing that take a node's own fill and outline, by their place among the
 * drawing's shapes: those of the item (the one with its id and the ones named beside it)
 * that are painted as the layout paints a node; where none is, the shape with the node's id
 * when it has a fill at all, as the box of an item under another has.
 */
export function nodePaintedShapes(
  drawingXml: string,
  nodeId: string,
  nodeFill: string,
): Set<number> {
  const shapes = [...drawingXml.matchAll(SHAPE)].map((m) => ({
    id: unescapeAttr(m[2]!),
    fill: shapeFill(m[3]!),
  }))
  const ids = new Set([nodeId])
  for (let n = 1; n <= shapes.length; n++) ids.add(besideId(nodeId, n))
  const asNode = `<a:solidFill>${nodeFill}</a:solidFill>`
  const of = (keep: (s: (typeof shapes)[number]) => boolean): number[] =>
    shapes.flatMap((s, i) => (ids.has(s.id) && keep(s) ? [i] : []))
  const painted = of((s) => s.fill === asNode)
  return new Set(painted.length ? painted : of((s) => s.id === nodeId && !!s.fill))
}

/** A place for a picture, in the frame's own space (EMU); no path for the diagram's one place */
export interface DiagramPictureSlot {
  path?: number[]
  x: number
  y: number
  cx: number
  cy: number
  filled: boolean
}

export interface DiagramNodeBox {
  path: number[]
  /** in the frame's own space, EMU */
  x: number
  y: number
  cx: number
  cy: number
  rot?: number
  /** the shape that has the node's id: the one that holds its text */
  own?: true
  /** that shape shows other lines too: what is under the node, listed in it */
  more?: true
}

/**
 * The choices of Change Colors and SmartArt Styles a diagram's parts are, by their ids:
 * this app's own or PowerPoint's. Every reading of a diagram says them through this.
 */
export function dgmGalleryKeys(
  colorsXml: string | null | undefined,
  quickStyleXml: string | null | undefined,
): { colors?: string; style?: string } {
  const colors = dgmColorChoiceOf(colorsXml)?.key
  const style = dgmQuickStyleOf(quickStyleXml)?.key
  return { ...(colors ? { colors } : {}), ...(style ? { style } : {}) }
}

/**
 * A diagram in one of this app's layouts laid out: the drawing the layout makes of the
 * parts and the frame, with the fill and outline a node's own point states laid on the
 * shapes painted for that node, and where each node is drawn: the shape with its id and
 * the shapes painted for it.
 */
export function layDiagramOut(
  layout: DgmLayoutKey,
  dataXml: string,
  cx: number,
  cy: number,
  opts: DgmDrawingOptions = {},
): {
  drawing: string
  nodes: DiagramNodeBox[]
  ids: string[]
  rtl?: true
  assts?: string[]
  accent: DgmAccent
  /** the choice of Change Colors and of SmartArt Styles the diagram's parts are, where they are one */
  colors?: string
  style?: string
  /** its pictures are recoloured with it */
  recolor?: true
  slots?: DiagramPictureSlot[]
} {
  const rtl = dgmRightToLeft(dataXml)
  // a layout that is the same both ways keeps the direction and is drawn as it was
  const mirror = rtl && dgmLayoutTakesDirection(layout)
  const built = buildDgmDrawingXml(
    layout,
    dataXml,
    cx,
    cy,
    mirror ? { ...opts, mirrored: true } : opts,
  )
  const plain = mirror ? mirrorDgmDrawing(built, cx) : built
  const looks = nodeShapeLooks(dataXml)
  const nodeFill = readDgmColors(opts.colorsXml, dgmNodeLabel(layout)).fill
  const paths = new Map<string, number[]>()
  const ownParagraphs = new Map<string, number>()
  const assts: string[] = []
  const walk = (list: readonly DgmDataNode[], prefix: number[]): void => {
    list.forEach((n, i) => {
      paths.set(n.modelId, [...prefix, i])
      ownParagraphs.set(n.modelId, textParagraphs(n.text, n.softBreaks).length)
      if (n.asst) assts.push(n.modelId)
      walk(n.children ?? [], [...prefix, i])
    })
  }
  walk(readDgmDataTree(dataXml), [])
  const shapes = [...plain.matchAll(SHAPE)]
  const whole = plain.match(/<dsp:sp\b[\s\S]*?<\/dsp:sp>/g) ?? []
  const owner = new Map<number, string>()
  shapes.forEach((m, i) => {
    const id = unescapeAttr(m[2]!)
    if (paths.has(id)) owner.set(i, id)
  })
  for (const id of paths.keys())
    for (const i of nodePaintedShapes(plain, id, nodeFill)) if (!owner.has(i)) owner.set(i, id)
  const nodes: DiagramNodeBox[] = []
  for (const [i, id] of [...owner].sort((p, q) => p[0] - q[0])) {
    const m =
      /<a:xfrm\b([^>]*)><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(
        shapes[i]![3]!,
      )
    if (!m) continue
    const rot = Number(/\brot="(-?\d+)"/.exec(m[1]!)?.[1] ?? 0)
    nodes.push({
      path: paths.get(id)!,
      ...(unescapeAttr(shapes[i]![2]!) === id ? { own: true as const } : {}),
      ...(unescapeAttr(shapes[i]![2]!) === id &&
      (whole[i]?.match(/<a:p>/g)?.length ?? 0) > (ownParagraphs.get(id) ?? 1)
        ? { more: true as const }
        : {}),
      x: Number(m[2]),
      y: Number(m[3]),
      cx: Number(m[4]),
      cy: Number(m[5]),
      ...(rot ? { rot: rot / 60000 } : {}),
    })
  }
  // a place for an item's picture is part of what shows the item
  const slots = dgmPictureSlots(layout, dataXml, cx, cy).map(
    ({ item, ...slot }): DiagramPictureSlot => ({
      ...slot,
      ...(mirror ? { x: cx - slot.x - slot.cx } : {}),
      ...(item == null ? {} : { path: [item] }),
    }),
  )
  for (const slot of slots)
    if (slot.path) nodes.push({ path: slot.path, x: slot.x, y: slot.y, cx: slot.cx, cy: slot.cy })
  // the points of the items, in the order of the outline
  const ids = [...paths.keys()]
  const base = paletteDrawing(plain, opts.colorsXml, dgmNodeLabel(layout), opts.resolveColor)
  const quick = dgmQuickStyleOf(opts.quickStyleXml)
  // the style is laid on last, over the colours each shape has by then: this app's own, or
  // the one of its gallery a part of PowerPoint's stands for
  const styled = (drawing: string): string => (quick ? styledDgmDrawing(drawing, quick) : drawing)
  const said = {
    nodes,
    ids,
    ...(assts.length ? { assts } : {}),
    ...(rtl ? { rtl: true as const } : {}),
    accent: colorsAccent(opts.colorsXml),
    ...dgmGalleryKeys(opts.colorsXml, opts.quickStyleXml),
    ...(dgmRecolorsPictures(dataXml) ? { recolor: true as const } : {}),
    ...(slots.length ? { slots } : {}),
  }
  if (!looks.size) return { drawing: styled(base), ...said }
  const laid = new Map<number, { fill?: string; line?: string }>()
  for (const [id, look] of looks)
    for (const i of nodePaintedShapes(plain, id, nodeFill)) laid.set(i, look)
  let at = -1
  const drawing = base.replace(
    SHAPE,
    (whole, head: string, _id: string, body: string, tail: string) => {
      const look = laid.get(++at)
      if (!look) return whole
      let next = body
      const ln = LINE.exec(next)?.[0]
      if (look.fill) {
        const rest = ln ? next.replace(ln, '') : next
        if (SOLID.test(rest)) next = rest.replace(SOLID, () => look.fill!) + (ln ?? '')
      }
      if (look.line && ln) {
        const width = /^<a:ln\b[^>]*\bw="(\d+)"/.exec(ln)?.[1] ?? '12700'
        next = next.replace(ln, () => `<a:ln w="${width}">${look.line}</a:ln>`)
      }
      return head + next + tail
    },
  )
  return { drawing: styled(drawing), ...said }
}

export const buildDiagramDrawingXml = (
  layout: DgmLayoutKey,
  dataXml: string,
  cx: number,
  cy: number,
  opts: DgmDrawingOptions = {},
): string => layDiagramOut(layout, dataXml, cx, cy, opts).drawing

const unescapeAttr = (s: string): string =>
  s
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
