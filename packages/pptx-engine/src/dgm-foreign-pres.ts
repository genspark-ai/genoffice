/**
 * The presentation of a diagram another application made, kept whole through an edit of its
 * items. PowerPoint drops the pictures of a diagram whose presentation points no longer
 * cover its items, so after an edit the points are completed here from what the file's own
 * presentation already says: a new item gets the points an item beside it has, under the
 * names those have, and the points are put in the items' order. The definition is not read.
 */
import { readDgmDataTree, type DgmDataNode } from './dgm-model'
import { attrOf, joinData, setAttr, splitData, type DataParts } from './dgm-nodes'

interface Pres {
  id: string
  xml: string
  of: string
  name: string
  label?: string
}

const PR_SET = /<dgm:prSet\b([^>]*?)(\/?)>/
const SP_PR = /<dgm:spPr\b[^>]*?(?:\/>|>[\s\S]*?<\/dgm:spPr>)/
const newId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`

const presOfPt = (p: DataParts['pts'][number]): Pres | null => {
  const attrs = PR_SET.exec(p.xml)?.[1] ?? ''
  const name = attrOf(attrs, 'presName')
  return p.type === 'pres' && p.assoc && name != null
    ? { id: p.id, xml: p.xml, of: p.assoc, name, label: attrOf(attrs, 'presStyleLbl') }
    : null
}

const withPrSet = (xml: string, set: Record<string, string>): string =>
  xml.replace(PR_SET, (tag) =>
    Object.entries(set).reduce((t, [name, value]) => setAttr(t, name, value), tag),
  )

type Kind = 'node' | 'asst'

interface Item {
  node: DgmDataNode
  depth: number
  kind: Kind
  up?: Item
  /** the points made for it, in the order the presentation has them */
  own: Pres[]
  /** how deep the presentation has it, when it has it at all */
  wasDepth?: number
}

interface Pattern {
  ref: Item
  /** the point that leads to the item and the one that follows it, where its level has them */
  lead?: Pres
  gap?: Pres
}

interface Read {
  d: DataParts
  tree: DgmDataNode[]
  pres: Pres[]
  items: Map<string, Item>
  parent: Map<string, string>
  kids: Map<string, string[]>
  /** the transitions to and after each item */
  trans: Map<string, { par?: string; sib?: string }>
  /** the points of each top-level item that has any, by the item's id */
  groups: Map<string, Pres[]>
  /** the point the top-level items' points hang from */
  holder: string
  presId: string
  /** the layout gives an item under another points of its own */
  nested: boolean
}

// PowerPoint's layouts that give an item under another points of its own, by the name of the
// definition: with nothing under any item yet, the presentation itself does not tell
const LEVELLED = /\/layout\/(?:orgChart1|hierarchy3)(?:#\d+)?$/

const levelKey = (depth: number, kind: Kind): string => `${depth}${kind}`

/**
 * The presentation as the file has it: each item's points, under one point for the top-level
 * items and, where the layout draws the items under an item, under a point of that item's.
 */
function read(dataXml: string): Read | null {
  const d = splitData(dataXml)
  if (!d) return null
  const tree = readDgmDataTree(dataXml)
  const live = new Set(d.pts.filter((p) => p.type !== 'pres').map((p) => p.id))
  const pres = d.pts.flatMap((p) => presOfPt(p) ?? []).filter((p) => live.has(p.of))
  const ids = new Set(pres.map((p) => p.id))
  const byId = new Map(pres.map((p) => [p.id, p]))
  const parent = new Map<string, string>()
  const ord = new Map<string, number>()
  let presId = ''
  for (const c of d.cxns) {
    if (c.type !== 'presParOf' || !c.src || !c.dest || !ids.has(c.src) || !ids.has(c.dest)) continue
    parent.set(c.dest, c.src)
    ord.set(c.dest, Number(attrOf(/<dgm:cxn\b([^>]*)/.exec(c.xml)?.[1] ?? '', 'srcOrd') ?? 0))
    presId ||= attrOf(/<dgm:cxn\b([^>]*)/.exec(c.xml)?.[1] ?? '', 'presId') ?? ''
  }
  const kids = new Map<string, string[]>()
  for (const p of pres) {
    const up = parent.get(p.id)
    if (up) kids.set(up, [...(kids.get(up) ?? []), p.id])
  }
  for (const list of kids.values()) list.sort((a, b) => (ord.get(a) ?? 0) - (ord.get(b) ?? 0))
  const items = new Map<string, Item>()
  const index = (list: readonly DgmDataNode[], depth: number, up?: Item): void =>
    list.forEach((node) => {
      const item: Item = {
        node,
        depth,
        kind: node.asst ? 'asst' : 'node',
        own: [],
        ...(up ? { up } : {}),
      }
      items.set(node.modelId, item)
      index(node.children ?? [], depth + 1, item)
    })
  index(tree, 1)
  for (const p of pres) items.get(p.of)?.own.push(p)
  for (const item of items.values()) {
    if (!item.own.length) continue
    const over = new Set<string>()
    for (let at = parent.get(item.own[0]!.id); at; at = parent.get(at)) {
      const of = byId.get(at)!.of
      if (of !== item.node.modelId && items.has(of)) over.add(of)
    }
    item.wasDepth = over.size + 1
  }
  const trans = new Map<string, { par?: string; sib?: string }>()
  for (const c of d.cxns)
    if ((!c.type || c.type === 'parOf') && c.dest)
      trans.set(c.dest, { ...(c.par ? { par: c.par } : {}), ...(c.sib ? { sib: c.sib } : {}) })
  const groups = new Map<string, Pres[]>()
  for (const node of tree) {
    const item = items.get(node.modelId)!
    if (item.own.length && item.wasDepth === 1) groups.set(node.modelId, item.own)
  }
  const sibs = new Set(tree.flatMap((n) => trans.get(n.modelId)?.sib ?? []))
  const heads = [...groups.values()].flat().filter((p) => {
    const up = parent.get(p.id)
    return up != null && byId.get(up)!.of !== p.of
  })
  const gaps = pres.filter(
    (p) => sibs.has(p.of) && !items.has(byId.get(parent.get(p.id) ?? '')?.of ?? ''),
  )
  const holders = new Set([...heads, ...gaps].map((p) => parent.get(p.id)))
  const [holder] = [...holders]
  if (!groups.size || holders.size !== 1 || !holder || !presId) return null
  const nested =
    LEVELLED.test(presId) || [...items.values()].some((item) => (item.wasDepth ?? 1) > 1)
  return { d, tree, pres, items, parent, kids, trans, groups, holder, presId, nested }
}

/** Whether the presentation of a data part is one this module can keep whole through an edit */
export const canCompleteDgmPresentation = (dataXml: string): boolean =>
  completeDgmPresentation(dataXml) != null

/**
 * The data part with its presentation covering its items as they are now. Null when the
 * presentation is not of a form this module completes, or says nothing of how an item at a
 * level, or the place for the items under one, is presented.
 */
export function completeDgmPresentation(dataXml: string): string | null {
  const r = read(dataXml)
  if (!r) return null
  const { d, tree, pres, items, parent, kids, trans, groups, holder } = r
  const byId = new Map(pres.map((p) => [p.id, p]))
  const stays = (item: Item): boolean => item.own.length > 0 && item.wasDepth === item.depth
  const headsOf = (item: Item): Pres[] =>
    item.own.filter((p) => byId.get(parent.get(p.id) ?? '')?.of !== item.node.modelId)
  // what a level's items look like, and which of an item's points holds the items under it:
  // told by the items that are where they were
  const patterns = new Map<string, Pattern>()
  const places = new Map<string, string>()
  const transOf = (item: Item, which: 'par' | 'sib'): Pres | undefined => {
    const id = trans.get(item.node.modelId)?.[which]
    const at = parent.get(headsOf(item)[0]?.id ?? '')
    return id == null ? undefined : pres.find((p) => p.of === id && parent.get(p.id) === at)
  }
  for (const item of items.values()) {
    if (!stays(item)) continue
    const key = levelKey(item.depth, item.kind)
    const had = patterns.get(key)
    const lead = transOf(item, 'par')
    const gap = transOf(item, 'sib')
    patterns.set(key, {
      ref: had?.ref ?? item,
      ...((had?.lead ?? lead) ? { lead: had?.lead ?? lead } : {}),
      ...((had?.gap ?? gap) ? { gap: had?.gap ?? gap } : {}),
    })
    const over = byId.get(parent.get(headsOf(item)[0]?.id ?? '') ?? '')
    if (item.up && over?.of === item.up.node.modelId) {
      const place = `${levelKey(item.up.depth, item.up.kind)}>${item.kind}`
      if (!places.has(place)) places.set(place, over.name)
    }
  }
  // Names that count the items (circ1, circ1Tx, circ2, ...): the number is the item's place.
  // Which names do is told from the names themselves, however many items still have points:
  // with several, a name whose number differs from item to item; with one, every name that
  // carries the one number its points share.
  const shapeOf = (name: string): string | null =>
    /\d/.test(name) ? name.replace(/\d+/, '#') : null
  const numbers = new Map<string, string[]>()
  for (const group of groups.values())
    for (const p of group) {
      const shape = shapeOf(p.name)
      if (shape) numbers.set(shape, [...(numbers.get(shape) ?? []), /\d+/.exec(p.name)![0]])
    }
  const alone = groups.size === 1
  const shared = new Set([...numbers.values()].flat())
  const counted = new Set(
    [...numbers]
      // places are counted from one: a lone name that ends in 0 is no count
      .filter(([, of]) =>
        alone ? shared.size === 1 && !shared.has('0') : new Set(of).size === of.length,
      )
      .map(([shape]) => shape),
  )
  const added = new Set<string>()
  const up = new Map<string, string>()
  const below = new Map<string, string[]>()
  // what shows which point, as the pattern's points show the pattern's item
  const shows = new Map<string, Array<{ src: string; srcOrd: string; destOrd: string }>>()
  for (const c of d.cxns) {
    if (c.type !== 'presOf' || !c.src || !c.dest) continue
    const a = /<dgm:cxn\b([^>]*)/.exec(c.xml)?.[1] ?? ''
    shows.set(c.dest, [
      ...(shows.get(c.dest) ?? []),
      { src: c.src, srcOrd: attrOf(a, 'srcOrd') ?? '0', destOrd: attrOf(a, 'destOrd') ?? '0' },
    ])
  }
  const clone = (from: Pres, of: string): Pres => {
    const id = newId()
    const xml = withPrSet(from.xml.replace(/modelId="[^"]*"/, `modelId="${id}"`), {
      presAssocID: of,
    }).replace(SP_PR, '<dgm:spPr/>')
    const p = { ...from, id, of, xml }
    added.add(id)
    byId.set(id, p)
    const own = (shows.get(from.id) ?? []).filter((s) => s.src === from.of)
    if (own.length)
      shows.set(
        id,
        own.map((s) => ({ ...s, src: of })),
      )
    return p
  }
  /** The points of an item as they stand after the edit: its own, or those of its level's pattern */
  const groupOf = (item: Item): Pres[] | null => {
    const mine = (p: Pres): boolean => p.of === item.node.modelId
    if (stays(item)) {
      for (const p of item.own)
        below.set(
          p.id,
          (kids.get(p.id) ?? []).filter((k) => mine(byId.get(k)!)),
        )
      return item.own
    }
    const pattern = patterns.get(levelKey(item.depth, item.kind))
    if (!pattern) return null
    const swap = new Map<string, Pres>()
    const group = pattern.ref.own.map((p) => {
      const made = clone(p, item.node.modelId)
      swap.set(p.id, made)
      return made
    })
    for (const p of pattern.ref.own) {
      const inside = swap.get(parent.get(p.id) ?? '')
      if (inside) {
        up.set(swap.get(p.id)!.id, inside.id)
        below.set(inside.id, [...(below.get(inside.id) ?? []), swap.get(p.id)!.id])
      }
    }
    return group
  }
  /** Puts the points of `list` under `into`, among the points `into` has of its own; false when it cannot */
  const place = (list: readonly DgmDataNode[], into: string, top: boolean): boolean => {
    const order: string[] = []
    for (const [i, node] of list.entries()) {
      const item = items.get(node.modelId)!
      const group = groupOf(item)
      if (!group) {
        // a layout that draws what is under an item in the item's own shapes has no points for it
        if (r.nested) return false
        continue
      }
      const pattern = patterns.get(levelKey(item.depth, item.kind))
      const link = (which: 'par' | 'sib', from: Pres | undefined): void => {
        const id = trans.get(node.modelId)?.[which]
        if (!from || !id) return
        const has = stays(item) ? pres.find((p) => p.of === id) : undefined
        const point = has ?? clone(from, id)
        up.set(point.id, into)
        order.push(point.id)
      }
      link('par', pattern?.lead)
      if (top)
        for (const p of group) {
          const shape = shapeOf(p.name)
          if (!shape || !counted.has(shape)) continue
          const name = shape.replace('#', String(i + 1))
          if (name !== p.name)
            byId.set(p.id, { ...p, name, xml: withPrSet(p.xml, { presName: name }) })
        }
      for (const p of group)
        if (!up.has(p.id) && (added.has(p.id) || byId.get(parent.get(p.id) ?? '')?.of !== p.of)) {
          up.set(p.id, into)
          order.push(p.id)
        }
      if (i < list.length - 1) link('sib', pattern?.gap)
      // the items under it, each kind in the place its level keeps for that kind
      const under = new Map<string, DgmDataNode[]>()
      for (const child of node.children ?? []) {
        const kind: Kind = child.asst ? 'asst' : 'node'
        if (!patterns.has(levelKey(item.depth + 1, kind))) {
          if (r.nested) return false
          continue
        }
        const name = places.get(`${levelKey(item.depth, item.kind)}>${kind}`)
        const at = group.find((p) => p.name === name)
        if (!at) return false
        under.set(at.id, [...(under.get(at.id) ?? []), child])
      }
      for (const [at, children] of under) if (!place(children, at, false)) return false
    }
    // the place's other points stay where they were about the items' points
    const of = byId.get(into)!.of
    const was = kids.get(into) ?? []
    const others = added.has(into) ? [] : was.filter((id) => byId.get(id)!.of === of)
    const at = was.findIndex((id) => !others.includes(id))
    const before = others.filter((id) => was.indexOf(id) < (at < 0 ? was.length : at))
    below.set(into, [...before, ...order, ...others.filter((id) => !before.includes(id))])
    return true
  }
  if (!place(tree, holder, true)) return null
  const kept = new Set<string>()
  const inOrder: Pres[] = []
  const visit = (id: string): void => {
    const p = byId.get(id)
    if (!p || kept.has(id)) return
    kept.add(id)
    inOrder.push(p)
    ;(below.get(id) ?? kids.get(id) ?? []).forEach(visit)
  }
  pres.filter((p) => !parent.has(p.id)).forEach((p) => visit(p.id))
  // A label counts what it is on: its points, or the items they are for where the file has
  // an item's several points of one label share a number. One the file leaves uncounted stays so.
  const uncounted = new Set(
    pres.filter((p) => p.label && /presStyleCnt="0"/.test(p.xml)).map((p) => p.label!),
  )
  const idx = (p: Pres): string => attrOf(PR_SET.exec(p.xml)?.[1] ?? '', 'presStyleIdx') ?? ''
  const byItem = new Set<string>()
  const numbered = new Map<string, Map<string, Set<string>>>()
  for (const p of pres) {
    if (!p.label || uncounted.has(p.label)) continue
    const of = numbered.get(p.label) ?? new Map<string, Set<string>>()
    of.set(p.of, (of.get(p.of) ?? new Set()).add(idx(p)))
    numbered.set(p.label, of)
  }
  for (const [label, of] of numbered) {
    const several = pres.filter((p) => p.label === label).length > of.size
    if (several && [...of.values()].every((n) => n.size === 1)) byItem.add(label)
  }
  const unit = (p: Pres): string => (byItem.has(p.label!) ? p.of : p.id)
  const units = new Map<string, string[]>()
  for (const p of inOrder) {
    if (!p.label) continue
    const list = units.get(p.label) ?? []
    if (!list.includes(unit(p))) list.push(unit(p))
    units.set(p.label, list)
  }
  const pts = inOrder.map((p) => {
    if (!p.label || uncounted.has(p.label)) return p.xml
    const list = units.get(p.label)!
    return withPrSet(p.xml, {
      presStyleIdx: String(list.indexOf(unit(p))),
      presStyleCnt: String(list.length),
    })
  })
  const cxn = (type: string, src: string, dest: string, srcOrd: string | number, destOrd: string) =>
    `<dgm:cxn modelId="${newId()}" type="${type}" srcId="${src}" destId="${dest}" srcOrd="${srcOrd}" destOrd="${destOrd}" presId="${r.presId}"/>`
  const liveSrc = new Set(d.pts.filter((p) => p.type !== 'pres').map((p) => p.id))
  const presCxns: string[] = []
  for (const p of inOrder) {
    for (const s of shows.get(p.id) ?? [])
      if (liveSrc.has(s.src)) presCxns.push(cxn('presOf', s.src, p.id, s.srcOrd, s.destOrd))
    ;(below.get(p.id) ?? kids.get(p.id) ?? []).forEach((kid, i) => {
      if (kept.has(kid)) presCxns.push(cxn('presParOf', p.id, kid, i, '0'))
    })
  }
  return joinData(
    d,
    [...d.pts.filter((p) => p.type !== 'pres').map((p) => p.xml), ...pts],
    [
      ...d.cxns.filter((c) => c.type !== 'presOf' && c.type !== 'presParOf').map((c) => c.xml),
      ...presCxns,
    ],
  )
}

const IMAGE_PLACE = /ImgPlace\d*$/

/**
 * The presentation point a picture goes on for `of` (an item, or the document point): the
 * one the other application's colours call a place for an image. Undefined when it has none.
 */
export function foreignPicturePlace(dataXml: string, of: string): string | undefined {
  const d = splitData(dataXml)
  return d?.pts
    .flatMap((p) => presOfPt(p) ?? [])
    .find((p) => p.of === of && IMAGE_PLACE.test(p.label ?? ''))?.id
}

/** The data part with a fill, or with null no fill, on a presentation point's shape */
export function withPresFill(dataXml: string, presId: string, fill: string | null): string | null {
  const d = splitData(dataXml)
  const pt = d?.pts.find((p) => p.id === presId)
  if (!d || !pt) return null
  const spPr = fill ? `<dgm:spPr>${fill}</dgm:spPr>` : '<dgm:spPr/>'
  const next = SP_PR.test(pt.xml)
    ? pt.xml.replace(SP_PR, () => spPr)
    : pt.xml.replace('</dgm:pt>', () => `${spPr}</dgm:pt>`)
  return joinData(
    d,
    d.pts.map((p) => (p === pt ? next : p.xml)),
    d.cxns.map((c) => c.xml),
  )
}

/** Of a layout's places for pictures, those the other application's presentation has a point for */
export function foreignPictureSlots<T extends { path?: number[] }>(
  slots: readonly T[],
  dataXml: string,
): T[] {
  const tree = readDgmDataTree(dataXml)
  const doc = splitData(dataXml)?.pts.find((p) => p.type === 'doc')?.id
  return slots.filter((slot) => {
    const of = slot.path ? tree[slot.path[0]!]?.modelId : doc
    return of != null && foreignPicturePlace(dataXml, of) != null
  })
}
