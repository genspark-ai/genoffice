/**
 * Connectors glued to shapes: where each glued end belongs, on the slide or
 * inside groups at any depth, and putting it back there after an edit.
 */
import { elementSpid } from './animation'
import { patchElementXfrm } from './generate'
import {
  connectionPoint,
  connectionSites,
  findConnectionTarget,
  outOfGroup,
} from './connection-sites'
import {
  patchConnectionXml,
  patchGroupMemberXml,
  refitGroupFrames,
  setElementConnection,
} from './index'
import type { GroupElement, Slide, SlideElement, Transform } from './types'

interface Pt {
  x: number
  y: number
}

interface Ref {
  id: number
  idx: number
}

type EndName = 'start' | 'end'
const ENDS: EndName[] = ['start', 'end']

interface Located {
  el: SlideElement
  /** the groups it sits in, outermost first */
  groups: GroupElement[]
}

interface EndState {
  ref: Ref
  /** the site on the slide and in the space the connector is written in; null when the shape is not there */
  at: { onSlide: Pt; local: Pt } | null
}

type Glue = Partial<Record<EndName, EndState>>

/** Each glued connector of a slide by its `<p:cNvPr id>`, with where its glued ends belong. */
export type ConnectorGlue = Map<number, Glue>

const hasGlue = (els: SlideElement[]): boolean =>
  els.some((el) => !!el.connection || (el.type === 'group' && hasGlue(el.children)))

/** Every object of the slide by its `<p:cNvPr id>`, through its groups; the first holder of an id keeps it. */
function locate(slide: Slide): Map<number, Located> {
  const index = new Map<number, Located>()
  const walk = (els: SlideElement[], groups: GroupElement[]): void => {
    for (const el of els) {
      const spid = groups.length ? Number(el.nvId ?? NaN) : elementSpid(el)
      // a hidden object is held as bytes only: where it is drawn is not known
      const held = el.type === 'passthrough' && el.noChip
      if (spid != null && Number.isFinite(spid) && !held && !index.has(spid)) {
        index.set(spid, { el, groups })
      }
      if (el.type === 'group') walk(el.children, [...groups, el])
    }
  }
  walk(slide.elements, [])
  return index
}

const turn = (p: Pt, rot: number): Pt => {
  if (!rot) return p
  const a = ((rot / 60000) * Math.PI) / 180
  const cos = Math.cos(a)
  const sin = Math.sin(a)
  return { x: p.x * cos - p.y * sin, y: p.x * sin + p.y * cos }
}

const childBox = (g: GroupElement) => {
  const o = g.transform.offset
  const ch = g.childOffset
  return { x: ch?.x ?? o.x, y: ch?.y ?? o.y, cx: ch?.cx || o.cx, cy: ch?.cy || o.cy }
}

/** The reverse of outOfGroup. */
function intoGroup(g: GroupElement, p: Pt): Pt {
  const t = g.transform
  const o = t.offset
  const ch = childBox(g)
  const d = turn({ x: p.x - o.x - o.cx / 2, y: p.y - o.y - o.cy / 2 }, -t.rot)
  const u = o.cx ? d.x / o.cx + 0.5 : 0.5
  const v = o.cy ? d.y / o.cy + 0.5 : 0.5
  return { x: ch.x + (t.flipH ? 1 - u : u) * ch.cx, y: ch.y + (t.flipV ? 1 - v : v) * ch.cy }
}

function endStates(cxn: Located, index: Map<number, Located>): Glue {
  const out: Glue = {}
  for (const name of ENDS) {
    const ref = cxn.el.connection?.[name]
    if (!ref) continue
    const target = index.get(ref.id)
    if (!target || target.el === cxn.el) {
      out[name] = { ref, at: null }
      continue
    }
    out[name] = { ref, at: siteOf(cxn, target, ref.idx) }
  }
  return out
}

/** One site of a shape, on the slide and in the space the connector is written in. */
function siteOf(cxn: Located, target: Located, idx: number): { onSlide: Pt; local: Pt } {
  // groups both sit in cancel out: a group moved with both in it changes nothing between them
  let shared = 0
  while (
    shared < target.groups.length &&
    shared < cxn.groups.length &&
    target.groups[shared] === cxn.groups[shared]
  ) {
    shared++
  }
  let p = connectionPoint(target.el, idx)
  for (let i = target.groups.length - 1; i >= shared; i--) p = outOfGroup(target.groups[i]!, p)
  let onSlide = p
  for (let i = shared - 1; i >= 0; i--) onSlide = outOfGroup(target.groups[i]!, onSlide)
  let local = p
  for (let i = shared; i < cxn.groups.length; i++) local = intoGroup(cxn.groups[i]!, local)
  return { onSlide, local }
}

/** Where the glued connector ends of a slide belong now; null when it has no glued connector. */
export function connectorGlue(slide: Slide): ConnectorGlue | null {
  if (!hasGlue(slide.elements)) return null
  const index = locate(slide)
  const glue: ConnectorGlue = new Map()
  for (const [spid, located] of index) {
    if (located.el.connection) glue.set(spid, endStates(located, index))
  }
  return glue
}

/** The two ends of a connector in the space it is written in: its box diagonal, flipped and turned. */
function connectorEnds(t: Transform): [Pt, Pt] {
  const o = t.offset
  const half = turn(
    { x: (t.flipH ? 1 : -1) * (o.cx / 2), y: (t.flipV ? 1 : -1) * (o.cy / 2) },
    t.rot,
  )
  const cx = o.x + o.cx / 2
  const cy = o.y + o.cy / 2
  return [
    { x: cx + half.x, y: cy + half.y },
    { x: cx - half.x, y: cy - half.y },
  ]
}

/** The box whose diagonal runs between two points at the connector's own rotation, direction in the flips. */
function boxBetween(p1: Pt, p2: Pt, rot: number): Pick<Transform, 'offset' | 'flipH' | 'flipV'> {
  const mx = (p1.x + p2.x) / 2
  const my = (p1.y + p2.y) / 2
  const settle = (v: number) => (rot && Math.abs(v) < 1e-6 ? 0 : v)
  const d = turn({ x: p1.x - mx, y: p1.y - my }, -rot)
  const dx = settle(d.x)
  const dy = settle(d.y)
  return {
    offset: {
      x: Math.round(mx - Math.abs(dx)),
      y: Math.round(my - Math.abs(dy)),
      cx: Math.round(2 * Math.abs(dx)),
      cy: Math.round(2 * Math.abs(dy)),
    },
    flipH: dx > 0,
    flipV: dy > 0,
  }
}

/** Put the glued ends of a connector at their sites; an end that is not glued stays. False when it is there already. */
function place(slide: Slide, cxn: Located, glue: Glue): boolean {
  const el = cxn.el
  const t = el.transform
  const [curStart, curEnd] = connectorEnds(t)
  const next = boxBetween(glue.start?.at?.local ?? curStart, glue.end?.at?.local ?? curEnd, t.rot)
  const o = t.offset
  const n = next.offset
  if (
    n.x === o.x &&
    n.y === o.y &&
    n.cx === o.cx &&
    n.cy === o.cy &&
    next.flipH === !!t.flipH &&
    next.flipV === !!t.flipV
  ) {
    return false
  }
  const [grp, ...above] = cxn.groups
  if (!grp) {
    el.transform = { ...t, ...next }
    el.dirtyTransform = true
    return true
  }
  el.transform = { ...t, ...next }
  if (!patchGroupMemberXml(grp, [...above, el], (xml) => patchElementXfrm(el, xml))) {
    el.transform = t
    return false
  }
  refitGroupFrames(grp, above)
  slide.structureDirty = true
  return true
}

/** Unglue ends whose shape is gone; the end stays where it is. */
function detach(slide: Slide, cxn: Located, ends: EndName[]): boolean {
  const patch = Object.fromEntries(ends.map((name) => [name, null]))
  const [grp, ...above] = cxn.groups
  if (!grp) return setElementConnection(slide, cxn.el.id, patch)
  let done = false
  const ok = patchGroupMemberXml(grp, [...above, cxn.el], (xml) => {
    const next = patchConnectionXml(xml, patch)
    done = next != null
    return next ?? xml
  })
  if (!ok || !done) return false
  const left = { ...cxn.el.connection }
  for (const name of ends) delete left[name]
  cxn.el.connection = left.start || left.end ? left : undefined
  slide.structureDirty = true
  return true
}

/** Hiding an object takes it out of the model, not out of the file: only what the bytes no longer hold is gone. */
function inBytes(slide: Slide, spid: number): boolean {
  const re = new RegExp(`<p:cNvPr\\s[^>]*\\bid=["']${spid}["']`)
  return slide.elements.some((el) => re.test(el.anchor.originalXml))
}

const apart = (a: Pt, b: Pt): boolean => Math.abs(a.x - b.x) > 0.5 || Math.abs(a.y - b.y) > 0.5

/**
 * After an edit: each connector whose glued shape went somewhere else on the
 * slide, and somewhere else relative to the connector, has its glued ends put
 * back on their sites; an end whose shape is gone is unglued and stays. `before`
 * is connectorGlue() taken before the edit. A connector the edit glued anew is
 * left to that edit. Returns how many connectors changed.
 */
export function followConnectors(slide: Slide, before: ConnectorGlue | null): number {
  if (!before?.size) return 0
  const index = locate(slide)
  let changed = 0
  for (const [spid, was] of before) {
    const cxn = index.get(spid)
    if (!cxn?.el.connection) continue
    const now = endStates(cxn, index)
    const lost: EndName[] = []
    let moved = false
    for (const name of ENDS) {
      const a = was[name]
      const b = now[name]
      if (!a?.at || !b || a.ref.id !== b.ref.id || a.ref.idx !== b.ref.idx) continue
      if (!b.at) {
        if (!inBytes(slide, a.ref.id)) lost.push(name)
      } else if (apart(a.at.onSlide, b.at.onSlide) && apart(a.at.local, b.at.local)) moved = true
    }
    const placed = moved && place(slide, cxn, now)
    const detached = lost.length > 0 && detach(slide, cxn, lost)
    if (placed || detached) changed++
  }
  return changed
}

/** Change Shape: the connectors glued to the shape let go of it and stay where they are. */
export function unglueConnectorsFrom(slide: Slide, spid: number | null): number {
  if (spid == null || !Number.isFinite(spid) || !hasGlue(slide.elements)) return 0
  let n = 0
  for (const cxn of locate(slide).values()) {
    const c = cxn.el.connection
    if (!c) continue
    const ends = ENDS.filter((name) => c[name]?.id === spid)
    if (ends.length && detach(slide, cxn, ends)) n++
  }
  return n
}

/**
 * Put the connectors glued to these top-level elements, or to anything inside
 * them, back on their sites. A connector inside one of them moved with it and
 * is left alone.
 */
export function placeConnectorsGluedTo(slide: Slide, movedIds: string[]): number {
  if (!hasGlue(slide.elements)) return 0
  const moved = new Set(slide.elements.filter((e) => movedIds.includes(e.id)))
  if (!moved.size) return 0
  const index = locate(slide)
  const top = (l: Located): SlideElement => l.groups[0] ?? l.el
  let n = 0
  for (const cxn of index.values()) {
    const c = cxn.el.connection
    if (!c || (cxn.groups.length && moved.has(top(cxn)))) continue
    const glued = ENDS.some((name) => {
      const target = c[name] && index.get(c[name]!.id)
      return !!target && target.el !== cxn.el && moved.has(top(target))
    })
    if (glued && place(slide, cxn, endStates(cxn, index))) n++
  }
  return n
}

export interface ReroutedConnector {
  /** its two ends, in the space the connector is written in */
  p1: Pt
  p2: Pt
  startIdx?: number
  endIdx?: number
  before: Transform['offset']
  changed: boolean
}

/**
 * Reroute Connectors: each glued end goes to the site of its shape that makes the connector
 * shortest. `groups` are the groups the connector sits in, outermost first. The sites are
 * compared, and the frame is written, in the space the connector is written in: inside a
 * turned or flipped group the frame then lands on the sites wherever the group is drawn.
 * Null when no end is glued to a shape of the slide, or the connector's bytes cannot take it.
 */
export function rerouteConnector(
  slide: Slide,
  el: SlideElement,
  groups: GroupElement[] = [],
): ReroutedConnector | null {
  const cxn: Located = { el, groups }
  const t = el.transform
  const o = t.offset
  const round = (p: Pt): Pt => ({ x: Math.round(p.x), y: Math.round(p.y) })
  // the current site goes first and only a strictly shorter pair replaces it
  const choices = (ref: Ref | undefined) => {
    const target = ref && findConnectionTarget(slide, ref.id, el)
    if (!target) return null
    const sites = connectionSites(target.el).map((_site, idx) => ({
      idx,
      pt: round(siteOf(cxn, target, idx).local),
    }))
    return {
      ref,
      target: target.el,
      sites: [...sites.filter((s) => s.idx === ref.idx), ...sites.filter((s) => s.idx !== ref.idx)],
    }
  }
  const start = choices(el.connection?.start)
  const end = choices(el.connection?.end)
  if (!start && !end) return null
  const [free1, free2] = connectorEnds(t)
  const as = start?.sites ?? [{ idx: -1, pt: round(free1) }]
  const bs = end?.sites ?? [{ idx: -1, pt: round(free2) }]
  const sameShape = !!start && !!end && start.target === end.target
  let best = { a: as[0]!, b: bs[0]!, d: Infinity }
  for (const a of as) {
    for (const b of bs) {
      if (sameShape && a.idx === b.idx) continue
      const d = (a.pt.x - b.pt.x) ** 2 + (a.pt.y - b.pt.y) ** 2
      if (d < best.d) best = { a, b, d }
    }
  }
  const p1 = best.a.pt
  const p2 = best.b.pt
  const out = {
    p1,
    p2,
    ...(start ? { startIdx: best.a.idx } : {}),
    ...(end ? { endIdx: best.b.idx } : {}),
    before: { ...o },
  }
  const box = {
    x: Math.min(p1.x, p2.x),
    y: Math.min(p1.y, p2.y),
    cx: Math.abs(p2.x - p1.x),
    cy: Math.abs(p2.y - p1.y),
  }
  const unchanged =
    (!start || start.ref.idx === best.a.idx) &&
    (!end || end.ref.idx === best.b.idx) &&
    !t.rot &&
    box.x === o.x &&
    box.y === o.y &&
    box.cx === o.cx &&
    box.cy === o.cy &&
    !!t.flipH === p1.x > p2.x &&
    !!t.flipV === p1.y > p2.y
  if (unchanged) return { ...out, changed: false }
  const glue = {
    ...(start ? { start: { id: start.ref.id, idx: best.a.idx } } : {}),
    ...(end ? { end: { id: end.ref.id, idx: best.b.idx } } : {}),
  }
  el.transform = { ...t, offset: box, rot: 0, flipH: p1.x > p2.x, flipV: p1.y > p2.y }
  const [grp, ...above] = groups
  if (!grp) {
    el.dirtyTransform = true
    setElementConnection(slide, el.id, glue)
    return { ...out, changed: true }
  }
  let glued = false
  const ok = patchGroupMemberXml(grp, [...above, el], (xml) => {
    const next = patchConnectionXml(patchElementXfrm(el, xml), glue)
    glued = next != null
    return next ?? xml
  })
  if (!ok || !glued) {
    el.transform = t
    return null
  }
  el.connection = { ...el.connection, ...glue }
  refitGroupFrames(grp, above)
  slide.structureDirty = true
  return { ...out, changed: true }
}
