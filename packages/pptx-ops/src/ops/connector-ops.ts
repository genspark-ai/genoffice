/**
 * Reroute Connectors: move each attached end of a connector to the connection
 * site of its shape that makes the connector shortest.
 */
import {
  connectionSiteForSide,
  elementSpid,
  isConnectorXml,
  setElementConnection,
  type ConnectionSide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { GuidedError, register, resolveElement, type OpRecord } from './registry'

const NAME = 'rerouteConnectors'
const SIDES: ConnectionSide[] = ['top', 'left', 'bottom', 'right']

interface Pt {
  x: number
  y: number
}

interface End {
  target: SlideElement
  spid: number
  idx: number
}

/** Edge midpoint as the engine's move-following places it: mirrored by the flips, rotated about the centre. */
function sitePoint(el: SlideElement, side: ConnectionSide): Pt {
  const t = el.transform
  const o = t.offset
  const u = side === 'left' ? 0 : side === 'right' ? 1 : 0.5
  const v = side === 'top' ? 0 : side === 'bottom' ? 1 : 0.5
  const dx = ((t.flipH ? 1 - u : u) - 0.5) * o.cx
  const dy = ((t.flipV ? 1 - v : v) - 0.5) * o.cy
  const rad = (((t.rot ?? 0) / 60000) * Math.PI) / 180
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  return {
    x: Math.round(o.x + o.cx / 2 + dx * cos - dy * sin),
    y: Math.round(o.y + o.cy / 2 + dx * sin + dy * cos),
  }
}

const dist2 = (a: Pt, b: Pt) => (a.x - b.x) ** 2 + (a.y - b.y) ** 2

register({
  name: NAME,
  validate(op, ctx) {
    const { el } = resolveElement(ctx, op)
    if (!isConnectorXml(el.anchor.originalXml)) {
      throw new GuidedError(`op "${NAME}": element "${el.id}" is not a connector.`)
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op)
    const attached = (ref: { id: number; idx: number } | undefined): End | undefined => {
      if (!ref) return undefined
      const target = slide.elements.find((x) => x !== el && elementSpid(x) === ref.id)
      return target ? { target, spid: ref.id, idx: ref.idx } : undefined
    }
    const start = attached(el.connection?.start)
    const end = attached(el.connection?.end)
    if (!start && !end) {
      throw new GuidedError(
        `op "${NAME}": connector "${el.id}" is not connected to any shape — attach an end with setConnectorEndpoints (start/end) or create it with addConnector.`,
      )
    }
    const t = el.transform
    const o = t.offset
    const cur1 = { x: t.flipH ? o.x + o.cx : o.x, y: t.flipV ? o.y + o.cy : o.y }
    const cur2 = { x: t.flipH ? o.x : o.x + o.cx, y: t.flipV ? o.y : o.y + o.cy }
    // The current site goes first and only a strictly shorter pair replaces it
    const candidates = (e: End | undefined, free: Pt) => {
      if (!e) return [{ idx: -1, pt: free }]
      const sites = SIDES.map((side) => ({
        idx: connectionSiteForSide(e.target, side),
        pt: sitePoint(e.target, side),
      }))
      return [...sites.filter((s) => s.idx === e.idx), ...sites.filter((s) => s.idx !== e.idx)]
    }
    const sameShape = !!start && !!end && start.target === end.target
    const as = candidates(start, cur1)
    const bs = candidates(end, cur2)
    let best = { a: as[0]!, b: bs[0]!, d: Infinity }
    for (const a of as) {
      for (const b of bs) {
        if (sameShape && a.idx === b.idx) continue
        const d = dist2(a.pt, b.pt)
        if (d < best.d) best = { a, b, d }
      }
    }
    const p1 = best.a.pt
    const p2 = best.b.pt
    const after = {
      p1,
      p2,
      ...(start ? { startIdx: best.a.idx } : {}),
      ...(end ? { endIdx: best.b.idx } : {}),
    }
    const box = {
      x: Math.min(p1.x, p2.x),
      y: Math.min(p1.y, p2.y),
      cx: Math.abs(p2.x - p1.x),
      cy: Math.abs(p2.y - p1.y),
    }
    const unchanged =
      (!start || start.idx === best.a.idx) &&
      (!end || end.idx === best.b.idx) &&
      !t.rot &&
      box.x === o.x &&
      box.y === o.y &&
      box.cx === o.cx &&
      box.cy === o.cy &&
      !!t.flipH === p1.x > p2.x &&
      !!t.flipV === p1.y > p2.y
    if (unchanged) return { op, after: { ...after, changed: false } }
    const before = { ...o }
    el.transform = { ...t, offset: box, rot: 0, flipH: p1.x > p2.x, flipV: p1.y > p2.y }
    el.dirtyTransform = true
    setElementConnection(slide, el.id, {
      ...(start ? { start: { id: start.spid, idx: best.a.idx } } : {}),
      ...(end ? { end: { id: end.spid, idx: best.b.idx } } : {}),
    })
    return { op, before, after: { ...after, changed: true } }
  },
})
