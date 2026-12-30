/** a canvas element and the copy of it painted on a Multiple Pages slot */
export interface PaintedBlock {
  source: Node
  clone: Node
}

interface Point {
  node: Node
  offset: number
}

/** the point of `clone` at the same place as (node, offset) under `source`; null once the two trees differ */
export function mirrorPoint(source: Node, clone: Node, node: Node, offset: number): Point | null {
  const path: number[] = []
  for (let n = node; n !== source;) {
    const parent: Node | null = n.parentNode
    if (!parent) return null
    path.push(Array.prototype.indexOf.call(parent.childNodes, n))
    n = parent
  }
  let at = clone
  for (let i = path.length - 1; i >= 0; i--) {
    const child = at.childNodes[path[i]]
    if (!child) return null
    at = child
  }
  if (at.nodeType !== node.nodeType) return null
  const size = at.nodeType === 3 ? (at as Text).length : at.childNodes.length
  return { node: at, offset: Math.min(offset, size) }
}

/** the part of `range` that falls inside `source`, as a range over its clone */
export function mirrorRange(range: Range, source: Node, clone: Node): Range | null {
  if (!range.intersectsNode(source)) return null
  const start = (source.contains(range.startContainer) &&
    mirrorPoint(source, clone, range.startContainer, range.startOffset)) || {
    node: clone,
    offset: 0,
  }
  const end = (source.contains(range.endContainer) &&
    mirrorPoint(source, clone, range.endContainer, range.endOffset)) || {
    node: clone,
    offset: clone.childNodes.length,
  }
  const out = range.cloneRange()
  out.setStart(start.node, start.offset)
  out.setEnd(end.node, end.offset)
  return out.collapsed ? null : out
}
