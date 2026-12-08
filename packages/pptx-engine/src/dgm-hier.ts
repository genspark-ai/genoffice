/**
 * Hierarchy-family (orgChart1, and the built-in hierarchy1) diagram layout
 * interpreter.
 *
 * PowerPoint org charts carry the full layout algorithm in diagrams/layoutN.xml:
 * box proportions and gaps as <dgm:constr> factors, and the std/hang branch
 * decision as <dgm:choose> conditions on node depth. This module evaluates those
 * instead of approximating them:
 *  - box h = `h` fact × w (0.5); sibling gap = `sibSp` fact × w (0.21);
 *    row gap = `sp` fact × w (0.21) — all read from the constraint list
 *  - subtrees pack by per-row contours (a hanging overhang may slide under a
 *    sibling's box row), parent centered on the midpoint of its outer children
 *  - `init` auto-branch: deep all-leaf branches hang beside the trunk once the
 *    standard layout reaches 4+ rows (see branchOf)
 *  - hang trunk drops from the hidden rootConnector (left 20% of the box, so
 *    x = left + 0.1w); hanging boxes start at left + 0.25w (PowerPoint measured); a
 *    definition that says otherwise gives its own `trunkOff` / `hangIndent`;
 *    `hang` (Both) sets the items two to a row, left and right of a line from the middle
 *  - the whole unit-space layout scales uniformly into the frame and centers
 * All geometry below is in units of one box width.
 */

export interface HierTreeNode {
  texts: string[]
  children: HierTreeNode[]
  asst?: boolean
  hierBranch?: string
  spPr?: any
}

export interface HierConstraints {
  boxAspect: number
  sibSp: number
  sp: number
  trunkOff: number
  hangIndent: number
  fontMax: number
  /**
   * Assistants two to a row, left and right of the line down, as the hierarchy algorithm's
   * second arrangement sets them; without it, all in one row at the left. Set so, an
   * assistant stands there with all that is under it.
   */
  asstPairs?: boolean
  /**
   * What is set at one side of a line (assistants, hanging items) at the other side: for a
   * drawing that is then shown as its mirror image, where only the rows change direction.
   */
  swapSides?: boolean
}

export interface HierBox {
  node: HierTreeNode
  x: number
  y: number
  w: number
  h: number
}

export interface HierLine {
  x1: number
  y1: number
  x2: number
  y2: number
  /** The child node of the connection this segment draws. Callers rendering
   *  the layout use it to key each segment to the connection's presentation
   *  point; the trunk segment shared by a parent's children points at the
   *  first child. */
  to?: HierTreeNode
}

/** One connection as a single line with its bends: from the item above to `to` */
export interface HierLink {
  pts: Array<[number, number]>
  to: HierTreeNode
}

const DEFAULTS: HierConstraints = {
  boxAspect: 0.5,
  sibSp: 0.21,
  sp: 0.21,
  trunkOff: 0.1,
  hangIndent: 0.25,
  fontMax: 65,
}

/** Pull the factors this engine consumes out of the layout part's constraint lists. */
export function parseHierConstraints(layoutXml: string | undefined): HierConstraints {
  const cons = { ...DEFAULTS }
  if (!layoutXml) return cons
  const fact = (re: RegExp): number | undefined => {
    const m = re.exec(layoutXml)
    if (!m) return undefined
    const v = parseFloat(m[1]!)
    return Number.isFinite(v) && v > 0 ? v : undefined
  }
  // The box and gap facts hang off the node composite. Office's orgChart1 names
  // it rootComposite1; the built-in hierarchy1 layout names it composite.
  const composite = '(?:rootComposite1?|composite)'
  cons.boxAspect =
    fact(
      new RegExp(
        `<dgm:constr type="h" for="des" forName="${composite}"[^>]*refForName="${composite}"[^>]*fact="([\\d.]+)"`,
      ),
    ) ?? cons.boxAspect
  cons.sibSp =
    fact(
      new RegExp(`<dgm:constr type="sibSp"[^>]*refForName="${composite}"[^>]*fact="([\\d.]+)"`),
    ) ?? cons.sibSp
  // Row gap: measured against a sibling box width (orgChart1) or against the
  // composite height (hierarchy1), so a height reference scales by the aspect.
  const sp =
    /<dgm:constr type="sp" for="des" forName="hierRoot1"[^>]*?refType="(w|h)"[^>]*?fact="([\d.]+)"/.exec(
      layoutXml,
    )
  if (sp) {
    const v = parseFloat(sp[2]!)
    if (Number.isFinite(v) && v > 0) cons.sp = sp[1] === 'h' ? v * cons.boxAspect : v
  } else {
    cons.sp =
      fact(/<dgm:constr type="sp" for="des" forName="hierRoot1"[^>]*fact="([\d.]+)"/) ?? cons.sp
  }
  const connW = fact(/<dgm:constr type="w" for="ch" forName="rootConnector1?"[^>]*fact="([\d.]+)"/)
  if (connW != null) cons.trunkOff = connW / 2
  const fsz = /<dgm:constr type="primFontSz"[^>]*\bval="([\d.]+)"/.exec(layoutXml)
  if (fsz) cons.fontMax = parseFloat(fsz[1]!) || cons.fontMax
  return cons
}

interface Sub {
  rows: number
  /** per-row x extents relative to this subtree's root box center */
  l: number[]
  r: number[]
  boxes: Array<{ node: HierTreeNode; cx: number; row: number }>
  lines: HierLine[]
  links: HierLink[]
}

// in one row at the left only an assistant with nothing under it has a place
const isAide = (c: HierTreeNode, pairs: boolean) => !!c.asst && (pairs || !c.children.length)
const kidsOf = (n: HierTreeNode, pairs: boolean) => n.children.filter((c) => !isAide(c, pairs))
const asstsOf = (n: HierTreeNode, pairs: boolean) => n.children.filter((c) => isAide(c, pairs))

const asstRowsOf = (n: HierTreeNode, pairs: boolean): number => {
  const assts = asstsOf(n, pairs)
  if (!pairs) return assts.length ? 1 : 0
  let rows = 0
  for (let i = 0; i < assts.length; i += 2) {
    const other = assts[i + 1]
    rows += Math.max(stdRowsOf(assts[i]!, true), other ? stdRowsOf(other, true) : 0)
  }
  return rows
}

type Branch = 'std' | 'hangR' | 'hangL' | 'both'

/** Whole-tree row count with every branch laid out standard (incl. assistant rows). */
function stdRowsOf(node: HierTreeNode, pairs = false): number {
  const kids = kidsOf(node, pairs)
  const asstRows = asstRowsOf(node, pairs)
  if (!kids.length) return 1 + asstRows
  let deepest = 0
  for (const kid of kids) {
    const rows = stdRowsOf(kid, pairs)
    if (rows > deepest) deepest = rows
  }
  return 1 + asstRows + deepest
}

/**
 * Branch style for a node's children. Explicit hierBranch (from the node's
 * presentation point) wins. `init` means the algorithm decides; PowerPoint
 * measured (smartart-org-chart2 hangs its depth-3 leaves, smartart-recursion —
 * same depth, one row shorter — keeps everything standard): only charts whose
 * standard layout reaches 4+ rows hang their deep all-leaf branches, never at
 * the root row.
 */
function branchOf(
  node: HierTreeNode,
  depth: number,
  kids: HierTreeNode[],
  stdRows: number,
): Branch {
  if (!kids.length) return 'std'
  const allLeaves = node.children.every((c) => !c.children.length)
  const hb = node.hierBranch
  if (hb === 'l') return 'hangL'
  if (hb === 'r') return 'hangR'
  if (hb === 'hang') return 'both'
  if (hb === 'std') return 'std'
  return stdRows >= 4 && depth >= 2 && kids.length >= 2 && allLeaves ? 'hangR' : 'std'
}

function shiftSub(sub: Sub, dx: number, dRow: number, into: Sub, dy: number) {
  for (let i = 0; i < sub.rows; i++) {
    const row = dRow + i
    const sl = sub.l[i]! + dx
    const sr = sub.r[i]! + dx
    into.l[row] = into.l[row] == null ? sl : Math.min(into.l[row]!, sl)
    into.r[row] = into.r[row] == null ? sr : Math.max(into.r[row]!, sr)
  }
  for (const b of sub.boxes) into.boxes.push({ node: b.node, cx: b.cx + dx, row: b.row + dRow })
  for (const ln of sub.lines)
    into.lines.push({ ...ln, x1: ln.x1 + dx, y1: ln.y1 + dy, x2: ln.x2 + dx, y2: ln.y2 + dy })
  for (const link of sub.links)
    into.links.push({ to: link.to, pts: link.pts.map(([x, y]) => [x + dx, y + dy]) })
  into.rows = Math.max(into.rows, dRow + sub.rows)
}

export function layoutHierTree(
  roots: HierTreeNode[],
  cons: HierConstraints,
  frameCx: number,
  frameCy: number,
): {
  boxes: HierBox[]
  lines: Array<{ x: number; y: number; cx: number; cy: number; to?: HierTreeNode }>
  links: HierLink[]
  boxW: number
} | null {
  if (!roots.length) return null
  const bh = cons.boxAspect
  const pitch = bh + cons.sp
  const rowTop = (row: number) => row * pitch
  const pairs = !!cons.asstPairs
  let stdRows = 0
  for (const root of roots) {
    const rows = stdRowsOf(root, pairs)
    if (rows > stdRows) stdRows = rows
  }

  const left = (sub: Sub): number => sub.l.reduce((m, v) => Math.min(m, v), -0.5)
  const right = (sub: Sub): number => sub.r.reduce((m, v) => Math.max(m, v), 0.5)

  const layout = (node: HierTreeNode, depth: number): Sub => {
    const kids = kidsOf(node, pairs)
    const assts = asstsOf(node, pairs)
    const out: Sub = {
      rows: 1,
      l: [-0.5],
      r: [0.5],
      boxes: [{ node, cx: 0, row: 0 }],
      lines: [],
      links: [],
    }
    if (!kids.length && !assts.length) return out

    const said = branchOf(node, depth, kids, stdRows)
    const branch =
      cons.swapSides && said === 'hangL'
        ? 'hangR'
        : cons.swapSides && said === 'hangR'
          ? 'hangL'
          : said
    const mir = branch === 'hangL' ? -1 : 1
    const oneSide = branch === 'hangL' || branch === 'hangR'
    // PowerPoint drops the line from the box's edge only where the items hang on one side of
    // an item without assistants; with assistants, or items on both sides, from its middle
    const trunkX = oneSide && !node.children.some((c) => c.asst) ? mir * (cons.trunkOff - 0.5) : 0
    let lastMidY = bh
    // `near` is the side of the item's own box that faces the line
    const hang = (to: HierTreeNode, sub: Sub, cx: number, near: number, row: number): void => {
      const midY = rowTop(row) + bh / 2
      out.lines.push({ x1: trunkX, y1: midY, x2: near, y2: midY, to })
      out.links.push({
        to,
        pts: [
          [trunkX, bh],
          [trunkX, midY],
          [near, midY],
        ],
      })
      shiftSub(sub, cx, row, out, rowTop(row))
      lastMidY = midY
    }
    // Two to a row, at one side of the line and at the other; those of the first side start at
    // one x, the widest of them ending half a space from the line (PowerPoint measured).
    // The row after them comes back.
    const inPairs = (items: HierTreeNode[], subs: Sub[], from: number, toLine: boolean): number => {
      const half = cons.sp / 2
      const side = cons.swapSides ? 1 : -1
      const width = subs.reduce((w, sub, i) => (i % 2 ? w : Math.max(w, right(sub) - left(sub))), 0)
      let row = from
      for (let i = 0; i < subs.length; i += 2) {
        const first = subs[i]!
        const cxA =
          side < 0 ? trunkX - half - width - left(first) : trunkX + half + width - right(first)
        hang(items[i]!, first, cxA, cxA - side * 0.5, row)
        const other = subs[i + 1]
        if (other) {
          const cxB = side < 0 ? trunkX + half - left(other) : trunkX - half - right(other)
          hang(items[i + 1]!, other, cxB, cxB + side * 0.5, row)
        }
        if (toLine) {
          out.l[row] = Math.min(out.l[row]!, trunkX)
          out.r[row] = Math.max(out.r[row]!, trunkX)
        }
        row += Math.max(first.rows, other?.rows ?? 0)
      }
      return row
    }
    let childRow0 = 1

    if (assts.length && pairs) {
      childRow0 = inPairs(
        assts,
        assts.map((a) => layout(a, depth + 1)),
        1,
        true,
      )
    } else if (assts.length) {
      // Leaf assistants: own row between the parent and its children, tucked
      // beside the trunk with a sp/2 elbow (PowerPoint measured)
      const asstMidY = rowTop(1) + bh / 2
      assts.forEach((a, j) => {
        const right = trunkX - cons.sp / 2 - j * (1 + cons.sibSp)
        out.boxes.push({ node: a, cx: right - 0.5, row: 1 })
        out.lines.push({ x1: right, y1: asstMidY, x2: trunkX, y2: asstMidY, to: a })
        out.links.push({
          to: a,
          pts: [
            [trunkX, bh],
            [trunkX, asstMidY],
            [right, asstMidY],
          ],
        })
        out.l[1] = Math.min(out.l[1] ?? Infinity, right - 1)
        out.r[1] = Math.max(out.r[1] ?? -Infinity, trunkX)
      })
      out.rows = 2
      childRow0 = 2
      lastMidY = asstMidY
    }

    if (!kids.length) {
      // assistant-only: trunk still drops to the assistant elbow
      out.lines.push({ x1: trunkX, y1: bh, x2: trunkX, y2: lastMidY, to: assts[0] })
      return out
    }

    const subs = kids.map((k) => layout(k, depth + 1))

    if (branch === 'std') {
      // Contour packing: each subtree shifts right until every shared row keeps
      // a sibSp gap; the parent centers on its first/last child box centers
      const merged: { l: number[]; r: number[] } = { l: [], r: [] }
      const offs: number[] = []
      for (const sub of subs) {
        let dx = 0
        if (offs.length) {
          dx = -Infinity
          for (let i = 0; i < sub.rows; i++)
            if (merged.r[i] != null) dx = Math.max(dx, merged.r[i]! + cons.sibSp - sub.l[i]!)
          if (!Number.isFinite(dx)) dx = merged.r[0]! + cons.sibSp - sub.l[0]!
        }
        offs.push(dx)
        for (let i = 0; i < sub.rows; i++) {
          merged.l[i] =
            merged.l[i] == null ? sub.l[i]! + dx : Math.min(merged.l[i]!, sub.l[i]! + dx)
          merged.r[i] =
            merged.r[i] == null ? sub.r[i]! + dx : Math.max(merged.r[i]!, sub.r[i]! + dx)
        }
      }
      const mid = (offs[0]! + offs[offs.length - 1]!) / 2
      const top = rowTop(childRow0)
      // Past paired assistants each line bends where PowerPoint bends one that is told to
      // bend at its beginning: half the straight distance between its ends down from the item.
      // Under assistants that have items of their own that would cross those items: the lines
      // bend in the space over the row, as everywhere else.
      const bendY = (cx: number): number =>
        pairs && assts.length && !assts.some((a) => a.children.length)
          ? Math.min(bh + Math.hypot(top - bh, cx - trunkX) / 2, top)
          : top - cons.sp / 2
      const bends = subs.map((_sub, i) => bendY(offs[i]! - mid))
      out.lines.push({
        x1: trunkX,
        y1: bh,
        x2: trunkX,
        y2: bends.reduce((low, y) => Math.max(low, y), bh),
        to: kids[0],
      })
      for (let i = 0; i < subs.length; i++) {
        const cx = offs[i]! - mid
        const busY = bends[i]!
        out.lines.push({ x1: trunkX, y1: busY, x2: cx, y2: busY, to: kids[i] })
        out.lines.push({ x1: cx, y1: busY, x2: cx, y2: top, to: kids[i] })
        out.links.push({
          to: kids[i]!,
          pts:
            cx === trunkX
              ? [
                  [trunkX, bh],
                  [cx, top],
                ]
              : [
                  [trunkX, bh],
                  [trunkX, busY],
                  [cx, busY],
                  [cx, top],
                ],
        })
        shiftSub(subs[i]!, cx, childRow0, out, top)
      }
    } else {
      lastMidY = bh
      if (branch === 'both') inPairs(kids, subs, childRow0, false)
      else {
        // One under another beside the line, each with what is under it: the side of that
        // whole that faces the line is hangIndent in from the item's edge (PowerPoint measured)
        const gap = cons.hangIndent - cons.trunkOff
        let row = childRow0
        subs.forEach((sub, i) => {
          const cx = trunkX + mir * gap - (mir > 0 ? left(sub) : right(sub))
          hang(kids[i]!, sub, cx, cx - mir * 0.5, row)
          row += sub.rows
        })
      }
      out.lines.push({ x1: trunkX, y1: bh, x2: trunkX, y2: lastMidY, to: kids[0] })
    }
    return out
  }

  // Top level (hierChild1): root subtrees pack like siblings
  const top: Sub = { rows: 0, l: [], r: [], boxes: [], lines: [], links: [] }
  const merged: { l: number[]; r: number[] } = { l: [], r: [] }
  let placed = 0
  for (const r of roots) {
    const sub = layout(r, 1)
    let dx = 0
    if (placed) {
      dx = -Infinity
      for (let i = 0; i < sub.rows; i++)
        if (merged.r[i] != null) dx = Math.max(dx, merged.r[i]! + cons.sibSp - sub.l[i]!)
      if (!Number.isFinite(dx)) dx = 0
    }
    for (let i = 0; i < sub.rows; i++) {
      merged.l[i] = merged.l[i] == null ? sub.l[i]! + dx : Math.min(merged.l[i]!, sub.l[i]! + dx)
      merged.r[i] = merged.r[i] == null ? sub.r[i]! + dx : Math.max(merged.r[i]!, sub.r[i]! + dx)
    }
    shiftSub(sub, dx, 0, top, 0)
    placed++
  }

  let minX = Infinity
  let maxX = -Infinity
  for (let i = 0; i < top.rows; i++) {
    if (top.l[i] != null) minX = Math.min(minX, top.l[i]!)
    if (top.r[i] != null) maxX = Math.max(maxX, top.r[i]!)
  }
  for (const ln of top.lines) {
    minX = Math.min(minX, ln.x1, ln.x2)
    maxX = Math.max(maxX, ln.x1, ln.x2)
  }
  const unitW = maxX - minX
  const unitH = top.rows * bh + (top.rows - 1) * cons.sp
  if (!(unitW > 0) || !(unitH > 0)) return null
  const scale = Math.min(frameCx / unitW, frameCy / unitH)
  const offX = (frameCx - unitW * scale) / 2 - minX * scale
  const offY = (frameCy - unitH * scale) / 2

  const boxes: HierBox[] = top.boxes.map((b) => ({
    node: b.node,
    x: offX + (b.cx - 0.5) * scale,
    y: offY + rowTop(b.row) * scale,
    w: scale,
    h: bh * scale,
  }))
  const lines = top.lines.map((ln) => ({
    x: offX + Math.min(ln.x1, ln.x2) * scale,
    y: offY + Math.min(ln.y1, ln.y2) * scale,
    cx: Math.abs(ln.x2 - ln.x1) * scale,
    cy: Math.abs(ln.y2 - ln.y1) * scale,
    ...(ln.to ? { to: ln.to } : {}),
  }))
  const links = top.links.map((link) => ({
    to: link.to,
    pts: link.pts.map(([x, y]): [number, number] => [offX + x * scale, offY + y * scale]),
  }))
  return { boxes, lines, links, boxW: scale }
}
