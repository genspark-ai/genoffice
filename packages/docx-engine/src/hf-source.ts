/**
 * Saving a header or footer part by HfParagraph.source: a paragraph is written
 * where it was read from, one without a source after the one before it, and a
 * paragraph of the file that none names is deleted. A text box keeps its bytes.
 */
import { splitXmlChildren } from './generate'
import { hfHeldContent, hfWithHeld } from './hf-held-content'
import type { HfParagraph } from './types'

export const HF_BLOCK_NAMES: ReadonlySet<string> = new Set(['w:p', 'w:tbl', 'w:sdt', 'w:customXml'])

export interface HfReadPlace {
  at: string
  box?: true
  /** in a bound control: its bytes are never written */
  fixed?: true
  lineOnly?: true
}

/** the paragraphs the reader makes of a part's XML, and every block it steps through */
export interface HfPartPlaces {
  places: HfReadPlace[]
  shape: string
}

interface Block {
  name: string
  xml: string
  at?: string
  inside?: Block[]
  wrap?: (content: string) => string
}

const openOf = (xml: string) => /^<[^>]*>/.exec(xml)?.[0] ?? ''
const closeOf = (xml: string) => /<\/[^>]*>$/.exec(xml)?.[0] ?? ''
const innerOf = (xml: string) => xml.slice(openOf(xml).length, xml.length - closeOf(xml).length)

function blocksOf(inner: string, prefix: string, shape: string[]): Block[] {
  let index = 0
  return splitXmlChildren(inner).map((child): Block => {
    if (!HF_BLOCK_NAMES.has(child.name)) return child
    const at = `${prefix}${index++}`
    shape.push(`${at}:${child.name}`)
    if (child.name === 'w:customXml') {
      const open = openOf(child.xml)
      const close = closeOf(child.xml)
      return {
        ...child,
        at,
        inside: blocksOf(innerOf(child.xml), `${at}/`, shape),
        wrap: (content) => `${open}${content}${close}`,
      }
    }
    if (child.name !== 'w:sdt') return { ...child, at }
    const kids = splitXmlChildren(innerOf(child.xml))
    const k = kids.findIndex((kid) => kid.name === 'w:sdtContent')
    if (k < 0) return { ...child, at }
    const before = `${openOf(child.xml)}${kids
      .slice(0, k)
      .map((kid) => kid.xml)
      .join('')}`
    const contentOpen = kids[k].xml.endsWith('/>') ? '<w:sdtContent>' : openOf(kids[k].xml)
    const after = `${kids
      .slice(k + 1)
      .map((kid) => kid.xml)
      .join('')}${closeOf(child.xml)}`
    return {
      ...child,
      at,
      inside: blocksOf(innerOf(kids[k].xml), `${at}/`, shape),
      wrap: (content) => `${before}${contentOpen}${content}</w:sdtContent>${after}`,
    }
  })
}

const pathOf = (at: string) => at.split('/').map(Number)

function comparePaths(a: readonly number[], b: readonly number[]): number {
  for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i] - b[i]
  return a.length - b.length
}

/** inline blips beside text are runs of the model, so the paragraph is regenerated like any text */
const isModelledPictures = (xml: string) =>
  /<w:t[\s>]/.test(xml) &&
  !/<w:pict[\s>]|<w:object[\s>]|<wp:anchor[\s>]/.test(xml) &&
  (xml.match(/<w:drawing[\s>][\s\S]*?<\/w:drawing>/g) ?? []).every(
    (d) => d.includes('<wp:inline') && d.includes('<a:blip'),
  )

export const isHfProtectedPara = (xml: string) =>
  /<w:drawing[\s>]|<w:pict[\s>]|<w:object[\s>]/.test(xml) && !isModelledPictures(xml)

function inFileOrder<T extends { path: number[] }>(items: T[]): Set<T> {
  const best = items.map(() => 1)
  const prev = items.map(() => -1)
  let end = -1
  items.forEach((item, i) => {
    for (let j = 0; j < i; j++) {
      if (comparePaths(items[j].path, item.path) < 0 && best[j] + 1 > best[i]) {
        best[i] = best[j] + 1
        prev[i] = j
      }
    }
    if (end < 0 || best[i] > best[end]) end = i
  })
  const out = new Set<T>()
  for (let i = end; i >= 0; i = prev[i]) out.add(items[i])
  return out
}

type Sourced = Pick<HfParagraph, 'source' | 'cells'>

/** the paragraphs that keep the place they name: the first to name it, in the order of the file */
function keptPlaces(
  paras: readonly Sourced[],
  valid: (at: string) => boolean,
): Map<number, number[]> {
  const claimed = new Set<string>()
  const candidates: Array<{ index: number; path: number[] }> = []
  paras.forEach((para, index) => {
    const source = para.source
    if (para.cells || !source || source.box || source.bound || source.half) return
    if (!valid(source.at) || claimed.has(source.at)) return
    claimed.add(source.at)
    candidates.push({ index, path: pathOf(source.at) })
  })
  const kept = new Map<number, number[]>()
  for (const item of inFileOrder(candidates)) kept.set(item.index, item.path)
  return kept
}

/**
 * For each line of the part that is no paragraph of the strip (a line of
 * pictures), the paragraph it stands before once the strip is saved
 * (paras.length: after them all). Null when a line does not tell its place.
 */
export function hfLineSlots(
  paras: readonly Sourced[],
  lines: ReadonlyArray<{ at?: string; lead?: true }>,
): number[] | null {
  if (lines.some((line) => !line.at)) return null
  const kept = keptPlaces(paras, () => true)
  const keptAt = new Set([...kept.keys()].map((i) => paras[i].source!.at))
  type Key = { path: number[]; rel: 'at' | 'after' | 'before' } | null
  const keys: Key[] = []
  let last: number[] | undefined
  let open: number[] = []
  const reach = (path: number[]) => {
    if (!last || comparePaths(path, last) > 0) last = path
    for (const i of open) keys[i] = { path, rel: 'before' }
    open = []
  }
  paras.forEach((para, i) => {
    const source = para.source
    const half = source?.half && keptAt.has(source.at) ? source.half : undefined
    const own = source && (para.cells || source.box || source.bound || half)
    const path = own ? pathOf(source.at) : kept.get(i)
    if (path) {
      keys[i] = { path, rel: 'at' }
      if (half !== 'before') reach(path)
    } else if (last) keys[i] = { path: last, rel: 'after' }
    else {
      keys[i] = null
      open.push(i)
    }
  })
  return lines.map((line) => {
    const at = pathOf(line.at!)
    const slot = keys.findIndex((key) =>
      !key
        ? !!line.lead
        : key.rel === 'before'
          ? at[0] < key.path[0]
          : comparePaths(at, key.path) < 0,
    )
    return slot < 0 ? paras.length : slot
  })
}

const MARK_RE = / hfAt="([^"]*)"/

/** `inner` with every paragraph a path steps to carrying its path, to follow it through a replay */
export function hfMarkedPlaces(inner: string): string {
  const render = (blocks: Block[]): string =>
    blocks
      .map((block) =>
        block.at === undefined
          ? block.xml
          : block.name === 'w:p'
            ? block.xml.replace(/^<w:p\b/, `<w:p hfAt="${block.at}"`)
            : block.inside && block.wrap
              ? block.wrap(render(block.inside))
              : block.xml,
      )
      .join('')
  return render(blocksOf(inner, '', []))
}

/** the marks read back: the XML without them, each marked path -> where its paragraph is now, and its bytes */
export function hfReadMarks(inner: string): {
  inner: string
  moved: Map<string, { at: string; xml: string }>
} {
  const moved = new Map<string, { at: string; xml: string }>()
  const visit = (blocks: Block[]) => {
    for (const block of blocks) {
      const mark = block.name === 'w:p' && block.at ? MARK_RE.exec(openOf(block.xml)) : null
      if (mark) moved.set(mark[1], { at: block.at!, xml: block.xml.replace(MARK_RE, '') })
      else if (block.inside) visit(block.inside)
    }
  }
  visit(blocksOf(inner, '', []))
  return { inner: inner.replace(new RegExp(MARK_RE, 'g'), ''), moved }
}

export function hfPlaceBytes(inner: string): Map<string, string> {
  const out = new Map<string, string>()
  const visit = (blocks: Block[]) => {
    for (const block of blocks) {
      if (block.name === 'w:p' && block.at) out.set(block.at, block.xml)
      else if (block.inside) visit(block.inside)
    }
  }
  visit(blocksOf(inner, '', []))
  return out
}

export interface HfPlacedOptions {
  inner: string
  paras: readonly HfParagraph[]
  read: HfPartPlaces
  /** called once for each written paragraph, in the model's order */
  xmlOf: (para: HfParagraph) => { pPr: string; runs: string }
  /** places whose paragraph was joined with another: what it holds goes before its text */
  joined?: ReadonlySet<string>
  /** the paragraph is as it was read from its place: its bytes stay */
  unchanged?: (para: HfParagraph, at: string) => boolean
  /** the paragraph has the format it was read with at its place */
  sameFormat?: (para: HfParagraph, at: string) => boolean
  patchTable: (xml: string) => string
  /** asked for after the last `xmlOf` */
  tail: () => string
}

/** null when the XML does not step the way the reader saw it, so no path can be
 *  trusted; `bare` when only rewritten paragraphs are left */
export function hfPlacedContent(opts: HfPlacedOptions): { xml: string; bare: boolean } | null {
  const shape: string[] = []
  const root = blocksOf(opts.inner, '', shape)
  if (shape.join(' ') !== opts.read.shape) return null

  const flow = new Map<string, { lineOnly: boolean; fixed: boolean }>()
  const hosts = new Set<string>()
  for (const place of opts.read.places) {
    hosts.add(place.at)
    if (!place.box) flow.set(place.at, { lineOnly: !!place.lineOnly, fixed: !!place.fixed })
  }
  const tables: number[][] = []
  const collectTables = (blocks: Block[]) => {
    for (const block of blocks) {
      if (block.name === 'w:tbl' && block.at) tables.push(pathOf(block.at))
      else if (block.inside) collectTables(block.inside)
    }
  }
  collectTables(root)

  const kept = keptPlaces(opts.paras, (at) => flow.get(at)?.fixed === false)
  const keptAt = new Set([...kept.keys()].map((i) => opts.paras[i].source!.at))

  const placed = new Map<string, { pPr: string; runs: string; ownPPr?: boolean } | 'kept'>()
  type Added = { xml: string; after?: number[]; before?: number[]; beside?: 'before' | 'after' }
  const added: Added[] = []
  let last: number[] | undefined
  const reach = (path: number[] | undefined) => {
    if (!path) return
    if (!last || comparePaths(path, last) > 0) last = path
    for (const item of added) {
      if (item.beside || item.before) continue
      if (item.after && comparePaths(path, item.after) <= 0) continue
      item.before = path
    }
  }
  opts.paras.forEach((para, index) => {
    const source = para.source
    if (para.cells) {
      reach(tables[para.row?.source?.tbl ?? -1])
      return
    }
    if (source?.box || source?.bound) {
      if (hosts.has(source.at)) reach(pathOf(source.at))
      return
    }
    const path = kept.get(index)
    if (path) {
      const at = source!.at
      // text typed in the line of a drawing joins the drawing's paragraph, as in Word
      const drawing = flow.get(at)!.lineOnly
      const bytes = drawing ? para.runs.length === 0 : !!opts.unchanged?.(para, at)
      // only text was added to the drawing's paragraph: its own properties stay
      const ownPPr = drawing && !!opts.sameFormat?.(para, at)
      placed.set(at, bytes ? 'kept' : { ...opts.xmlOf(para), ownPPr })
      reach(path)
      return
    }
    if (para.lineOnly && para.runs.length === 0) return
    const { pPr, runs } = opts.xmlOf(para)
    const xml = `<w:p>${pPr}${runs}</w:p>`
    // a second paragraph that names a place the model has kept was split off it;
    // with its paragraph gone from that place it is a new line where it stands
    const half = source && (source.half ?? (placed.has(source.at) ? 'after' : undefined))
    if (half && keptAt.has(source.at)) {
      const beside = pathOf(source.at)
      added.push({ xml, after: beside, beside: half })
      if (half === 'after') reach(beside)
    } else added.push({ xml, ...(last ? { after: last } : {}) })
  })

  const tail = opts.tail()
  const before = new Map<string, string>()
  const after = new Map<string, string>()
  const put = (map: Map<string, string>, at: string, xml: string) =>
    map.set(at, (map.get(at) ?? '') + xml)
  const rootBlocks = root.filter((block) => block.at !== undefined)
  const firstFlow = [...flow]
    .filter(([, read]) => !read.lineOnly && !read.fixed)
    .map(([at]) => pathOf(at))
    .sort(comparePaths)[0]
  let start = ''
  for (const item of added) {
    const { after: a, before: b } = item
    if (item.beside) put(item.beside === 'before' ? before : after, a!.join('/'), item.xml)
    else if (a) {
      // a line between two of one control stays in it; one after the last line of
      // a control goes after the control, unless the control is all the part has
      let shared = 0
      while (b && shared < a.length - 1 && shared < b.length - 1 && a[shared] === b[shared])
        shared++
      const alone = shared === 0 && a.length > 1 && rootBlocks.length === 1
      put(after, (alone ? a : a.slice(0, shared + 1)).join('/'), item.xml)
    } else if (b) put(before, String(b[0]), item.xml)
    // with nothing of the model left in place, new lines stand where its first line stood
    else if (firstFlow) put(before, firstFlow.join('/'), item.xml)
    else start += item.xml
  }

  let bare = true
  const render = (blocks: Block[]): { xml: string; blocks: number } => {
    let xml = ''
    let count = 0
    for (const block of blocks) {
      const at = block.at
      if (at === undefined) {
        xml += block.xml
        bare = false
        continue
      }
      let own: string
      if (block.name === 'w:tbl') {
        own = opts.patchTable(block.xml)
        bare = false
      } else if (block.name === 'w:p') {
        own = paragraph(block.xml, at)
      } else if (!block.inside || !block.wrap) {
        own = block.xml
        bare = false
      } else {
        const content = render(block.inside)
        const had = block.inside.some((kid) => kid.at !== undefined)
        const same = content.xml === block.inside.map((kid) => kid.xml).join('')
        // a control the edit took everything out of goes with its content
        own = same ? block.xml : had && content.blocks === 0 ? '' : block.wrap(content.xml)
        bare = false
      }
      const all = `${before.get(at) ?? ''}${own}${after.get(at) ?? ''}`
      if (all) count++
      xml += all
    }
    return { xml, blocks: count }
  }
  const paragraph = (xml: string, at: string): string => {
    const read = flow.get(at)
    const now = placed.get(at)
    if (!read || read.fixed || now === 'kept' || (!now && read.lineOnly)) {
      bare = false
      return xml
    }
    const typed = now ? `<w:p>${now.pPr}${now.runs}</w:p>` : ''
    const held = isHfProtectedPara(xml) ? hfHeldContent(xml, true) : null
    if (read.lineOnly && !held) {
      bare = false
      return xml + typed
    }
    if (!isHfProtectedPara(xml)) return typed
    bare = false
    if (!held) return typed || xml
    if (!now) return `<w:p>${held.pPr}${held.xml}</w:p>`
    const pieces = opts.joined?.has(at)
      ? held.pieces.map((piece) => ({ ...piece, at: 0 }))
      : held.pieces
    const pPr = now.ownPPr ? held.pPr : now.pPr
    return `<w:p>${pPr}${hfWithHeld(now.runs, { ...held, pieces })}</w:p>`
  }
  const body = render(root)
  return { xml: `${start}${body.xml}${tail}`, bare }
}
