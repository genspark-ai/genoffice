import { buildMxfile, drawioPages } from './drawio-pages'
import { isMxGraphModel, isMxfile, normalizeToMxfile, stripXmlProlog } from './mxfile'

function parseXml(xml: string): Document | null {
  const doc = new DOMParser().parseFromString(xml, 'text/xml')
  return doc.getElementsByTagName('parsererror').length ? null : doc
}

function serialize(node: Node): string {
  return new XMLSerializer().serializeToString(node)
}

function num(value: string | null, fallback = 0): number {
  const parsed = Number.parseFloat(value ?? '')
  return Number.isFinite(parsed) ? parsed : fallback
}

function modelFromReply(reply: string): string {
  const normalized = normalizeToMxfile(stripXmlProlog(reply))
  if (isMxGraphModel(normalized)) return normalized
  if (!isMxfile(normalized)) throw new Error('The model did not return a draw.io diagram.')
  const { pages } = drawioPages(normalized)
  const model = pages[0]?.model
  if (!model) throw new Error('The generated draw.io diagram is empty.')
  return model
}

function maxVertexRight(model: string): number {
  const doc = parseXml(model)
  if (!doc) return 0
  let right = 0
  let found = false
  for (const cell of Array.from(doc.getElementsByTagName('mxCell'))) {
    if (cell.getAttribute('vertex') !== '1') continue
    const id = cell.getAttribute('id')
    if (!id || id === '0' || id === '1') continue
    const geometry = cell.getElementsByTagName('mxGeometry')[0]
    if (!geometry) continue
    right = Math.max(right, num(geometry.getAttribute('x')) + num(geometry.getAttribute('width')))
    found = true
  }
  return found ? right : 0
}

function hasUserCells(model: string): boolean {
  const doc = parseXml(model)
  if (!doc) return false
  return Array.from(doc.getElementsByTagName('mxCell')).some((cell) => {
    const id = cell.getAttribute('id')
    return Boolean(id && id !== '0' && id !== '1')
  })
}

/** Merge a generated one-page model into an existing page without touching other pages. */
export function mergeGeneratedModel(
  xml: string,
  pageIndex: number,
  replyXml: string,
): { xml: string; warnings: string[] } {
  const warnings: string[] = []
  const { pages, warnings: pageWarnings } = drawioPages(xml)
  warnings.push(...pageWarnings)
  const index = Math.max(0, Math.min(pageIndex, pages.length - 1))
  const target = pages[index]
  if (!target) throw new Error('The draw.io page is unavailable.')

  const existingDoc = parseXml(target.model)
  const generatedModel = modelFromReply(replyXml)
  const generatedDoc = parseXml(generatedModel)
  if (!existingDoc || !generatedDoc)
    throw new Error('The generated draw.io diagram is not valid XML.')

  const existingRoot = existingDoc.getElementsByTagName('root')[0]
  const generatedRoot = generatedDoc.getElementsByTagName('root')[0]
  if (!existingRoot || !generatedRoot) throw new Error('The generated draw.io diagram has no root.')

  const offsetX = hasUserCells(target.model) ? maxVertexRight(target.model) + 80 : 0
  const generatedCells = Array.from(generatedRoot.getElementsByTagName('mxCell')).filter((cell) => {
    const id = cell.getAttribute('id')
    return Boolean(id && id !== '0' && id !== '1')
  })

  const used = new Set<string>(['0', '1'])
  for (const cell of Array.from(existingRoot.getElementsByTagName('mxCell'))) {
    const id = cell.getAttribute('id')
    if (id) used.add(id)
  }
  const idMap = new Map<string, string>()
  for (const cell of generatedCells) {
    const original = cell.getAttribute('id')
    if (!original) continue
    const base = `ai-${original.replace(/[^A-Za-z0-9_-]/g, '-')}`
    let next = base
    let suffix = 2
    while (used.has(next)) next = `${base}-${suffix++}`
    used.add(next)
    idMap.set(original, next)
  }

  for (const cell of generatedCells) {
    const original = cell.getAttribute('id')
    if (!original) continue
    const clone = existingDoc.importNode(cell, true) as Element
    clone.setAttribute('id', idMap.get(original) ?? original)
    const parent = clone.getAttribute('parent')
    clone.setAttribute('parent', parent && idMap.has(parent) ? idMap.get(parent)! : '1')
    const source = clone.getAttribute('source')
    if (source) clone.setAttribute('source', idMap.get(source) ?? source)
    const targetId = clone.getAttribute('target')
    if (targetId) clone.setAttribute('target', idMap.get(targetId) ?? targetId)

    const geometry = clone.getElementsByTagName('mxGeometry')[0]
    if (geometry) {
      if (clone.getAttribute('vertex') === '1') {
        geometry.setAttribute('x', String(num(geometry.getAttribute('x')) + offsetX))
      } else {
        // Edge control points are page coordinates even when the edge is
        // bound, so every point has to follow the shifted vertices.
        for (const point of Array.from(geometry.getElementsByTagName('mxPoint'))) {
          point.setAttribute('x', String(num(point.getAttribute('x')) + offsetX))
        }
      }
    }
    existingRoot.appendChild(clone)
  }

  if (!generatedCells.length) warnings.push('The generated diagram contained no shapes.')
  pages[index] = { ...target, model: serialize(existingDoc.documentElement) }
  return { xml: buildMxfile(pages), warnings }
}

/** Add a generated page after the current one. */
export function appendGeneratedPage(
  xml: string,
  replyXml: string,
  name = 'AI diagram',
): { xml: string; warnings: string[] } {
  const { pages, warnings } = drawioPages(xml)
  const model = modelFromReply(replyXml)
  const id = `ai-${Date.now().toString(36)}`
  pages.push({ id, name, model })
  return { xml: buildMxfile(pages), warnings }
}

export function replacePageModel(xml: string, pageIndex: number, model: string): string {
  const { pages } = drawioPages(xml)
  const index = Math.max(0, Math.min(pageIndex, pages.length - 1))
  if (!pages[index]) return xml
  pages[index] = { ...pages[index], model }
  return buildMxfile(pages)
}

/** Right edge of user shapes on a page, used to place generated content beside it. */
export function drawioContentRight(xml: string, pageIndex = 0): number {
  const { pages } = drawioPages(xml)
  const model = pages[Math.max(0, Math.min(pageIndex, pages.length - 1))]?.model ?? ''
  return maxVertexRight(model)
}

export interface CellSummaryItem {
  type: 'shape' | 'edge'
  text: string
}

export function summarizeCells(xml: string, pageIndex = 0, limit = 120): CellSummaryItem[] {
  const { pages } = drawioPages(xml)
  const model = pages[Math.max(0, Math.min(pageIndex, pages.length - 1))]?.model ?? ''
  const doc = parseXml(model)
  if (!doc) return []
  const items: CellSummaryItem[] = []
  for (const cell of Array.from(doc.getElementsByTagName('mxCell'))) {
    if (items.length >= limit) break
    const id = cell.getAttribute('id')
    if (!id || id === '0' || id === '1') continue
    if (cell.getAttribute('edge') === '1') {
      items.push({ type: 'edge', text: '' })
      continue
    }
    const value = cell.getAttribute('value') ?? ''
    const text = value
      .replace(/<br\s*\/?>/gi, ' ')
      .replace(/<[^>]*>/g, '')
      .replace(/\s+/g, ' ')
      .trim()
    items.push({ type: 'shape', text: text.slice(0, 160) })
  }
  return items
}
