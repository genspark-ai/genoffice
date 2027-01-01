import JSZip from 'jszip'
import { assertZipInflatesWithinLimits, assertZipWithinLimits } from '@genoffice/docx-engine'
import { ommlToText } from '@genoffice/pptx-engine'
import { resolveTarget } from './opc'
import { XMLParser } from 'fast-xml-parser'

// Text fidelity: no trim (xml:space="preserve" runs carry the spaces between words),
// no numeric coercion of tag values (otherwise <a:t>02139</a:t> becomes a number and loses characters).
// preserveOrder keeps <a:br> and <a:fld> in sequence with the <a:r> runs around them; grouped by
// tag name they lose that position, and a deck's soft breaks and field text land in the wrong place.
const parser = new XMLParser({
  ignoreAttributes: true,
  trimValues: false,
  parseTagValue: false,
  preserveOrder: true,
  removeNSPrefix: true,
})

const notesParser = new XMLParser({
  ignoreAttributes: false,
  trimValues: false,
  parseTagValue: false,
  preserveOrder: true,
  removeNSPrefix: true,
})

function stripNamespacePrefix(name: string): string {
  const separator = name.indexOf(':')
  return separator < 0 ? name : name.slice(separator + 1)
}

const manifestParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  removeNSPrefix: false,
  transformTagName: stripNamespacePrefix,
  attributeValueProcessor: (_name, value) => value.trim(),
})

function asArray<T>(value: T | T[] | undefined): T[] {
  if (value === undefined || value === null) return []
  return Array.isArray(value) ? value : [value]
}

function relationshipId(node: Record<string, unknown>): string {
  const qualified = Object.entries(node).find(([key]) => /^@_[^:]+:id$/.test(key))
  return String(qualified?.[1] ?? node['@_id'] ?? '')
}

function slideNumber(path: string): number {
  const m = /slide(\d+)\.xml$/.exec(path)
  return m ? Number(m[1]) : 0
}

async function presentationSlideEntries(zip: JSZip): Promise<(string | null)[] | null> {
  let presentationPath = 'ppt/presentation.xml'
  const packageRels = await zipText(zip, '_rels/.rels')
  if (packageRels) {
    const root = manifestParser.parse(packageRels)
    for (const rel of asArray(root.Relationships?.Relationship) as Record<string, string>[]) {
      if (
        !String(rel['@_Type'] ?? '').endsWith('/officeDocument') ||
        String(rel['@_TargetMode'] ?? '').toLowerCase() === 'external'
      )
        continue
      const target = String(rel['@_Target'] ?? '')
      const resolved = target ? resolveTarget('', target) : ''
      if (resolved) {
        presentationPath = resolved
        break
      }
    }
  }
  const presXml = await zipText(zip, presentationPath)
  if (presXml === undefined) return null
  const pres = manifestParser.parse(presXml) as {
    presentation?: {
      sldIdLst?: { sldId?: Record<string, string> | Record<string, string>[] }
    }
  }
  const slideIds = asArray(pres.presentation?.sldIdLst?.sldId)

  const rels = new Map<string, { target: string; type: string; external: boolean }>()
  const relsXml = await zipText(zip, presentationPath.replace(/([^/]+)$/, '_rels/$1.rels'))
  if (relsXml) {
    const doc = manifestParser.parse(relsXml) as {
      Relationships?: { Relationship?: Record<string, string> | Record<string, string>[] }
    }
    for (const rel of asArray(doc.Relationships?.Relationship)) {
      const id = String(rel['@_Id'] ?? '')
      if (!id) continue
      rels.set(id, {
        target: String(rel['@_Target'] ?? ''),
        type: String(rel['@_Type'] ?? ''),
        external: String(rel['@_TargetMode'] ?? '').toLowerCase() === 'external',
      })
    }
  }

  const entries: (string | null)[] = []
  for (const sldId of slideIds) {
    const rel = rels.get(relationshipId(sldId))
    entries.push(
      rel && !rel.external && rel.target && rel.type.endsWith('/slide')
        ? resolveTarget(presentationPath, rel.target)
        : null,
    )
  }
  return entries
}

function legacySlidePaths(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
    .sort((a, b) => slideNumber(a) - slideNumber(b))
}

async function zipText(zip: JSZip, path: string): Promise<string | undefined> {
  const file = zip.files[path]
  return file ? file.async('text') : undefined
}

const NOTES_SLIDE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide'

async function notesXmlForSlide(zip: JSZip, slidePath: string): Promise<string | undefined> {
  const relsPath = slidePath.replace(/([^/]+)$/, '_rels/$1.rels')
  const relsXml = await zipText(zip, relsPath)
  if (!relsXml) return undefined
  const doc = manifestParser.parse(relsXml) as {
    Relationships?: { Relationship?: Record<string, string> | Record<string, string>[] }
  }
  for (const rel of asArray(doc.Relationships?.Relationship)) {
    const type = String(rel['@_Type'] ?? '')
    if (
      type !== NOTES_SLIDE_REL &&
      type !== 'http://purl.oclc.org/ooxml/officeDocument/relationships/notesSlide'
    )
      continue
    if (String(rel['@_TargetMode'] ?? '').toLowerCase() === 'external') continue
    const target = String(rel['@_Target'] ?? '')
    return target ? zipText(zip, resolveTarget(slidePath, target)) : undefined
  }
  return undefined
}

const MATH_TAG_RE = /<(\/?)a14:m(?=[\s/>])[^<>]*>/g

/**
 * Put each equation's one-line reading where its OMML stands, as the slide model does: the m:t
 * tokens on their own would read a fraction 1/2 as 12. The a14:m element stays, for mcBranch.
 * One pass over the tags, so markup with unclosed equations stays cheap; an equation with no
 * reading keeps its markup.
 */
function readEquations(xml: string): string {
  let out = ''
  let copied = 0
  let start = -1
  for (const tag of xml.matchAll(MATH_TAG_RE)) {
    if (!tag[1]) {
      if (!tag[0].endsWith('/>')) start = tag.index + tag[0].length
      continue
    }
    if (start < 0) continue
    const text = ommlToText(xml.slice(start, tag.index))
    if (text) {
      const escaped = text.replace(/&/g, '&amp;').replace(/</g, '&lt;')
      out += `${xml.slice(copied, start)}<a:t>${escaped}</a:t>`
      copied = tag.index
    }
    start = -1
  }
  return out + xml.slice(copied)
}

/** body placeholder only: the notes page's slide-number field would read as a stray digit */
function notesParagraphs(notesXml: string): string[] {
  const out: string[] = []
  type Node = Record<string, unknown>
  const child = (nodes: Node[], name: string): Node[] =>
    (nodes.find((node) => Array.isArray(node[name]))?.[name] as Node[] | undefined) ?? []
  const tree = notesParser.parse(readEquations(notesXml)) as Node[]
  const shapes = child(child(child(tree, 'notes'), 'cSld'), 'spTree')
  const walkShapes = (nodes: Node[]): void => {
    for (const shape of nodes) {
      if (Array.isArray(shape.grpSp)) walkShapes(shape.grpSp as Node[])
      if (Array.isArray(shape.AlternateContent))
        walkShapes(mcBranch(shape.AlternateContent) as Node[])
      if (!Array.isArray(shape.sp)) continue
      const children = shape.sp as Node[]
      const properties = child(child(children, 'nvSpPr'), 'nvPr')
      const placeholder = properties.find((node) => Array.isArray(node.ph))
      const attributes = placeholder?.[':@'] as Record<string, string> | undefined
      if (attributes?.['@_type'] !== 'body') continue
      collectParagraphs(child(children, 'txBody'), out)
    }
  }
  walkShapes(shapes)
  return out
}

/** whether an a14:m equation (prefix stripped by the parser) sits anywhere below these nodes */
function hasEquation(nodes: readonly unknown[]): boolean {
  return nodes.some(
    (node) =>
      node != null &&
      typeof node === 'object' &&
      Object.entries(node).some(
        ([key, value]) => Array.isArray(value) && (key === 'm' || hasEquation(value)),
      ),
  )
}

/**
 * One compatibility branch of an mc:AlternateContent element: the Fallback when the
 * producer wrote one, else the first Choice. Reading both branches would duplicate
 * every run and every picture the element carries. The parser strips namespace
 * prefixes, so the branches arrive as AlternateContent / Choice / Fallback.
 *
 * A Choice with an equation wins over its Fallback: PowerPoint wraps the whole shape or
 * table that holds one, and the Fallback is a picture of it with a blank run for text.
 */
function mcBranch(value: readonly unknown[]): readonly unknown[] {
  let choice: readonly unknown[] | undefined
  for (const entry of value) {
    if (entry == null || typeof entry !== 'object') continue
    for (const [key, branch] of Object.entries(entry)) {
      if (key === 'Fallback') return Array.isArray(branch) ? branch : []
      if (key === 'Choice' && !choice && Array.isArray(branch)) {
        if (hasEquation(branch)) return branch
        choice = branch
      }
    }
  }
  return choice ?? []
}

/**
 * One paragraph's text in document order. Only #text directly under a:t counts: untrimmed, the
 * whitespace laying out any other element is a value too. <a:br> is a soft line break, <a:tab>
 * is a tab stop between runs, and <a:fld> (slide number, date) contributes its own a:t where it sits.
 */
function collectText(nodes: readonly unknown[], out: string[], isText = false): void {
  for (const node of nodes) {
    if (node == null || typeof node !== 'object') continue
    for (const [key, value] of Object.entries(node)) {
      if (key === '#text') {
        if (isText) out.push(String(value))
      } else if (key === 'br') {
        out.push('\n')
      } else if (key === 'tab') {
        out.push('\t')
      } else if (Array.isArray(value)) {
        if (key === 'AlternateContent') collectText(mcBranch(value), out)
        else collectText(value, out, key === 't')
      }
    }
  }
}

/** walk the slide tree; each a:p paragraph becomes one output entry (a:br splits it further) */
function collectParagraphs(nodes: readonly unknown[], out: string[]): void {
  for (const node of nodes) {
    if (node == null || typeof node !== 'object') continue
    for (const [key, value] of Object.entries(node)) {
      if (!Array.isArray(value)) continue
      if (key === 'p') {
        const texts: string[] = []
        collectText(value, texts)
        const line = texts.join('')
        if (line.trim()) out.push(line)
      } else {
        collectParagraphs(key === 'AlternateContent' ? mcBranch(value) : value, out)
      }
    }
  }
}

function countPictures(nodes: readonly unknown[]): number {
  let count = 0
  for (const node of nodes) {
    if (node == null || typeof node !== 'object') continue
    for (const [key, value] of Object.entries(node)) {
      if (key === 'pic') count += 1
      else if (Array.isArray(value))
        count += countPictures(key === 'AlternateContent' ? mcBranch(value) : value)
    }
  }
  return count
}

/**
 * A slide whose only content is pictures yields no a:t text. Without a marker the model
 * (and the user reading the attachment chip) takes the bare "## Slide N" heading for a slide
 * that was read, when its figures never reached anyone.
 */
interface SlideSection {
  section: string
  hasText: boolean
  pictures: number
}

function slideSection(heading: string, xml: string, notesXml?: string): SlideSection {
  const tree = parser.parse(readEquations(xml))
  const paras: string[] = []
  collectParagraphs(tree, paras)
  const notes = notesXml ? notesParagraphs(notesXml) : []
  const notesBlock = notes.length > 0 ? ['### Notes', ...notes] : []
  if (paras.length > 0)
    return {
      section: [heading, ...paras, ...notesBlock].join('\n'),
      hasText: true,
      pictures: 0,
    }
  const pictures = countPictures(tree)
  const note = `[picture-only slide: ${pictures} image${pictures === 1 ? '' : 's'}, no extractable text]`
  const lines = [heading, ...(pictures > 0 ? [note] : []), ...notesBlock]
  return { section: lines.join('\n'), hasText: notes.length > 0, pictures }
}

function joinSections(sections: SlideSection[]): string {
  const body = sections.map((s) => s.section).join('\n\n')
  if (sections.some((s) => s.hasText) || !sections.some((s) => s.pictures > 0)) return body
  const n = sections.length
  return `[No extractable text: none of the ${n} slide${n === 1 ? '' : 's'} carries text; the content is in embedded images, which this extraction does not read.]\n\n${body}`
}

/** extract slide text from a pptx: one "## Slide N" section per slide, a line per paragraph */
export async function pptxToText(bytes: Uint8Array): Promise<string> {
  // The declared-size pass below is advisory; this metered gate is the one that
  // holds when a part lies about its size (GH #759).
  await assertZipInflatesWithinLimits(bytes)
  const zip = await JSZip.loadAsync(bytes)
  assertZipWithinLimits(zip)
  const slideEntries = await presentationSlideEntries(zip)
  const sections: SlideSection[] = []
  if (slideEntries) {
    for (const [index, path] of slideEntries.entries()) {
      if (path === null) continue
      const xml = await zipText(zip, path)
      if (!xml) continue
      sections.push(slideSection(`## Slide ${index + 1}`, xml, await notesXmlForSlide(zip, path)))
    }
    return joinSections(sections)
  }
  for (const path of legacySlidePaths(zip)) {
    const xml = await zipText(zip, path)
    if (!xml) continue
    sections.push(
      slideSection(`## Slide ${slideNumber(path)}`, xml, await notesXmlForSlide(zip, path)),
    )
  }
  return joinSections(sections)
}
