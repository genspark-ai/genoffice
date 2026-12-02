/**
 * Speaker notes (notesSlide) read/write — archive surgery, same approach as
 * duplicateSlide.
 *
 * - Read: slide rels → notesSlide part → body placeholder <a:t> text (\n-separated).
 * - Write: patch the existing notesSlide's body txBody; if there is no notesSlide,
 *   create one (creating a notesMaster too if needed and registering it in
 *   presentation.xml).
 * All changes land in archive.entries: savePptx persists automatically, and the
 * main process's snapshot-style undo (shallow copy of entries) covers them.
 */
import type { OpenedPptx } from './index'
import { resolveTarget, type PackageArchive } from './zip'
import { decodeNumericCharRefs, escapeXmlText } from './xml-utils'
import { wrapMathAnchor } from './generate'
import { ommlToText } from './omml-text'
import { addContentTypeOverride, appendRelationship } from './part-registry'
import { ensurePageMaster, newNotesSlideHfShapes } from './page-master'

export { addContentTypeOverride, appendRelationship }

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NOTES_SLIDE_REL = `${REL_BASE}/notesSlide`
const NOTES_MASTER_REL = `${REL_BASE}/notesMaster`
const SLIDE_REL = `${REL_BASE}/slide`

const NOTES_SLIDE_CT = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'

function setEntry(archive: PackageArchive, path: string, xml: string): void {
  archive.entries.set(path, Buffer.from(xml, 'utf8'))
}

/** Unescape XML text (for reading <a:t>). */
export function unescapeXml(s: string): string {
  return decodeNumericCharRefs(s)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

/** Path of the slide's notesSlide part (null if there is no notes slide). */
export function notesPathForSlide(archive: PackageArchive, slidePath: string): string | null {
  for (const rel of archive.readRels(slidePath).values()) {
    if (rel.type === NOTES_SLIDE_REL) return resolveTarget(slidePath, rel.target)
  }
  return null
}

/** Find the body placeholder sp block in the notesSlide xml. */
function findBodySp(xml: string): { xml: string; start: number; end: number } | null {
  for (const m of xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)) {
    // quote-agnostic: a deck written with type='body' is still a body placeholder
    if (/<p:ph\b[^>]*\btype=["']body["']/.test(m[0])) {
      return { xml: m[0], start: m.index!, end: m.index! + m[0].length }
    }
  }
  return null
}

/** Read notes as plain text (body placeholder paragraphs joined by \n); '' if none. */
export function getSlideNotes(archive: PackageArchive, slidePath: string): string {
  const notesPath = notesPathForSlide(archive, slidePath)
  if (!notesPath) return ''
  const xml = archive.readText(notesPath)
  if (!xml) return ''
  const body = findBodySp(xml)
  if (!body) return ''
  const paras = notesParagraphs(body.xml).map((p) => p.text)
  // Drop trailing empty paragraphs (PowerPoint templates often carry an empty placeholder paragraph)
  while (paras.length && paras[paras.length - 1] === '') paras.pop()
  return paras.join('\n')
}

const MATH_RE = /<a14:m\b[^>]*(?:\/>|>[\s\S]*?<\/a14:m>)/g

/** An equation in the notes: the line of getSlideNotes it is on, what it reads as there, and its OMML. */
export interface NotesEquation {
  line: number
  reading: string
  omml: string
}

/** The equations of a slide's notes in reading order; a line's readings are in the order they stand in it. */
export function getSlideNotesEquations(
  archive: PackageArchive,
  slidePath: string,
): NotesEquation[] {
  const notesPath = notesPathForSlide(archive, slidePath)
  const xml = notesPath ? archive.readText(notesPath) : ''
  const body = xml ? findBodySp(xml) : null
  if (!body) return []
  return notesParagraphs(body.xml).flatMap((p, line) =>
    (p.xml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '').match(MATH_RE) ?? [])
      .map((omml) => ({ line, reading: ommlToText(omml), omml }))
      .filter((eq) => eq.reading),
  )
}

/** The paragraphs of a notes body: their bytes, and their text with each equation as its reading. */
function notesParagraphs(bodyXml: string): Array<{ xml: string; text: string }> {
  const tx = /<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(bodyXml)?.[1] ?? ''
  return [...tx.matchAll(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g)].map((p) => ({
    xml: p[0],
    text: [
      ...p[0]
        .replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '')
        .replace(MATH_RE, (m) => `<a:t>${escapeXmlText(ommlToText(m))}</a:t>`)
        .matchAll(/<a:t(?:\s[^>]*[^/>])?>([\s\S]*?)<\/a:t>/g),
    ]
      .map((t) => unescapeXml(t[1]!))
      .join(''),
  }))
}

/**
 * text (\n-separated) → notes txBody. A line that is still the text of a paragraph with
 * an equation keeps that paragraph's bytes: the notes are edited as plain text, and
 * the equation in a line nobody changed is not turned into its reading. A line changed
 * around its equations, standing where the paragraph stood, keeps them too; one whose
 * equation's reading is gone is plain text.
 */
function buildNotesTxBody(text: string, old: Array<{ xml: string; text: string }> = []): string {
  const lines = text.split('\n')
  if (lines.every((l) => l === ''))
    return '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>'
  const kept = old
    .map((p, at) => ({ ...p, at, used: false }))
    .filter((p) => p.xml.includes('<a14:m'))
  // First the lines nobody changed: each takes its own paragraph back, whole. Only then
  // the changed ones, so that a line which merely says what an equation reads as cannot
  // take the equation of a line that is still there.
  const out: Array<string | null> = lines.map((line) => {
    const same = kept.find((p) => !p.used && p.text === line)
    if (!same) return null
    same.used = true
    return same.xml
  })
  lines.forEach((line, i) => {
    if (out[i] != null) return
    // a line changed around its equations is the line that stands where the paragraph stood
    const here = line === '' ? undefined : kept.find((p) => !p.used && p.at === i)
    const around = here ? rewrittenAroundMath(line, here.xml) : null
    if (around) here!.used = true
    out[i] =
      around ??
      (line === '' ? '<a:p><a:endParaRPr lang="zh-CN"/></a:p>' : `<a:p>${textRun(line)}</a:p>`)
  })
  return `<p:txBody><a:bodyPr/><a:lstStyle/>${out.join('')}</p:txBody>`
}

const textRun = (text: string): string =>
  text ? `<a:r><a:rPr lang="zh-CN" dirty="0"/><a:t>${escapeXmlText(text)}</a:t></a:r>` : ''

/**
 * A line whose text was changed around the equations of the paragraph it replaces: when
 * the reading of every one of them is still in the line, in order, the line is that text
 * with those equations in their places. Null when one is gone: the line is then plain text.
 */
function rewrittenAroundMath(line: string, paragraphXml: string): string | null {
  const maths = paragraphXml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '').match(MATH_RE)
  if (!maths?.length) return null
  let from = 0
  const parts: string[] = []
  for (const math of maths) {
    const reading = ommlToText(math)
    const at = reading ? line.indexOf(reading, from) : -1
    if (at < 0) return null
    parts.push(textRun(line.slice(from, at)), math)
    from = at + reading.length
  }
  return `<a:p>${parts.join('')}${textRun(line.slice(from))}</a:p>`
}

const NOTES_BODY_SP_OPEN =
  '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/>' +
  '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
  '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'

/**
 * Write notes (overwrite): patch the existing notesSlide's body txBody;
 * if there is no notesSlide, create the part (with a notesMaster if needed).
 */
export function setSlideNotes(opened: OpenedPptx, slideIndex: number, text: string): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  const { archive } = opened
  const notesPath = notesPathForSlide(archive, slide.path) ?? createNotesSlide(opened, slide.path)
  if (!notesPath) return false
  const xml = archive.readText(notesPath)
  if (!xml) return false

  const body = findBodySp(xml)
  const txBody = buildNotesTxBody(text, body ? notesParagraphs(body.xml) : [])
  let next: string
  if (body) {
    const patched = body.xml.replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, () => txBody)
    // PowerPoint wraps a notes body that holds an equation as it wraps a shape; the
    // wrapper follows what the body holds now, its Fallback what the body says now
    const open = xml.lastIndexOf('<mc:AlternateContent', body.start)
    const wrapped =
      open >= 0 &&
      /^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*$/.test(xml.slice(open, body.start))
    const close = wrapped ? xml.indexOf('</mc:AlternateContent>', body.end) : -1
    next =
      close >= 0
        ? xml.slice(0, open) + wrapMathAnchor(patched) + xml.slice(close + 23)
        : xml.slice(0, body.start) + wrapMathAnchor(patched) + xml.slice(body.end)
  } else {
    next = xml.replace('</p:spTree>', () => `${NOTES_BODY_SP_OPEN}${txBody}</p:sp></p:spTree>`)
  }
  setEntry(archive, notesPath, next)
  return true
}

/** Create an empty notesSlide for a slide (part + rels + CT + slide rels); returns the part path. */
function createNotesSlide(opened: OpenedPptx, slidePath: string): string | null {
  const { archive } = opened
  const master = ensurePageMaster(archive, 'notes')
  if (!master) return null

  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  const notesPath = `ppt/notesSlides/notesSlide${maxNum + 1}.xml`

  const xml =
    XMLDECL +
    `<p:notes xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
    '<p:cSld><p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/>' +
    '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>' +
    '<p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
    NOTES_BODY_SP_OPEN +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>' +
    newNotesSlideHfShapes(archive, 4) +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
  setEntry(archive, notesPath, xml)
  addContentTypeOverride(archive, notesPath, NOTES_SLIDE_CT)

  // notesSlide rels: notesMaster + owning slide
  appendRelationship(archive, notesPath, NOTES_MASTER_REL, `../${master.slice(4)}`)
  appendRelationship(archive, notesPath, SLIDE_REL, `../${slidePath.slice(4)}`)

  // slide rels: point to the new notesSlide
  appendRelationship(archive, slidePath, NOTES_SLIDE_REL, `../${notesPath.slice(4)}`)
  return notesPath
}
