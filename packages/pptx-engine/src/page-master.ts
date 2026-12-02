/**
 * Notes master and handout master: where the parts are, the default ones
 * PowerPoint writes for a deck that has none, and which placeholders they show.
 * Everything is archive surgery on the part's bytes, so what is not modelled
 * here passes through untouched.
 */
import { resolveTarget, type PackageArchive } from './zip'
import { addContentTypeOverride, appendRelationship } from './part-registry'
import type { SlideSize } from './types'

export type PageMasterKind = 'notes' | 'handout'
export type PageMasterPlaceholder = 'hdr' | 'dt' | 'sldImg' | 'body' | 'ftr' | 'sldNum'

/** The placeholders each master can show, in the order PowerPoint writes them. */
export const PAGE_MASTER_PLACEHOLDERS: Record<PageMasterKind, readonly PageMasterPlaceholder[]> = {
  notes: ['hdr', 'dt', 'sldImg', 'body', 'ftr', 'sldNum'],
  handout: ['hdr', 'dt', 'ftr', 'sldNum'],
}

export interface PageBox {
  x: number
  y: number
  cx: number
  cy: number
}

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT_BASE = 'application/vnd.openxmlformats-officedocument'
const PRES = 'ppt/presentation.xml'

const PART = {
  notes: { dir: 'notesMasters', file: 'notesMaster', root: 'p:notesMaster' },
  handout: { dir: 'handoutMasters', file: 'handoutMaster', root: 'p:handoutMaster' },
} as const

/** PowerPoint's page for notes and handouts when the file gives none: 7.5 x 10 in. */
const DEFAULT_PAGE: SlideSize = { cx: 6858000, cy: 9144000 }

// PowerPoint's default frames on the default page
const FRAME: Record<PageMasterPlaceholder, PageBox> = {
  hdr: { x: 0, y: 0, cx: 2971800, cy: 458788 },
  dt: { x: 3884613, y: 0, cx: 2971800, cy: 458788 },
  sldImg: { x: 685800, y: 1143000, cx: 5486400, cy: 3086100 },
  body: { x: 685800, y: 4400550, cx: 5486400, cy: 3600450 },
  ftr: { x: 0, y: 8685213, cx: 2971800, cy: 458787 },
  sldNum: { x: 3884613, y: 8685213, cx: 2971800, cy: 458787 },
}

const LABEL: Record<PageMasterPlaceholder, string> = {
  hdr: 'Header',
  dt: 'Date',
  sldImg: 'Slide Image',
  body: 'Notes',
  ftr: 'Footer',
  sldNum: 'Slide Number',
}

function setEntry(archive: PackageArchive, path: string, xml: string): void {
  archive.entries.set(path, Buffer.from(xml, 'utf8'))
}

function sizeAttr(xml: string | null, tag: string): SlideSize | null {
  const el = xml ? new RegExp(`<p:${tag}\\b[^>]*>`).exec(xml)?.[0] : undefined
  const cx = Number(/\bcx="(\d+)"/.exec(el ?? '')?.[1])
  const cy = Number(/\bcy="(\d+)"/.exec(el ?? '')?.[1])
  return cx > 0 && cy > 0 ? { cx, cy } : null
}

/** The page notes and handouts are laid out on (<p:notesSz>). */
export function notesPageSize(archive: PackageArchive): SlideSize {
  return sizeAttr(archive.readText(PRES), 'notesSz') ?? { ...DEFAULT_PAGE }
}

/** The deck's notes or handout master part; null when it has none. */
export function pageMasterPath(archive: PackageArchive, kind: PageMasterKind): string | null {
  const { dir, file } = PART[kind]
  for (const rel of archive.readRels(PRES).values()) {
    if (!rel.type.endsWith(`/${file}`)) continue
    const path = resolveTarget(PRES, rel.target)
    if (archive.has(path)) return path
  }
  const loose = new RegExp(`^ppt/${dir}/${file}\\d+\\.xml$`)
  return [...archive.entries.keys()].find((p) => loose.test(p)) ?? null
}

const TOP_SP = /<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g

function placeholderOf(sp: string): string | undefined {
  const ph = /<p:ph\b[^>]*>/.exec(sp)?.[0]
  return ph ? (/\btype="([^"]+)"/.exec(ph)?.[1] ?? 'body') : undefined
}

/** The placeholders the master shows now. */
export function pageMasterPlaceholders(
  archive: PackageArchive,
  kind: PageMasterKind,
): PageMasterPlaceholder[] {
  const path = pageMasterPath(archive, kind)
  const xml = path ? archive.readText(path) : null
  if (!xml) return []
  const present = new Set((xml.match(TOP_SP) ?? []).map(placeholderOf))
  return PAGE_MASTER_PLACEHOLDERS[kind].filter((type) => present.has(type))
}

function defaultFrame(type: PageMasterPlaceholder, page: SlideSize, slideRatio: number): PageBox {
  const fx = page.cx / DEFAULT_PAGE.cx
  const fy = page.cy / DEFAULT_PAGE.cy
  const f = FRAME[type]
  const box = {
    x: Math.round(f.x * fx),
    y: Math.round(f.y * fy),
    cx: Math.round(f.cx * fx),
    cy: Math.round(f.cy * fy),
  }
  if (type !== 'sldImg' || !(slideRatio > 0)) return box
  // the slide image keeps the slide's proportions inside its frame
  const cx = Math.min(box.cx, Math.round(box.cy * slideRatio))
  const cy = Math.round(cx / slideRatio)
  return { x: box.x + Math.round((box.cx - cx) / 2), y: box.y, cx, cy }
}

const BODY_LEVELS = [
  'Click to edit Master text styles',
  'Second level',
  'Third level',
  'Fourth level',
  'Fifth level',
]

function shortDate(d: Date): string {
  return `${d.getMonth() + 1}/${d.getDate()}/${String(d.getFullYear()).slice(2)}`
}

function placeholderXml(
  kind: PageMasterKind,
  type: PageMasterPlaceholder,
  id: number,
  box: PageBox,
): string {
  const idx = PAGE_MASTER_PLACEHOLDERS[kind].indexOf(type)
  const quarter = kind === 'handout' || (type !== 'dt' && type !== 'sldImg')
  const ph = `<p:ph type="${type}"${quarter ? ' sz="quarter"' : ''}${idx > 0 ? ` idx="${idx}"` : ''}/>`
  const locks =
    type === 'sldImg'
      ? '<a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/>'
      : '<a:spLocks noGrp="1"/>'
  const outline =
    type === 'sldImg'
      ? '<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>'
      : ''
  const right = type === 'dt' || type === 'sldNum'
  const anchor =
    type === 'sldImg' ? ' anchor="ctr"' : type === 'ftr' || type === 'sldNum' ? ' anchor="b"' : ''
  const lstStyle =
    type === 'sldImg' || type === 'body'
      ? '<a:lstStyle/>'
      : `<a:lstStyle><a:lvl1pPr algn="${right ? 'r' : 'l'}"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>`
  const end = '<a:endParaRPr lang="en-US"/>'
  const field = (guid: string, fldType: string, text: string) =>
    `<a:p><a:fld id="{${guid}}" type="${fldType}"><a:rPr lang="en-US"/><a:t>${text}</a:t></a:fld>${end}</a:p>`
  const paragraphs =
    type === 'body'
      ? BODY_LEVELS.map(
          (text, lvl) =>
            `<a:p><a:pPr lvl="${lvl}"/><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>` +
            `${lvl === BODY_LEVELS.length - 1 ? end : ''}</a:p>`,
        ).join('')
      : type === 'dt'
        ? field('5F2B6E0C-3D4A-4C52-9A0E-6B7D1C2E8F10', 'datetimeFigureOut', shortDate(new Date()))
        : type === 'sldNum'
          ? field('8C1D2E3F-4A5B-4C6D-8E7F-9A0B1C2D3E4F', 'slidenum', '‹#›')
          : `<a:p>${end}</a:p>`
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${LABEL[type]} Placeholder ${id - 1}"/>` +
    `<p:cNvSpPr>${locks}</p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${outline}</p:spPr>` +
    `<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"${anchor}/>` +
    `${lstStyle}${paragraphs}</p:txBody></p:sp>`
  )
}

function notesStyleXml(): string {
  const level = (n: number) =>
    `<a:lvl${n}pPr marL="${(n - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">` +
    '<a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>' +
    '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>' +
    `</a:lvl${n}pPr>`
  return `<p:notesStyle>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(level).join('')}</p:notesStyle>`
}

function slideRatio(archive: PackageArchive): number {
  const size = sizeAttr(archive.readText(PRES), 'sldSz')
  return size ? size.cx / size.cy : 16 / 9
}

function masterXml(archive: PackageArchive, kind: PageMasterKind): string {
  const page = notesPageSize(archive)
  const ratio = slideRatio(archive)
  const shapes = PAGE_MASTER_PLACEHOLDERS[kind]
    .map((type, i) => placeholderXml(kind, type, i + 2, defaultFrame(type, page, ratio)))
    .join('')
  const { root } = PART[kind]
  return (
    XMLDECL +
    `<${root} ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` +
    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
    `<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld>` +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"' +
    ' accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    `${kind === 'notes' ? notesStyleXml() : ''}</${root}>`
  )
}

const partNum = (p: string) => Number(/(\d+)\.xml$/.exec(p)?.[1] ?? 0)

/** A theme part of the master's own, as PowerPoint gives each master: a copy of the deck's. */
function addThemeCopy(archive: PackageArchive, masterPath: string): void {
  const themes = [...archive.entries.keys()].filter((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
  let source: string | undefined
  for (const [path] of archive.entries) {
    if (!/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(path)) continue
    const rel = [...archive.readRels(path).values()].find((r) => r.type.endsWith('/theme'))
    if (rel) source = resolveTarget(path, rel.target)
    break
  }
  const bytes = archive.readBytes(source ?? themes[0] ?? '')
  if (!bytes) return
  const path = `ppt/theme/theme${Math.max(0, ...themes.map(partNum)) + 1}.xml`
  archive.entries.set(path, bytes.slice())
  addContentTypeOverride(archive, path, `${CT_BASE}.theme+xml`)
  appendRelationship(archive, masterPath, `${REL_BASE}/theme`, `../${path.slice(4)}`)
}

/** <p:notesMasterIdLst> follows the slide masters; <p:handoutMasterIdLst> follows it. */
function registerInPresentation(archive: PackageArchive, kind: PageMasterKind, path: string) {
  const { file } = PART[kind]
  const pres = archive.readText(PRES)
  if (!pres) return
  const tag = `p:${file}IdLst`
  const existing = new RegExp(`<${tag}\\b[^>]*(?:/>|>[\\s\\S]*?</${tag}>)`).exec(pres)?.[0]
  if (existing && !existing.endsWith('/>')) return
  const rid = appendRelationship(archive, PRES, `${REL_BASE}/${file}`, path.slice(4))
  const list = `<${tag}><p:${file}Id r:id="${rid}"/></${tag}>`
  const after = ['</p:notesMasterIdLst>', '</p:sldMasterIdLst>'].find(
    (close) => !close.includes(file) && pres.includes(close),
  )
  const next = existing
    ? pres.replace(existing, () => list)
    : after
      ? pres.replace(after, () => `${after}${list}`)
      : pres.replace('<p:sldIdLst', () => `${list}<p:sldIdLst`)
  setEntry(archive, PRES, next)
}

/** Notes slides left without a master (the deck lost it) take the new one. */
function linkNotesSlides(archive: PackageArchive, masterPath: string): void {
  for (const path of [...archive.entries.keys()]) {
    if (!/^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(path)) continue
    const linked = [...archive.readRels(path).values()].some((r) => r.type.endsWith('/notesMaster'))
    if (!linked)
      appendRelationship(archive, path, `${REL_BASE}/notesMaster`, `../${masterPath.slice(4)}`)
  }
}

/** The master's part path, creating PowerPoint's default master when the deck has none. */
export function ensurePageMaster(archive: PackageArchive, kind: PageMasterKind): string | null {
  const have = pageMasterPath(archive, kind)
  if (have) return have
  if (!archive.has(PRES)) return null
  const { dir, file } = PART[kind]
  const path = `ppt/${dir}/${file}1.xml`
  setEntry(archive, path, masterXml(archive, kind))
  addContentTypeOverride(archive, path, `${CT_BASE}.presentationml.${file}+xml`)
  addThemeCopy(archive, path)
  registerInPresentation(archive, kind, path)
  if (kind === 'notes') linkNotesSlides(archive, path)
  return path
}

/**
 * Show or hide one placeholder of the master. Hiding removes its shape, as
 * PowerPoint does; showing puts the default one back. False when nothing changed.
 */
export function setPageMasterPlaceholder(
  archive: PackageArchive,
  kind: PageMasterKind,
  type: PageMasterPlaceholder,
  visible: boolean,
): boolean {
  if (!PAGE_MASTER_PLACEHOLDERS[kind].includes(type)) return false
  const path = ensurePageMaster(archive, kind)
  const xml = path ? archive.readText(path) : null
  if (!path || !xml) return false
  const shown = (xml.match(TOP_SP) ?? []).some((sp) => placeholderOf(sp) === type)
  if (shown === visible) return false
  if (!visible) {
    setEntry(
      archive,
      path,
      xml.replace(TOP_SP, (sp) => (placeholderOf(sp) === type ? '' : sp)),
    )
    return true
  }
  const end = xml.lastIndexOf('</p:spTree>')
  if (end < 0) return false
  const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))
  const sp = placeholderXml(
    kind,
    type,
    Math.max(1, ...ids) + 1,
    defaultFrame(type, notesPageSize(archive), slideRatio(archive)),
  )
  setEntry(archive, path, xml.slice(0, end) + sp + xml.slice(end))
  return true
}

function frameOf(sp: string): PageBox | undefined {
  const xfrm = /<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/.exec(sp)?.[0]
  const off = /<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)"/.exec(xfrm ?? '')
  const ext = /<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xfrm ?? '')
  return off && ext
    ? { x: Number(off[1]), y: Number(off[2]), cx: Number(ext[1]), cy: Number(ext[2]) }
    : undefined
}

export interface NotesPageFrames {
  page: SlideSize
  slideImage?: PageBox
  body?: PageBox
}

/** Where the notes master puts the slide image and the notes; null when the deck has no notes master. */
export function notesPageFrames(archive: PackageArchive): NotesPageFrames | null {
  const path = pageMasterPath(archive, 'notes')
  const xml = path ? archive.readText(path) : null
  if (!xml) return null
  const frame = (type: PageMasterPlaceholder) =>
    frameOf((xml.match(TOP_SP) ?? []).find((sp) => placeholderOf(sp) === type) ?? '')
  const slideImage = frame('sldImg')
  const body = frame('body')
  return {
    page: notesPageSize(archive),
    ...(slideImage ? { slideImage } : {}),
    ...(body ? { body } : {}),
  }
}

/** The frames PowerPoint's default notes master would have for this deck's page and slide. */
export function defaultNotesPageFrames(archive: PackageArchive): NotesPageFrames {
  const page = notesPageSize(archive)
  return {
    page,
    slideImage: defaultFrame('sldImg', page, slideRatio(archive)),
    body: defaultFrame('body', page, slideRatio(archive)),
  }
}

export type NotesPageTextKind = 'hdr' | 'dt' | 'ftr' | 'sldNum'

/** One header, date, footer or page-number box of a slide's notes page, with the text it shows. */
export interface NotesPageText {
  type: NotesPageTextKind
  box: PageBox
  text: string
  align: 'l' | 'ctr' | 'r'
  anchor: 't' | 'ctr' | 'b'
  sizePt: number
}

const TEXT_KINDS: readonly NotesPageTextKind[] = ['hdr', 'dt', 'ftr', 'sldNum']

const unescapeText = (s: string) =>
  s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')

/** What a date field of this type and language shows now; null keeps the cached text */
export type DateFieldText = (type: string, lang: string | undefined) => string | null

function textOf(sp: string, slideNumber: number, dateText?: DateFieldText): string {
  return (sp.match(/<a:p\b[^>]*>[\s\S]*?<\/a:p>|<a:p\/>/g) ?? [])
    .map((p) =>
      p
        // a slide-number field shows the number of the slide the notes belong to
        .replace(
          /<a:fld\b[^>]*\btype="slidenum"[^>]*>[\s\S]*?<\/a:fld>/g,
          () => `<a:t>${slideNumber}</a:t>`,
        )
        .replace(
          /<a:fld\b[^>]*\btype="(datetime\w*)"[^>]*>[\s\S]*?<\/a:fld>/g,
          (fld, type: string) => {
            const lang = /<a:rPr\b[^>]*\blang="([^"]+)"/.exec(fld)?.[1]
            const text = dateText?.(type, lang) ?? null
            return text === null ? fld : `<a:t>${text}</a:t>`
          },
        )
        .match(/<a:t>[^<]*<\/a:t>|<a:br\b[^>]*\/>/g)
        ?.map((t) => (t.startsWith('<a:br') ? '\n' : unescapeText(t.slice(5, -6))))
        .join(''),
    )
    .join('\n')
    .trim()
}

function pageText(
  type: NotesPageTextKind,
  own: string,
  master: string,
  pageNumber: number,
  dateText?: DateFieldText,
): NotesPageText | null {
  const box = frameOf(own) ?? frameOf(master)
  const text = textOf(own, pageNumber, dateText)
  if (!box || !text) return null
  const pick = (re: RegExp) => re.exec(own)?.[1] ?? re.exec(master)?.[1]
  const align = pick(/<a:(?:pPr|lvl1pPr)\b[^>]*\balgn="(l|ctr|r)"/)
  const anchor = pick(/<a:bodyPr\b[^>]*\banchor="(t|ctr|b)"/)
  const size = Number(pick(/<a:(?:rPr|defRPr)\b[^>]*\bsz="(\d+)"/) ?? 1200)
  return {
    type,
    box,
    text,
    align: (align as NotesPageText['align']) ?? 'l',
    anchor: (anchor as NotesPageText['anchor']) ?? 't',
    sizePt: size / 100,
  }
}

const findPlaceholder = (source: string | null, type: string): string | undefined =>
  (source?.match(TOP_SP) ?? []).find((sp) => placeholderOf(sp) === type)

const HF_ATTR: Record<NotesPageTextKind, string> = {
  hdr: 'hdr',
  dt: 'dt',
  ftr: 'ftr',
  sldNum: 'sldNum',
}

/** The master's <p:hf>: which of the four its pages carry; null when it has no <p:hf>. */
function masterHf(xml: string | null): Record<NotesPageTextKind, boolean> | null {
  const hf = /<p:hf\b[^>]*>/.exec(xml ?? '')?.[0]
  if (!hf) return null
  const on = (type: NotesPageTextKind) => !new RegExp(`\\b${HF_ATTR[type]}="(?:0|false)"`).test(hf)
  return { hdr: on('hdr'), dt: on('dt'), ftr: on('ftr'), sldNum: on('sldNum') }
}

/**
 * The header, date, footer and page number a slide's notes page shows: the
 * placeholders its notes slide has, with their own text, placed and styled by
 * the notes master unless the notes slide says otherwise. A slide without a
 * notes slide shows what the master's <p:hf> gives a new one.
 */
export function notesPageTexts(
  archive: PackageArchive,
  notesSlidePath: string | null,
  slideNumber: number,
  dateText?: DateFieldText,
): NotesPageText[] {
  const xml = notesSlidePath ? archive.readText(notesSlidePath) : null
  const masterPath = pageMasterPath(archive, 'notes')
  const masterXml = masterPath ? archive.readText(masterPath) : null
  const hf = xml ? null : masterHf(masterXml)
  if (!xml && !hf) return []
  const out: NotesPageText[] = []
  for (const type of TEXT_KINDS) {
    const master = findPlaceholder(masterXml, type) ?? ''
    const own = xml ? findPlaceholder(xml, type) : hf![type] ? master : undefined
    const text = own ? pageText(type, own, master, slideNumber, dateText) : null
    if (text) out.push(text)
  }
  return out
}

/**
 * The header, date, footer and page number of a printed handout page: the
 * handout master's placeholders, less what its <p:hf> turns off.
 */
export function handoutPageTexts(
  archive: PackageArchive,
  pageNumber: number,
  dateText?: DateFieldText,
): NotesPageText[] {
  const path = pageMasterPath(archive, 'handout')
  const xml = path ? archive.readText(path) : null
  if (!xml) return []
  const hf = masterHf(xml)
  const out: NotesPageText[] = []
  for (const type of TEXT_KINDS) {
    const sp = hf && !hf[type] ? undefined : findPlaceholder(xml, type)
    const text = sp ? pageText(type, sp, sp, pageNumber, dateText) : null
    if (text) out.push(text)
  }
  return out
}

/** Header and Footer > Notes and Handouts: null turns an item off. */
export interface PageHeaderFooter {
  header: string | null
  footer: string | null
  /** the fixed text; with `dateAuto` the date updates itself and this is only its cached text */
  date: string | null
  dateAuto?: boolean
  pageNumber: boolean
}

const escText = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

const DATE_FIELD_ID = '{5F2B6E0C-3D4A-4C52-9A0E-6B7D1C2E8F11}'
const NUMBER_FIELD_ID = '{8C1D2E3F-4A5B-4C6D-8E7F-9A0B1C2D3E4E}'

function hfParagraph(type: NotesPageTextKind, settings: PageHeaderFooter): string {
  const end = '<a:endParaRPr lang="en-US"/>'
  const run = (text: string) =>
    text
      ? `<a:p><a:r><a:rPr lang="en-US"/><a:t>${escText(text)}</a:t></a:r>${end}</a:p>`
      : `<a:p>${end}</a:p>`
  const field = (id: string, fldType: string, text: string) =>
    `<a:p><a:fld id="${id}" type="${fldType}"><a:rPr lang="en-US"/><a:t>${escText(text)}</a:t></a:fld>${end}</a:p>`
  if (type === 'hdr') return run(settings.header ?? '')
  if (type === 'ftr') return run(settings.footer ?? '')
  if (type === 'sldNum') return field(NUMBER_FIELD_ID, 'slidenum', '\u2039#\u203a')
  return settings.dateAuto
    ? field(DATE_FIELD_ID, 'datetime1', settings.date || shortDate(new Date()))
    : run(settings.date ?? '')
}

const hfOn = (type: NotesPageTextKind, s: PageHeaderFooter): boolean =>
  type === 'hdr'
    ? s.header !== null
    : type === 'ftr'
      ? s.footer !== null
      : type === 'dt'
        ? s.date !== null
        : s.pageNumber

/** The sp with its paragraphs replaced; the body properties and list style stay. */
function withParagraphs(sp: string, paragraphs: string): string {
  const first = sp.search(/<a:p[\s>/]/)
  const close = sp.lastIndexOf('</p:txBody>')
  return first < 0 || close < 0 ? sp : sp.slice(0, first) + paragraphs + sp.slice(close)
}

function nextShapeId(xml: string): number {
  return (
    Math.max(1, ...[...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))) + 1
  )
}

function writeMasterHf(xml: string, settings: PageHeaderFooter): string {
  const attrs = TEXT_KINDS.filter((type) => !hfOn(type, settings))
    .map((type) => ` ${HF_ATTR[type]}="0"`)
    .join('')
  const hf = `<p:hf${attrs}/>`
  const existing = /<p:hf\b[^>]*(?:\/>|>[\s\S]*?<\/p:hf>)/.exec(xml)?.[0]
  if (existing) return xml.replace(existing, () => hf)
  // CT_NotesMaster / CT_HandoutMaster: cSld, clrMap, hf, ...
  const clrMap = /<p:clrMap\b[^>]*(?:\/>|>[\s\S]*?<\/p:clrMap>)/.exec(xml)?.[0]
  return clrMap ? xml.replace(clrMap, () => clrMap + hf) : xml
}

/** The four placeholders a notes slide carries for these settings, bound to the master's. */
function notesSlideHfShapes(
  masterXml: string,
  settings: PageHeaderFooter,
  firstId: number,
): string {
  let id = firstId
  // a header, footer or fixed date without text is on, but there is nothing to carry
  const empty = (type: NotesPageTextKind) =>
    (type === 'hdr' && !settings.header) ||
    (type === 'ftr' && !settings.footer) ||
    (type === 'dt' && !settings.dateAuto && !settings.date)
  return TEXT_KINDS.filter((type) => hfOn(type, settings) && !empty(type))
    .map((type) => {
      const ph =
        /<p:ph\b[^>]*\/>/.exec(findPlaceholder(masterXml, type) ?? '')?.[0] ??
        `<p:ph type="${type}" sz="quarter"/>`
      const shapeId = id++
      return (
        `<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="${LABEL[type]} Placeholder ${shapeId - 1}"/>` +
        `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/>` +
        `<p:txBody><a:bodyPr/><a:lstStyle/>${hfParagraph(type, settings)}</p:txBody></p:sp>`
      )
    })
    .join('')
}

function settingsFromMaster(masterXml: string): PageHeaderFooter {
  const hf = masterHf(masterXml) ?? { hdr: true, dt: true, ftr: true, sldNum: true }
  const sp = (type: NotesPageTextKind) => findPlaceholder(masterXml, type) ?? ''
  const date = sp('dt')
  const dateAuto = /<a:fld\b[^>]*\btype="datetime/.test(date)
  return {
    header: hf.hdr ? textOf(sp('hdr'), 0) : null,
    footer: hf.ftr ? textOf(sp('ftr'), 0) : null,
    date: hf.dt ? textOf(date, 0) : null,
    ...(hf.dt && dateAuto ? { dateAuto: true } : {}),
    pageNumber: hf.sldNum,
  }
}

/**
 * What a notes slide made now carries for the header, date, footer and page
 * number: the notes master's <p:hf> and texts. Empty when the master has no
 * <p:hf>, as before Header and Footer was ever applied.
 */
export function newNotesSlideHfShapes(archive: PackageArchive, firstId: number): string {
  const path = pageMasterPath(archive, 'notes')
  const xml = path ? archive.readText(path) : null
  return xml && masterHf(xml) ? notesSlideHfShapes(xml, settingsFromMaster(xml), firstId) : ''
}

const NOTES_SLIDE_RE = /^ppt\/notesSlides\/notesSlide\d+\.xml$/

/** What Header and Footer > Notes and Handouts shows for the deck as it is. */
export function readPageHeaderFooter(archive: PackageArchive): PageHeaderFooter {
  const path = pageMasterPath(archive, 'notes')
  const masterXml = path ? archive.readText(path) : null
  if (masterXml && masterHf(masterXml)) return settingsFromMaster(masterXml)
  // never applied here: the first notes slide tells what the pages carry
  const first = [...archive.entries.keys()].filter((p) => NOTES_SLIDE_RE.test(p)).sort()[0]
  const xml = first ? archive.readText(first) : null
  const own = (type: NotesPageTextKind) => findPlaceholder(xml ?? null, type)
  if (!xml || !TEXT_KINDS.some(own)) {
    return { header: null, footer: null, date: null, pageNumber: true }
  }
  const date = own('dt')
  return {
    header: own('hdr') ? textOf(own('hdr')!, 0) : null,
    footer: own('ftr') ? textOf(own('ftr')!, 0) : null,
    date: date ? textOf(date, 0) : null,
    ...(date && /<a:fld\b[^>]*\btype="datetime/.test(date) ? { dateAuto: true } : {}),
    pageNumber: !!own('sldNum'),
  }
}

/**
 * Header and Footer > Notes and Handouts, Apply to All: the notes and handout
 * masters take the texts and a <p:hf> naming what is off, and every notes slide
 * carries exactly the placeholders that are on. False when nothing changed.
 */
export function applyPageHeaderFooter(
  archive: PackageArchive,
  settings: PageHeaderFooter,
): boolean {
  let changed = false
  const write = (path: string, before: string, after: string) => {
    if (after === before) return
    setEntry(archive, path, after)
    changed = true
  }
  let notesMasterXml = ''
  for (const kind of ['notes', 'handout'] as const) {
    const path = ensurePageMaster(archive, kind)
    const before = path ? archive.readText(path) : null
    if (!path || !before) continue
    let xml = before
    for (const type of TEXT_KINDS) {
      if (!hfOn(type, settings)) continue
      if (!findPlaceholder(xml, type)) {
        const end = xml.lastIndexOf('</p:spTree>')
        if (end < 0) continue
        const sp = placeholderXml(
          kind,
          type,
          nextShapeId(xml),
          defaultFrame(type, notesPageSize(archive), slideRatio(archive)),
        )
        xml = xml.slice(0, end) + sp + xml.slice(end)
      }
      // the page number keeps the field the master has
      if (type === 'sldNum') continue
      const sp = findPlaceholder(xml, type)!
      xml = xml.replace(sp, () => withParagraphs(sp, hfParagraph(type, settings)))
    }
    xml = writeMasterHf(xml, settings)
    write(path, before, xml)
    if (kind === 'notes') notesMasterXml = xml
  }
  for (const path of [...archive.entries.keys()]) {
    if (!NOTES_SLIDE_RE.test(path)) continue
    const before = archive.readText(path)
    if (!before) continue
    const kinds: readonly string[] = TEXT_KINDS
    const stripped = before.replace(TOP_SP, (sp) =>
      kinds.includes(placeholderOf(sp) ?? '') ? '' : sp,
    )
    const end = stripped.lastIndexOf('</p:spTree>')
    if (end < 0) continue
    const shapes = notesSlideHfShapes(notesMasterXml, settings, nextShapeId(stripped))
    write(path, before, stripped.slice(0, end) + shapes + stripped.slice(end))
  }
  return changed
}

/** The number the first slide carries (<p:presentation firstSlideNum>, 1 when absent). */
export function firstSlideNumber(archive: PackageArchive): number {
  const root = /<p:presentation\b[^>]*>/.exec(archive.readText(PRES) ?? '')?.[0] ?? ''
  return Number(/\bfirstSlideNum="(\d+)"/.exec(root)?.[1] ?? 1)
}

export type PageOrientation = 'portrait' | 'landscape'

/** Which way the notes and handout page is turned: one setting for both (<p:notesSz>). */
export function notesPageOrientation(archive: PackageArchive): PageOrientation {
  const { cx, cy } = notesPageSize(archive)
  return cx > cy ? 'landscape' : 'portrait'
}

/**
 * Turns the notes and handout page. Every frame on the two masters, and every
 * frame a notes slide sets itself, keeps its share of the page; the slide image
 * keeps the slide's proportions inside its share. False when nothing changed.
 */
export function setNotesPageOrientation(
  archive: PackageArchive,
  orientation: PageOrientation,
): boolean {
  const pres = archive.readText(PRES)
  if (!pres || notesPageOrientation(archive) === orientation) return false
  const from = notesPageSize(archive)
  const to = { cx: from.cy, cy: from.cx }
  const size = `<p:notesSz cx="${to.cx}" cy="${to.cy}"/>`
  setEntry(
    archive,
    PRES,
    /<p:notesSz\b[^>]*\/>/.test(pres)
      ? pres.replace(/<p:notesSz\b[^>]*\/>/, size)
      : pres.replace(/(<p:sldSz\b[^>]*\/>)/, `$1${size}`),
  )
  const fx = to.cx / from.cx
  const fy = to.cy / from.cy
  const ratio = slideRatio(archive)
  const turn = (xml: string) =>
    xml.replace(TOP_SP, (sp) => {
      const box = frameOf(sp)
      if (!box || !/<p:ph\b/.test(sp)) return sp
      let next = {
        x: Math.round(box.x * fx),
        y: Math.round(box.y * fy),
        cx: Math.round(box.cx * fx),
        cy: Math.round(box.cy * fy),
      }
      if (placeholderOf(sp) === 'sldImg') {
        const cx = Math.min(next.cx, Math.round(next.cy * ratio))
        const cy = Math.round(cx / ratio)
        next = {
          x: next.x + Math.round((next.cx - cx) / 2),
          y: next.y + Math.round((next.cy - cy) / 2),
          cx,
          cy,
        }
      }
      return sp
        .replace(/(<a:off\b[^>]*\bx=")-?\d+("[^>]*\by=")-?\d+"/, `$1${next.x}$2${next.y}"`)
        .replace(/(<a:ext\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+"/, `$1${next.cx}$2${next.cy}"`)
    })
  const notesSlide = /^ppt\/notesSlides\/notesSlide\d+\.xml$/
  for (const [path] of [...archive.entries]) {
    const master = (['notes', 'handout'] as const).some((k) => pageMasterPath(archive, k) === path)
    if (!master && !notesSlide.test(path)) continue
    const xml = archive.readText(path)!
    const next = turn(xml)
    if (next !== xml) setEntry(archive, path, next)
  }
  return true
}

export const HANDOUT_SLIDES_PER_PAGE = [1, 2, 3, 4, 6, 9] as const
export type HandoutSlidesPerPage = (typeof HANDOUT_SLIDES_PER_PAGE)[number]

const PRN_PR = /<p:prnPr\b([^>]*?)(\/>|>[\s\S]*?<\/p:prnPr>)/

/**
 * Slides per handout page, as the file's print properties have it
 * (<p:prnPr prnWhat="handoutsN">); null when the file does not print handouts.
 */
export function handoutSlidesPerPage(presPropsXml: string | null): HandoutSlidesPerPage | null {
  const n = Number(/\bprnWhat="handouts(\d)"/.exec(PRN_PR.exec(presPropsXml ?? '')?.[1] ?? '')?.[1])
  return (HANDOUT_SLIDES_PER_PAGE as readonly number[]).includes(n)
    ? (n as HandoutSlidesPerPage)
    : null
}
