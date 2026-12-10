// Package-level parts: main document path, relationships, comments,
// protection settings and numbering definitions.
import JSZip from 'jszip'

import {
  attrsOf,
  childrenOf,
  findChild,
  findChildren,
  nameOf,
  textOf,
  xmlParser,
  type XNode,
} from './xml-utils'
import { customEnumItems } from './list-markers'
import { decodeNumericCharRefs, onOffOf, type RelInfo } from './parse-xml-text'
import type {
  CommentImage,
  CommentInfo,
  DocProtection,
  NumberingDef,
  NumberingLevel,
  WriteProtection,
} from './types'

/**
 * Main document part: word/document.xml when present, else the package-level
 * officeDocument relationship target (LO corpus has e.g. word/trial.xml).
 */
export async function resolveMainDocumentPath(zip: JSZip): Promise<string | null> {
  if (zip.file('word/document.xml')) return 'word/document.xml'
  const rels = await parseRels(zip, '_rels/.rels')
  for (const rel of rels.values()) {
    if (!/\/officeDocument$/.test(rel.type) || rel.targetMode === 'External') continue
    const target = resolveRelationshipTargetPath('', rel.target)
    if (target && zip.file(target)) return target
  }
  return null
}

export function resolveRelationshipTargetPath(sourcePath: string, target: string): string | null {
  const withoutFragment = target.split('#', 1)[0]
  if (!withoutFragment || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(withoutFragment)) return null
  let decoded: string
  try {
    decoded = decodeURIComponent(withoutFragment)
  } catch {
    return null
  }
  const sourceSlash = sourcePath.lastIndexOf('/')
  const base = sourceSlash >= 0 ? sourcePath.slice(0, sourceSlash + 1) : ''
  // Test the root anchor after normalizing: a backslash-led target is rooted too.
  const normalized = decoded.replace(/\\/g, '/')
  const path = normalized.startsWith('/') ? normalized.slice(1) : `${base}${normalized}`
  const parts: string[] = []
  for (const segment of path.split('/')) {
    if (!segment || segment === '.') continue
    if (segment === '..') {
      if (parts.length === 0) return null
      parts.pop()
    } else {
      parts.push(segment)
    }
  }
  return parts.join('/') || null
}

/** end of the DOCTYPE declaration that opens at `start`, -1 when it never closes */
function doctypeEnd(xml: string, start: number): number {
  let depth = 0
  let i = start + '<!DOCTYPE'.length
  while (i < xml.length) {
    const ch = xml[i]
    const opener =
      depth > 0 && xml.startsWith('<!--', i)
        ? '<!--'
        : depth > 0 && xml.startsWith('<?', i)
          ? '<?'
          : ch === '"' || ch === "'"
            ? ch
            : null
    if (opener) {
      const closer = opener === '<!--' ? '-->' : opener === '<?' ? '?>' : opener
      const close = xml.indexOf(closer, i + opener.length)
      if (close === -1) return -1
      i = close + closer.length
      continue
    }
    if (ch === '[') depth++
    else if (ch === ']') depth = Math.max(0, depth - 1)
    else if (ch === '>' && depth === 0) return i + 1
    i++
  }
  return -1
}

/** where the prolog's DOCTYPE opens, past any comments and instructions before it; -1 when the root comes first */
function prologDoctypeStart(xml: string): number {
  let i = 0
  for (;;) {
    i = xml.indexOf('<', i)
    if (i === -1) return -1
    if (xml.startsWith('<!DOCTYPE', i)) return i
    const comment = xml.startsWith('<!--', i)
    if (!comment && !xml.startsWith('<?', i)) return -1
    const closer = comment ? '-->' : '?>'
    const close = xml.indexOf(closer, i + (comment ? 4 : 2))
    if (close === -1) return -1
    i = close + closer.length
  }
}

/** the part without the DOCTYPE of its prolog; the same string when it has none */
function stripDoctype(xml: string): string {
  const start = prologDoctypeStart(xml)
  if (start === -1) return xml
  const end = doctypeEnd(xml, start)
  return end === -1 ? xml : xml.slice(0, start) + xml.slice(end)
}

const OPAQUE_OR_DECLARED_REF =
  /<!--[\s\S]*?(?:-->|$)|<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|<\?[\s\S]*?(?:\?>|$)|&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/g

/** OPC forbids a DTD and Word refuses one: drop it, keeping references to its entities as literal text. */
export function dropDoctype(xml: string): string {
  const stripped = stripDoctype(xml)
  if (stripped === xml) return xml
  return stripped.replace(OPAQUE_OR_DECLARED_REF, (m) => (m === '&' ? '&amp;' : m))
}

export async function parseRels(zip: JSZip, path: string): Promise<Map<string, RelInfo>> {
  const rels = new Map<string, RelInfo>()
  const file = zip.file(path)
  if (!file) return rels
  // fast-xml-parser rejects a DOCTYPE declaring external entities; drop the
  // prologue instead of failing the whole document (entities never resolve —
  // XXE-safe — and Relationship elements carry everything in attributes)
  const relsXml = stripDoctype(await file.async('string'))
  const parsed = xmlParser.parse(relsXml) as XNode[]
  const root = parsed.find((n) => nameOf(n) === 'Relationships')
  if (!root) return rels
  for (const relNode of findChildren(root, 'Relationship')) {
    const attrs = attrsOf(relNode)
    if (!attrs['Id']) continue
    rels.set(attrs['Id'], {
      target: attrs['Target'] ?? '',
      type: attrs['Type'] ?? '',
      targetMode: attrs['TargetMode'],
    })
  }
  return rels
}

/** w:t text only: field instructions (w:instrText) and deleted runs are not part of the display text */
function resultTextOf(node: XNode): string {
  let out = ''
  for (const child of childrenOf(node)) {
    if ('#text' in child) continue
    const name = nameOf(child)
    if (name === 'w:t') out += textOf(child)
    else if (name !== 'w:instrText' && name !== 'w:delInstrText' && name !== 'w:delText')
      out += resultTextOf(child)
  }
  return out
}

/**
 * The first picture a comment carries: the blip's relationship resolves
 * against word/_rels/comments.xml.rels, the bytes come from the media part,
 * the display size from wp:extent. Everything missing (no rels part, an
 * external target, an unknown media path) degrades to no image — the text
 * still shows.
 */
async function commentImageOf(zip: JSZip, comment: XNode): Promise<CommentImage | undefined> {
  let blipAttrs: Record<string, string> | undefined
  let extent: Record<string, string> | undefined
  const walk = (node: XNode): void => {
    if (blipAttrs) return
    const name = nameOf(node)
    if (name === 'a:blip') {
      blipAttrs = attrsOf(node)
      return
    }
    if (name === 'wp:extent') extent = attrsOf(node)
    for (const child of childrenOf(node)) walk(child)
  }
  for (const para of findChildren(comment, 'w:p')) walk(para)
  const relId = blipAttrs?.['r:embed']
  if (!relId) return undefined
  const relsFile = zip.file('word/_rels/comments.xml.rels')
  if (!relsFile) return undefined
  const relsXml = await relsFile.async('string')
  // relId comes from the document: escape it before it reaches RegExp (a
  // metacharacter would throw and fail the whole open), and anchor Id=" on
  // whitespace so TargetId="…" and friends cannot false-match
  const relIdRe = relId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const relRe = new RegExp(`<Relationship\\b[^>]*\\sId="${relIdRe}"[^>]*/>`)
  const rel = relRe.exec(relsXml)?.[0]
  const target = rel ? /Target="([^"]+)"/.exec(rel)?.[1] : undefined
  if (!target || /TargetMode="External"/.test(rel ?? '')) return undefined
  const mediaPath = `word/${target.replace(/^\//, '').replace(/^word\//, '')}`
  const mediaFile = zip.file(mediaPath)
  if (!mediaFile) return undefined
  const mime = mediaPath.toLowerCase().endsWith('.png')
    ? 'image/png'
    : mediaPath.toLowerCase().endsWith('.gif')
      ? 'image/gif'
      : 'image/jpeg'
  const widthPx = extent?.cx ? Math.round(parseInt(extent.cx, 10) / 9525) : 0
  const heightPx = extent?.cy ? Math.round(parseInt(extent.cy, 10) / 9525) : 0
  return {
    mime,
    base64: await mediaFile.async('base64'),
    ...(widthPx > 0 ? { widthPx } : { widthPx: 160 }),
    ...(heightPx > 0 ? { heightPx } : { heightPx: 120 }),
  }
}

/** word/comments.xml (+ reply/resolved relations from commentsExtended) -> display list, file order */
export async function parseComments(zip: JSZip): Promise<CommentInfo[]> {
  const file = zip.file('word/comments.xml')
  if (!file) return []
  const parsed = xmlParser.parse(await file.async('string')) as XNode[]
  const root = parsed.find((n) => nameOf(n) === 'w:comments')
  if (!root) return []
  const out: CommentInfo[] = []
  for (const node of findChildren(root, 'w:comment')) {
    const attrs = attrsOf(node)
    if (!attrs['w:id']) continue
    const paras = findChildren(node, 'w:p')
    const paraId = paras.length > 0 ? attrsOf(paras[paras.length - 1])['w14:paraId'] : undefined
    const image = await commentImageOf(zip, node)
    out.push({
      id: attrs['w:id'],
      author: attrs['w:author'] ?? '',
      initials: attrs['w:initials'],
      date: attrs['w:date'],
      text: paras.map(resultTextOf).join('\n'),
      ...(paraId ? { paraId } : {}),
      ...(image ? { image } : {}),
    })
  }
  // commentsExtended.xml: paraId → parent paraId / done (Word 2013+ replies and resolution)
  const extFile = zip.file('word/commentsExtended.xml')
  if (extFile) {
    const extXml = await extFile.async('string')
    const byParaId = new Map(out.filter((c) => c.paraId).map((c) => [c.paraId!, c]))
    for (const m of extXml.match(/<w15:commentEx [^>]*\/>/g) ?? []) {
      const paraId = /w15:paraId="([^"]+)"/.exec(m)?.[1]
      const parentParaId = /w15:paraIdParent="([^"]+)"/.exec(m)?.[1]
      const done = /w15:done="(?:1|true)"/.test(m)
      const c = paraId ? byParaId.get(paraId) : undefined
      if (!c) continue
      if (done) c.done = true
      if (parentParaId) {
        const parent = byParaId.get(parentParaId)
        if (parent) c.parentId = parent.id
      }
    }
  }
  return out
}

/** w:documentProtection from word/settings.xml (editing restriction) */
export async function parseProtection(zip: JSZip): Promise<DocProtection | null> {
  const file = zip.file('word/settings.xml')
  if (!file) return null
  const xml = await file.async('string')
  const tag = /<w:documentProtection\b[^>]*?(?:\/>|>)/.exec(xml)?.[0]
  if (!tag) return null
  const editMatch = /w:edit=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const edit = editMatch?.[1] ?? editMatch?.[2]
  if (!edit || edit === 'none') return null
  const enforcementMatch = /w:enforcement=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const enforcement = enforcementMatch?.[1] ?? enforcementMatch?.[2]
  const hashMatch = /w:hash=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const hash = hashMatch?.[1] ?? hashMatch?.[2]
  const saltMatch = /w:salt=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const salt = saltMatch?.[1] ?? saltMatch?.[2]
  const spinMatch = /w:cryptSpinCount=(?:"(\d+)"|'(\d+)')/.exec(tag)
  const spin = spinMatch?.[1] ?? spinMatch?.[2]
  const sidMatch = /w:cryptAlgorithmSid=(?:"(\d+)"|'(\d+)')/.exec(tag)
  const sid = sidMatch?.[1] ?? sidMatch?.[2]
  return {
    edit,
    enforced: enforcement === '1' || enforcement === 'true' || enforcement === 'on',
    ...(hash ? { hash } : {}),
    ...(salt ? { salt } : {}),
    ...(spin ? { spinCount: parseInt(spin, 10) } : {}),
    ...(sid ? { algorithmSid: parseInt(sid, 10) } : {}),
  }
}

/** w:writeProtection from word/settings.xml (password to modify / read-only recommended) */
export async function parseWriteProtection(zip: JSZip): Promise<WriteProtection | null> {
  const file = zip.file('word/settings.xml')
  if (!file) return null
  const tag = /<w:writeProtection\b[^>]*?(?:\/>|>)/.exec(await file.async('string'))?.[0]
  if (!tag) return null
  const recommended = /w:recommended=(?:"(?:1|true|on)"|'(?:1|true|on)')/.test(tag)
  const hashMatch = /w:hash=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const hash = hashMatch?.[1] ?? hashMatch?.[2]
  const saltMatch = /w:salt=(?:"([^"]+)"|'([^']+)')/.exec(tag)
  const salt = saltMatch?.[1] ?? saltMatch?.[2]
  const spinMatch = /w:cryptSpinCount=(?:"(\d+)"|'(\d+)')/.exec(tag)
  const spin = spinMatch?.[1] ?? spinMatch?.[2]
  const sidMatch = /w:cryptAlgorithmSid=(?:"(\d+)"|'(\d+)')/.exec(tag)
  const sid = sidMatch?.[1] ?? sidMatch?.[2]
  if (!recommended && !hash) return null
  return {
    ...(recommended ? { recommended } : {}),
    ...(hash ? { hash } : {}),
    ...(salt ? { salt } : {}),
    ...(spin ? { spinCount: parseInt(spin, 10) } : {}),
    ...(sid ? { algorithmSid: parseInt(sid, 10) } : {}),
  }
}

/** settings.xml removePersonalInformation (namespace prefix and quote style are arbitrary). */
export async function parseRemovePersonalInfo(zip: JSZip): Promise<boolean> {
  return parseSettingsOnOff(zip, 'removePersonalInformation')
}

/** settings.xml removeDateAndTime: Word saves comments and tracked changes without their
 *  dates (it writes no w:date on a comment or revision while the flag is set) */
export async function parseRemoveDateAndTime(zip: JSZip): Promise<boolean> {
  return parseSettingsOnOff(zip, 'removeDateAndTime')
}

/** an on/off settings.xml flag, whatever its namespace prefix and quote style */
async function parseSettingsOnOff(zip: JSZip, localName: string): Promise<boolean> {
  const file = zip.file('word/settings.xml')
  if (!file) return false
  const xml = await file.async('string')
  const prefixes = new Set<string>()
  const namespace = /\bxmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(["'])([^"']*)\2/g
  let declaration: RegExpExecArray | null
  while ((declaration = namespace.exec(xml)) !== null) {
    if (
      declaration[3] === 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' ||
      declaration[3] === 'http://purl.oclc.org/ooxml/wordprocessingml/main'
    ) {
      prefixes.add(declaration[1] ?? '')
    }
  }
  const escapedPrefixes = [...prefixes]
    .filter(Boolean)
    .map((prefix) => prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
  for (const prefix of prefixes) {
    const qName = prefix ? `${prefix}:${localName}` : localName
    const escapedName = qName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const tag = new RegExp(`<${escapedName}\\b[^>]*(?:\\/\\s*>|>\\s*<\\/${escapedName}\\s*>)`).exec(
      xml,
    )?.[0]
    if (!tag) continue
    const valPrefix = escapedPrefixes.length > 0 ? `(?:${escapedPrefixes.join('|')}):` : ''
    const val = new RegExp(`(?:^|\\s)(?:${valPrefix})?val\\s*=\\s*(["'])(0|false)\\1`, 'i')
    return !val.test(tag)
  }
  return false
}

/** w:numFmt of a w:lvl, including w14 custom formats hidden in mc:AlternateContent
 *  (mc:Choice carries val="custom" + w:format; mc:Fallback the standard substitute) */
function numFmtOfLevel(lvlNode: XNode): { numFmt?: string; customFormat?: string } {
  const direct = findChild(lvlNode, 'w:numFmt')
  if (direct) return { numFmt: attrsOf(direct)['w:val'] }
  const alt = childrenOf(lvlNode).find((c) => nameOf(c)?.endsWith(':AlternateContent'))
  if (!alt) return {}
  const pick = (local: string) => childrenOf(alt).find((c) => nameOf(c)?.endsWith(`:${local}`))
  const choice = attrsOf(findChild(pick('Choice') ?? {}, 'w:numFmt') ?? {})
  const format = choice['w:format']
  if (choice['w:val'] === 'custom' && format && customEnumItems(format))
    return { numFmt: 'custom', customFormat: format }
  if (choice['w:val'] && choice['w:val'] !== 'custom') return { numFmt: choice['w:val'] }
  return { numFmt: attrsOf(findChild(pick('Fallback') ?? {}, 'w:numFmt') ?? {})['w:val'] }
}

function parseNumberingLevel(lvlNode: XNode): NumberingLevel {
  // ECMA-376: a w:lvl without w:start starts at 0 (Word renders "0.")
  const start = parseInt(attrsOf(findChild(lvlNode, 'w:start') ?? {})['w:val'] ?? '0', 10)
  const { numFmt, customFormat } = numFmtOfLevel(lvlNode)
  const level: NumberingLevel = {
    numFmt: numFmt ?? 'decimal',
    lvlText: decodeNumericCharRefs(attrsOf(findChild(lvlNode, 'w:lvlText') ?? {})['w:val'] ?? ''),
    start: Number.isFinite(start) ? start : 0,
  }
  if (customFormat) level.customFormat = customFormat
  const suff = attrsOf(findChild(lvlNode, 'w:suff') ?? {})['w:val']
  if (suff === 'space' || suff === 'nothing' || suff === 'tab') level.suff = suff
  const isLgl = findChild(lvlNode, 'w:isLgl')
  if (isLgl && !['0', 'false', 'off'].includes(attrsOf(isLgl)['w:val'] ?? '')) level.isLgl = true
  const lvlJc = attrsOf(findChild(lvlNode, 'w:lvlJc') ?? {})['w:val']
  if (lvlJc === 'right' || lvlJc === 'end') level.lvlJc = 'right'
  else if (lvlJc === 'center') level.lvlJc = 'center'
  const pStyle = attrsOf(findChild(lvlNode, 'w:pStyle') ?? {})['w:val']
  if (pStyle) level.pStyle = pStyle
  const lvlRestart = parseInt(attrsOf(findChild(lvlNode, 'w:lvlRestart') ?? {})['w:val'] ?? '', 10)
  if (Number.isFinite(lvlRestart)) level.lvlRestart = lvlRestart
  const lvlPPr = findChild(lvlNode, 'w:pPr')
  if (lvlPPr && onOffOf(lvlPPr, 'w:bidi')) level.bidi = true
  const tabs = lvlPPr ? findChild(lvlPPr, 'w:tabs') : undefined
  const tabPos = tabs ? parseInt(attrsOf(findChild(tabs, 'w:tab') ?? {})['w:pos'] ?? '', 10) : NaN
  if (Number.isFinite(tabPos)) level.tabStop = tabPos
  const ind = lvlPPr ? findChild(lvlPPr, 'w:ind') : undefined
  if (ind) {
    const attrs = attrsOf(ind)
    // an explicit 0 is a real value: left="0" firstLine="0" puts the marker at the
    // margin with no hanging area (Word then tabs to the next default stop); an
    // absent left is 0 too (Word probe 2026-10-20: `right=360 hanging=360` hangs
    // the marker 18pt outside the start margin), left/right are logical start/end
    const left = parseInt(attrs['w:left'] ?? attrs['w:start'] ?? '', 10)
    level.indentLeft = Number.isFinite(left) ? left : 0
    const right = parseInt(attrs['w:right'] ?? attrs['w:end'] ?? '', 10)
    if (Number.isFinite(right)) level.indentRight = right
    const hanging = parseInt(attrs['w:hanging'] ?? '', 10)
    if (hanging > 0) level.hanging = hanging
    const firstLine = parseInt(attrs['w:firstLine'] ?? '', 10)
    if (!level.hanging && firstLine >= 0) level.firstLine = firstLine
  }
  const lvlRPr = findChild(lvlNode, 'w:rPr')
  const sz = lvlRPr ? parseInt(attrsOf(findChild(lvlRPr, 'w:sz') ?? {})['w:val'] ?? '', 10) : NaN
  if (sz > 0) level.szHalfPoints = sz
  const color = lvlRPr ? attrsOf(findChild(lvlRPr, 'w:color') ?? {})['w:val'] : undefined
  if (color && /^[0-9a-f]{6}$/i.test(color)) level.color = color.toUpperCase()
  const flag = (name: string) => {
    const el = lvlRPr ? findChild(lvlRPr, name) : undefined
    return !!el && !['0', 'false', 'off'].includes(attrsOf(el)['w:val'] ?? '')
  }
  if (flag('w:b')) level.bold = true
  if (flag('w:i')) level.italic = true
  const fonts = lvlRPr ? attrsOf(findChild(lvlRPr, 'w:rFonts') ?? {}) : {}
  const font = fonts['w:ascii'] ?? fonts['w:hAnsi'] ?? fonts['w:eastAsia']
  if (font) level.font = font
  const picId = parseInt(attrsOf(findChild(lvlNode, 'w:lvlPicBulletId') ?? {})['w:val'] ?? '', 10)
  if (Number.isFinite(picId)) level.picBulletId = picId
  return level
}

/** image relationship id inside a w:numPicBullet (VML v:imagedata or DrawingML a:blip) */
function picBulletRId(node: XNode): string | undefined {
  for (const child of childrenOf(node)) {
    if ('#text' in child) continue
    const name = nameOf(child)
    if (name === 'v:imagedata') return attrsOf(child)['r:id']
    if (name === 'a:blip') return attrsOf(child)['r:embed']
    const nested = picBulletRId(child)
    if (nested) return nested
  }
  return undefined
}

/** word/numbering.xml -> per-numId level definitions + the bullet/ordered classification */
export async function parseNumbering(zip: JSZip): Promise<{
  formats: Map<string, 'bullet' | 'ordered'>
  defs: Map<string, NumberingDef>
  /** w:numPicBulletId -> image relationship id (relative to word/_rels/numbering.xml.rels) */
  picBullets: Map<number, string>
}> {
  const formats = new Map<string, 'bullet' | 'ordered'>()
  const defs = new Map<string, NumberingDef>()
  const picBullets = new Map<number, string>()
  const file = zip.file('word/numbering.xml')
  if (!file) return { formats, defs, picBullets }
  const parsed = xmlParser.parse(await file.async('string')) as XNode[]
  const root = parsed.find((n) => nameOf(n) === 'w:numbering')
  if (!root) return { formats, defs, picBullets }

  for (const pic of findChildren(root, 'w:numPicBullet')) {
    const id = parseInt(attrsOf(pic)['w:numPicBulletId'] ?? '', 10)
    const rId = picBulletRId(pic)
    if (Number.isFinite(id) && rId) picBullets.set(id, rId)
  }

  const absLevels = new Map<string, Record<number, NumberingLevel>>()
  const numStyleLinks = new Map<string, string>()
  const styleLinkAbs = new Map<string, string>()
  const absStyleLink = new Map<string, string>()
  for (const abs of findChildren(root, 'w:abstractNum')) {
    const absId = attrsOf(abs)['w:abstractNumId']
    if (!absId) continue
    const levels: Record<number, NumberingLevel> = {}
    for (const lvl of findChildren(abs, 'w:lvl')) {
      const ilvl = parseInt(attrsOf(lvl)['w:ilvl'] ?? '', 10)
      if (Number.isFinite(ilvl)) levels[ilvl] = parseNumberingLevel(lvl)
    }
    absLevels.set(absId, levels)
    const numStyleLink = attrsOf(findChild(abs, 'w:numStyleLink') ?? {})['w:val']
    if (numStyleLink) numStyleLinks.set(absId, numStyleLink)
    const styleLink = attrsOf(findChild(abs, 'w:styleLink') ?? {})['w:val']
    if (styleLink) {
      styleLinkAbs.set(styleLink, absId)
      absStyleLink.set(absId, styleLink)
    }
  }
  // w:numStyleLink indirection: the abstractNum is a reference to a numbering style;
  // the real levels live on the abstractNum carrying the matching w:styleLink
  for (const absId of numStyleLinks.keys()) {
    const seen = new Set([absId])
    let target = absId
    for (;;) {
      const styleId = numStyleLinks.get(target)
      const next = styleId !== undefined ? styleLinkAbs.get(styleId) : undefined
      if (next === undefined || seen.has(next)) break
      seen.add(next)
      target = next
    }
    if (target !== absId) {
      absLevels.set(absId, { ...absLevels.get(target), ...absLevels.get(absId) })
    }
  }
  for (const num of findChildren(root, 'w:num')) {
    const numId = attrsOf(num)['w:numId']
    const absId = attrsOf(findChild(num, 'w:abstractNumId') ?? {})['w:val']
    if (!numId || !absId) continue
    const levels: Record<number, NumberingLevel> = { ...(absLevels.get(absId) ?? {}) }
    const startOverrides: Record<number, number> = {}
    for (const over of findChildren(num, 'w:lvlOverride')) {
      const ilvl = parseInt(attrsOf(over)['w:ilvl'] ?? '', 10)
      if (!Number.isFinite(ilvl)) continue
      const startVal = attrsOf(findChild(over, 'w:startOverride') ?? {})['w:val']
      if (startVal !== undefined) {
        const n = parseInt(startVal, 10)
        if (Number.isFinite(n)) startOverrides[ilvl] = n
      }
      const lvl = findChild(over, 'w:lvl')
      if (lvl) levels[ilvl] = parseNumberingLevel(lvl)
    }
    const listStyleId = numStyleLinks.get(absId) ?? absStyleLink.get(absId)
    defs.set(numId, {
      numId,
      abstractNumId: absId,
      levels,
      startOverrides,
      ...(listStyleId ? { listStyleId } : {}),
    })
    formats.set(numId, levels[0]?.numFmt === 'bullet' ? 'bullet' : 'ordered')
  }
  return { formats, defs, picBullets }
}
