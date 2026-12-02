/**
 * File > Always Open Read-Only: `p1710:readonlyRecommended` in an extension of
 * presProps ([MS-PPTX] 2.2.16). A deck that carries it asks to be opened
 * read-only; it is a recommendation, not a protection.
 */
import type { OpenedPptx } from './index'
import { presPropsPath } from './narration'
import { resolveTarget } from './zip'

const EXT_URI = '{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}'
const NS = 'http://schemas.microsoft.com/office/powerpoint/2017/10/main'
const PRES_PATH = 'ppt/presentation.xml'
const PRES_PROPS_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps'

const EXT = new RegExp(
  `<p:ext\\b[^>]*\\buri="${EXT_URI.replace(/[{}]/g, '\\$&')}"[^>]*>[\\s\\S]*?</p:ext>`,
  'i',
)
const FLAG = /<(?:[\w.-]+:)?readonlyRecommended\b[^>]*\bval="([^"]*)"/

export function parseReadOnlyRecommended(presPropsXml: string | null | undefined): boolean {
  const ext = presPropsXml ? EXT.exec(presPropsXml) : null
  const val = ext ? FLAG.exec(ext[0])?.[1] : undefined
  return val === '1' || val === 'true'
}

/** presProps XML with the recommendation set or taken out; everything else stays. */
export function writeReadOnlyRecommendedXml(presPropsXml: string, on: boolean): string {
  const existing = EXT.exec(presPropsXml)
  if (!on) {
    if (!existing) return presPropsXml
    return presPropsXml.replace(existing[0], '').replace(/<p:extLst>\s*<\/p:extLst>/, '')
  }
  const ext =
    `<p:ext uri="${EXT_URI}">` + `<p1710:readonlyRecommended xmlns:p1710="${NS}" val="1"/></p:ext>`
  if (existing) return presPropsXml.replace(existing[0], ext)
  if (presPropsXml.includes('</p:extLst>'))
    return presPropsXml.replace('</p:extLst>', `${ext}</p:extLst>`)
  const list = `<p:extLst>${ext}</p:extLst>`
  const opened = presPropsXml.replace(
    /<p:presentationPr\b([^>]*?)\/>/,
    (_all, attrs: string) => `<p:presentationPr${attrs}>${list}</p:presentationPr>`,
  )
  if (opened !== presPropsXml) return opened
  return presPropsXml.replace('</p:presentationPr>', `${list}</p:presentationPr>`)
}

export function readReadOnlyRecommended(opened: OpenedPptx): boolean {
  for (const rel of opened.archive.readRels(PRES_PATH).values()) {
    if (rel.type !== PRES_PROPS_REL) continue
    return parseReadOnlyRecommended(opened.archive.readText(resolveTarget(PRES_PATH, rel.target)))
  }
  return false
}

/** False when the file already says so. */
export function setReadOnlyRecommended(opened: OpenedPptx, on: boolean): boolean {
  if (readReadOnlyRecommended(opened) === on) return false
  const path = presPropsPath(opened)
  const xml = path && opened.archive.readText(path)
  if (!path || !xml) return false
  const next = writeReadOnlyRecommendedXml(xml, on)
  if (next === xml) return false
  opened.archive.entries.set(path, Buffer.from(next, 'utf8'))
  return true
}
