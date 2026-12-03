/**
 * Slide Show > Set Up Show: the deck's `<p:showPr>` in presProps. Only what the
 * app's own show honours is modelled; the show type, pen colour and a custom
 * show reference are kept as the file has them.
 */
import type { OpenedPptx } from './index'
import { presPropsPath, SHOW_PR_FOLLOWERS } from './narration'
import { resolveTarget } from './zip'
import {
  handoutSlidesPerPage,
  notesPageOrientation,
  setNotesPageOrientation,
  type HandoutSlidesPerPage,
  type PageOrientation,
} from './page-master'

export interface ShowSetup {
  loop: boolean
  showNarration: boolean
  showAnimation: boolean
  useTimings: boolean
  /** 1-based first and last slide; null plays all, or the custom show */
  range: { start: number; end: number } | null
  /** id of the custom show to play, from `<p:custShowLst>` */
  customShow: number | null
  /** presented by a speaker, browsed in a window, or run at a kiosk */
  type: ShowType
}

export type ShowType = 'speaker' | 'window' | 'kiosk'
const TYPE_ELEMENT: Record<ShowType, string> = {
  speaker: 'present',
  window: 'browse',
  kiosk: 'kiosk',
}

/** A deck without `<p:showPr>` plays everything, as PowerPoint does. */
export const DEFAULT_SHOW_SETUP: ShowSetup = {
  loop: false,
  showNarration: true,
  showAnimation: true,
  useTimings: true,
  range: null,
  customShow: null,
  type: 'speaker',
}

const SHOW_PR = /<p:showPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/p:showPr>)/
const SLIDE_LIST =
  /<p:(?:sldAll|sldRg|custShow)\b[^>]*?(?:\/>|>[\s\S]*?<\/p:(?:sldAll|sldRg|custShow)>)/
const SHOW_TYPE = /<p:(present|browse|kiosk)\b[^>]*?(?:\/>|>[\s\S]*?<\/p:\1>)/

function flag(attrs: string, name: string, fallback: boolean): boolean {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)
  return m ? m[1] === '1' || m[1] === 'true' : fallback
}

export function parseShowSetup(presPropsXml: string | null | undefined): ShowSetup {
  const m = presPropsXml ? SHOW_PR.exec(presPropsXml) : null
  if (!m) return { ...DEFAULT_SHOW_SETUP }
  const attrs = m[1] ?? ''
  const rg = /<p:sldRg\b[^>]*>/.exec(m[2] ?? '')
  const st = rg && /\sst="(\d+)"/.exec(rg[0])
  const end = rg && /\send="(\d+)"/.exec(rg[0])
  const custom = /<p:custShow\b[^>]*\sid="(\d+)"/.exec(m[2] ?? '')
  const element = SHOW_TYPE.exec(m[2] ?? '')?.[1]
  return {
    loop: flag(attrs, 'loop', false),
    // the schema default: an element that does not say so plays no narration
    showNarration: flag(attrs, 'showNarration', false),
    showAnimation: flag(attrs, 'showAnimation', true),
    useTimings: flag(attrs, 'useTimings', true),
    range: st && end ? { start: Number(st[1]), end: Number(end[1]) } : null,
    customShow: custom ? Number(custom[1]) : null,
    type: element === 'browse' ? 'window' : element === 'kiosk' ? 'kiosk' : 'speaker',
  }
}

function sameRange(a: ShowSetup['range'], b: ShowSetup['range']): boolean {
  return a === b || (!!a && !!b && a.start === b.start && a.end === b.end)
}

/** presProps XML with the setup written into `<p:showPr>`; other show properties stay. */
export function writeShowSetupXml(presPropsXml: string, setup: ShowSetup): string {
  const flags: [string, boolean][] = [
    ['loop', setup.loop],
    ['showNarration', setup.showNarration],
    ['showAnimation', setup.showAnimation],
    ['useTimings', setup.useTimings],
  ]
  const m = SHOW_PR.exec(presPropsXml)
  let attrs = m?.[1] ?? ''
  for (const [name, on] of flags) {
    const value = ` ${name}="${on ? '1' : '0'}"`
    const existing = new RegExp(`\\s${name}="[^"]*"`)
    attrs = existing.test(attrs) ? attrs.replace(existing, value) : attrs + value
  }
  let inner = m?.[2] ?? ''
  const now = parseShowSetup(presPropsXml)
  if (now.type !== setup.type) {
    const type = `<p:${TYPE_ELEMENT[setup.type]}/>`
    const existing = SHOW_TYPE.exec(inner)
    inner = existing ? inner.replace(existing[0], type) : type + inner
  }
  if (!sameRange(now.range, setup.range) || now.customShow !== setup.customShow) {
    inner = inner.replace(SLIDE_LIST, '')
    const list =
      setup.customShow !== null
        ? `<p:custShow id="${setup.customShow}"/>`
        : setup.range
          ? `<p:sldRg st="${setup.range.start}" end="${setup.range.end}"/>`
          : ''
    if (list) {
      const type = SHOW_TYPE.exec(inner)
      inner = type ? inner.replace(type[0], type[0] + list) : list + inner
    }
  }
  const element = inner ? `<p:showPr${attrs}>${inner}</p:showPr>` : `<p:showPr${attrs}/>`
  if (m) return presPropsXml.replace(m[0], element)
  const opened = presPropsXml.replace(
    /<p:presentationPr\b([^>]*?)\/>/,
    (_all, rootAttrs: string) => `<p:presentationPr${rootAttrs}>${element}</p:presentationPr>`,
  )
  if (opened !== presPropsXml) return opened
  return presPropsXml.replace(SHOW_PR_FOLLOWERS, (follower) => `${element}${follower}`)
}

const PRES_PATH = 'ppt/presentation.xml'
const PRES_PROPS_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps'

export function readShowSetup(opened: OpenedPptx): ShowSetup {
  for (const rel of opened.archive.readRels(PRES_PATH).values()) {
    if (rel.type !== PRES_PROPS_REL) continue
    return parseShowSetup(opened.archive.readText(resolveTarget(PRES_PATH, rel.target)))
  }
  return { ...DEFAULT_SHOW_SETUP }
}

/** False when the file already says exactly this. */
export function setShowSetup(opened: OpenedPptx, setup: ShowSetup): boolean {
  const now = readShowSetup(opened)
  const same =
    now.loop === setup.loop &&
    now.showNarration === setup.showNarration &&
    now.showAnimation === setup.showAnimation &&
    now.useTimings === setup.useTimings &&
    sameRange(now.range, setup.range) &&
    now.customShow === setup.customShow &&
    now.type === setup.type
  if (same) return false
  const path = presPropsPath(opened)
  const xml = path && opened.archive.readText(path)
  if (!path || !xml) return false
  const next = writeShowSetupXml(xml, setup)
  if (next === xml) return false
  opened.archive.entries.set(path, Buffer.from(next, 'utf8'))
  return true
}

export interface HandoutSetup {
  /** what the file's print properties name (`<p:prnPr prnWhat>`); null when they name no handout layout */
  slidesPerPage: HandoutSlidesPerPage | null
  orientation: PageOrientation
}

const presPropsXml = (opened: OpenedPptx): string | null => {
  for (const rel of opened.archive.readRels(PRES_PATH).values()) {
    if (rel.type === PRES_PROPS_REL) {
      return opened.archive.readText(resolveTarget(PRES_PATH, rel.target))
    }
  }
  return null
}

export function readHandoutSetup(opened: OpenedPptx): HandoutSetup {
  return {
    slidesPerPage: handoutSlidesPerPage(presPropsXml(opened)),
    orientation: notesPageOrientation(opened.archive),
  }
}

/**
 * Turns the handout (and notes) page; false when nothing changed. Slides per
 * page is read for the print dialog but never written: PowerPoint does not
 * keep Handout Master's choice in the file.
 */
export function setHandoutSetup(
  opened: OpenedPptx,
  setup: { orientation: PageOrientation },
): boolean {
  return setNotesPageOrientation(opened.archive, setup.orientation)
}
