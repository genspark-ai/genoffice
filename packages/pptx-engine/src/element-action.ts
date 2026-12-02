/**
 * Action Settings: what a click on an object, or the pointer moving over it,
 * does in the show. PowerPoint keeps the two as <a:hlinkClick> and
 * <a:hlinkHover> in the object's cNvPr; each names a target (a relationship or
 * a ppaction:// action), may hold a sound (<a:snd r:embed name/>, the WAV being
 * an audio part of the slide) and may ask for the highlight (highlightClick).
 */
import type { GroupElement, Slide } from './types'
import { escapeXmlAttr } from './xml-utils'
import { sliceGroupChildXmls } from './parse'
import { resolveTarget } from './zip'
import { cleanupSupersededSlideResources } from './resource-cleanup'
import {
  findGroupMember,
  groupChildSlices,
  materializeSlide,
  patchGroupMemberXml,
  patchedElementXml,
  patchSlideXml,
  type OpenedPptx,
} from './index'
import { appendRels, ensureDefaultContentType, newMediaPart } from './media-insert'
import {
  HYPERLINK_REL_TYPE,
  isFileLinkTarget,
  NO_ACTION,
  SLDJUMP_ACTION,
  SLIDE_REL_TYPE,
  resolveHlinkTag,
  type LinkTarget,
} from './hyperlink'
import { namedActionAttr } from './named-action'
import { unescapeXml } from './notes'

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const AUDIO_REL_TYPE = `${R_NS}/audio`

export type ActionEvent = 'click' | 'hover'

/** Hyperlink to: Custom Show…; `id` is the `id` of a <p:custShow>, which may no longer be there. */
export interface CustomShowTarget {
  kind: 'customshow'
  id: number
  /** Show and return: when the custom show ends, back to the slide the action is on */
  return?: boolean
  tooltip?: string
}

/**
 * Hyperlink to: Other File… and Other PowerPoint Presentation…. `target` is the
 * relationship's target as the file gives it: a file: URL, or a path relative to the deck.
 */
export interface FileTarget {
  kind: 'file'
  target: string
  tooltip?: string
}

export interface PresentationTarget {
  kind: 'presentation'
  target: string
  /** the slide to open at, counted from 1, with its title as PowerPoint keeps it beside the number */
  slide?: number
  title?: string
  /** that slide's id in the other presentation (`p:sldId id`), which PowerPoint adds to the target */
  slideId?: number
  tooltip?: string
}

export type ActionTarget = LinkTarget | CustomShowTarget | FileTarget | PresentationTarget

const FILE_ACTION = 'ppaction://hlinkfile'
const PRES_ACTION = 'ppaction://hlinkpres'

/** A link to a file outside the deck: the action says which kind, an external hyperlink relationship where. */
function externalFileOf(
  opened: OpenedPptx,
  slide: Slide,
  attrs: string,
  action: string | undefined,
): Omit<FileTarget, 'tooltip'> | Omit<PresentationTarget, 'tooltip'> | null {
  const pres = action?.startsWith(`${PRES_ACTION}?`) || action === PRES_ACTION
  // PowerPoint writes a link to a file with no action at all: the target says what it is
  if (!pres && action !== FILE_ACTION && action) return null
  const rId = attrOf(attrs, 'r:id')
  const rel = rId ? opened.archive.readRels(slide.path).get(rId) : undefined
  if (!rel || rel.type !== HYPERLINK_REL_TYPE || rel.targetMode !== 'External') return null
  if (!action && !isFileLinkTarget(rel.target)) return null
  if (!pres) return { kind: 'file', target: rel.target }
  // the target ends in "#<slide id>,<slide index>,<slide title>", the action repeats index and title
  const hash = rel.target.indexOf('#')
  const place = hash < 0 ? null : /^(\d*),(\d*),(.*)$/.exec(rel.target.slice(hash + 1))
  const query = action!.slice(PRES_ACTION.length + 1)
  const index = Number(/(?:^|&)slideindex=(\d+)/.exec(query)?.[1] ?? place?.[2] ?? 0)
  // the title comes last and may hold an ampersand of its own
  const title = /(?:^|&)slidetitle=(.*)$/.exec(query)?.[1] ?? place?.[3]
  const slideId = Number(place?.[1] ?? 0)
  return {
    kind: 'presentation',
    target: hash < 0 ? rel.target : rel.target.slice(0, hash),
    ...(index > 0 ? { slide: index } : {}),
    ...(title ? { title } : {}),
    ...(slideId > 0 ? { slideId } : {}),
  }
}

const CUSTOM_SHOW_ACTION = 'ppaction://customshow?id='

function customShowOf(action: string | undefined): Omit<CustomShowTarget, 'tooltip'> | null {
  const m = /^ppaction:\/\/customshow\?id=(\d+)(&return=(?:true|false))?$/.exec(action ?? '')
  if (!m) return null
  return {
    kind: 'customshow',
    id: Number(m[1]),
    ...(m[2]?.endsWith('true') ? { return: true } : {}),
  }
}

export interface ElementAction {
  /** null: nothing to follow (None), or an action this model does not follow (see `other`) */
  link: ActionTarget | null
  /** the ppaction:// value when it is one this model does not follow (a program, a macro, media…) */
  other?: string
  /** the sound's name as the file gives it, with the relationship of its WAV */
  sound?: { name: string; rId: string }
  highlight?: boolean
}

export interface ElementActions {
  click?: ElementAction
  hover?: ElementAction
}

export interface NewElementAction {
  link: ActionTarget | null
  /** a WAV to embed, or `keep` for the sound the action already plays; absent plays none */
  sound?: { name: string; bytes: Uint8Array } | 'keep'
  highlight?: boolean
}

const TAG: Record<ActionEvent, string> = { click: 'a:hlinkClick', hover: 'a:hlinkHover' }

const tagRe = (event: ActionEvent): RegExp =>
  new RegExp(`<${TAG[event]}\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${TAG[event]}>)`)

const attrOf = (attrs: string, name: string): string | undefined => {
  const m = new RegExp(`(?:^|\\s)${name}=(?:"([^"]*)"|'([^']*)')`).exec(attrs)
  return m ? unescapeXml(m[1] ?? m[2] ?? '') : undefined
}

/** The object's own cNvPr: where its open tag ends and, unless self-closing, its children. */
function ownCNvPr(xml: string): { open: RegExpExecArray; inner: string; innerEnd: number } | null {
  const open = /<p:cNvPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(xml)
  if (!open) return null
  const innerStart = open.index + open[0].length
  if (open[2] === '/') return { open, inner: '', innerEnd: innerStart }
  const end = xml.indexOf('</p:cNvPr>', innerStart)
  return end < 0 ? null : { open, inner: xml.slice(innerStart, end), innerEnd: end }
}

function readAction(
  opened: OpenedPptx,
  slide: Slide,
  inner: string,
  event: ActionEvent,
): ElementAction | undefined {
  const m = tagRe(event).exec(inner)
  if (!m) return undefined
  const attrs = m[1]!
  const action = attrOf(attrs, 'action')
  const own = customShowOf(action) ?? externalFileOf(opened, slide, attrs, action)
  const tooltip = attrOf(attrs, 'tooltip')
  const link: ActionTarget | null = own
    ? { ...own, ...(tooltip ? { tooltip } : {}) }
    : resolveHlinkTag(opened, slide, `<${TAG[event]}${attrs}>`)
  const snd = /<a:snd\b([^>]*?)\/?>/.exec(m[2] ?? '')
  const rId = snd && attrOf(snd[1]!, 'r:embed')
  return {
    link,
    ...(!link && action && action !== NO_ACTION ? { other: action } : {}),
    ...(snd && rId ? { sound: { name: attrOf(snd[1]!, 'name') ?? '', rId } } : {}),
    ...(/^(?:1|true)$/.test(attrOf(attrs, 'highlightClick') ?? '') ? { highlight: true } : {}),
  }
}

function actionsIn(opened: OpenedPptx, slide: Slide, xml: string): ElementActions {
  const own = ownCNvPr(xml)
  if (!own) return {}
  const click = readAction(opened, slide, own.inner, 'click')
  const hover = readAction(opened, slide, own.inner, 'hover')
  return { ...(click ? { click } : {}), ...(hover ? { hover } : {}) }
}

/** The member's own bytes inside its top-level group, through the groups on the way. */
function groupMemberXml(slide: Slide, groupId: string, memberId: string): string | null {
  const found = findGroupMember(slide, groupId, memberId)
  if (!found) return null
  let xml = found.grp.anchor.originalXml
  for (const el of found.chain) {
    const slice = el.nvId ? groupChildSlices(xml).find((s) => s.nvId === el.nvId) : undefined
    if (!slice) return null
    xml = slice.xml
  }
  return xml
}

/** The click and mouse-over actions of an object; `groupId` names the top-level group of a member. */
export function getElementActions(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  groupId?: string,
): ElementActions {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return {}
  if (groupId) {
    const xml = groupMemberXml(slide, groupId, elementId)
    return xml == null ? {} : actionsIn(opened, slide, xml)
  }
  const el = slide.elements.find((e) => e.id === elementId)
  return el ? actionsIn(opened, slide, patchedElementXml(el)) : {}
}

/** Every object of the slide that answers a click or the pointer (group members included). */
export function getSlideActions(
  opened: OpenedPptx,
  slideIndex: number,
): Array<{ elementId: string } & ElementActions> {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return []
  const out: Array<{ elementId: string } & ElementActions> = []
  const walk = (elements: Slide['elements'], xmlOf: (i: number) => string) => {
    elements.forEach((el, i) => {
      const xml = xmlOf(i)
      const actions = actionsIn(opened, slide, xml)
      if (actions.click || actions.hover) out.push({ elementId: el.id, ...actions })
      if (el.type === 'group') {
        const childXmls = sliceGroupChildXmls(xml)
        walk((el as GroupElement).children, (j) => childXmls[j] ?? '')
      }
    })
  }
  walk(slide.elements, (i) => patchedElementXml(slide.elements[i]!))
  return out
}

/** The WAV behind an action's sound relationship; null when it is not an audio part of the slide. */
export function readActionSoundBytes(
  opened: OpenedPptx,
  slideIndex: number,
  rId: string,
): Uint8Array | null {
  const slide = opened.deck.slides[slideIndex]
  const rel = slide && opened.archive.readRels(slide.path).get(rId)
  if (!slide || !rel || rel.type !== AUDIO_REL_TYPE || rel.targetMode === 'External') return null
  const bytes = opened.archive.entries.get(resolveTarget(slide.path, rel.target))
  return bytes ? new Uint8Array(bytes) : null
}

function buildTag(
  opened: OpenedPptx,
  slide: Slide,
  event: ActionEvent,
  action: NewElementAction,
  oldTag: RegExpExecArray | null,
): string | null {
  let target: string
  const { link } = action
  if (!link) {
    target = ` r:id="" action="${NO_ACTION}"`
  } else if (link.kind === 'url') {
    const [rid] = appendRels(opened, slide, [
      { type: HYPERLINK_REL_TYPE, target: link.url, external: true },
    ])
    target = ` r:id="${rid}"`
  } else if (link.kind === 'action') {
    target = ` r:id="" action="${namedActionAttr(link.action)}"`
  } else if (link.kind === 'customshow') {
    target = ` r:id="" action="${CUSTOM_SHOW_ACTION}${link.id}${link.return ? '&amp;return=true' : ''}"`
  } else if (link.kind === 'file') {
    const [rid] = appendRels(opened, slide, [
      { type: HYPERLINK_REL_TYPE, target: link.target, external: true },
    ])
    target = ` r:id="${rid}"`
  } else if (link.kind === 'presentation') {
    const at = link.slide ?? 1
    const title = link.title ?? ''
    const place = link.slideId ? `#${link.slideId},${at},${title}` : ''
    const [rid] = appendRels(opened, slide, [
      { type: HYPERLINK_REL_TYPE, target: link.target + place, external: true },
    ])
    const action = `${PRES_ACTION}?slideindex=${at}&slidetitle=${title}`
    target = ` r:id="${rid}" action="${escapeXmlAttr(action)}"`
  } else {
    const dst = opened.deck.slides[link.slideIndex]
    if (!dst) return null
    const [rid] = appendRels(opened, slide, [
      { type: SLIDE_REL_TYPE, target: dst.path.split('/').pop()! },
    ])
    target = ` r:id="${rid}" action="${SLDJUMP_ACTION}"`
  }
  let snd = ''
  if (action.sound === 'keep') {
    snd = /<a:snd\b[^>]*?\/>|<a:snd\b[^>]*>[\s\S]*?<\/a:snd>/.exec(oldTag?.[2] ?? '')?.[0] ?? ''
  } else if (action.sound) {
    const part = newMediaPart(opened, 'audio', 'wav', action.sound.bytes)
    ensureDefaultContentType(opened, 'wav', 'audio/x-wav')
    const [rid] = appendRels(opened, slide, [
      { type: AUDIO_REL_TYPE, target: `../media/${part.split('/').pop()}` },
    ])
    snd = `<a:snd r:embed="${rid}" name="${escapeXmlAttr(action.sound.name)}"/>`
  }
  if (!link && !snd && !action.highlight) return ''
  const tooltip = link?.tooltip ?? (oldTag ? attrOf(oldTag[1]!, 'tooltip') : undefined)
  const tip = link && tooltip ? ` tooltip="${escapeXmlAttr(tooltip)}"` : ''
  const highlight = action.highlight ? ' highlightClick="1"' : ''
  const head = `<${TAG[event]} xmlns:r="${R_NS}"${target}${tip}${highlight}`
  return snd ? `${head}>${snd}</${TAG[event]}>` : `${head}/>`
}

/** The object's bytes with the actions of its cNvPr patched; null when it has none or a target is gone. */
function patchActionsXml(
  opened: OpenedPptx,
  slide: Slide,
  xml: string,
  patch: { click?: NewElementAction | null; hover?: NewElementAction | null },
): string | null {
  const own = ownCNvPr(xml)
  if (!own) return null

  // schema order inside cNvPr: hlinkClick, hlinkHover, extLst
  let rest = own.inner
  const tags: string[] = []
  for (const event of ['click', 'hover'] as const) {
    const old = tagRe(event).exec(rest)
    if (old) rest = rest.slice(0, old.index) + rest.slice(old.index + old[0].length)
    const next = patch[event]
    if (next === undefined) tags.push(old?.[0] ?? '')
    else if (next) {
      const tag = buildTag(opened, slide, event, next, old)
      if (tag === null) return null
      tags.push(tag)
    }
  }
  const inner = tags.join('') + rest
  const attrs = own.open[1]!
  const innerStart = own.open.index + own.open[0].length
  const tail = xml.slice(own.open[2] === '/' ? innerStart : own.innerEnd + '</p:cNvPr>'.length)
  return (
    xml.slice(0, own.open.index) +
    (inner ? `<p:cNvPr${attrs}>${inner}</p:cNvPr>` : `<p:cNvPr${attrs}/>`) +
    tail
  )
}

/**
 * Sets the click and/or mouse-over action of an object: a key left out of
 * `patch` keeps what the object has, null removes it. An action with no
 * target, sound or highlight is removed too, as PowerPoint writes None.
 * `groupId` names the top-level group of a member, at any depth.
 * Returns the re-read slide (element ids refreshed), or null when it fails.
 */
export function setElementActions(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: { click?: NewElementAction | null; hover?: NewElementAction | null },
  groupId?: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const previousXml = patchSlideXml(slide)
  if (groupId) {
    const found = findGroupMember(slide, groupId, elementId)
    if (!found) return null
    let done = false
    const ok = patchGroupMemberXml(found.grp, found.chain, (xml) => {
      const next = patchActionsXml(opened, slide, xml, patch)
      done = next != null
      return next ?? xml
    })
    if (!ok || !done) return null
  } else {
    const el = slide.elements.find((e) => e.id === elementId)
    const next = el && patchActionsXml(opened, slide, patchedElementXml(el), patch)
    if (!el || next == null) return null
    el.anchor = { ...el.anchor, originalXml: next }
    el.dirty = false
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return materializeSlide(opened, slideIndex)
}
