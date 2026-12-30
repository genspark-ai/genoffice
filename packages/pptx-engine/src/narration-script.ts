/**
 * The narration script of a slide: what is said, sentence by sentence, when each sentence
 * starts in the slide's narration audio, and which object it is about. Captions, "appears
 * when mentioned" and the pointer of an exported video are all read from it.
 *
 * It is kept as a slide tag (`<p:custDataLst><p:tags r:id>` → `ppt/tags/tagN.xml`), the
 * storage PowerPoint gives add-ins, so PowerPoint carries it through a save untouched.
 */
import { animClassOf, animTargets, getSlideAnimations, setSlideAnimations } from './animation'
import type { SlideAnimation } from './animation'
import type { OpenedPptx } from './index'
import { narrationSpids } from './narration'
import { addContentTypeOverride, appendRelationship } from './notes'
import type { Slide } from './types'
import { escapeXmlAttr } from './xml-utils'
import { relsPathFor, resolveTarget } from './zip'
import {
  scriptVoiced,
  sentenceTargets,
  type NarrationCueTarget,
  type NarrationScript,
  type NarrationSentence,
} from './narration-text'
import type { SlideElement } from './types'

export * from './narration-text'

const TAGS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags'
const TAGS_CT = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
/** PowerPoint upper-cases tag names on save. */
export const NARRATION_SCRIPT_TAG = 'GENOFFICE_NARRATION_SCRIPT'
type CueEntrance = Pick<SlideAnimation, 'effect' | 'durationMs' | 'direction'>

/**
 * Entrance given to an object that appears when mentioned and has none of its own: a chart
 * is drawn along its axis, a table comes down row by row, a picture grows into its place.
 */
function cueEntrance(el: SlideElement | undefined): CueEntrance {
  const kind = el?.type === 'passthrough' ? el.kind : el?.type
  if (kind === 'chart') return { effect: 'wipe', direction: 'left', durationMs: 900 }
  if (kind === 'table') return { effect: 'wipe', direction: 'top', durationMs: 600 }
  if (kind === 'picture') return { effect: 'fadedZoom', durationMs: 600 }
  return { effect: 'fade', durationMs: 400 }
}

function parseScript(raw: string): NarrationScript | null {
  try {
    const data = JSON.parse(raw) as Partial<NarrationScript>
    if (!data || !Array.isArray(data.sentences)) return null
    const sentences = data.sentences.flatMap((s): NarrationSentence[] => {
      if (!s || typeof s.text !== 'string') return []
      const num = (v: unknown): number | undefined =>
        typeof v === 'number' && Number.isFinite(v) ? v : undefined
      const startMs = num(s.startMs)
      const endMs = num(s.endMs)
      const spid = num(s.spid)
      const paragraph = num(s.paragraph)
      const also = (Array.isArray(s.also) ? s.also : []).flatMap((t): NarrationCueTarget[] => {
        const id = num(t?.spid)
        const para = num(t?.paragraph)
        return id == null ? [] : [{ spid: id, ...(para != null ? { paragraph: para } : {}) }]
      })
      return [
        {
          text: s.text,
          ...(typeof s.say === 'string' && s.say ? { say: s.say } : {}),
          ...(startMs != null && endMs != null ? { startMs, endMs } : {}),
          ...(typeof s.voiced === 'string' ? { voiced: s.voiced } : {}),
          ...(typeof s.sent === 'string' ? { sent: s.sent } : {}),
          ...(spid != null ? { spid } : {}),
          ...(spid != null && paragraph != null ? { paragraph } : {}),
          ...(spid != null
            ? { action: s.action === 'highlight' ? ('highlight' as const) : ('appear' as const) }
            : {}),
          ...(spid != null && also.length ? { also } : {}),
        },
      ]
    })
    return {
      ...(typeof data.voice === 'string' ? { voice: data.voice } : {}),
      ...(typeof data.language === 'string' ? { language: data.language } : {}),
      ...(typeof data.speed === 'number' ? { speed: data.speed } : {}),
      ...(typeof data.tone === 'string' ? { tone: data.tone } : {}),
      sentences,
    }
  } catch {
    return null
  }
}

const decodeAttr = (v: string): string =>
  v
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_m, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')

/** The slide's own `<p:custDataLst>` sits in `<p:cSld>`, after the shape tree. */
function slideTagsRid(slide: Slide): string | null {
  const end = slide.bodySuffix.indexOf('</p:cSld>')
  if (end < 0) return null
  const m = /<p:custDataLst>[\s\S]*?<p:tags\b[^>]*\br:id="([^"]+)"/.exec(
    slide.bodySuffix.slice(0, end),
  )
  return m ? m[1]! : null
}

function slideTagsPath(opened: OpenedPptx, slide: Slide): string | null {
  const rid = slideTagsRid(slide)
  const rel = rid ? opened.archive.readRels(slide.path).get(rid) : undefined
  const path = rel ? resolveTarget(slide.path, rel.target) : ''
  return path && opened.archive.has(path) ? path : null
}

const TAG_RE = new RegExp(`<p:tag\\b[^>]*\\bname="${NARRATION_SCRIPT_TAG}"[^>]*?/>`, 'i')

export function getNarrationScript(opened: OpenedPptx, slideIndex: number): NarrationScript | null {
  const slide = opened.deck.slides[slideIndex]
  const path = slide && slideTagsPath(opened, slide)
  const xml = path ? opened.archive.readText(path) : null
  const tag = xml ? TAG_RE.exec(xml) : null
  const val = tag ? /\bval="([^"]*)"/.exec(tag[0]) : null
  return val ? parseScript(decodeAttr(val[1]!)) : null
}

function nextTagsPath(opened: OpenedPptx): string {
  let max = 0
  for (const path of opened.archive.entries.keys()) {
    const m = /^ppt\/tags\/tag(\d+)\.xml$/.exec(path)
    if (m) max = Math.max(max, Number(m[1]))
  }
  return `ppt/tags/tag${max + 1}.xml`
}

/** A copied slide shares its source's tags part until one of the two is written. */
function tagsPartShared(opened: OpenedPptx, slide: Slide, tagsPath: string): boolean {
  return opened.deck.slides.some(
    (other) =>
      other !== slide &&
      [...opened.archive.readRels(other.path).values()].some(
        (rel) => rel.type === TAGS_REL && resolveTarget(other.path, rel.target) === tagsPath,
      ),
  )
}

function writeTagsPart(opened: OpenedPptx, path: string, xml: string): void {
  opened.archive.entries.set(path, Buffer.from(xml, 'utf8'))
}

/** Stores the slide's script; `null` removes it. Other tags of the slide are kept. */
export function setNarrationScript(
  opened: OpenedPptx,
  slideIndex: number,
  script: NarrationScript | null,
): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  const { archive } = opened
  const tag = script
    ? `<p:tag name="${NARRATION_SCRIPT_TAG}" val="${escapeXmlAttr(JSON.stringify(script))}"/>`
    : ''
  let path = slideTagsPath(opened, slide)
  if (path) {
    const xml = archive.readText(path) ?? ''
    const next = TAG_RE.test(xml)
      ? xml.replace(TAG_RE, () => tag)
      : /<p:tagLst\b[^>]*\/>/.test(xml)
        ? xml.replace(/<p:tagLst\b([^>]*)\/>/, (_m, a: string) => `<p:tagLst${a}>${tag}</p:tagLst>`)
        : xml.replace('</p:tagLst>', () => `${tag}</p:tagLst>`)
    if (next === xml) return true
    if (tagsPartShared(opened, slide, path)) {
      const own = nextTagsPath(opened)
      addContentTypeOverride(archive, own, TAGS_CT)
      const relsPath = relsPathFor(slide.path)
      const rid = slideTagsRid(slide)!
      const rels = archive.readText(relsPath) ?? ''
      archive.entries.set(
        relsPath,
        Buffer.from(
          rels.replace(
            new RegExp(`(<Relationship\\b[^>]*\\bId="${rid}"[^>]*\\bTarget=")[^"]*"`),
            (_m, head: string) => `${head}../${own.slice(4)}"`,
          ),
          'utf8',
        ),
      )
      path = own
    }
    writeTagsPart(opened, path, next)
    return true
  }
  if (!script) return true
  const end = slide.bodySuffix.indexOf('</p:cSld>')
  if (end < 0) return false
  path = nextTagsPath(opened)
  writeTagsPart(
    opened,
    path,
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      `<p:tagLst xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">${tag}</p:tagLst>`,
  )
  addContentTypeOverride(archive, path, TAGS_CT)
  const rid = appendRelationship(archive, slide.path, TAGS_REL, `../${path.slice(4)}`)
  const ns = /\bxmlns:r=/.test(slide.bodyPrefix) ? '' : ` xmlns:r="${NS_R}"`
  const ref = `<p:tags${ns} r:id="${rid}"/>`
  const head = slide.bodySuffix.slice(0, end)
  const list = /<p:custDataLst\s*\/>|<\/p:custDataLst>/.exec(head)
  if (list) {
    const filled = list[0].startsWith('</')
      ? `${ref}${list[0]}`
      : `<p:custDataLst>${ref}</p:custDataLst>`
    slide.bodySuffix =
      head.slice(0, list.index) + filled + slide.bodySuffix.slice(list.index + list[0].length)
  } else {
    const ext = head.lastIndexOf('<p:extLst')
    const at = ext >= 0 ? ext : end
    slide.bodySuffix =
      slide.bodySuffix.slice(0, at) +
      `<p:custDataLst>${ref}</p:custDataLst>` +
      slide.bodySuffix.slice(at)
  }
  slide.structureDirty = true
  return true
}

const cueKey = (spid: number, paragraph?: number): string => `${spid}:${paragraph ?? ''}`

const isCueEntrance = (a: SlideAnimation, keys: ReadonlySet<string>): boolean =>
  a.triggerSpid == null &&
  animClassOf(a.effect) === 'entrance' &&
  keys.has(cueKey(a.spid, a.paragraph))

/**
 * Times the entrance of every object a voiced sentence makes appear to the moment the
 * sentence starts, as effects that run with the narration, so the slide show plays them the
 * same way the exported video does. An object keeps the entrance it had; one without gets a
 * fade. `previous` is the script these effects were last written from: an object it made
 * appear and this one does not loses that entrance.
 */
export function applyNarrationCues(
  slide: Slide,
  script: NarrationScript,
  previous?: NarrationScript | null,
): void {
  const cues = new Map<string, { spid: number; paragraph?: number; startMs: number }>()
  if (scriptVoiced(script)) {
    for (const s of script.sentences) {
      if (s.action !== 'appear') continue
      for (const t of sentenceTargets(s)) {
        const key = cueKey(t.spid, t.paragraph)
        if (!cues.has(key)) cues.set(key, { ...t, startMs: s.startMs! })
      }
    }
  }
  const managed = new Set(cues.keys())
  // only a voiced script wrote entrances: one never voiced owns none of the slide's
  if (previous && scriptVoiced(previous))
    for (const s of previous.sentences)
      if (s.action === 'appear')
        for (const t of sentenceTargets(s)) managed.add(cueKey(t.spid, t.paragraph))
  if (!managed.size) return
  const targets = animTargets(slide)

  const anims = getSlideAnimations(slide)
  const narration = new Set(narrationSpids(slide))
  const lead = anims.filter((a) => narration.has(a.spid))
  const rest = anims.filter((a) => !narration.has(a.spid) && !isCueEntrance(a, managed))
  const timed = [...cues.values()].sort((a, b) => a.startMs - b.startMs)
  let prevStart = 0
  const entrances = timed.map((cue, i): SlideAnimation => {
    const own = anims.find((a) => isCueEntrance(a, new Set([cueKey(cue.spid, cue.paragraph)])))
    const delayMs = cue.startMs - prevStart
    prevStart = cue.startMs
    return {
      ...(own ?? { spid: cue.spid, ...cueEntrance(targets.get(cue.spid)?.el) }),
      ...(cue.paragraph != null ? { paragraph: cue.paragraph } : {}),
      // with no narration ahead of it, the first one opens the slide's automatic step
      trigger: i === 0 && !lead.length ? 'afterPrev' : 'withPrev',
      delayMs,
    } as SlideAnimation
  })
  setSlideAnimations(slide, [...lead, ...entrances, ...rest])
}

/** Drops the links to objects the slide no longer has. */
export function pruneNarrationTargets(slide: Slide, script: NarrationScript): NarrationScript {
  const ids = animTargets(slide)
  return {
    ...script,
    sentences: script.sentences.map((s) => {
      const all = sentenceTargets(s)
      const left = all.filter((t) => ids.has(t.spid))
      if (left.length === all.length) return s
      const { spid: _spid, paragraph: _paragraph, action, also: _also, ...kept } = s
      const [first, ...rest] = left
      // the sentence stays about what is left of its objects
      return first ? { ...kept, ...first, action, ...(rest.length ? { also: rest } : {}) } : kept
    }),
  }
}
