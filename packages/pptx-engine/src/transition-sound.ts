/**
 * Transitions > Sound: the sound a slide change starts. The file names it as
 * <p:sndAc><p:stSnd><p:snd r:embed name/></p:stSnd></p:sndAc> inside the
 * slide's <p:transition>, the WAV being a part the slide relates to as audio.
 */
import type { OpenedPptx } from './index'
import type { Slide } from './types'
import {
  patchSlideTransitionSoundXml,
  readSlideTransitionSoundXml,
  type SlideTransitionSound,
} from './generate'
import { appendRels, ensureDefaultContentType, newMediaPart } from './media-insert'
import { cleanupDeletedElementResources } from './resource-cleanup'
import { resolveTarget } from './zip'

const AUDIO_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio'

const escapeAttr = (s: string) =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

export type NewTransitionSound =
  { kind: 'none' } | { kind: 'stop' } | { kind: 'file'; name: string; bytes: Uint8Array }

/** Sets the slide's transition sound; false when the slide is missing or nothing changes. */
export function setSlideTransitionSound(
  opened: OpenedPptx,
  slideIndex: number,
  sound: NewTransitionSound,
): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  const had = readSlideTransitionSoundXml(slide.bodySuffix)
  if (sound.kind !== 'file' && had.kind === sound.kind) return false
  let sndAc: string | null = null
  if (sound.kind === 'stop') sndAc = '<p:sndAc><p:endSnd/></p:sndAc>'
  if (sound.kind === 'file') {
    const part = newMediaPart(opened, 'audio', 'wav', sound.bytes)
    ensureDefaultContentType(opened, 'wav', 'audio/x-wav')
    const [rId] = appendRels(opened, slide, [
      { type: AUDIO_REL, target: `../media/${part.split('/').pop()}` },
    ])
    sndAc = `<p:sndAc><p:stSnd><p:snd r:embed="${rId}" name="${escapeAttr(sound.name)}"/></p:stSnd></p:sndAc>`
  }
  const body = patchSlideTransitionSoundXml(slide.bodySuffix, sndAc)
  if (body === slide.bodySuffix) return false
  const before = slide.bodySuffix
  slide.bodySuffix = body
  slide.structureDirty = true
  // the sound it replaces: its relationship goes, and its part when nothing else uses it
  if (had.kind === 'file') cleanupDeletedElementResources(opened, slide, before)
  return true
}

/** Loop Until Next Sound, on the sound the slide already has; false when it has none or nothing changes. */
export function setSlideTransitionSoundLoop(slide: Slide, loop: boolean): boolean {
  const had = readSlideTransitionSoundXml(slide.bodySuffix)
  if (had.kind !== 'file' || had.loop === loop) return false
  slide.bodySuffix = slide.bodySuffix.replace(
    /<p:stSnd\b[^>]*>/g,
    loop ? '<p:stSnd loop="1">' : '<p:stSnd>',
  )
  slide.structureDirty = true
  return true
}

/**
 * A sound the slide relates to as audio, by its relationship id: what an effect's
 * `<p:sndTgt r:embed>` names. Null for another kind of relationship or a part not in the file.
 */
export function readSlideSoundBytes(
  opened: OpenedPptx,
  slideIndex: number,
  rId: string,
): { bytes: Uint8Array; ext: string } | null {
  const slide = opened.deck.slides[slideIndex]
  const rel = slide && opened.archive.readRels(slide.path).get(rId)
  if (!slide || !rel || !/\/(?:audio|media)$/.test(rel.type)) return null
  const part = resolveTarget(slide.path, rel.target)
  const bytes = opened.archive.entries.get(part)
  return bytes
    ? { bytes: new Uint8Array(bytes), ext: part.split('.').pop()?.toLowerCase() ?? '' }
    : null
}

/** The WAV the slide's transition plays, for the show; null when it plays none. */
export function readSlideTransitionSoundBytes(
  opened: OpenedPptx,
  slideIndex: number,
): Uint8Array | null {
  const slide = opened.deck.slides[slideIndex]
  const sound: SlideTransitionSound | null = slide
    ? readSlideTransitionSoundXml(slide.bodySuffix)
    : null
  if (!slide || sound?.kind !== 'file') return null
  const rel = opened.archive.readRels(slide.path).get(sound.rId)
  const bytes = rel && opened.archive.entries.get(resolveTarget(slide.path, rel.target))
  return bytes ? new Uint8Array(bytes) : null
}
