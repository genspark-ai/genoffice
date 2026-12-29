import type { ClipboardContents, PasteSlideMode } from '../shared/ipc'
import type { StringKey } from './i18n/locale'

export type PasteFormat =
  'slide-theme' | 'slide-source' | 'slide-picture' | 'object' | 'picture' | 'html' | 'text'

export const PASTE_FORMAT_LABEL: Record<PasteFormat, StringKey> = {
  'slide-theme': 'appPasteOptTheme',
  'slide-source': 'appPasteOptSource',
  'slide-picture': 'appCtxPasteSlideAsPicture',
  object: 'ribbonPasteFormatObject',
  picture: 'ribbonPasteFormatPicture',
  html: 'ribbonPasteFormatHtml',
  text: 'ribbonPasteFormatText',
}

/** what the choice does, where "as {format}" would not say it */
export const PASTE_FORMAT_HINT: Partial<Record<PasteFormat, StringKey>> = {
  'slide-theme': 'ribbonPasteSpecialHintTheme',
  'slide-source': 'ribbonPasteSpecialHintSource',
  'slide-picture': 'ribbonPasteSpecialHintPicture',
}

export const SLIDE_PASTE_MODE: Partial<Record<PasteFormat, PasteSlideMode>> = {
  'slide-theme': 'theme',
  'slide-source': 'source',
  'slide-picture': 'picture',
}

/**
 * The formats a paste can take now, the default first. Text goes into the text
 * being edited; anything else lands on the slide, where a copy made in this
 * app comes before what other apps can read of it.
 */
export function pasteFormats(clip: ClipboardContents, editingText: boolean): PasteFormat[] {
  if (editingText && clip.text) return ['html', 'text']
  if (clip.source === 'slide') return ['slide-theme', 'slide-source', 'slide-picture']
  const formats: PasteFormat[] = clip.source === 'elements' ? ['object'] : []
  if (clip.image) formats.push('picture')
  if (clip.text && clip.source === 'external') formats.push('text')
  return formats
}
