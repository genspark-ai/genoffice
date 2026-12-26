import type { RenderSlide } from '@genoffice/pptx-render'
import type { TFunc } from './i18n/locale'
import { slideTitleText } from './zoom-actions'

/** what the file format writes for a slide without a title (PowerPoint's own words, never translated) */
const UNTITLED = 'PowerPoint Presentation'

/** The titles of another deck's slides, as its file gives them, with the stand-in taken out */
export const realTitle = (stored: string | undefined): string =>
  stored && stored !== UNTITLED ? stored : ''

/** A slide in a list, as PowerPoint writes it: "1. Agenda", or "1. Slide 1" when it has no title */
export const slideLabel = (t: TFunc, index: number, title = ''): string =>
  `${index + 1}. ${slideName(t, index, title)}`

/** without its number, for a list with numbers of its own */
export const slideName = (t: TFunc, index: number, title = ''): string =>
  title || t('ribbonSlideN', { n: index + 1 })

export const deckSlideLabel = (t: TFunc, slides: readonly RenderSlide[], index: number): string =>
  slideLabel(t, index, slides[index] ? slideTitleText(slides[index]) : '')
