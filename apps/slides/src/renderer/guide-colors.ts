/**
 * The colours guides are drawn in when their file names none: PowerPoint's own
 * for a slide's guides and for those of a slide master and a layout. Document
 * data, the same in both UI themes.
 */
import { STANDARD_COLORS } from '@genoffice/ui'
import type { ViewGuide } from '../shared/ipc'

export type GuideKind = 'slide' | 'master' | 'layout'

export const GUIDE_COLORS: Record<GuideKind, string> = {
  slide: '#A4A3A4',
  master: '#F26B43',
  layout: '#FBAE40',
}

export const guideLineColor = (guide: ViewGuide, kind: GuideKind): string =>
  guide.color ?? GUIDE_COLORS[kind]

/** the swatches of a guide's Color menu: PowerPoint's three guide colours, then the standard row */
export const GUIDE_SWATCHES: string[] = [
  ...Object.values(GUIDE_COLORS),
  ...STANDARD_COLORS.map((c) => `#${c.hex}`),
]
