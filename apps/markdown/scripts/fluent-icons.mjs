// Markdown's ribbon / status-bar glyphs taken from Fluent UI System Icons: the
// keys it shares with Docs come from the suite's dictionary (same meaning, same
// glyph), the meaning only this app has is added below. Regenerate with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/markdown/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/components/fluent-ribbon-icons.ts'
export const EXPORT = 'MD_FLUENT_ICONS'
export const TYPE = 'MdFluentIconName'

export const ICONS = {
  // Find (the quick-access row) and the status bar's zoom - / +, as in Docs
  ...pick(['search', 'zoomOut', 'zoomIn']),
  // Markdown only: withhold the selection from the model
  hideFromAi: ['eye_off', 'regular'],
  // (Image host is line art in md-ribbon-icons.tsx: Fluent's cloud_arrow_up
  // carries a solid disc, the band's only solid shape)
}
