import { FluentIcon as SharedFluentIcon, type FluentIconProps } from '@genoffice/ui/fluent-icon'
import { FLUENT_RIBBON_ICONS, type FluentRibbonIconName } from './fluent-ribbon-icons'

// Office ribbon glyph sizes, shared by every app (see @genoffice/ui/ribbon-metrics)
export { FL_BIG, FL_SMALL, FL_STACK } from '@genoffice/ui/ribbon-metrics'

/**
 * A Word ribbon glyph from Microsoft's Fluent UI System Icons: the shared
 * FluentIcon over Docs' own generated table (apps/docs/scripts/fluent-icons.mjs).
 */
export function FluentIcon(props: FluentIconProps<FluentRibbonIconName>) {
  return <SharedFluentIcon table={FLUENT_RIBBON_ICONS} {...props} />
}
