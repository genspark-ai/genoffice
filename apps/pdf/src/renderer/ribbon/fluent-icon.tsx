import { FluentIcon as SharedFluentIcon, type FluentIconProps } from '@genoffice/ui/fluent-icon'
import { FLUENT_PDF_ICONS, type FluentPdfIconName } from './fluent-pdf-icons'

// the ribbon's glyph sizes, shared by every app (see @genoffice/ui/ribbon-metrics)
export { FL_BIG, FL_SMALL, FL_STACK } from '@genoffice/ui/ribbon-metrics'

/**
 * A PDF ribbon glyph from Microsoft's Fluent UI System Icons: the shared
 * FluentIcon over PDF's own generated table (apps/pdf/scripts/fluent-icons.mjs).
 * The same meaning wears the same Fluent icon as in Docs.
 */
export function FluentIcon(props: FluentIconProps<FluentPdfIconName>) {
  return <SharedFluentIcon table={FLUENT_PDF_ICONS} {...props} />
}
