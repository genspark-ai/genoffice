/// How the PDF band gives up room in a narrow window: the shared Office steps
/// (@genoffice/ui ribbon-group-fit), in this ribbon's own order per tab. The
/// groups used most hold out longest.

import {
  fitOrder,
  installRibbonGroupFit,
  type RibbonFitOrder,
} from '@genoffice/ui/ribbon-group-fit'

export const SPACING = ['ribbon-tight', 'ribbon-snug'] as const

/** by ribbon tab (`data-ribbon-body`) */
export const FIT_ORDERS: Readonly<Record<string, RibbonFitOrder>> = {
  home: fitOrder('document', 'zoom', 'edit', 'markup'),
  annotate: fitOrder('protect', 'redact', 'line', 'draw', 'ai', 'markup'),
  edit: fitOrder('edit'),
  page: fitOrder('organize', 'pageSize', 'pages', 'rotate'),
  view: fitOrder('view', 'zoom', 'panels'),
  fillForm: fitOrder('insert', 'fields', 'fill'),
  formDesign: fitOrder('tools', 'fields'),
}

export function installRibbonFit(root: HTMLElement): () => void {
  return installRibbonGroupFit(root, { orders: FIT_ORDERS, spacing: SPACING, popovers: '.rb-drop' })
}
