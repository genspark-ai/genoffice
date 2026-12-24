/// How the band gives up room in a narrow window: the shared Office steps
/// (@genoffice/ui ribbon-group-fit) in this ribbon's own order.

import { fitOrder, installRibbonGroupFit } from '@genoffice/ui/ribbon-group-fit'

export const SPACING = ['ribbon-tight', 'ribbon-snug'] as const
export const FIT_ORDER = fitOrder('view', 'insert')

export function installRibbonFit(root: HTMLElement): () => void {
  return installRibbonGroupFit(root, {
    orders: { '': FIT_ORDER },
    spacing: SPACING,
    popovers: '.rb-menu, .table-picker',
  })
}
