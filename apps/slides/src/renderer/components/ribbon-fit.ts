/**
 * How the Slides band gives up room in a narrow window: the shared Office
 * steps (@genoffice/ui ribbon-group-fit) in PowerPoint for Mac's order where
 * it has one. What a tab leaves out follows, rightmost group first.
 */
import {
  fitOrder,
  installRibbonGroupFit,
  type RibbonFitOrder,
} from '@genoffice/ui/ribbon-group-fit'

export const SPACING = ['rb-band-tight', 'rb-band-snug'] as const

/** by ribbon tab (`data-ribbon-body`) */
export const FIT_ORDERS: Readonly<Record<string, RibbonFitOrder>> = {
  home: [
    ['homeInsert', 'icons'],
    ['drawing', 'icons'],
    ['slides', 'icons'],
    ['homeEditing', 'fold'],
    ['drawing', 'fold'],
    ['homeInsert', 'fold'],
    ['slides', 'fold'],
    ['paragraph', 'fold'],
    ['font', 'fold'],
  ],
  insert: [
    ['insertText', 'rows'],
    ['insertText', 'icons'],
    ['insertIllustrations', 'rows'],
    ['insertIllustrations', 'icons'],
    ['insertMedia', 'fold'],
    ['insertSymbols', 'fold'],
    ['insertText', 'fold'],
    ['insertLinks', 'fold'],
    ['insertIllustrations', 'fold'],
    ['insertImages', 'fold'],
  ],
  slideShow: fitOrder('showSetUp', 'showStart'),
}

export function installRibbonFit(root: HTMLElement): () => void {
  return installRibbonGroupFit(root, {
    orders: FIT_ORDERS,
    spacing: SPACING,
    popovers: '.rb-drop',
  })
}
