import type { RenderNode } from '@genoffice/pptx-render'
import {
  contextElementTypeForNode,
  contextualTabFor,
  type ContextTab,
} from './components/context-tabs'

export type DblClickAction =
  | { kind: 'editText' }
  | { kind: 'enterGroup' }
  | { kind: 'editSmartArt' }
  | { kind: 'editCell' }
  | { kind: 'playMedia' }
  | { kind: 'openObject' }
  | { kind: 'openTab'; tab: ContextTab; formatPane?: true }

export interface DblClickContext {
  /** Text can be edited in place (connectors never; group children only when the overlay can follow) */
  editable: boolean
  insideGroup: boolean
  canEnterGroup: boolean
  canPlayMedia: boolean
  canOpenObject?: boolean
  canEditSmartArt?: boolean
  /** Table only: the pointer landed on a cell rather than the border */
  hitCell?: boolean
}

/** A shape that shows a picture and holds no text: to the user it is a picture */
function isPictureFilledShape(node: RenderNode): boolean {
  return (
    (node.type === 'shape' || node.type === 'text') &&
    node.fill?.kind === 'image' &&
    contextElementTypeForNode(node) === 'shape'
  )
}

export function dblClickActionFor(node: RenderNode, ctx: DblClickContext): DblClickAction | null {
  if (isPictureFilledShape(node)) return { kind: 'openTab', tab: 'shapeFormat', formatPane: true }
  if (ctx.editable) return { kind: 'editText' }
  if (!ctx.insideGroup) {
    // a diagram is edited as a list of items; the shapes drawn for it cannot be entered
    if (node.type === 'group' && node.smartArt)
      return ctx.canEditSmartArt ? { kind: 'editSmartArt' } : null
  }
  if (node.type === 'group' && !node.smartArt && ctx.canEnterGroup) return { kind: 'enterGroup' }
  if (!ctx.insideGroup) {
    if (node.type === 'table' && ctx.hitCell) return { kind: 'editCell' }
  }
  if (node.type === 'picture' && node.media && ctx.canPlayMedia) return { kind: 'playMedia' }
  if (node.type === 'picture' && node.ole && ctx.canOpenObject) return { kind: 'openObject' }
  const member3d = ctx.insideGroup && node.type === 'picture' && !!node.model3d
  const tab = member3d ? null : contextualTabFor(node)
  if (!tab) return null
  // PowerPoint opens the Format Picture pane along with the tab
  const plainPicture = tab === 'pictureFormat' && node.type === 'picture' && !node.media
  return plainPicture ? { kind: 'openTab', tab, formatPane: true } : { kind: 'openTab', tab }
}

/** A picture the viewer can show: image data of its own, and not a media poster frame (those play) */
export function viewablePicture(
  node: RenderNode | undefined,
): { sourceId: string; dataUrl: string } | null {
  return node?.type === 'picture' && node.dataUrl && !node.media
    ? { sourceId: node.sourceId, dataUrl: node.dataUrl }
    : null
}
