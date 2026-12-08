import type { RenderNode } from '@genoffice/pptx-render'

/**
 * 'pictures' = several pictures, 'mixed' = pictures with shapes or groups: only
 * selection-wide commands (outline) apply
 */
export type ContextElementType =
  'table' | 'chart' | 'picture' | 'model3d' | 'shape' | 'textShape' | 'pictures' | 'mixed' | null
export type ContextTab =
  | 'tableDesign'
  | 'tableLayout'
  | 'chartDesign'
  | 'pictureFormat'
  | 'model3dFormat'
  | 'smartArtDesign'
  | 'shapeFormat'
/** Canvas request to activate a contextual tab (seq distinguishes repeated requests for the same tab) */
export interface ContextTabRequest {
  tab: ContextTab
  seq: number
}

function nodeHasVisibleText(node: RenderNode): boolean {
  if (node.type === 'text' || node.type === 'shape') {
    return (node.text?.lines ?? []).some((line) =>
      line.runs.some((run) => run.text.trim().length > 0),
    )
  }
  return node.type === 'group' && node.children.some(nodeHasVisibleText)
}

/** A shape or a text box: both take a fill, an outline and a shape style */
export function isShapeNode(node: RenderNode | undefined | null): boolean {
  return node?.type === 'shape' || node?.type === 'text'
}

/** A real diagram, drawn as a group: one object, formatted through its own parts */
export function isDiagramNode(node: RenderNode | undefined | null): boolean {
  return node?.type === 'group' && !!node.smartArt
}

export function contextElementTypeForNode(node: RenderNode): ContextElementType {
  if (node.type === 'picture' && node.model3d) return 'model3d'
  if (node.type === 'picture' && node.ole) return 'shape'
  if (node.type === 'table' || node.type === 'chart' || node.type === 'picture') return node.type
  if (isShapeNode(node)) return nodeHasVisibleText(node) ? 'textShape' : 'shape'
  if (node.type === 'group') return nodeHasVisibleText(node) ? 'textShape' : 'shape'
  return null
}

/**
 * A multiple selection: shapes, text boxes and groups get the shape tools (each pick reaches
 * every shape and the members of each group); one with a picture in it keeps the picture
 * tools, where the outline spans the selection and picture-only tools stay off: 'pictures'
 * when it holds nothing else, 'mixed' when a shape or group is selected with them.
 */
export function contextElementTypeForNodes(
  nodes: ReadonlyArray<RenderNode | undefined>,
): ContextElementType {
  if (nodes.length < 2) return null
  if (nodes.every((n) => !!n && (isShapeNode(n) || n.type === 'group')))
    return nodes.some((n) => nodeHasVisibleText(n!)) ? 'textShape' : 'shape'
  if (nodes.every((n) => n?.type === 'picture')) return 'pictures'
  if (nodes.every((n) => n && (isShapeNode(n) || n.type === 'picture' || n.type === 'group')))
    return 'mixed'
  return null
}

export function contextTabForElement(type: ContextElementType): ContextTab | null {
  if (type === 'table') return 'tableDesign'
  if (type === 'chart') return 'chartDesign'
  if (type === 'model3d') return 'model3dFormat'
  // Mixed selections use picture-format: its outline command spans the whole
  // selection while picture-only tools (crop/transparency) stay disabled
  if (type === 'picture' || type === 'pictures' || type === 'mixed') return 'pictureFormat'
  if (type === 'shape' || type === 'textShape') return 'shapeFormat'
  return null
}

/**
 * Tab the ribbon jumps to on selection. PowerPoint only reveals Shape Format for
 * shapes and text boxes (Home stays active so text formatting is one click
 * away); pictures/tables/charts still switch to their dedicated tools.
 */
export function autoContextTabForElement(type: ContextElementType): ContextTab | null {
  const tab = contextTabForElement(type)
  return tab === 'shapeFormat' ? null : tab
}

/** Tab a double-click on a non-text object jumps to (PowerPoint opens the object's tools) */
export function contextualTabFor(node: RenderNode): ContextTab | null {
  return contextTabForElement(contextElementTypeForNode(node))
}

/** Every tab a selection offers, in strip order: a table has Design and Layout */
export function contextTabsForElement(type: ContextElementType): ContextTab[] {
  const tab = contextTabForElement(type)
  if (!tab) return []
  // shapes selected with pictures have both format tabs, as in PowerPoint
  if (type === 'mixed') return ['shapeFormat', tab]
  return tab === 'tableDesign' ? ['tableDesign', 'tableLayout'] : [tab]
}
