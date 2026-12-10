import { convertToExcalidrawElements } from '@excalidraw/excalidraw'
import type { ExcalidrawElement } from '../shared/convert'
import { bindSelfLoopLabels } from '../shared/self-loop'

export interface MermaidScene {
  elements: ExcalidrawElement[]
  files: Record<string, unknown>
}

/**
 * Parse a Mermaid definition into editable Excalidraw elements and place the
 * whole diagram to the right of the current canvas.
 */
export async function mermaidToExcalidraw(
  definition: string,
  offsetX: number,
): Promise<MermaidScene> {
  // Mermaid's parser and layout engine are large; load them on first use.
  const { parseMermaidToExcalidraw } = await import('@excalidraw/mermaid-to-excalidraw')
  const { elements: skeletons, files } = await parseMermaidToExcalidraw(definition, {
    themeVariables: { fontSize: '20px' },
  })
  const elements = convertToExcalidrawElements(skeletons, {
    regenerateIds: true,
  }) as unknown as ExcalidrawElement[]
  bindSelfLoopLabels(elements, definition)
  for (const element of elements) {
    const x = Number(element.x)
    if (Number.isFinite(x)) element.x = x + offsetX
  }
  return { elements, files: (files ?? {}) as Record<string, unknown> }
}
