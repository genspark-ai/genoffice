import type { ExcalidrawElement } from './convert'

function bindingId(
  element: ExcalidrawElement,
  key: 'startBinding' | 'endBinding',
): string | undefined {
  const binding = element[key] as { elementId?: unknown } | null | undefined
  return binding && typeof binding.elementId === 'string' ? binding.elementId : undefined
}

function textOf(element: ExcalidrawElement): string {
  return typeof element.text === 'string' ? element.text : ''
}

function selfLoopLabels(definition: string): Map<string, string> {
  const labels = new Map<string, string>()
  for (const line of definition.split(/\r?\n/)) {
    const match = line.match(/^\s*([^\s:]+)\s*-->\s*\1\s*:\s*(.+?)\s*$/)
    if (match) labels.set(match[1], match[2])
  }
  return labels
}

/**
 * Mermaid leaves self-loop labels as free text. Bind that text to the loop
 * arrow so the draw.io conversion can store it as the edge label instead of a
 * detached text cell.
 */
export function bindSelfLoopLabels(elements: ExcalidrawElement[], definition: string): number {
  const labels = selfLoopLabels(definition)
  const unbound = elements.filter((element) => element.type === 'text' && !element.containerId)
  const shapeNames = new Map<string, string>()
  for (const element of elements) {
    if (element.type === 'text' && typeof element.containerId === 'string') {
      shapeNames.set(element.containerId, textOf(element))
    }
  }

  let bound = 0
  for (const arrow of elements) {
    if (arrow.type !== 'arrow' && arrow.type !== 'line') continue
    const start = bindingId(arrow, 'startBinding')
    if (!start || start !== bindingId(arrow, 'endBinding')) continue

    const wanted = labels.get(shapeNames.get(start) ?? '')
    let label = wanted
      ? unbound.find((element) => !element.containerId && textOf(element) === wanted)
      : undefined
    if (!label) {
      const centerX = Number(arrow.x) + Number(arrow.width) / 2
      const centerY = Number(arrow.y) + Number(arrow.height) / 2
      const radius = Math.max(80, Math.hypot(Number(arrow.width), Number(arrow.height)) * 2)
      let nearest = radius
      for (const candidate of unbound) {
        if (candidate.containerId) continue
        const distance = Math.hypot(
          Number(candidate.x) + Number(candidate.width) / 2 - centerX,
          Number(candidate.y) + Number(candidate.height) / 2 - centerY,
        )
        if (distance <= nearest) {
          nearest = distance
          label = candidate
        }
      }
    }
    if (!label) continue

    label.containerId = arrow.id
    label.textAlign = 'center'
    label.verticalAlign = 'middle'
    const width = Number(label.width) || 120
    const height = Number(label.height) || 20
    label.x = Number(arrow.x) + Number(arrow.width) / 2 - width / 2
    label.y = Number(arrow.y) + Number(arrow.height) / 2 - height / 2
    const existing = Array.isArray(arrow.boundElements)
      ? (arrow.boundElements as { type: string; id: string }[])
      : []
    arrow.boundElements = [...existing, { type: 'text', id: label.id }]
    bound++
  }
  return bound
}
