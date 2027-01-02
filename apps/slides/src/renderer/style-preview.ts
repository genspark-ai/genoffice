import type { RenderNode, RenderSlide, RenderStroke } from '@genoffice/pptx-render'
import type { ShapeStylePreset } from './components/ribbon-shared'

/**
 * Transient visual preview for hovering style / colour picks in the ribbon
 * (genoffice#3520 item 4). Nothing here touches the document model: App.tsx
 * renders the patched slide while the pointer is over a swatch and drops it on
 * mouse-leave; the click still goes through the normal commit action.
 */
export type StylePreview =
  | { kind: 'shapeStyle'; preset: ShapeStylePreset }
  | { kind: 'fill'; fill: string | 'none' }
  | { kind: 'textColor'; color: string }

function hashHex(color: string): string {
  const bare = color.replace(/^#/, '').toUpperCase()
  return /^[0-9A-F]{6}$/.test(bare) ? `#${bare}` : color
}

function previewStroke(node: RenderNode, preset: ShapeStylePreset): RenderStroke {
  const prev = node.type === 'shape' || node.type === 'text' ? node.stroke : undefined
  const widthPt = prev?.widthPt ?? 1
  return {
    ...(prev ?? {}),
    color: hashHex(preset.stroke),
    widthPt,
    widthPx: Math.round((widthPt * 96) / 72),
    ...(preset.dash ? { dash: [6, 4], dashPreset: preset.dash } : { dash: undefined }),
  }
}

function patchNode(node: RenderNode, preview: StylePreview): RenderNode {
  if (node.type === 'group') {
    return { ...node, children: node.children.map((child) => patchNode(child, preview)) }
  }
  if (node.type !== 'shape' && node.type !== 'text') return node
  if (preview.kind === 'shapeStyle') {
    return {
      ...node,
      fill: { kind: 'solid', color: hashHex(preview.preset.fill) },
      stroke: previewStroke(node, preview.preset),
    }
  }
  if (preview.kind === 'fill') {
    return {
      ...node,
      fill:
        preview.fill === 'none'
          ? { kind: 'none' }
          : { kind: 'solid', color: hashHex(preview.fill) },
    }
  }
  // textColor: recolour the rendered glyph runs (bullets keep their own colour)
  if (!node.text) return node
  const color = hashHex(preview.color)
  return {
    ...node,
    text: {
      ...node.text,
      lines: node.text.lines.map((line) => ({
        ...line,
        runs: line.runs.map((run) => (run.isBullet ? run : { ...run, color })),
      })),
    },
  }
}

/** Return a copy of `slide` with `preview` applied to the selected nodes (or the slide itself). */
export function applyStylePreview(
  slide: RenderSlide,
  selectedIds: readonly string[],
  preview: StylePreview | null,
): RenderSlide {
  if (!preview || selectedIds.length === 0) return slide
  const ids = new Set(selectedIds)
  return {
    ...slide,
    nodes: slide.nodes.map((node) => (ids.has(node.sourceId) ? patchNode(node, preview) : node)),
  }
}
