import type { RenderFill, RenderNode, RenderSlide } from '@genoffice/pptx-render'

/**
 * Every image a deck draws: pictures, picture fills, picture bullets and
 * backgrounds, through groups, tables and charts.
 */
export function collectSlideImageUrls(slides: readonly RenderSlide[]): Set<string> {
  const urls = new Set<string>()
  const addFillUrl = (fill: RenderFill | undefined) => {
    if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
  }
  const addBulletUrls = (
    text: { lines: Array<{ runs: Array<{ image?: string }> }> } | undefined,
  ) => {
    for (const l of text?.lines ?? []) for (const r of l.runs) if (r.image) urls.add(r.image)
  }
  const walk = (nodes: readonly RenderNode[]) => {
    for (const n of nodes) {
      if (n.type === 'picture' && n.dataUrl) urls.add(n.dataUrl)
      if (n.type === 'shape' || n.type === 'text') {
        if (n.fill) addFillUrl(n.fill)
        addBulletUrls(n.text)
      }
      if (n.type === 'chart') {
        addFillUrl((n as { bgFill?: RenderFill }).bgFill)
        for (const b of (n as { bars: Array<{ fill?: RenderFill }> }).bars)
          if (b.fill) addFillUrl(b.fill)
      }
      if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
      if (n.type === 'table' && Array.isArray(n.cells)) {
        for (const c of n.cells) {
          if (c.fill) addFillUrl(c.fill)
          addBulletUrls(c.text)
        }
      }
    }
  }
  for (const s of slides) {
    addFillUrl(s.background)
    walk(s.nodes)
  }
  return urls
}
