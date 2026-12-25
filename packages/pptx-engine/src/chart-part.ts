import { parseChartXml, type ChartModel } from './chart'
import { resolveColorNode } from './color'
import { gradFillOf } from './grad-fill'
import { parseTheme } from './theme'
import type { Fill } from './types'

export type { ChartModel } from './chart'

/**
 * A chart part read outside a deck (a chart in a text document). Solid and gradient fills
 * resolve against the theme part; picture fills hang off the chart part's own relationships
 * and are left out.
 */
export function parseChartPart(
  xml: string,
  themeXml: string | undefined,
  hasStylePart: boolean,
): ChartModel | null {
  let theme: ReturnType<typeof parseTheme> | undefined
  try {
    theme = themeXml ? parseTheme(themeXml) : undefined
  } catch {
    theme = undefined
  }
  const fillOf = (spPr: unknown): Fill | undefined => {
    const node = spPr as any
    if (!node || typeof node !== 'object') return undefined
    if ('a:noFill' in node) return { type: 'none' }
    const solid = node['a:solidFill']
    const color = solid ? resolveColorNode(solid, theme) : undefined
    if (color) return { type: 'solid', color }
    const grad = node['a:gradFill']
    return grad ? gradFillOf(grad, theme) : undefined
  }
  const model = parseChartXml(xml, theme, fillOf)
  if (model && hasStylePart) model.hasStylePart = true
  return model
}
