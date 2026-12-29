import { buildChartPartXml } from './chart'
import { buildChartexPartXml } from './chartex-build'
import type { ChartDisplay, NewChart } from './types'

/** the relationship a chart part of ours names its workbook by */
const WORKBOOK_RID = 'rId1'
/** no chart made here comes near this; a huge part is not worth writing again to find out */
const MAX_PART_CHARS = 500_000

const partXmlOf = (spec: NewChart): string =>
  spec.layout
    ? buildChartexPartXml(spec, spec.layout, WORKBOOK_RID)
    : buildChartPartXml(spec, WORKBOOK_RID)

function specOf(display: ChartDisplay): NewChart | null {
  if (display.kind === 'other' || display.kind === 'bubble') return null
  return {
    kind: display.kind,
    ...(display.layout ? { layout: display.layout } : {}),
    ...(display.horizontal ? { horizontal: true } : {}),
    ...(display.title !== undefined ? { title: display.title } : {}),
    categories: display.categories,
    series: display.series.map((s) => ({ name: s.name ?? '', values: s.values })),
  }
}

/**
 * What a chart part of our own was built from. Null unless building it again
 * gives the very same text: then the part holds nothing (formatting, a
 * reference, an extension) that writing it anew could lose. A chart another
 * program made or saved over never passes.
 */
function sourceOf(partXml: string, read: ChartDisplay): NewChart | null {
  if (partXml.length > MAX_PART_CHARS) return null
  const spec = specOf(read)
  return spec && partXmlOf(spec) === partXml ? spec : null
}

export const isRebuildableChart = (partXml: string, read: ChartDisplay): boolean =>
  sourceOf(partXml, read) !== null

/**
 * The part and the workbook data of a chart whose categories or series changed
 * in number, for a part that is ours (see sourceOf). `read` is the model parsed
 * from `partXml`.
 */
export function rebuildChartPart(
  partXml: string,
  read: ChartDisplay,
  next: ChartDisplay,
): { xml: string; chart: NewChart } | null {
  const chart = sourceOf(partXml, read) && specOf(next)
  return chart ? { xml: partXmlOf(chart), chart } : null
}
