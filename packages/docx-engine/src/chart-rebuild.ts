import {
  buildChartPartXml,
  buildChartWorkbookXlsxBase64,
  parseChartPartXml,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  scatterXValues,
  type ChartPatch,
} from './chart'
import { buildChartexPartXml } from './chartex-build'
import { findChartWorkbookPath, readDocxPartBase64, type SaveOptions } from './patch'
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

/**
 * The package parts an edit of chart data changes: the chart part, and the workbook in it
 * so that Word's "Edit Data" shows the same. `chartParts` holds the parts as they were
 * read. With `rebuild` the part is one of ours and is written anew from that model.
 */
export async function chartPartEdits(
  docxBytes: Uint8Array,
  chartParts: Record<string, string>,
  edits: Array<{ partPath: string; patch: ChartPatch; rebuild?: ChartDisplay }>,
): Promise<Required<Pick<SaveOptions, 'partXml' | 'partBinary'>>> {
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  for (const { partPath, patch, rebuild } of edits) {
    const part = chartParts[partPath]
    if (!part) continue
    const workbookPath = await findChartWorkbookPath(docxBytes, partPath)
    if (rebuild) {
      const read = parseChartPartXml(part, partPath)
      const built = read && rebuildChartPart(part, read, rebuild)
      if (!built) throw new Error(`chart part ${partPath} cannot be rebuilt`)
      partXml[partPath] = built.xml
      const { kind, categories, series } = built.chart
      if (workbookPath)
        partBinary[workbookPath] = await buildChartWorkbookXlsxBase64(
          categories,
          series,
          kind === 'scatter' ? scatterXValues(categories) : undefined,
        )
      continue
    }
    partXml[partPath] = patchChartPartXml(part, patch)
    const workbook = workbookPath && (await readDocxPartBase64(docxBytes, workbookPath))
    const display = workbook && parseChartPartXml(partXml[partPath], partPath)
    if (!workbook || !display) continue
    const updated = await patchChartWorkbookXlsxBase64(
      workbook,
      display.categories,
      display.series.map((s, i) => ({ name: s.name ?? `Series${i + 1}`, values: s.values })),
    )
    if (updated) partBinary[workbookPath] = updated
  }
  return { partXml, partBinary }
}
