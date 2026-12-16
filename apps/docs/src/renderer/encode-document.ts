import {
  applyPageNumType,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  findChartWorkbookPath,
  parseChartPartXml,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  readDocxPartBase64,
  saveDocx,
  type ParsedDocFull,
  type SaveOptions,
  type SectionInfo,
} from '@genoffice/docx-engine'
import { pmDocToSavePlan, type PmNode } from './editor/convert'
import { buildInkImages, type InkAnnotation, type InkRaster, type InkStroke } from './editor/ink'
import type { PendingNumbering } from './doc-state'
import { pruneUnreferencedNumbering } from './numbering-actions'
import { applySectPrRewrites, type SectPrRewrite } from './sectpr-rewrite'

export interface DocumentSaveInputs {
  sections: { section: SectionInfo; pageNumberChanged: boolean }[]
  numbering?: PendingNumbering
  annotations?: InkAnnotation[]
  options: SaveOptions
}

export async function encodeDocument(
  parsed: ParsedDocFull,
  pmJson: PmNode,
  snapshot: DocumentSaveInputs,
  present?: <T>(operation: () => Promise<T>) => Promise<T>,
  rasterize?: (stroke: InkStroke) => InkRaster,
): Promise<Uint8Array> {
  const plan = pmDocToSavePlan(pmJson, parsed.blocks)
  // chart data edits patch the chart's own zip part, not the body XML
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  for (const { partPath, patch } of plan.chartPatches) {
    const originalPart = parsed.extras.chartParts[partPath]
    if (originalPart) {
      const patchedXml = patchChartPartXml(originalPart, patch)
      partXml[partPath] = patchedXml
      // Also update the embedded workbook so Word's "Edit Data" shows correct data
      const wbPath = await findChartWorkbookPath(parsed.internal.originalBytes, partPath)
      if (wbPath) {
        const existingBase64 = await readDocxPartBase64(parsed.internal.originalBytes, wbPath)
        if (existingBase64) {
          const display = parseChartPartXml(patchedXml, partPath)
          if (display) {
            const namedSeries = display.series.map((s, i) => ({
              name: s.name ?? `Series${i + 1}`,
              values: s.values as (number | null)[],
            }))
            const updated = await patchChartWorkbookXlsxBase64(
              existingBase64,
              display.categories,
              namedSeries,
            )
            if (updated) partBinary[wbPath] = updated
          }
        }
      }
    }
  }
  const rewrites = new Map<number, SectPrRewrite>()
  for (const { section, pageNumberChanged } of snapshot.sections) {
    const block = parsed.blocks.find((item) => item.docxIndex === section.lastBlockIndex)
    if (!block?.originalXml || !section.sectPrXml) continue
    let sectPr = applySectionSettings(section.sectPrXml, section.settings)
    sectPr = applySectionStartType(sectPr, section.startType)
    sectPr = applyTitlePg(sectPr, section.titlePg)
    if (pageNumberChanged) {
      sectPr = applyPageNumType(sectPr, section.pageNumberFmt, section.pageNumberStart)
    }
    rewrites.set(section.lastBlockIndex, {
      from: section.sectPrXml,
      to: sectPr,
      originalXml: block.originalXml,
    })
  }
  const saveBlocks = rewrites.size
    ? applySectPrRewrites(plan.saveBlocks, plan.saveBlockIndexByDocx, rewrites)
    : plan.saveBlocks
  // Ink must travel with a regenerated anchor paragraph, even when unchanged.
  const encode = () =>
    saveDocx(parsed, saveBlocks, {
      ...snapshot.options,
      newPictures: Object.keys(plan.newPictures).length ? plan.newPictures : undefined,
      trailingSectPrChange: plan.trailingSectPrChange,
      numbering: snapshot.numbering
        ? pruneUnreferencedNumbering(snapshot.numbering, pmJson)
        : undefined,
      partXml: Object.keys(partXml).length ? partXml : undefined,
      partBinary: Object.keys(partBinary).length ? partBinary : undefined,
      inks: snapshot.annotations
        ? buildInkImages(snapshot.annotations, plan.saveBlockIndexByDocx, rasterize)
        : undefined,
    })
  return present?.(encode) ?? encode()
}
