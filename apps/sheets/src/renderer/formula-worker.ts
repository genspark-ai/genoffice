/// Excel's formula engine, run in a Web Worker so that a recalculation never
/// freezes the grid. The page keeps rendering and editing; this worker holds
/// a copy of the workbook's formula-related state (kept in step by Univer's
/// RPC sync) and posts calculated values back.
///
/// The page sends `genoffice-formula-worker-update` messages with the UI
/// language and the workbook path that CELL("filename") reports.
import { LifecycleService, LifecycleStages, LocaleType } from '@univerjs/core'
import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker'
import type { Lang } from '@genoffice/i18n'
import { installCellFilenameFunction } from './cell-function'
import { createUniver } from './create-univer'
import { installCriteriaCompareCacheFix } from './criteria-compare-cache'
import { installExcel365Aggregators } from './excel-365-aggregators'
import { installExcel365Functions } from './excel-365-functions'
import { installFormulaLexerFix } from './formula-lexer-fix'
import { installFormulaLocaleCoercion } from './formula-locale-coercion'
import { installFormulaNullResultFix } from './formula-null-result'
import { isFormulaWorkerUpdate } from './formula-worker-protocol'
import { installIfsEmptySetFix } from './ifs-empty-set'
import { installOtherFormulaAnchor } from './other-formula-anchor'
import { installRateFallback } from './rate-function'
import {
  installRangeAggregateFastPath,
  installReferenceReadFastPath,
} from './reference-read-fast-path'
import { installSyncedValueOrderFix } from './synced-value-order'

let currentLang: Lang = 'en'
let currentPath: string | null = null
addEventListener('message', (event: MessageEvent) => {
  if (!isFormulaWorkerUpdate(event.data)) return
  if (event.data.lang !== undefined) currentLang = event.data.lang
  if (event.data.path !== undefined) currentPath = event.data.path
})

const runtime = createUniver({
  locale: LocaleType.EN_US,
  presets: [UniverSheetsCoreWorkerPreset()],
})
// before the page's first synced write
installSyncedValueOrderFix(runtime)

// The same calculation patches the page installs on its own engine. The
// engine registers its built-in functions when it reaches Ready, which here
// is when the page's workbook arrives; the patches replace some built-ins
// (MINIFS, CELL, ...), so they go in after that. Calculation requests come
// in later messages, so none runs before the patches are in.
void runtime.univer
  .__getInjector()
  .get(LifecycleService)
  .onStage(LifecycleStages.Ready)
  .then(() => {
    installOtherFormulaAnchor()
    installCellFilenameFunction(runtime, () => currentPath)
    installRateFallback(runtime)
    installIfsEmptySetFix(runtime)
    installExcel365Aggregators(runtime)
    installExcel365Functions(runtime)
    installFormulaLocaleCoercion(() => currentLang)
    installCriteriaCompareCacheFix()
    installReferenceReadFastPath()
    installRangeAggregateFastPath(runtime)
    installFormulaLexerFix(runtime)
    installFormulaNullResultFix(runtime)
  })
