import { LifecycleStages, LifecycleService, type ICellData, type Nullable } from '@univerjs/core'
import { SheetsSortService, SortType } from '@univerjs/preset-sheets-sort'
import { compareSortTextAsc } from '@genoffice/xlsx-gateway/domain/text-compare'

import type { UniverRuntime } from './univer-state'

/// Text of a raw sort cell for string ordering. Rich-text cells carry their
/// visible text in `p.body.dataStream`; plain string cells use `v`. Numeric and
/// boolean cells return null so the built-in type comparators keep handling them.
export function cellSortText(cell: Nullable<ICellData>): string | null {
  if (!cell) return null
  const richText = cell.p?.body?.dataStream
  if (typeof richText === 'string' && richText.trim().length > 0) return richText.trim()
  if (typeof cell.v === 'string') return cell.v
  return null
}

/// Univer `ICellValueCompareFn`. Claim every non-blank string/string pair and use
/// the same transitive text comparator as the engine, so a mixed column cannot
/// cycle between our pinyin order and Univer's code-unit fallback. Return null
/// for non-string cells and blank strings so Univer's built-in comparators keep
/// their type ranking and blank-last behavior.
export function pinyinCellCompare(
  type: SortType,
  a: Nullable<ICellData>,
  b: Nullable<ICellData>,
): number | null {
  const textA = cellSortText(a)
  const textB = cellSortText(b)
  if (textA === null || textB === null) return null
  if (textA === '' || textB === '') return null
  const ascending = compareSortTextAsc(textA, textB)
  return type === SortType.DESC ? -ascending : ascending
}

/// Univer keeps compare fns on a stack and the command uses the first non-null
/// result; there is no unregister API, so registration lives for the
/// SheetsSortService (and Univer instance) lifetime, mirroring the built-in fn.
const installedServices = new WeakSet<SheetsSortService>()

/// Register the pinyin comparator ahead of Univer's built-in one. The built-in
/// fn is registered by the sort controller at lifecycle Ready (which can run
/// after this setup), so register immediately and again at Steady only if the
/// pinyin fn is not already on top.
export function installPinyinSortCompare(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const sortService = injector.get(SheetsSortService)
  if (!installedServices.has(sortService)) {
    sortService.registerCompareFn(pinyinCellCompare)
    installedServices.add(sortService)
  }
  let disposed = false
  injector
    .get(LifecycleService)
    .onStage(LifecycleStages.Steady)
    .then(() => {
      if (disposed) return
      const fns = sortService.getAllCompareFns()
      if (fns[0] !== pinyinCellCompare) sortService.registerCompareFn(pinyinCellCompare)
    })
    .catch(() => {
      // The stage may never be reached in a headless/test instance; the immediate
      // registration covers those and real desktop instances reach Steady.
    })
  return {
    dispose() {
      // The comparator cannot be removed through the public API; the flag only
      // cancels the deferred Steady re-registration. The service is torn down
      // with the Univer instance.
      disposed = true
    },
  }
}
