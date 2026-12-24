import {
  CellValueType,
  LifecycleStages,
  LifecycleService,
  type ICellData,
  type Nullable,
} from '@univerjs/core'
import { SheetsSortService, SortType } from '@univerjs/preset-sheets-sort'
import { compareToolbarTextAsc } from '@genoffice/xlsx-gateway/domain/text-compare'

import type { UniverRuntime } from './univer-state'

/// Visible text of a raw cell: rich-text dataStream for rich cells, otherwise
/// the string `v`. Non-string cells return null for the built-in type ranking.
export function cellSortText(cell: Nullable<ICellData>): string | null {
  if (!cell) return null
  const richText = cell.p?.body?.dataStream
  if (typeof richText === 'string' && richText.trim().length > 0) return richText.trim()
  if (typeof cell.v === 'string') return cell.v
  return null
}

/// Compare-fn on the Univer sort stack. Returns null for numeric/blank cells so
/// the built-in comparators keep their type and blank ordering.
export function pinyinCellCompare(
  type: SortType,
  a: Nullable<ICellData>,
  b: Nullable<ICellData>,
): number | null {
  // NUMBER cells keep numeric ranking even when their `v` is a string.
  if (a?.t === CellValueType.NUMBER || b?.t === CellValueType.NUMBER) return null
  const textA = cellSortText(a)
  const textB = cellSortText(b)
  if (textA === null || textB === null || textA === '' || textB === '') return null
  const ascending = compareToolbarTextAsc(textA, textB)
  return type === SortType.DESC ? -ascending : ascending
}

// The stack has no unregister API, so register at most once per service.
const installedServices = new WeakSet<SheetsSortService>()

/// Register ahead of the built-in comparator (registerCompareFn unshifts).
export function installPinyinSortCompare(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const sortService = injector.get(SheetsSortService)
  const lifecycle = injector.get(LifecycleService)
  let disposed = false

  const register = (): void => {
    if (disposed || installedServices.has(sortService)) return
    sortService.registerCompareFn(pinyinCellCompare)
    installedServices.add(sortService)
  }

  // The built-in fn is registered by the sort controller at Ready; at or after
  // that stage it is already on the stack, so this single registration wins.
  if (lifecycle.stage >= LifecycleStages.Ready) {
    register()
  } else {
    lifecycle
      .onStage(LifecycleStages.Ready)
      .then(register)
      .catch(() => undefined)
  }

  return {
    dispose() {
      disposed = true
    },
  }
}
