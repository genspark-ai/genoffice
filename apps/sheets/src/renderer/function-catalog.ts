import { FunctionType, type IFunctionInfo } from '@univerjs/engine-formula'
import { IDescriptionService } from '@univerjs/sheets-formula'

import { parseSyntaxParams, type ParamInfo } from './function-arguments'
import type { UniverRuntime } from './univer-state'

/// One Insert Function row. `category` is a stable English id, displayed
/// through the dialog's label table; `abstract` is the one-line list text,
/// `description` the longer text shown once a function is picked.
export interface FunctionSpec {
  readonly name: string
  readonly category: string
  readonly syntax: string
  readonly abstract: string
  readonly description: string
  readonly params: readonly ParamInfo[]
}

/// Excel's Insert Function category order.
export const FUNCTION_CATEGORIES = [
  'Financial',
  'Date & Time',
  'Math',
  'Statistical',
  'Lookup',
  'Database',
  'Text',
  'Logical',
  'Information',
  'Engineering',
  'Cube',
  'Compatibility',
  'Web',
  'Array',
  'Other',
] as const

export type FunctionCategory = (typeof FUNCTION_CATEGORIES)[number]

const CATEGORY_BY_TYPE: Partial<Record<FunctionType, FunctionCategory>> = {
  [FunctionType.Financial]: 'Financial',
  [FunctionType.Date]: 'Date & Time',
  [FunctionType.Math]: 'Math',
  [FunctionType.Statistical]: 'Statistical',
  [FunctionType.Lookup]: 'Lookup',
  [FunctionType.Database]: 'Database',
  [FunctionType.Text]: 'Text',
  [FunctionType.Logical]: 'Logical',
  [FunctionType.Information]: 'Information',
  [FunctionType.Engineering]: 'Engineering',
  [FunctionType.Cube]: 'Cube',
  [FunctionType.Compatibility]: 'Compatibility',
  [FunctionType.Web]: 'Web',
  [FunctionType.Array]: 'Array',
  [FunctionType.User]: 'Other',
}

/// Excel syntax line: required params bare, optional in brackets, a
/// repeating tail as an ellipsis.
export function functionSyntax(
  info: Pick<IFunctionInfo, 'functionName' | 'functionParameter'>,
): string {
  const parts = info.functionParameter.map((param) =>
    param.require ? param.name : `[${param.name}]`,
  )
  if (info.functionParameter.some((param) => param.repeat)) parts.push('…')
  return `${info.functionName}(${parts.join(', ')})`
}

/// Descriptions for the active Univer locale. The description service is
/// what resolves the locale keys into the function registry (lazily, on first
/// resolve), so it is asked rather than the registry directly.
export function readLiveFunctionInfos(runtime: UniverRuntime): IFunctionInfo[] {
  return [...runtime.univer.__getInjector().get(IDescriptionService).getDescriptions().values()]
}

/**
 * Catalog for the Insert Function dialog: every function the running engine
 * describes, plus `fallback` entries for names the engine has no description
 * for (executors the app registers itself). Sorted by name.
 */
export function buildFunctionCatalog(
  live: readonly IFunctionInfo[],
  fallback: readonly Omit<FunctionSpec, 'params'>[] = [],
): FunctionSpec[] {
  const byName = new Map<string, FunctionSpec>()
  for (const info of live) {
    const category = CATEGORY_BY_TYPE[info.functionType]
    if (!category) continue
    const name = info.functionName.toUpperCase()
    byName.set(name, {
      name,
      category,
      syntax: functionSyntax({ ...info, functionName: name }),
      abstract: info.abstract,
      description: info.description,
      params: info.functionParameter.map((param) => ({
        name: param.name,
        detail: param.detail,
        require: param.require === 1,
        repeat: param.repeat === 1,
      })),
    })
  }
  for (const spec of fallback) {
    if (!byName.has(spec.name)) {
      byName.set(spec.name, { ...spec, params: parseSyntaxParams(spec.syntax) })
    }
  }
  return [...byName.values()].sort((a, b) => a.name.localeCompare(b.name))
}

/// Insert Function search: the exact name first, then names that start with
/// the query, names that contain it, and matches in the description only.
export function searchFunctions(catalog: readonly FunctionSpec[], query: string): FunctionSpec[] {
  const needle = query.trim().toUpperCase()
  if (needle === '') return [...catalog]
  const rank = (spec: FunctionSpec): number => {
    const name = spec.name.toUpperCase()
    if (name === needle) return 0
    if (name.startsWith(needle)) return 1
    if (name.includes(needle)) return 2
    return spec.abstract.toUpperCase().includes(needle) ? 3 : 4
  }
  return catalog
    .map((spec) => ({ spec, rank: rank(spec) }))
    .filter((entry) => entry.rank < 4)
    .sort((a, b) => a.rank - b.rank || a.spec.name.localeCompare(b.spec.name))
    .map((entry) => entry.spec)
}
