import type { Plugin } from 'vite'
import { univerSourcePatchPlugin } from './univer-source-patch'

const UPSTREAM =
  'const filteredOutRows = Array.from(filterModel.filteredOutRows).sort((a, b) => a - b);'

const ON_DEMAND =
  'const filteredOutRows = command.id === RemoveRowMutation.id || command.id === InsertRowMutation.id ? Array.from(filterModel.filteredOutRows).sort((a, b) => a - b) : [];'

/**
 * Univer's filter controller copies and sorts the filtered-out rows after
 * every command but reads the copy only when rows were inserted or removed.
 * A filtered viewport of a streamed sheet installs one row run per command.
 */
export function sortFilteredRowsOnDemand(code: string): string | null {
  const at = code.indexOf(UPSTREAM)
  if (at < 0 || code.indexOf(UPSTREAM, at + 1) >= 0) return null
  return code.slice(0, at) + ON_DEMAND + code.slice(at + UPSTREAM.length)
}

export function univerFilterRowsPlugin(): Plugin {
  return univerSourcePatchPlugin({
    name: 'genoffice:univer-filter-rows',
    entry: /[\\/]@univerjs[\\/]sheets-filter[\\/]lib[\\/]es[\\/]index\.js$/,
    module: '@univerjs/sheets-filter',
    patch: sortFilteredRowsOnDemand,
  })
}
