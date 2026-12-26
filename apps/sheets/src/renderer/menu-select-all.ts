import { DocSelectAllCommand } from '@univerjs/docs-ui'
import { SelectAllCommand } from '@univerjs/sheets-ui'

import { menuSelectAllTarget } from './global-shortcuts'
import type { UniverRuntime } from './univer-state'

/** Select All of the application menu: what Ctrl+A does where the focus is. */
export function runMenuSelectAll(
  runtime: UniverRuntime | null,
  cellEditing: boolean,
  root: Document = document,
): void {
  const target = menuSelectAllTarget(cellEditing, root)
  if (target === 'text') {
    root.execCommand('selectAll')
  } else if (target === 'editor') {
    void runtime?.univerAPI.executeCommand(DocSelectAllCommand.id)
  } else if (target === 'grid') {
    // the parameters of the grid's own Ctrl+A binding
    void runtime?.univerAPI.executeCommand(SelectAllCommand.id, {
      expandToGapFirst: true,
      loop: true,
    })
  }
}
