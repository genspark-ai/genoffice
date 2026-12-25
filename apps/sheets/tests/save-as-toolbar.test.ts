import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')

const shellSrc = read('src/renderer/ExcelShell.tsx')
const mainSrc = read('src/main/sheets-main.ts')
const tabRow = shellSrc.slice(
  shellSrc.indexOf('<nav\n          className={`ribbon-tabs'),
  shellSrc.indexOf('</nav>', shellSrc.indexOf('className={`ribbon-tabs')),
)

describe('tab row quick access', () => {
  it('holds Save, Undo, Redo and Versions before the tabs, and nothing else', () => {
    expect(tabRow.match(/className="qa-btn[^"]*"/g)).toHaveLength(4)
    expect(tabRow).toMatch(
      /<SaveIcon \/>[\s\S]*<UndoIcon \/>[\s\S]*<RedoIcon \/>[\s\S]*qa-versions[\s\S]*qa-sep[\s\S]*visibleTabs\.map/,
    )
  })

  it('leads with AutoSave before Save, label before knob', () => {
    expect(tabRow).toMatch(
      /autosave-toggle[\s\S]*autosave-text[\s\S]*autosave-knob[\s\S]*<SaveIcon \/>[\s\S]*visibleTabs\.map/,
    )
  })

  it('keeps Save As in the File menu with its shortcut', () => {
    expect(mainSrc).toMatch(
      /label: tm\('menuSaveAs'\),\s*accelerator: 'Shift\+CmdOrCtrl\+S',\s*click: \(\) => sendMenuAction\('save-as'\)/,
    )
  })
})
