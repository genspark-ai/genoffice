import {
  ContextService,
  FOCUSING_FX_BAR_EDITOR,
  IContextService,
  IPermissionService,
  PermissionService,
} from '@univerjs/core'
import { WorkbookEditablePermission, WorksheetEditPermission } from '@univerjs/sheets'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import { describe, expect, it } from 'vitest'

import { installReadOnlyFormulaBarFocusRelease } from '../src/renderer/context-reset'
import type { UniverRuntime } from '../src/renderer/univer-state'

function book(unitId: string) {
  const permissions = new PermissionService()
  const context = new ContextService()
  const editable = new WorkbookEditablePermission(unitId)
  permissions.addPermissionPoint(editable)
  const editor = { visible: false }
  const services = new Map<unknown, unknown>([
    [IPermissionService, permissions],
    [IContextService, context],
    [IEditorBridgeService, { isVisible: () => editor }],
  ])
  const runtime = {
    univer: { __getInjector: () => ({ get: (token: unknown) => services.get(token) }) },
    univerAPI: { getActiveWorkbook: () => ({ getId: () => unitId }) },
  } as unknown as UniverRuntime
  const release = installReadOnlyFormulaBarFocusRelease(runtime)
  return {
    permissions,
    editor,
    release,
    setEditable: (value: boolean) => permissions.updatePermissionPoint(editable.id, value),
    focusFormulaBar: () => context.setContextValue(FOCUSING_FX_BAR_EDITOR, true),
    formulaBarFocused: () => context.getContextValue(FOCUSING_FX_BAR_EDITOR),
  }
}

describe('formula-bar focus taken on a read-only workbook', () => {
  it('ends when the workbook becomes editable again', () => {
    const sheet = book('book-a')
    sheet.setEditable(false)
    sheet.focusFormulaBar()
    expect(sheet.formulaBarFocused()).toBe(true)

    sheet.setEditable(true)
    expect(sheet.formulaBarFocused()).toBe(false)
  })

  it('stays while the workbook is still read-only', () => {
    const sheet = book('book-b')
    sheet.setEditable(false)
    sheet.focusFormulaBar()
    sheet.setEditable(false)
    expect(sheet.formulaBarFocused()).toBe(true)
  })

  it('is left to the edit session when one is open', () => {
    const sheet = book('book-c')
    sheet.focusFormulaBar()
    sheet.editor.visible = true
    sheet.setEditable(true)
    expect(sheet.formulaBarFocused()).toBe(true)
  })

  it('ignores other permission points and other workbooks', () => {
    const sheet = book('book-d')
    const sheetEdit = new WorksheetEditPermission('book-d', 'sheet-1')
    const other = new WorkbookEditablePermission('book-other')
    sheet.permissions.addPermissionPoint(sheetEdit)
    sheet.permissions.addPermissionPoint(other)
    sheet.focusFormulaBar()

    sheet.permissions.updatePermissionPoint(sheetEdit.id, true)
    sheet.permissions.updatePermissionPoint(other.id, true)
    expect(sheet.formulaBarFocused()).toBe(true)
  })

  it('stops once disposed', () => {
    const sheet = book('book-e')
    sheet.release.dispose()
    sheet.focusFormulaBar()
    sheet.setEditable(true)
    expect(sheet.formulaBarFocused()).toBe(true)
  })
})
