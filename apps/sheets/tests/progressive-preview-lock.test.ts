import { PermissionService } from '@univerjs/core'
import { WorkbookEditablePermission, WorksheetEditPermission } from '@univerjs/sheets'
import { afterEach, describe, expect, it } from 'vitest'

import { setProgressivePreviewEditable } from '../src/renderer/sheet-protection'
import {
  journalSuppression,
  type ActiveWorkbook,
  type UniverRuntime,
} from '../src/renderer/univer-state'

function preview(unitId: string) {
  const permissions = new PermissionService()
  const editable = new WorkbookEditablePermission(unitId)
  permissions.addPermissionPoint(editable)
  const runtime = {
    univer: { __getInjector: () => ({ get: () => permissions }) },
  } as unknown as UniverRuntime
  const workbook = {
    getId: () => unitId,
    setEditable: (value: boolean) => permissions.updatePermissionPoint(editable.id, value),
  } as unknown as ActiveWorkbook
  const allowed = (id: string) => permissions.getPermissionPoint(id)?.value
  return { permissions, runtime, workbook, id: editable.id, allowed }
}

describe('progressive preview lock', () => {
  afterEach(() => {
    journalSuppression.active = false
  })

  it('refuses edits while the preview is read-only and lets file installs through', () => {
    const book = preview('preview-a')
    expect(book.allowed(book.id)).toBe(true)

    setProgressivePreviewEditable(book.runtime, book.workbook, false)
    expect(book.allowed(book.id)).toBe(false)

    journalSuppression.active = true
    expect(book.allowed(book.id)).toBe(true)
    journalSuppression.active = false
    expect(book.allowed(book.id)).toBe(false)
  })

  it('lifts nothing but the preview lock during a file install', () => {
    const book = preview('preview-b')
    const sheetEdit = new WorksheetEditPermission('preview-b', 'sheet-1')
    book.permissions.addPermissionPoint(sheetEdit)
    book.permissions.updatePermissionPoint(sheetEdit.id, false)
    const other = preview('preview-c')
    other.workbook.setEditable(false)
    setProgressivePreviewEditable(book.runtime, book.workbook, false)

    journalSuppression.active = true
    expect(book.allowed(book.id)).toBe(true)
    expect(book.allowed(sheetEdit.id)).toBe(false)
    expect(other.allowed(other.id)).toBe(false)
  })

  it('hides the permission dialog during the preview and restores the setting after', () => {
    const book = preview('preview-d')
    book.permissions.setShowComponents(true)

    setProgressivePreviewEditable(book.runtime, book.workbook, false)
    expect(book.permissions.getShowComponents()).toBe(false)

    setProgressivePreviewEditable(book.runtime, book.workbook, true)
    expect(book.permissions.getShowComponents()).toBe(true)
    expect(book.allowed(book.id)).toBe(true)
  })

  it('stops lifting the lock once the workbook is editable again', () => {
    const book = preview('preview-e')
    setProgressivePreviewEditable(book.runtime, book.workbook, false)
    setProgressivePreviewEditable(book.runtime, book.workbook, true)

    // a later read-only state that is not the preview stays refused during installs
    book.workbook.setEditable(false)
    journalSuppression.active = true
    expect(book.allowed(book.id)).toBe(false)
  })
})
