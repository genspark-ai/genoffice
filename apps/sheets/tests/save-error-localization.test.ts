import { describe, expect, it } from 'vitest'

import { localizeSaveError, stripIpcErrorWrapper } from '../src/renderer/save-actions'

describe('localizeSaveError', () => {
  it('maps user-reachable gateway errors to localized messages', () => {
    const localized = [
      'Charts or tables on "Sheet1" cannot shift here.',
      'Multi-select list rules are Univer-only and cannot be saved to xlsx — delete the rule before saving.',
      'This range has extended conditional formatting (x14) that cannot be modified yet',
      'This range has a data-bar extension format (x14) that cannot be modified yet',
      'A new pivot cannot be saved together with sheet management changes — save the pivot first.',
      'A new pivot cannot be saved together with row/column changes on its sheets — save the pivot first.',
      'A new table cannot be saved together with row/column changes on its sheet — save the table first.',
      'Defined-name edits cannot be saved together with row/column or sheet changes.',
      'The workbook changed on disk while saving — aborted.',
      'The workbook stylesheet is missing fonts, fills, or cellXfs — style edits cannot be saved.',
      'Saving would change the workbook package structure — aborted.',
      'Only pie and doughnut charts support explosion.',
      'Converting a scatter is not supported.',
      'Replacing series on a pie is not supported.',
      "The insert would push A1048576 off the end of the sheet, and that cell isn't blank. Undo the insert to save.",
    ]
    for (const message of localized) {
      const mapped = localizeSaveError(message)
      expect(mapped, message).not.toBeNull()
      expect(mapped, message).not.toBe(message)
    }
  })

  it('says what to do next when the file or its folder refuses the write', () => {
    for (const message of [
      'Permission denied (os error 13)',
      'Read-only file system (os error 30)',
      "EACCES: permission denied, open '/a/book.xlsx.1f2e.tmp'",
      "EPERM: operation not permitted, open '/a/book.xlsx'",
    ]) {
      const mapped = localizeSaveError(message)
      expect(mapped, message).not.toBeNull()
      expect(mapped, message).not.toContain('book.xlsx')
      expect(mapped, message).not.toContain('os error')
    }
  })

  it('passes unknown messages through as null', () => {
    expect(localizeSaveError('Relationship rId9 not found.')).toBeNull()
    expect(localizeSaveError('')).toBeNull()
  })

  it('passes the pre-save disk-changed error through: main already localized it, and its Save As advice must survive', () => {
    expect(
      localizeSaveError('The workbook changed on disk after it was opened — use Save As instead.'),
    ).toBeNull()
    expect(localizeSaveError('工作簿在打开后被磁盘上的改动覆盖——请改用另存为。')).toBeNull()
  })
})

describe('stripIpcErrorWrapper', () => {
  it('unwraps Electron remote-method errors', () => {
    expect(
      stripIpcErrorWrapper(
        "Error invoking remote method 'workbook:save': Error: 工作簿在打开后被磁盘上的改动覆盖——请改用另存为。",
      ),
    ).toBe('工作簿在打开后被磁盘上的改动覆盖——请改用另存为。')
    expect(stripIpcErrorWrapper("Error invoking remote method 'workbook:save': boom")).toBe('boom')
  })

  it('leaves plain messages alone', () => {
    expect(stripIpcErrorWrapper('The workbook changed on disk while saving — aborted.')).toBe(
      'The workbook changed on disk while saving — aborted.',
    )
  })
})
