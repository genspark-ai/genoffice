import { describe, expect, it } from 'vitest'
import { isWriteRefused, shortFileError } from '../src/file-error'

describe('shortFileError', () => {
  it('returns the code of a Node error', () => {
    const err = Object.assign(new Error('ENOSPC: no space left on device, write'), {
      code: 'ENOSPC',
    })
    expect(shortFileError(err)).toBe('ENOSPC')
  })

  it('finds the code in an error that crossed IPC as a string', () => {
    expect(shortFileError("Error: EBUSY: resource busy or locked, open '/a/b.docx'")).toBe('EBUSY')
    expect(shortFileError("EACCES: permission denied, open '/a/b.docx'")).toBe('EACCES')
    expect(shortFileError(new Error("EPERM: operation not permitted, rename 'a' -> 'b'"))).toBe(
      'EPERM',
    )
  })

  it('keeps a short message and cuts a long one', () => {
    expect(shortFileError('Canceled')).toBe('Canceled')
    expect(shortFileError('Export: the file is not a document')).toBe(
      'Export: the file is not a document',
    )
    const long = 'x'.repeat(80)
    expect(shortFileError(long)).toBe(`${'x'.repeat(60)}\u2026`)
    expect(shortFileError(null)).toBe('')
  })
})

describe('isWriteRefused', () => {
  it('knows a refusal by its code, as an error or as a string that crossed IPC', () => {
    expect(isWriteRefused(Object.assign(new Error('x'), { code: 'EROFS' }))).toBe(true)
    expect(isWriteRefused("EACCES: permission denied, open '/a/b.pdf.1f2e.tmp'")).toBe(true)
    expect(
      isWriteRefused(
        "Error invoking remote method 'workbook:save': Error: EPERM: operation not permitted, open '/a/b.xlsx'",
      ),
    ).toBe(true)
  })

  it('knows the refusals the Sheets engine words as the OS does', () => {
    expect(isWriteRefused('Permission denied (os error 13)')).toBe(true)
    expect(isWriteRefused('Read-only file system (os error 30)')).toBe(true)
  })

  it('leaves every other failure alone', () => {
    expect(isWriteRefused(Object.assign(new Error('x'), { code: 'ENOSPC' }))).toBe(false)
    expect(isWriteRefused("EBUSY: resource busy or locked, open '/a/b.docx'")).toBe(false)
    expect(isWriteRefused('No space left on device (os error 28)')).toBe(false)
    expect(isWriteRefused('Canceled')).toBe(false)
    expect(isWriteRefused(null)).toBe(false)
  })
})
