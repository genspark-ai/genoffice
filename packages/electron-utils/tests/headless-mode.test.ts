import { describe, expect, it } from 'vitest'
import {
  isHiddenExport,
  isHiddenExportPath,
  setHeadlessMode,
  setHiddenExport,
  setHiddenExportPath,
} from '../src/headless-mode'

describe('hidden exports inside a running app', () => {
  it('knows a hidden export window and its files only while they are marked', () => {
    expect(isHiddenExport(7)).toBe(false)
    setHiddenExport(7, true)
    expect(isHiddenExport(7)).toBe(true)
    expect(isHiddenExport(8)).toBe(false)
    setHiddenExport(7, false)
    expect(isHiddenExport(7)).toBe(false)

    setHiddenExportPath('/tmp/a/object.docx', true)
    expect(isHiddenExportPath('/tmp/a/object.docx')).toBe(true)
    expect(isHiddenExportPath('/tmp/a/other.docx')).toBe(false)
    setHiddenExportPath('/tmp/a/object.docx', false)
    expect(isHiddenExportPath('/tmp/a/object.docx')).toBe(false)
  })

  it('counts every path as a hidden export file in a headless export process', () => {
    expect(isHiddenExportPath('/tmp/a/converted.docx')).toBe(false)
    setHeadlessMode(true)
    try {
      expect(isHiddenExportPath('/tmp/a/converted.docx')).toBe(true)
    } finally {
      setHeadlessMode(false)
    }
    expect(isHiddenExportPath('/tmp/a/converted.docx')).toBe(false)
  })
})
