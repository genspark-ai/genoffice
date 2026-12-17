import { afterEach, describe, expect, it } from 'vitest'
import {
  exportCancelRequested,
  exportProgress,
  requestExportCancel,
  setExportBackdrop,
  setExportProgress,
  subscribeExportProgress,
} from '../src/renderer/export-progress'

afterEach(() => setExportProgress(null))

describe('export progress', () => {
  it('keeps a cancel request across the page counts that follow it', () => {
    setExportProgress({ done: 0, total: 30, overEditor: true })
    expect(exportCancelRequested()).toBe(false)
    requestExportCancel()
    setExportProgress({ done: 10, total: 30, overEditor: true })
    expect(exportProgress()).toEqual({
      done: 10,
      total: 30,
      overEditor: true,
      canceling: true,
      cancelable: true,
      backdrop: null,
    })
  })

  it('starts the next export without the cancel request of the last one', () => {
    setExportProgress({ done: 0, total: 30, overEditor: false })
    requestExportCancel()
    setExportProgress(null)
    requestExportCancel()
    setExportProgress({ done: 0, total: 12, overEditor: false })
    expect(exportCancelRequested()).toBe(false)
  })

  it('keeps the backdrop for the whole export and drops it with it', () => {
    setExportProgress({ done: 0, total: 0, overEditor: true })
    setExportBackdrop('data:image/jpeg;base64,AA')
    setExportProgress({ done: 10, total: 30, overEditor: true })
    expect(exportProgress()?.backdrop).toBe('data:image/jpeg;base64,AA')
    setExportProgress(null)
    setExportProgress({ done: 0, total: 0, overEditor: true })
    expect(exportProgress()?.backdrop).toBeNull()
  })

  it('takes no cancel request once the export is down to its last call', () => {
    setExportProgress({ done: 30, total: 30, overEditor: false, cancelable: false })
    requestExportCancel()
    expect(exportCancelRequested()).toBe(false)
  })

  it('tells its listeners once per change', () => {
    let calls = 0
    const stop = subscribeExportProgress(() => calls++)
    setExportProgress({ done: 0, total: 30, overEditor: false })
    setExportProgress({ done: 0, total: 30, overEditor: false })
    requestExportCancel()
    requestExportCancel()
    stop()
    expect(calls).toBe(2)
  })
})
