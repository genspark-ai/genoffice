import { CellAlertManagerService, CellAlertType, type ICellAlert } from '@univerjs/sheets-ui'
import { describe, expect, it, vi } from 'vitest'

import {
  installNumberAsTextAlertSeverity,
  isNumberAsTextAlert,
} from '../src/renderer/number-as-text-alert'

const location = { unitId: 'u', subUnitId: 's', row: 0, col: 0 }

function alert(key: string, type: CellAlertType): ICellAlert {
  return { key, type, title: 't', message: 'm', location, width: 200, height: 74 }
}

describe('isNumberAsTextAlert', () => {
  it('matches both number-stored-as-text alert keys', () => {
    expect(isNumberAsTextAlert(alert('SHEET_NUMFMT_ALERT', CellAlertType.ERROR))).toBe(true)
    expect(isNumberAsTextAlert(alert('SHEET_FORCE_STRING_ALERT', CellAlertType.ERROR))).toBe(true)
    expect(isNumberAsTextAlert(alert('SOME_OTHER_ALERT', CellAlertType.ERROR))).toBe(false)
  })
})

describe('installNumberAsTextAlertSeverity', () => {
  it('swallows the stock alerts (the app card replaces them) and passes others through', () => {
    const proto = CellAlertManagerService.prototype as unknown as {
      showAlert(alert: ICellAlert): void
    }
    const orig = vi.fn()
    proto.showAlert = orig
    installNumberAsTextAlertSeverity()
    installNumberAsTextAlertSeverity()
    proto.showAlert(alert('SHEET_NUMFMT_ALERT', CellAlertType.ERROR))
    proto.showAlert(alert('SHEET_FORCE_STRING_ALERT', CellAlertType.ERROR))
    proto.showAlert(alert('OTHER', CellAlertType.ERROR))
    expect(orig.mock.calls.map(([a]) => (a as ICellAlert).key)).toEqual(['OTHER'])
  })
})
