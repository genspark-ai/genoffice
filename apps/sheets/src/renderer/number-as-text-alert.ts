/**
 * Univer's own "number stored as text" hover alerts (a text-format cell
 * holding a number, or a force-string cell) duplicate the app's localized
 * indicator card (number-as-text-indicators.tsx) that carries the Convert and
 * Ignore actions — and their copy is English-only. They are swallowed here;
 * every other cell alert passes through untouched.
 */
import { CellAlertManagerService, type ICellAlert } from '@univerjs/sheets-ui'

const NUMBER_AS_TEXT_ALERT_KEYS = new Set(['SHEET_NUMFMT_ALERT', 'SHEET_FORCE_STRING_ALERT'])

export function isNumberAsTextAlert(alert: Pick<ICellAlert, 'key'>): boolean {
  return NUMBER_AS_TEXT_ALERT_KEYS.has(alert.key)
}

let installed = false

export function installNumberAsTextAlertSeverity(): void {
  if (installed) return
  installed = true
  const proto = CellAlertManagerService.prototype as { showAlert(alert: ICellAlert): void }
  const origShowAlert = proto.showAlert
  proto.showAlert = function (alert: ICellAlert) {
    if (isNumberAsTextAlert(alert)) return
    return origShowAlert.call(this, alert)
  }
}
