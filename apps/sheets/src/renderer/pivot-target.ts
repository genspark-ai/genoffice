import { parseAddress } from '@genoffice/xlsx-gateway/domain/cell-address'

import { t } from './i18n/locale'

const MAX_ROWS = 1_048_576
const MAX_COLUMNS = 16_384

/// The destination as the pivot code reads it, or null while the text is not one cell of the sheet.
export function pivotTargetCell(text: string): string | null {
  const cell = text.trim().toUpperCase()
  try {
    const { row, column } = parseAddress(cell)
    return row < MAX_ROWS && column < MAX_COLUMNS ? cell : null
  } catch {
    return null
  }
}

/// Why such a text was refused.
export function cellRefProblem(text: string): string {
  const ref = text.trim()
  return ref === '' ? t('dlgAdvFilterNeedValue1') : t('appConsolidateBadRef', { ref })
}
