import { SelectionControl } from '@univerjs/sheets-ui'

/// Excel outlines the selection with a two-pixel line; Univer draws one, which
/// reads as just another gridline at Excel for Mac's denser 100%. Every
/// selection drawn in the normal selection colour gets Excel's width; formula
/// reference ranges (their own colours) and the dashed copy outline keep theirs.
export const EXCEL_SELECTION_STROKE_WIDTH = 2

interface SelectionStyle {
  stroke?: string
  strokeWidth?: number
  strokeDash?: number | null
}

interface SelectionControlLike {
  _defaultStyle?: SelectionStyle
  currentStyle?: SelectionStyle
  _updateLayoutOfSelectionControl(style?: SelectionStyle): void
}

/// The style to lay a selection out with: the normal one at Excel's width.
export function excelSelectionStyle(
  style: SelectionStyle | undefined,
  current: SelectionStyle | undefined,
  defaults: SelectionStyle | undefined,
): SelectionStyle | undefined {
  const merged = { ...defaults, ...(style ?? current) }
  const normal =
    merged.strokeWidth === 1 && merged.strokeDash == null && merged.stroke === defaults?.stroke
  if (!normal) return style
  return { ...(style ?? current), strokeWidth: EXCEL_SELECTION_STROKE_WIDTH }
}

let installed = false

export function installExcelSelectionBorder(): void {
  if (installed) return
  const proto = SelectionControl.prototype as unknown as SelectionControlLike
  const original = proto._updateLayoutOfSelectionControl
  if (!original) return
  installed = true
  proto._updateLayoutOfSelectionControl = function (this: SelectionControlLike, style) {
    return original.call(this, excelSelectionStyle(style, this.currentStyle, this._defaultStyle))
  }
}
