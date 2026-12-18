import {
  BooleanNumber,
  LogLevel,
  Univer,
  UniverInstanceType,
  type IStyleData,
} from '@univerjs/core'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { FUniver } from '@univerjs/core/facade'
import { describe, expect, it } from 'vitest'

import {
  selectionFormatEquals,
  toSelectionFormat,
  underlineEcho,
} from '../src/renderer/selection-format'

describe('underline ribbon echo', () => {
  it('preserves the first-cell echo for mixed ranges', () => {
    const univer = new Univer({ logLevel: LogLevel.SILENT })
    univer.registerPlugin(UniverSheetsPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'underline-echo',
      name: 'Underline',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 10,
          columnCount: 10,
          cellData: {
            0: {
              0: { v: 'single', s: { ul: { s: BooleanNumber.TRUE } } },
              1: { v: 'double', s: { ul: { s: BooleanNumber.TRUE, t: 10 } } },
              2: { v: 'off' },
              3: { v: 'single', s: { ul: { s: BooleanNumber.TRUE } } },
            },
          },
        },
      },
    })
    try {
      const sheet = FUniver.newAPI(univer).getActiveWorkbook()!.getActiveSheet()!
      for (const [range, underline, doubleUnderline] of [
        ['A1:D1', true, false],
        ['B1:D1', true, true],
        ['C1:D1', false, false],
      ] as const) {
        const format = toSelectionFormat(sheet.getRange(range).getCellStyleData() ?? {}, 'General')
        expect(format).toMatchObject({ underline, doubleUnderline })
      }
    } finally {
      univer.dispose()
    }
  })
  it('refreshes the selection when only the underline variant changes', () => {
    const single = toSelectionFormat({ ul: { s: BooleanNumber.TRUE } }, 'General')
    const double = toSelectionFormat({ ul: { s: BooleanNumber.TRUE, t: 10 } }, 'General')
    expect(selectionFormatEquals(single, double)).toBe(false)
    expect(selectionFormatEquals(double, single)).toBe(false)
    expect(selectionFormatEquals(double, { ...double })).toBe(true)
  })

  it('presses the split Underline for either kind and repeats the current kind', () => {
    const cases: [IStyleData | null, boolean, boolean, string, string][] = [
      [{ ul: { s: BooleanNumber.TRUE } }, true, false, 'underline', 'underline:on'],
      [
        { ul: { s: BooleanNumber.TRUE, t: 10 } },
        true,
        true,
        'underline:double',
        'underline:double',
      ],
      [{ ul: { s: BooleanNumber.FALSE, t: 10 } }, false, false, 'underline', ''],
      [{}, false, false, 'underline', ''],
      [null, false, false, 'underline', ''],
    ]
    for (const [style, pressed, double, command, menuValue] of cases) {
      const format = style === null ? null : toSelectionFormat(style, 'General')
      expect(underlineEcho(format)).toEqual({ pressed, double, command, menuValue })
    }
  })
})
