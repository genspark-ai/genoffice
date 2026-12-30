/** @vitest-environment jsdom */
import { readFileSync } from 'node:fs'
import { URL as NodeURL } from 'node:url'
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
import { createElement, act } from 'react'
import * as jsxRuntime from 'react/jsx-runtime'
import { createRoot } from 'react-dom/client'
import ts from 'typescript'
import { describe, expect, it } from 'vitest'

import {
  selectionFormatEquals,
  toSelectionFormat,
  underlineEcho,
} from '../src/renderer/selection-format'

// Render the production split Underline, with its state expressions and handlers.
const source = readFileSync(new NodeURL('../src/renderer/ExcelShell.tsx', import.meta.url), 'utf8')
const tree = ts.createSourceFile(
  'ExcelShell.tsx',
  source,
  ts.ScriptTarget.Latest,
  true,
  ts.ScriptKind.TSX,
)
const splits: string[] = []
function visit(node: ts.Node) {
  if (ts.isJsxSelfClosingElement(node) && node.tagName.getText(tree) === 'SplitMenu') {
    const text = node.getText(tree)
    if (/label=\{t\('appUnderline'\)\}/.test(text)) splits.push(text)
  }
  ts.forEachChild(node, visit)
}
visit(tree)
const compiled = ts.transpileModule(
  `const ToolSymbol = () => null
   const MenuIcon = () => null
   function SplitMenu({ pressed, onMain, value, options, onPick }) {
     return <>
       <button data-face className={pressed ? 'is-active' : ''} onClick={onMain} />
       {options.map((o) => (
         <button key={o.value} data-value={o.value} data-current={o.value === value} onClick={() => onPick(o.value)} />
       ))}
     </>
   }
   export function Split({ selectionFormat, onCommand, underlineEcho }) {
     const t = (key) => key
     const underline = underlineEcho(selectionFormat)
     return <>${splits.join('\n')}</>
   }`,
  { compilerOptions: { jsx: ts.JsxEmit.ReactJSX, module: ts.ModuleKind.CommonJS } },
).outputText
const exports: { Split?: (props: unknown) => unknown } = {}
new Function('require', 'exports', compiled)((id: string) => {
  if (id === 'react/jsx-runtime') return jsxRuntime
  throw new Error(id)
}, exports)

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

  it('wires the ribbon control to that echo: pressed face, repeated command, marked menu entry', () => {
    expect(splits).toHaveLength(1)
    const container = document.createElement('div')
    const root = createRoot(container)
    const cases: [IStyleData | null, boolean, string, string][] = [
      [{ ul: { s: BooleanNumber.TRUE } }, true, 'underline', 'underline:on'],
      [{ ul: { s: BooleanNumber.TRUE, t: 10 } }, true, 'underline:double', 'underline:double'],
      [{}, false, 'underline', ''],
      [null, false, 'underline', ''],
    ]
    try {
      for (const [style, pressed, command, current] of cases) {
        const commands: string[] = []
        act(() =>
          root.render(
            createElement(exports.Split as never, {
              selectionFormat: style === null ? null : toSelectionFormat(style, 'General'),
              onCommand: (name: string) => commands.push(name),
              underlineEcho,
            }),
          ),
        )
        const face = container.querySelector<HTMLButtonElement>('[data-face]')!
        const entries = [...container.querySelectorAll<HTMLButtonElement>('[data-value]')]
        expect(face.classList.contains('is-active')).toBe(pressed)
        expect(entries.map((entry) => entry.dataset.value)).toEqual([
          'underline:on',
          'underline:double',
        ])
        expect(
          entries.filter((entry) => entry.dataset.current === 'true').map((e) => e.dataset.value),
        ).toEqual(current ? [current] : [])
        act(() => [face, ...entries].forEach((button) => button.click()))
        expect(commands).toEqual([command, 'underline:on', 'underline:double'])
      }
    } finally {
      act(() => root.unmount())
    }
  })
})
