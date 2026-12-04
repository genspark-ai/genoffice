/** @vitest-environment jsdom */
import { readFileSync } from 'node:fs'
import { URL as NodeURL } from 'node:url'
import { act, createElement, type ReactNode } from 'react'
import * as jsxRuntime from 'react/jsx-runtime'
import { createRoot } from 'react-dom/client'
import ts from 'typescript'
import { describe, expect, it, vi } from 'vitest'

import { alignmentEcho, type SelectionFormat } from '../src/renderer/selection-format'

// Render the production alignment buttons, with their state expressions.
const source = readFileSync(new NodeURL('../src/renderer/ExcelShell.tsx', import.meta.url), 'utf8')
const tree = ts.createSourceFile(
  'ExcelShell.tsx',
  source,
  ts.ScriptTarget.Latest,
  true,
  ts.ScriptKind.TSX,
)
const KEYS = [
  'appTopAlign',
  'appMiddleAlign',
  'appBottomAlign',
  'appAlignLeft',
  'appAlignCenter',
  'appAlignRight',
]
const buttons: string[] = []
function visit(node: ts.Node) {
  if (ts.isJsxElement(node) && node.openingElement.tagName.getText(tree) === 'button') {
    const text = node.getText(tree)
    if (KEYS.some((key) => text.includes(`data-tip={t('${key}')}`))) buttons.push(text)
  }
  ts.forEachChild(node, visit)
}
visit(tree)
const compiled = ts.transpileModule(
  `export function Buttons({ alignEcho, onCommand }) { const t = key => key; const ToolSymbol = () => null; return <>${buttons.join('\n')}</> }`,
  { compilerOptions: { jsx: ts.JsxEmit.ReactJSX, module: ts.ModuleKind.CommonJS } },
).outputText
const exports: { Buttons?: (props: { alignEcho: unknown; onCommand: () => void }) => ReactNode } =
  {}
new Function('require', 'exports', compiled)((id: string) => {
  if (id === 'react/jsx-runtime') return jsxRuntime
  throw new Error(id)
}, exports)

const format = (over: Partial<SelectionFormat>): SelectionFormat => ({
  fontFamily: 'Arial',
  fontSize: 8,
  bold: false,
  italic: false,
  underline: false,
  doubleUnderline: false,
  strike: false,
  vertAlign: null,
  wrap: false,
  horizontalAlignment: null,
  verticalAlignment: null,
  textRotation: null,
  indent: 0,
  fontColor: null,
  fillColor: null,
  numberFormat: 'General',
  link: null,
  ...over,
})

function pressed(echo: ReturnType<typeof alignmentEcho>): string[] {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  const host = document.createElement('div')
  const root = createRoot(host)
  act(() => root.render(createElement(exports.Buttons!, { alignEcho: echo, onCommand: () => {} })))
  const out = [...host.querySelectorAll('button[aria-pressed="true"]')].map(
    (button) => button.getAttribute('aria-label') ?? '',
  )
  act(() => root.unmount())
  return out
}

describe('alignment ribbon echo', () => {
  it('finds the six alignment buttons in the ribbon', () => {
    expect(buttons).toHaveLength(6)
  })

  it("presses the cell's own vertical and horizontal alignment", () => {
    expect(
      pressed(alignmentEcho(format({ verticalAlignment: 'top', horizontalAlignment: 'center' }))),
    ).toEqual(['appTopAlign', 'appAlignCenter'])
    expect(pressed(alignmentEcho(format({ verticalAlignment: 'center' })))).toEqual([
      'appMiddleAlign',
    ])
  })

  it('reads a cell without a vertical alignment as Bottom Align, as Excel does', () => {
    // and General (no horizontal alignment) presses none of Left, Center, Right
    expect(pressed(alignmentEcho(format({})))).toEqual(['appBottomAlign'])
  })

  it('presses nothing without a selection', () => {
    expect(pressed(alignmentEcho(null))).toEqual([])
  })
})
