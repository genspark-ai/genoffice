import { resolve } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import type { RunStyle } from '@genoffice/pptx-render'

vi.mock('@genoffice/ui/fonts/Carlito-Regular.ttf?asset', () => ({
  default: resolve(process.cwd(), '../../packages/ui/src/fonts/Carlito-Regular.ttf'),
}))
vi.mock('@genoffice/ui/fonts/Carlito-Bold.ttf?asset', () => ({
  default: resolve(process.cwd(), '../../packages/ui/src/fonts/Carlito-Bold.ttf'),
}))
vi.mock('@genoffice/ui/fonts/Carlito-Italic.ttf?asset', () => ({
  default: resolve(process.cwd(), '../../packages/ui/src/fonts/Carlito-Italic.ttf'),
}))
vi.mock('@genoffice/ui/fonts/Carlito-BoldItalic.ttf?asset', () => ({
  default: resolve(process.cwd(), '../../packages/ui/src/fonts/Carlito-BoldItalic.ttf'),
}))

const shapedFamily = vi.hoisted(() => vi.fn((): string | null => null))
// the harfbuzz wasm only resolves in electron builds: what fonts.ts hands it is what is checked
vi.mock('../src/main/shaped-metrics', () => ({
  initShapedMetrics: () => {},
  shapedMeasure: () => null,
  shapedFamily,
  gtMeasure: () => null,
  complexScriptOf: () => 'arabic',
}))

import { createSystemFontMetrics } from '../src/main/fonts'

const style = (fontFamily: string): RunStyle => ({
  fontFamily,
  fontSizePx: 100,
  bold: false,
  italic: false,
})
const ARABIC = '\u0627\u0644\u0628\u0646\u064a\u0629'

describe.runIf(process.platform === 'darwin')(
  'the face a complex-script run is shaped with',
  () => {
    const m = createSystemFontMetrics()
    const prefOf = (family: string) => {
      shapedFamily.mockClear()
      m.displayFamily!(style(family), ARABIC)
      return (shapedFamily.mock.calls[0] as unknown[])[1] as
        { family: string; serif?: boolean } | undefined
    }

    it('a missing face hands over the one that stands in for it, to draw the script if it can', () => {
      expect(m.substituted!(style('DejaVu Sans'))).toBe(true)
      expect(prefOf('DejaVu Sans')).toMatchObject({ family: 'Verdana' })
      expect(prefOf('DejaVu Sans')!.serif).toBeUndefined()
    })

    it('a face with serifs says so, for the stand-in where it lacks the script', () => {
      expect(prefOf('Georgia')).toMatchObject({ family: 'Georgia', serif: true })
      expect(prefOf('Verdana')!.serif).toBeUndefined()
    })
  },
)
