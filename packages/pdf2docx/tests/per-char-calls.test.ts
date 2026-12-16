import { describe, expect, it } from 'vitest'
import { perCharCalls } from '../src/extract/pdfium'
import type { PdfiumModule } from '../src'
import { loadPdfium } from './helpers/wasm'

describe('perCharCalls', () => {
  it('takes the wasm exports themselves when the module exposes them', async () => {
    const m = await loadPdfium()
    const raw = (m as unknown as { wasmExports: Record<string, unknown> }).wasmExports
    const calls = perCharCalls(m)
    expect(calls._FPDFText_GetCharBox).toBe(raw.FPDFText_GetCharBox)
    expect(calls._FPDFText_IsHyphen).toBe(raw.FPDFText_IsHyphen)
  })

  it("falls back to the module's own functions without them", () => {
    const seen: number[] = []
    const fake = {
      _FPDFText_GetUnicode(_page: number, i: number) {
        seen.push(i)
        return 65
      },
    } as unknown as PdfiumModule
    for (const name of [
      '_FPDFText_GetCharBox',
      '_FPDFText_GetLooseCharBox',
      '_FPDFText_GetCharOrigin',
      '_FPDFText_GetTextObject',
      '_FPDFText_IsGenerated',
      '_FPDFText_IsHyphen',
    ])
      (fake as unknown as Record<string, () => number>)[name] = () => 0
    expect(perCharCalls(fake)._FPDFText_GetUnicode(1, 7)).toBe(65)
    expect(seen).toEqual([7])
  })
})
