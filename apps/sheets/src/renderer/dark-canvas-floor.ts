import { invertColorByMatrix, type RGBColorType } from '@univerjs/core'
import { ICanvasColorService } from '@univerjs/engine-render'
import type { UniverRuntime } from './univer-state'

/// Dark-mode floor for Univer's canvas: authored white lands here. It equals
/// the dark `--surface` token (packages/ui/src/tokens.css) and Docs' dark
/// paper (apps/docs/src/renderer/editor/dark-page.ts), so the formula bar's
/// editor and the grid sit on the chrome's tone instead of `#000000`.
export const DARK_CANVAS_FLOOR: RGBColorType = [0x1e, 0x1e, 0x1e]

/// Univer's dark-mode inversion (black ↔ white, hue kept), compressed onto
/// `floor`: authored white → floor, authored black → white.
export function invertOntoFloor(
  color: RGBColorType,
  floor: RGBColorType = DARK_CANVAS_FLOOR,
): RGBColorType {
  const [r, g, b] = invertColorByMatrix(color)
  const [fr, fg, fb] = floor
  const lift = (c: number, f: number) => Math.round(f + (c * (255 - f)) / 255)
  return [lift(r, fr), lift(g, fg), lift(b, fb)]
}

interface CanvasColorServiceInternals {
  _invertAlgo?: (color: RGBColorType) => RGBColorType
  _cache?: Map<string, string>
}

/// In dark mode Univer paints every canvas colour through
/// `CanvasColorService.getRenderColor`, which inverts it with
/// `invertColorByMatrix`. The formula bar's editor is a small document on a
/// white page, and inverted white is pure black: a black hole next to the
/// dark-grey chrome (genoffice#2838). Univer has no public hook for the
/// inversion, so this swaps the service's private `_invertAlgo`; the guard
/// keeps a Univer upgrade that renames it from throwing, and
/// tests/dark-canvas-floor.test.ts fails loudly if it disappears.
///
/// Display-time only: the service does nothing outside dark mode, and the
/// workbook model, save and print never pass through it.
export function installDarkCanvasFloor(runtime: UniverRuntime): void {
  const service = runtime.univer
    .__getInjector()
    .get(ICanvasColorService) as unknown as CanvasColorServiceInternals
  if (typeof service._invertAlgo !== 'function') {
    console.warn('[sheets] CanvasColorService._invertAlgo is gone; dark canvas floor not applied')
    return
  }
  service._invertAlgo = (color) => invertOntoFloor(color)
  // colours resolved before the swap would otherwise keep the old mapping
  service._cache?.clear()
}
