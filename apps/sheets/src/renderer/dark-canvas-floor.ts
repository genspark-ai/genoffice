import { invertColorByMatrix, type RGBColorType } from '@univerjs/core'
import { ICanvasColorService } from '@univerjs/engine-render'
import { CANVAS_COLORS } from './canvas-colors'
import type { UniverRuntime } from './univer-state'

/// Univer's dark-mode inversion (black ↔ white, hue kept), compressed onto
/// `floor`: authored white → floor, authored black → white. The same mapping
/// as Docs' dark page (apps/docs/src/renderer/editor/dark-page.ts).
export function invertOntoFloor(color: RGBColorType, floor: RGBColorType): RGBColorType {
  const [r, g, b] = invertColorByMatrix(color)
  const [fr, fg, fb] = floor
  const lift = (c: number, f: number) => Math.round(f + (c * (255 - f)) / 255)
  return [lift(r, fr), lift(g, fg), lift(b, fb)]
}

/// `#rrggbb` → [r, g, b]; the canvas colour table holds six-digit hex only
export function rgbOfHex(hex: string): RGBColorType {
  const n = Number.parseInt(hex.replace(/^#/, ''), 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

interface CanvasColorServiceInternals {
  _invertAlgo?: (color: RGBColorType) => RGBColorType
  _cache?: Map<string, string>
}

/// In dark mode Univer paints every canvas colour through
/// `CanvasColorService.getRenderColor`, which inverts it with
/// `invertColorByMatrix`. The formula bar's editor is a small document on a
/// white page, and inverted white is pure black: a black hole next to the
/// dark-grey chrome (genoffice#2838).
///
/// The service is a plain (non-lazy) registration of the render engine
/// plugin, so the injector hands out the instance every engine draws
/// through; Univer has no public hook for the inversion, so this swaps its
/// private `_invertAlgo` on that instance. The guard keeps a Univer upgrade
/// that renames it from throwing, and tests/dark-canvas-floor.test.ts fails
/// loudly if it disappears.
///
/// The service is shared by every Univer canvas, so the grid's authored
/// colours are compressed too: a white fill lands on the chrome's tone like
/// the empty cells around it (which this does not repaint), other fills and
/// font colours keep their inverted hue, a little lifted. Display-time only:
/// the service does nothing outside dark mode, and the workbook model, save
/// and print never pass through it.
export function installDarkCanvasFloor(runtime: Pick<UniverRuntime, 'univer'>): void {
  const service = runtime.univer
    .__getInjector()
    .get(ICanvasColorService) as unknown as CanvasColorServiceInternals
  if (typeof service._invertAlgo !== 'function') {
    console.warn('[sheets] CanvasColorService._invertAlgo is gone; dark canvas floor not applied')
    return
  }
  const floor = rgbOfHex(CANVAS_COLORS.dark.surfaceFloor)
  service._invertAlgo = (color) => invertOntoFloor(color, floor)
  // colours resolved before the swap would otherwise keep the old mapping
  service._cache?.clear()
}
