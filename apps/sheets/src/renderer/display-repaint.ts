import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

/// Redraws every cell's text after the display locale changed. The same steps
/// Univer takes when Show Formulas flips: the skeleton caches the laid-out
/// text per cell, so marking the canvas dirty alone would repaint the old one.
export function repaintCellText(runtime: UniverRuntime): void {
  try {
    const renders = runtime.univer.__getInjector().get(IRenderManagerService).getRenderAll()
    renders.forEach((render) => {
      const skeleton = render.with(SheetSkeletonManagerService).getCurrentSkeleton()
      if (!skeleton) return
      skeleton.resetCache()
      skeleton.makeDirty(true)
      render.mainComponent?.makeForceDirty(true)
      render.mainComponent?.makeDirty(true)
    })
  } catch {
    // the workbook is being replaced: nothing on screen to refresh
  }
}
