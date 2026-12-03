interface PendingLayer {
  _waitingForDraw: boolean
  draw(): unknown
}

/**
 * Konva hit-tests against what its layers last drew, and a layer draws on the next animation
 * frame. A node put on the stage since then (a chart rebuilt by an edit) is missed by a press
 * that comes before that frame, which then lands on the slide behind it. Drawing the layers
 * that are still waiting makes the press see the stage as it is.
 */
export function drawPendingLayers(layers: readonly PendingLayer[]): void {
  for (const layer of layers) if (layer._waitingForDraw) layer.draw()
}
