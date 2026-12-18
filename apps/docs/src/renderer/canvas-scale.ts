/** The visual scale of the document under a pointer. Paginated paper uses a
 * paint transform. Fluid views and older embedding hosts can use CSS zoom. */
export function displayedCanvasScale(canvas: HTMLElement | null): number {
  if (!canvas) return 1
  const style = getComputedStyle(canvas)
  return parseFloat(style.scale) || parseFloat(style.zoom) || 1
}
