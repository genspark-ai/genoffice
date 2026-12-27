/** The style a slider under .gs-controls wants: how far along its value is, for the filled part of the rail. */
export function rangeAt(value: number, min: number, max: number): Record<string, number> {
  const share = max > min ? (value - min) / (max - min) : 0
  return { '--range-at': Math.round(Math.max(0, Math.min(1, share)) * 1000) / 1000 }
}
