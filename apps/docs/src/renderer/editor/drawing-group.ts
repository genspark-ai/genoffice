import type { DrawingGroupTranslations, TextboxDisplay } from '@genoffice/docx-engine'

export const DRAWING_GROUP_TRANSLATIONS = 'drawingGroupTranslations'
export const DRAWING_EMU_PER_PX = 9525

export function drawingGroupTranslations(attrs: Record<string, unknown>): DrawingGroupTranslations {
  return (attrs[DRAWING_GROUP_TRANSLATIONS] as DrawingGroupTranslations | null) ?? {}
}

/** Keep child geometry in its own space. Apply the parent translation only when laying it out. */
export function placedDrawingBoxes(
  boxes: TextboxDisplay[],
  attrs: Record<string, unknown>,
): TextboxDisplay[] {
  if (!attrs[DRAWING_GROUP_TRANSLATIONS]) return boxes
  const moves = drawingGroupTranslations(attrs)
  return boxes.map((box) => {
    const source = box.drawingSource
    const group = source?.group
    if (!group) return box
    const move = moves[source.drawingIndex]
    if (!move) return box
    const dy = move.dyEmu / DRAWING_EMU_PER_PX
    return {
      ...box,
      offsetXEmu: (box.offsetXEmu ?? 0) + move.dxEmu,
      offsetYEmu: (box.offsetYEmu ?? 0) + move.dyEmu,
      inlineExtentPx: group.inline ? undefined : box.inlineExtentPx,
      bandTopPx: box.bandTopPx === undefined ? undefined : box.bandTopPx + dy,
      bandBottomPx: box.bandBottomPx === undefined ? undefined : box.bandBottomPx + dy,
    }
  })
}

/** A top/bottom-wrapped group excludes text across its outer extent, including internal whitespace. */
export function drawingGroupBands(
  boxes: readonly TextboxDisplay[],
  attrs: Record<string, unknown>,
): Array<[number, number]> {
  const result: Array<[number, number]> = []
  const moves = drawingGroupTranslations(attrs)
  const seen = new Set<number>()
  for (const { drawingSource: source } of boxes) {
    const group = source?.group
    if (!group || seen.has(source.drawingIndex)) continue
    seen.add(source.drawingIndex)
    const move = moves[source.drawingIndex]
    const top = group.bandTopPx ?? (group.inline && move ? 0 : undefined)
    if (top === undefined) continue
    const y = Math.round(top + (move?.dyEmu ?? 0) / DRAWING_EMU_PER_PX)
    const bottom = y + group.heightPx
    if (bottom > 0) result.push([Math.max(0, y), bottom])
  }
  return result
}
