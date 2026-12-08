/**
 * PowerPoint mirrors a flipped shape's outline, never its glyphs: under a horizontal flip
 * the text stays as it was, under a vertical one it is turned half-way round with the box.
 * The box transform mirrors everything inside it, so the text layer is mirrored back
 * across the box's vertical axis when exactly one of the two flips is on.
 */
export const textMirrorsBack = (flipH: boolean, flipV: boolean): boolean => flipH !== flipV

/** How far round its box's middle a flipped shape's text is turned from how it lies unflipped, in degrees */
export const textTurnDeg = (flipV: boolean | undefined): number => (flipV ? 180 : 0)
