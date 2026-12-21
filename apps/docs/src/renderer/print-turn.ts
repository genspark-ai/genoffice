/**
 * A printer job has one paper. A document whose sections differ in orientation
 * prints on the first page's paper stated portrait, and each landscape sheet
 * goes onto it turned a quarter counter-clockwise (the print stylesheet's
 * .pv-print-turn), instead of the wide sheet shrinking the whole job to fit
 * (genoffice#3250). A document of one orientation prints as it always did.
 */

export interface SheetPx {
  w: number
  h: number
}

export interface PrintTurnPlan {
  paper: SheetPx
  /** per sheet: the scale it prints turned at, null where it prints as it lies */
  turns: (number | null)[]
}

export function planPrintTurns(sheets: readonly SheetPx[]): PrintTurnPlan | null {
  const first = sheets[0]
  if (!first) return null
  const wide = (s: SheetPx) => s.w > s.h
  const mixed = sheets.some((s) => s.w !== s.h && wide(s) !== wide(first))
  if (!mixed) return { paper: first, turns: sheets.map(() => null) }
  const paper = wide(first) ? { w: first.h, h: first.w } : first
  return {
    paper,
    turns: sheets.map((s) =>
      // a turned sheet keeps its layout box, which has to fit the paper's height
      wide(s) && s.h <= paper.h + 0.5 ? Math.min(1, paper.w / s.h, paper.h / s.w) : null,
    ),
  }
}
