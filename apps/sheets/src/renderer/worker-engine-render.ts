// What the formula worker gets for `@univerjs/engine-render` (aliased in
// vite.renderer.config.ts, worker build only). In the worker only
// `@univerjs/sheets` imports the renderer, for three names: the skeleton its
// SheetSkeletonService builds per sheet, and two helpers its commands use.
// Commands run on the page, so the worker never lays a sheet out; the real
// module would bring about 1.1 MB of canvas, font (opentype.js) and language
// detection (franc) code into the worker for nothing.

/** Rounds `num` to `accurate` decimal places, as engine-render does. */
export function precisionTo(num: number, accurate: number): number {
  const scale = 10 ** accurate
  return Math.round(num * scale) / scale
}

const CJK_LETTER =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}]/u

/** Whether `text` contains a CJK letter (used to validate defined names). */
export function hasCJKText(text: string): boolean {
  return CJK_LETTER.test(text)
}

/**
 * Stands in for the sheet skeleton: the worker's SheetSkeletonService creates,
 * attaches and disposes one per sheet, and nothing in the worker reads it.
 */
export class SpreadsheetSkeleton {
  setScene(_scene: unknown): void {}
  dispose(): void {}
}
