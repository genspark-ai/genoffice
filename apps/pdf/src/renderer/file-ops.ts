/** Outcomes of the page and file operations the editor runs on the open PDF. */

export type RotateDelta = 90 | -90 | 180

export type CropRect = { l: number; t: number; r: number; b: number }

/** A picker was dismissed; flushed = the pending edits had already been saved first */
export type FileOpCanceled = { ok: true; canceled: true; flushed: boolean }

/** In-place rewrite: pageCount is read from the reloaded document */
export type FileOpResult =
  { ok: true; pageCount: number } | FileOpCanceled | { ok: false; error: string }

export type NewFileResult =
  { ok: true; savedPath: string } | FileOpCanceled | { ok: false; error: string }

export type SplitPdfOutcome =
  { ok: true; savedDir: string; count: number } | FileOpCanceled | { ok: false; error: string }
