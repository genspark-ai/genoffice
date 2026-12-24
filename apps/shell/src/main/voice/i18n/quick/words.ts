/**
 * What one language says for the commands that run without the model: one
 * file per language, every key in each, so a command added here is missing
 * nowhere. A phrase counts only as the whole utterance.
 */
export interface QuickWords {
  next: string[]
  previous: string[]
  down: string[]
  up: string[]
  start: string[]
  end: string[]
  zoomIn: string[]
  zoomOut: string[]
  zoomFit: string[]
  undo: string[]
  redo: string[]
  /** GenOffice's home page, in words that cannot mean the start of a document */
  home: string[]
  again: string[]
  save: string[]
  copy: string[]
  paste: string[]
  selectAll: string[]
  newTab: string[]
  reload: string[]
  /** going to a page by its number, which stands where {n} is */
  page: string[]
  /** the words for 1, 2, 3… where the recognizer writes a number out */
  numbers?: string[]
  /** courtesy before and after a command, dropped before it is matched */
  before: string[]
  after: string[]
}
