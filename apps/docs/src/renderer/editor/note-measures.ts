import type { NoteInfo } from '@genoffice/docx-engine'

/**
 * Measurements kept per note. Every edit replaces the note it changes and leaves the
 * others as they are, so in a document with hundreds of notes only that one is measured
 * again. `key` names what else the result depends on.
 */
export class NoteMeasures<T> {
  private readonly byNote = new WeakMap<NoteInfo, Map<string, T>>()
  /** a reference whose note is missing */
  private readonly missing = new Map<string, T>()

  get(note: NoteInfo | undefined, key: string, measure: () => T): T {
    let known = note ? this.byNote.get(note) : this.missing
    if (!known) this.byNote.set(note!, (known = new Map<string, T>()))
    if (!known.has(key)) known.set(key, measure())
    return known.get(key)!
  }
}
