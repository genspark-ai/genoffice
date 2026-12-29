import type { DocVersion } from '@genoffice/doc-versioning'
import type { TFunc } from './locale'

/**
 * The single naming source for the versions UI (2026-12-25 user reports:
 * the diff window showed raw `manual`/`commit` sources and no commit
 * messages while the timeline already localized them; and the timeline
 * counter was relative-only). Timeline items, the diff modal title, the
 * checkpoint selectors and the split-column labels all render through these
 * helpers, so naming and time presentation can never drift apart again.
 */

/** The user-visible message of a version, or '' when the version carries no
 *  own message. Save/AI/base-triggered commits store the source name as
 *  their message — the timeline hides that redundancy, and so does this. */
function versionMessage(v: DocVersion): string {
  return v.message && v.message !== v.source ? v.message : ''
}

/** Compact absolute stamp: «25.12.26, 12:36» — the primary time presentation
 *  (2026-12-25 user report: relative-only counters lost the date). */
export function versionStamp(v: DocVersion, dateLocale?: string): string {
  return new Date(v.ts).toLocaleString(dateLocale, {
    day: '2-digit',
    month: '2-digit',
    year: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  })
}

export function versionSourceLabel(t: TFunc, source: string): string {
  const map: Record<string, string> = {
    // the Commit button's own label (already localised ×23) for explicit
    // panel commits; a save-triggered version reads "Save"
    commit: t('versionsCommit'),
    manual: t('versionsSourceSave'),
    autosave: t('versionsSourceAutosave'),
    ai: t('versionsSourceAi'),
    convert: t('versionsSourceConvert'),
    restore: t('versionsSourceRestore'),
    base: t('versionsSourceBase'),
  }
  return map[source] ?? source
}

/** Compact identity for modal titles: «Сохранение · dasdas» — the localized
 *  source plus the commit message when the user typed one. */
export function versionTitleName(t: TFunc, v: DocVersion): string {
  const message = versionMessage(v)
  return message
    ? `${versionSourceLabel(t, v.source)} · ${message}`
    : versionSourceLabel(t, v.source)
}

/** Full identity for checkpoint selectors and split-column labels:
 *  «Сохранение · dasdas · 25.12.26, 12:36» (message and/or stamp omitted
 *  when absent). */
export function versionOptionLabel(t: TFunc, v: DocVersion, dateLocale?: string): string {
  const message = versionMessage(v)
  const stamp = versionStamp(v, dateLocale)
  return message
    ? `${versionSourceLabel(t, v.source)} · ${message} · ${stamp}`
    : `${versionSourceLabel(t, v.source)} · ${stamp}`
}
