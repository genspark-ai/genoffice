import { useState } from 'react'
import { linkFrom } from '../shared/board'
import { useI18n } from './i18n/locale'

/** The address the selected objects open: typed and applied, opened, or taken away. */
export function LinkPanel({
  link,
  mixed,
  apply,
  open,
}: {
  link?: string
  // some of the objects open another address, or none
  mixed: boolean
  apply(link?: string): void
  open(link: string): void
}) {
  const { t } = useI18n()
  const [draft, setDraft] = useState(link ?? '')
  const typed = linkFrom(draft)
  return (
    <form
      className="link-form"
      onSubmit={(event) => {
        event.preventDefault()
        if (typed) apply(typed)
      }}
    >
      <input
        className="link-field"
        type="text"
        autoFocus
        maxLength={2000}
        spellCheck={false}
        aria-label={t('linkAddress')}
        aria-invalid={draft.trim() !== '' && !typed}
        placeholder="https://"
        value={draft}
        onChange={(event) => setDraft(event.target.value)}
      />
      <div className="link-actions">
        <button className="panel-row" type="submit" disabled={!typed || (typed === link && !mixed)}>
          {t('linkSet')}
        </button>
        <button
          className="panel-row"
          type="button"
          disabled={!link}
          onClick={() => link && open(link)}
        >
          {t('linkOpen')}
        </button>
        <button
          className="panel-row"
          type="button"
          disabled={!link}
          onClick={() => {
            setDraft('')
            apply(undefined)
          }}
        >
          {t('linkRemove')}
        </button>
      </div>
    </form>
  )
}
