import { Dropdown } from '@genoffice/ui'
import { useState } from 'react'
import { linkFrom, linkedPage, pageLink } from '../shared/board'
import { useI18n } from './i18n/locale'

/** The address the selected objects open: typed and applied, opened, or taken away. */
export function LinkPanel({
  subject,
  link,
  mixed,
  pages,
  apply,
  open,
}: {
  // the objects the address is for, and the one whose address is shown
  subject: string
  link?: string
  // some of the objects open another address, or none
  mixed: boolean
  // the pages of the board, which an object can turn to instead of opening an address
  pages: readonly { id: string; label: string }[]
  apply(link?: string): void
  open(link: string): void
}) {
  const { t } = useI18n()
  const toPage = linkedPage(link)
  const address = toPage === undefined ? (link ?? '') : ''
  const [draft, setDraft] = useState(address)
  // What is typed is for the objects it was typed for: with others selected the field shows
  // their address, not a draft that Apply would write onto them. The panel is not remounted
  // for this, so the field takes the focus when the panel is asked for and leaves it with the
  // board when the selection changes there (select all, a marquee).
  const [shown, setShown] = useState(subject)
  if (shown !== subject) {
    setShown(subject)
    setDraft(address)
  }
  const typed = linkFrom(draft)
  // a link to a page the board no longer has
  const gone = toPage !== undefined && !pages.some((item) => item.id === toPage)
  // with other links among the objects no page is the choice, so any page can be picked for all
  const choice = mixed ? '' : (toPage ?? '')
  return (
    <form
      className="link-form"
      onSubmit={(event) => {
        event.preventDefault()
        if (typed) apply(typed)
      }}
    >
      <input
        className="dlg-input"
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
      {(pages.length > 1 || toPage !== undefined) && (
        <label className="setting-row link-page">
          {t('linkPage')}
          <Dropdown
            typeToPick
            ariaLabel={t('linkPage')}
            value={choice}
            options={[
              { value: '', label: '—' },
              ...pages.map((item) => ({ value: item.id, label: item.label })),
              // a page that is gone still shows as the choice, so the blank one can replace it
              ...(gone && !mixed ? [{ value: toPage, label: '?' }] : []),
            ]}
            onPick={(page) => {
              setDraft('')
              if (page) apply(pageLink(page))
              else if (toPage !== undefined) apply(undefined)
            }}
          />
        </label>
      )}
      <div className="link-actions">
        <button className="gs-btn" type="submit" disabled={!typed || (typed === link && !mixed)}>
          {t('linkSet')}
        </button>
        <button
          className="gs-btn"
          type="button"
          disabled={!link || gone}
          onClick={() => link && open(link)}
        >
          {t('linkOpen')}
        </button>
        <button
          className="gs-btn"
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
