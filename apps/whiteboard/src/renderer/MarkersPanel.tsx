import { useState } from 'react'
import { MARK, MARKER_GROUPS, labelsOf, type MarkerGroup } from '../shared/mind-markers'
import type { StringKey } from './i18n/strings-app'
import { useI18n } from './i18n/locale'
import { MarkerGlyph } from './markers'

const GROUP_NAME: Record<MarkerGroup, StringKey> = {
  priority: 'markerPriority',
  task: 'markerTask',
  flag: 'markerFlag',
  star: 'markerStar',
  people: 'markerPeople',
  smiley: 'markerSmiley',
  arrow: 'markerArrow',
  symbol: 'markerSymbol',
}

/**
 * The markers and labels of the selected topics: a press on a marker puts it on them, or takes
 * it off when they all carry it; the labels are typed in one line, apart by commas.
 */
export function MarkersPanel({
  marks,
  labels,
  mark,
  label,
  picture,
}: {
  // the markers every selected topic carries
  marks: ReadonlySet<string>
  // the labels of the first of them
  labels: readonly string[]
  mark: (name: string) => void
  label: (labels: string[]) => void
  // of one topic picked alone: whether it carries a picture, and how one is put in or taken out
  picture?: { has: boolean; choose: () => void; remove: () => void }
}) {
  const { t } = useI18n()
  const [typed, setTyped] = useState(labels.join(', '))
  const commit = () => {
    if (typed === labels.join(', ')) return
    const next = labelsOf(typed)
    label(next)
    setTyped(next.join(', '))
  }
  return (
    <>
      {MARKER_GROUPS.map(([group, names]) => (
        <div className="marker-row" key={group} role="group" aria-label={t(GROUP_NAME[group])}>
          {names.map((name, index) => (
            <button
              key={name}
              className="marker-pick"
              data-marker-pick={name}
              aria-label={`${t(GROUP_NAME[group])} ${index + 1}`}
              title={`${t(GROUP_NAME[group])} ${index + 1}`}
              aria-pressed={marks.has(name)}
              onClick={() => mark(name)}
            >
              <svg width={MARK} height={MARK} viewBox={`0 0 ${MARK} ${MARK}`} aria-hidden="true">
                <MarkerGlyph name={name} />
              </svg>
            </button>
          ))}
        </div>
      ))}
      <label className="marker-labels">
        {t('labelsField')}
        <input
          className="dlg-input"
          value={typed}
          placeholder={t('labelsHint')}
          onChange={(event) => setTyped(event.target.value)}
          onBlur={commit}
          onKeyDown={(event) => {
            if (event.key === 'Enter') commit()
            event.stopPropagation()
          }}
        />
      </label>
      {picture && (
        <div className="marker-labels marker-picture">
          {t('objImage')}
          <div className="marker-picture-actions">
            <button className="panel-row" data-topic-picture-choose="" onClick={picture.choose}>
              {t('addImage')}
            </button>
            {picture.has && (
              <button className="panel-row" data-topic-picture-remove="" onClick={picture.remove}>
                {t('linkRemove')}
              </button>
            )}
          </div>
        </div>
      )}
    </>
  )
}
