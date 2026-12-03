/** Insert › Action Settings…: what a click on the object, or the pointer over it, does in the show */
import { useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import type {
  ActionFilePick,
  ActionInfo,
  ActionOp,
  ActionTargetOp,
  LinkTargetOp,
  ObjectActions,
} from '../../shared/ipc'
import { useI18n, type StringKey } from '../i18n/locale'
import type { CustomShow } from '../slideshow-utils'
import { fileLinkName } from '../show-object-actions'
import { transitionSoundLabel } from '../transition-sounds'
import { useModalDialog } from './modal-dialog'

type Event = 'click' | 'hover'
type NamedAction = Extract<LinkTargetOp, { kind: 'action' }>['action']
type LinkChoice = NamedAction | 'customshow' | 'slide' | 'url' | 'presentation' | 'file'

/** PowerPoint's Hyperlink to list, in its order (the targets this app follows) */
const LINK_CHOICES: ReadonlyArray<readonly [LinkChoice, StringKey]> = [
  ['nextslide', 'panePresenterNextSlide'],
  ['previousslide', 'ribbonActionPreviousSlide'],
  ['firstslide', 'ribbonActionFirstSlide'],
  ['lastslide', 'ribbonActionLastSlide'],
  ['lastslideviewed', 'ribbonActionLastViewed'],
  ['endshow', 'panePresenterEndShow'],
  ['customshow', 'ribbonActionCustomShow'],
  ['slide', 'ribbonActionSlide'],
  ['url', 'ribbonActionUrl'],
  ['presentation', 'ribbonActionOtherPresentation'],
  ['file', 'ribbonActionOtherFile'],
]

export interface ActionSideState {
  /** `other`: an action the file has that this dialog cannot express; it is left as it is */
  mode: 'none' | 'link' | 'other'
  choice: LinkChoice
  slideIndex: number
  url: string
  /** the custom show linked to, by the id the file gives it; it may no longer be in the deck */
  showId: number | null
  showReturn: boolean
  /** the file linked to, as the deck names it (a file: URL or a path beside the deck) */
  file: string | null
  /** the presentation linked to, with the slide it opens at (from 1) and that slide's title */
  pres: { target: string; slide?: number; title?: string; slideId?: number } | null
  /** null plays none; without `wavBase64` it is the sound the action already has */
  sound: { name: string; wavBase64?: string } | null
  highlight: boolean
}

export function sideState(info: ActionInfo | undefined, nextSlide: number): ActionSideState {
  const link = info?.link ?? null
  return {
    mode: link ? 'link' : info?.other ? 'other' : 'none',
    choice: link ? (link.kind === 'action' ? link.action : link.kind) : 'nextslide',
    slideIndex: link?.kind === 'slide' ? link.slideIndex : nextSlide,
    url: link?.kind === 'url' ? link.url : 'https://',
    showId: link?.kind === 'customshow' ? link.id : null,
    showReturn: link?.kind === 'customshow' && !!link.return,
    file: link?.kind === 'file' ? link.target : null,
    pres:
      link?.kind === 'presentation'
        ? {
            target: link.target,
            ...(link.slide ? { slide: link.slide } : {}),
            ...(link.title ? { title: link.title } : {}),
            ...(link.slideId ? { slideId: link.slideId } : {}),
          }
        : null,
    sound: info?.sound ? { name: info.sound.name } : null,
    highlight: !!info?.highlight,
  }
}

/** What to write for one side: undefined leaves it alone, null removes it. */
export function sideOp(
  state: ActionSideState,
  initial: ActionSideState,
): ActionOp | null | undefined {
  if (JSON.stringify(state) === JSON.stringify(initial)) return undefined
  if (state.mode === 'other') return undefined
  let link: ActionTargetOp | null = null
  if (state.mode === 'link') {
    if (state.choice === 'customshow') {
      if (state.showId == null) return undefined
      link = {
        kind: 'customshow',
        id: state.showId,
        ...(state.showReturn ? { return: true } : {}),
      }
    } else if (state.choice === 'file') {
      if (!state.file) return undefined
      link = { kind: 'file', target: state.file }
    } else if (state.choice === 'presentation') {
      if (!state.pres) return undefined
      link = { kind: 'presentation', ...state.pres }
    } else if (state.choice === 'slide') link = { kind: 'slide', slideIndex: state.slideIndex }
    else if (state.choice === 'url') link = { kind: 'url', url: state.url.trim() }
    else link = { kind: 'action', action: state.choice }
  }
  if (!link && !state.sound && !state.highlight) return null
  const { sound } = state
  return {
    link,
    ...(sound
      ? { sound: sound.wavBase64 ? { name: sound.name, wavBase64: sound.wavBase64 } : 'keep' }
      : {}),
    ...(state.highlight ? { highlight: true } : {}),
  }
}

const urlMissing = (state: ActionSideState): boolean =>
  state.mode === 'link' &&
  state.choice === 'url' &&
  (!state.url.trim() || state.url.trim() === 'https://')

/** The shows the file lists: one made in the Custom Shows dialog has no number until that dialog closes. */
export function linkableShows(shows: readonly CustomShow[]): Array<{ id: number; name: string }> {
  return shows.filter((s) => /^\d+$/.test(s.id)).map((s) => ({ id: Number(s.id), name: s.name }))
}

function LinkToCustomShowDialog({
  shows,
  initialId,
  initialReturn,
  onPick,
  onClose,
}: {
  shows: ReadonlyArray<{ id: number; name: string }>
  initialId: number | null
  initialReturn: boolean
  onPick: (id: number, showReturn: boolean) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [id, setId] = useState(
    () => shows.find((s) => s.id === initialId)?.id ?? shows[0]?.id ?? null,
  )
  const [showReturn, setShowReturn] = useState(initialReturn)
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal action-show-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonActionLinkToCustomShow')}</h2>
        <div className="csd-list action-show-list" role="listbox" aria-label={t('paneCsdTitle')}>
          {shows.map((s) => (
            <button
              key={s.id}
              role="option"
              aria-selected={s.id === id}
              className={`csd-item${s.id === id ? ' active' : ''}`}
              onClick={() => setId(s.id)}
              onDoubleClick={() => onPick(s.id, showReturn)}
            >
              {s.name}
            </button>
          ))}
        </div>
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={showReturn}
            onChange={(e) => setShowReturn(e.target.checked)}
          />
          {t('ribbonActionShowAndReturn')}
        </label>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            disabled={id == null}
            onClick={() => id != null && onPick(id, showReturn)}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** Hyperlink to Slide: which slide of the other presentation the link opens at */
function LinkToSlideDialog({
  titles,
  initial,
  onPick,
  onClose,
}: {
  titles: readonly string[]
  /** counted from 1 */
  initial: number
  onPick: (slide: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [slide, setSlide] = useState(Math.min(Math.max(initial, 1), titles.length))
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal action-show-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonActionLinkToSlide')}</h2>
        <div className="action-slide-label">{t('ribbonActionSlideTitle')}</div>
        <div
          className="csd-list action-show-list"
          role="listbox"
          aria-label={t('ribbonActionSlideTitle')}
        >
          {titles.map((title, i) => (
            <button
              key={i}
              role="option"
              aria-selected={i + 1 === slide}
              className={`csd-item${i + 1 === slide ? ' active' : ''}`}
              onClick={() => setSlide(i + 1)}
              onDoubleClick={() => onPick(i + 1)}
            >
              {`${i + 1}. ${title}`}
            </button>
          ))}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={() => onPick(slide)}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

export function ActionSettingsDialog({
  initial,
  slideCount,
  currentSlide,
  customShows,
  onApply,
  onClose,
}: {
  initial: ObjectActions
  slideCount: number
  currentSlide: number
  customShows: readonly CustomShow[]
  onApply: (op: { click?: ActionOp | null; hover?: ActionOp | null }) => void
  onClose: () => void
}) {
  const [pickingShow, setPickingShow] = useState(false)
  const [pickingSlide, setPickingSlide] = useState<ActionFilePick | null>(null)
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const shows = linkableShows(customShows)
  const nextSlide = (currentSlide + 1) % Math.max(slideCount, 1)
  const [start] = useState(() => ({
    click: sideState(initial.click, nextSlide),
    hover: sideState(initial.hover, nextSlide),
  }))
  const [sides, setSides] = useState(start)
  const [tab, setTab] = useState<Event>('click')
  const side = sides[tab]
  const patch = (next: Partial<ActionSideState>) =>
    setSides((all) => ({ ...all, [tab]: { ...all[tab], ...next } }))

  const pickSound = async () => {
    const picked = await window.slidesApi.pickSoundFile(t('ribbonActionOtherSound'))
    if (picked) patch({ sound: picked })
  }

  const pickFile = async (kind: 'file' | 'presentation') => {
    const picked = await window.slidesApi.pickActionFile(kind, {
      title: t(kind === 'file' ? 'ribbonActionLinkToFile' : 'ribbonActionLinkToPresentation'),
      filter: t('ribbonActionPresentations'),
    })
    if (!picked) return
    if (kind === 'file') patch({ choice: 'file', file: picked.target })
    else if (picked.slides?.length) setPickingSlide(picked)
    else patch({ choice: 'presentation', pres: { target: picked.target } })
  }

  const invalid = urlMissing(sides.click) || urlMissing(sides.hover)
  const apply = () => {
    if (invalid) return
    const click = sideOp(sides.click, start.click)
    const hover = sideOp(sides.hover, start.hover)
    onApply({
      ...(click !== undefined ? { click } : {}),
      ...(hover !== undefined ? { hover } : {}),
    })
  }

  const linkedShow = shows.find((s) => s.id === side.showId)
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div
        className="modal action-settings-dlg"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>{t('ribbonActionSettings')}</h2>
        <div className="dlg-tabs" role="tablist">
          <button role="tab" aria-selected={tab === 'click'} onClick={() => setTab('click')}>
            {t('ribbonActionMouseClick')}
          </button>
          <button role="tab" aria-selected={tab === 'hover'} onClick={() => setTab('hover')}>
            {t('ribbonActionMouseOver')}
          </button>
        </div>
        <label className="dlg-radio">
          <input
            type="radio"
            checked={side.mode === 'none'}
            onChange={() => patch({ mode: 'none' })}
          />
          {t('ribbonNone')}
        </label>
        <label className="dlg-radio">
          <input
            type="radio"
            checked={side.mode === 'link'}
            onChange={() => patch({ mode: 'link' })}
          />
          {t('ribbonActionHyperlinkTo')}
        </label>
        <div className="dlg-indent">
          <Dropdown
            value={side.choice}
            ariaLabel={t('ribbonActionHyperlinkTo')}
            disabled={side.mode !== 'link'}
            options={LINK_CHOICES.map(([value, key]) => ({
              value,
              label: t(key),
              disabled: value === 'customshow' && shows.length === 0,
            }))}
            onPick={(value) => {
              if (value === 'customshow') setPickingShow(true)
              else if (value === 'file' || value === 'presentation') void pickFile(value)
              else patch({ choice: value as LinkChoice })
            }}
          />
          {side.mode === 'link' && side.choice === 'file' && side.file && (
            <div className="action-show-row">
              <span className="action-show-name" title={side.file}>
                {fileLinkName(side.file)}
              </span>
            </div>
          )}
          {side.mode === 'link' && side.choice === 'presentation' && side.pres && (
            <div className="action-show-row">
              <span className="action-show-name" title={side.pres.target}>
                {fileLinkName(side.pres.target)}
              </span>
              {side.pres.slide != null && (
                <span className="action-show-return">
                  {t('ribbonSlideN', { n: side.pres.slide })}
                  {side.pres.title ? `: ${side.pres.title}` : ''}
                </span>
              )}
            </div>
          )}
          {side.mode === 'link' && side.choice === 'customshow' && (
            <div className="action-show-row">
              <span className="action-show-name">
                {linkedShow?.name ?? t('ribbonActionShowMissing')}
              </span>
              {side.showReturn && (
                <span className="action-show-return">{t('ribbonActionShowAndReturn')}</span>
              )}
            </div>
          )}
          {side.mode === 'link' && side.choice === 'slide' && (
            <Dropdown
              value={String(side.slideIndex)}
              ariaLabel={t('ribbonDlgGoTo')}
              options={Array.from({ length: slideCount }, (_, i) => ({
                value: String(i),
                label:
                  t('ribbonSlideN', { n: i + 1 }) +
                  (i === currentSlide ? t('ribbonCurrentSlideSuffix') : ''),
              }))}
              onPick={(value) => patch({ slideIndex: Number(value) })}
            />
          )}
          {side.mode === 'link' && side.choice === 'url' && (
            <input
              type="text"
              value={side.url}
              aria-label={t('ribbonDlgAddress')}
              aria-invalid={urlMissing(side)}
              placeholder="https://example.com"
              onChange={(e) => patch({ url: e.target.value })}
              onKeyDown={(e) => e.key === 'Enter' && apply()}
            />
          )}
        </div>
        {start[tab].mode === 'other' && (
          <label className="dlg-radio">
            <input
              type="radio"
              checked={side.mode === 'other'}
              onChange={() => patch({ ...start[tab] })}
            />
            {t('ribbonActionKeepOther')}
          </label>
        )}
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={!!side.sound}
            disabled={side.mode === 'other'}
            onChange={(e) => (e.target.checked ? void pickSound() : patch({ sound: null }))}
          />
          {t('ribbonActionPlaySound')}
        </label>
        {side.sound && (
          <div className="dlg-indent action-sound-row">
            <span className="action-sound-name">{transitionSoundLabel(side.sound.name)}</span>
            <button disabled={side.mode === 'other'} onClick={() => void pickSound()}>
              {t('ribbonActionOtherSound')}
            </button>
          </div>
        )}
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={side.highlight}
            disabled={side.mode === 'other'}
            onChange={(e) => patch({ highlight: e.target.checked })}
          />
          {t(tab === 'click' ? 'ribbonActionHighlightClick' : 'ribbonActionHighlightOver')}
        </label>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={invalid} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
      {pickingSlide && (
        <div onClick={(e) => e.stopPropagation()}>
          <LinkToSlideDialog
            titles={pickingSlide.slides ?? []}
            initial={side.pres?.target === pickingSlide.target ? (side.pres.slide ?? 1) : 1}
            onPick={(slide) => {
              const title = pickingSlide.slides?.[slide - 1]
              const slideId = pickingSlide.slideIds?.[slide - 1]
              setPickingSlide(null)
              patch({
                choice: 'presentation',
                pres: {
                  target: pickingSlide.target,
                  slide,
                  ...(title ? { title } : {}),
                  ...(slideId ? { slideId } : {}),
                },
              })
            }}
            onClose={() => setPickingSlide(null)}
          />
        </div>
      )}
      {pickingShow && (
        <div onClick={(e) => e.stopPropagation()}>
          <LinkToCustomShowDialog
            shows={shows}
            initialId={side.choice === 'customshow' ? side.showId : null}
            initialReturn={side.choice === 'customshow' && side.showReturn}
            onPick={(showId, showReturn) => {
              setPickingShow(false)
              patch({ choice: 'customshow', showId, showReturn })
            }}
            onClose={() => setPickingShow(false)}
          />
        </div>
      )}
    </div>
  )
}
