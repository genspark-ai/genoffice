/** Insert › Action Settings…: what a click on the object, or the pointer over it, does in the show */
import { useEffect, useId, useRef, useState } from 'react'
import { flushSync } from 'react-dom'
import { Dropdown, dialogTitle, fieldLabel } from '@genoffice/ui'
import type { RenderSlide } from '@genoffice/pptx-render'
import type {
  ActionFilePick,
  ActionInfo,
  ActionOp,
  ActionTargetOp,
  LinkTargetOp,
  ObjectActions,
} from '../../shared/ipc'
import { useI18n, type StringKey } from '../i18n/locale'
import { loadImages } from '../linked-show'
import { realTitle, slideLabel } from '../slide-label'
import { SlideThumb } from '../SlideThumb'
import type { CustomShow } from '../slideshow-utils'
import { fileLinkName } from '../show-object-actions'
import { transitionSoundLabel } from '../transition-sounds'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter, PickList } from './PickList'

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
  const [picked, setPicked] = useState(() => shows.findIndex((s) => s.id === initialId))
  const heading = dialogTitle(t('ribbonActionCustomShow'))
  const [showReturn, setShowReturn] = useState(initialReturn)
  const submit = (index: number) => {
    const show = shows[index]
    if (show) onPick(show.id, showReturn)
  }
  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins action-pick-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonActionLinkToCustomShow')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(() => submit(picked))}>
          <span className="dlg-label ins-above">{heading}</span>
          <PickList
            autoFocus
            label={heading}
            items={shows.map((s) => s.name)}
            picked={picked}
            onPick={setPicked}
            onSubmit={submit}
          />
          <div className="dlg-check-list">
            <label className="dlg-check">
              <input
                type="checkbox"
                checked={showReturn}
                onChange={(e) => setShowReturn(e.target.checked)}
              />
              {t('ribbonActionShowAndReturn')}
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!shows[picked]} onClick={() => submit(picked)}>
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
  previews,
  initial,
  onPick,
  onClose,
}: {
  titles: readonly string[]
  previews?: readonly RenderSlide[]
  /** counted from 1 */
  initial: number
  onPick: (slide: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [slide, setSlide] = useState(Math.min(Math.max(initial, 1), titles.length))
  const shown = previews?.[slide - 1]
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(() => new Map())
  useEffect(() => {
    if (!shown) return
    let stale = false
    void loadImages([shown]).then((loaded) => {
      if (!stale) setImages(loaded)
    })
    return () => {
      stale = true
    }
  }, [shown])
  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins action-pick-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonActionLinkToSlide')}</h2>
        <div className="dlg-body">
          <span className="dlg-label ins-above">{fieldLabel(t('ribbonActionSlideTitle'))}</span>
          <div className="action-slide-row">
            <PickList
              autoFocus
              label={fieldLabel(t('ribbonActionSlideTitle'))}
              items={titles.map((title, i) => slideLabel(t, i, realTitle(title)))}
              picked={slide - 1}
              onPick={(i) => setSlide(i + 1)}
              onSubmit={(i) => onPick(i + 1)}
            />
            {shown && (
              <div className="action-slide-preview" aria-hidden="true">
                <div>
                  <SlideThumb
                    slide={shown}
                    images={images}
                    width={Math.min(238, (198 * shown.widthPx) / shown.heightPx)}
                  />
                </div>
              </div>
            )}
          </div>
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
  slideTitles = [],
  currentSlide,
  customShows,
  onApply,
  onClose,
}: {
  initial: ObjectActions
  slideCount: number
  /** '' for a slide without a title */
  slideTitles?: readonly string[]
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
  const radios = useId()
  // a tab is at least as large as the one before it, so the dialog does not shrink under the pointer
  const panel = useRef<HTMLDivElement>(null)
  const [panelSize, setPanelSize] = useState<{ minWidth: number; minHeight: number }>()
  const pickTab = (next: Event) => {
    const el = panel.current
    if (el) setPanelSize({ minWidth: el.offsetWidth, minHeight: el.offsetHeight })
    setTab(next)
  }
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

  // the address of a side is judged once it was typed in, or OK pressed
  const [askedUrl, setAskedUrl] = useState({ click: false, hover: false })
  const urlField = useRef<HTMLInputElement>(null)
  const addressMissing = askedUrl[tab] && urlMissing(side)
  const errorId = useId()
  const apply = () => {
    const missing = [tab, 'click' as const, 'hover' as const].find((key) => urlMissing(sides[key]))
    if (missing) {
      // it can be on the other tab: OK leads to it
      flushSync(() => {
        setAskedUrl((asked) => ({ ...asked, [missing]: true }))
        if (missing !== tab) pickTab(missing)
      })
      urlField.current?.focus()
      return
    }
    const click = sideOp(sides.click, start.click)
    const hover = sideOp(sides.hover, start.hover)
    onApply({
      ...(click !== undefined ? { click } : {}),
      ...(hover !== undefined ? { hover } : {}),
    })
  }

  const linkedShow = shows.find((s) => s.id === side.showId)
  const radio = (mode: ActionSideState['mode'], label: string, onPick: () => void) => (
    <label className="dlg-check">
      <input type="radio" name={radios} checked={side.mode === mode} onChange={onPick} />
      {label}
    </label>
  )
  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins action-settings-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonActionSettings')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(['click', 'hover'] as const).map((key) => (
            <button
              key={key}
              type="button"
              role="tab"
              aria-selected={tab === key}
              className={tab === key ? 'active' : undefined}
              onClick={() => pickTab(key)}
            >
              {t(key === 'click' ? 'ribbonActionMouseClick' : 'ribbonActionMouseOver')}
            </button>
          ))}
        </div>
        <div className="dlg-body" role="tabpanel" onKeyDown={onEnter(apply)}>
          <div className="dlg-panel" ref={panel} style={panelSize}>
            <section className="dlg-group">
              <h3>{t(tab === 'click' ? 'ribbonActionOnClick' : 'ribbonActionOnOver')}</h3>
              <div className="dlg-check-list">
                {radio('none', t('ribbonNone'), () => patch({ mode: 'none' }))}
                {radio('link', fieldLabel(t('ribbonActionHyperlinkTo')), () =>
                  patch({ mode: 'link' }),
                )}
                <div className="ins-under">
                  <div className="dlg-field">
                    <Dropdown
                      value={side.choice}
                      ariaLabel={fieldLabel(t('ribbonActionHyperlinkTo'))}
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
                  </div>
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
                          {slideLabel(t, side.pres.slide - 1, realTitle(side.pres.title))}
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
                    <div className="dlg-field">
                      <Dropdown
                        value={String(side.slideIndex)}
                        ariaLabel={t('ribbonDlgGoTo')}
                        options={Array.from({ length: slideCount }, (_, i) => ({
                          value: String(i),
                          label:
                            slideLabel(t, i, slideTitles[i]) +
                            (i === currentSlide ? t('ribbonCurrentSlideSuffix') : ''),
                        }))}
                        onPick={(value) => patch({ slideIndex: Number(value) })}
                      />
                    </div>
                  )}
                  {side.mode === 'link' && side.choice === 'url' && (
                    <>
                      <input
                        ref={urlField}
                        type="text"
                        className="dlg-input"
                        value={side.url}
                        aria-label={t('ribbonDlgAddress')}
                        aria-invalid={addressMissing}
                        aria-describedby={addressMissing ? errorId : undefined}
                        placeholder="https://example.com"
                        onChange={(e) => {
                          patch({ url: e.target.value })
                          setAskedUrl((asked) => ({ ...asked, [tab]: true }))
                        }}
                      />
                      <FieldError
                        id={errorId}
                        error={addressMissing ? t('ribbonFieldAddress') : null}
                        place="end"
                        along
                      />
                    </>
                  )}
                </div>
                {start[tab].mode === 'other' &&
                  radio('other', t('ribbonActionKeepOther'), () => patch({ ...start[tab] }))}
              </div>
            </section>
            <section className="dlg-group">
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={!!side.sound}
                    disabled={side.mode === 'other'}
                    onChange={(e) => (e.target.checked ? void pickSound() : patch({ sound: null }))}
                  />
                  {fieldLabel(t('ribbonActionPlaySound'))}
                </label>
                <div className="ins-under">
                  <div className="dlg-field">
                    <Dropdown
                      value={side.sound ? 'current' : 'none'}
                      ariaLabel={fieldLabel(t('ribbonActionPlaySound'))}
                      disabled={!side.sound || side.mode === 'other'}
                      options={[
                        { value: 'none', label: t('ribbonTransSoundNone') },
                        ...(side.sound
                          ? [
                              {
                                value: 'current' as const,
                                label: transitionSoundLabel(side.sound.name),
                              },
                            ]
                          : []),
                        { value: 'file', label: t('ribbonActionOtherSound') },
                      ]}
                      onPick={(value) => {
                        if (value === 'none') patch({ sound: null })
                        else if (value === 'file') void pickSound()
                      }}
                    />
                  </div>
                </div>
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={side.highlight}
                    disabled={side.mode === 'other'}
                    onChange={(e) => patch({ highlight: e.target.checked })}
                  />
                  {t(tab === 'click' ? 'ribbonActionHighlightClick' : 'ribbonActionHighlightOver')}
                </label>
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={addressMissing} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
      {pickingSlide && (
        <LinkToSlideDialog
          titles={pickingSlide.slides ?? []}
          previews={pickingSlide.previews}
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
      )}
      {pickingShow && (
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
      )}
    </div>
  )
}
