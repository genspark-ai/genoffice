/**
 * Right-click menu of the slide show window, in PowerPoint's item order. Pure so the disabled
 * states can be unit-tested without mounting the show.
 */
import type { CtxItem } from './components/ContextMenu'
import type { TFunc } from './i18n/locale'
import { SHOW_LASER_COLORS, SHOW_PEN_COLORS } from './show-ink'
import type { ShowPointer, ShowScreen } from './show-keys'

export interface ShowMenuState {
  /** Current play-order position + total length */
  pos: number
  count: number
  /** Whether the "end of show" screen is up */
  ended: boolean
  /** Whether the show still has an in-page animation step on the current slide */
  pending: boolean
  hasLastViewed: boolean
  screen: ShowScreen
  pointer: ShowPointer
  /** ink on the slide on screen */
  hasInk: boolean
  /** the colour of the drawing tool in hand (the pen's while neither is) */
  penColor: string
  laserColor: string
  /** the slides of the show in play order, by number and title */
  titles: readonly string[]
  customShows: ReadonlyArray<{ id: string; name: string }>
  /** a recording: PowerPoint shows Black Screen and White Screen off */
  screenOff?: boolean
  /**
   * The audience window of Presenter View: Swap Displays and Use Slide Show come
   * after Pointer Options. `useSlideShow` false leaves that row disabled.
   */
  presenterView?: { useSlideShow: boolean }
}

export interface ShowMenuActions {
  next: () => void
  prev: () => void
  lastViewed: () => void
  /** By Title: a play-order position */
  goTo: (pos: number) => void
  playCustomShow: (id: string) => void
  setScreen: (screen: Exclude<ShowScreen, 'none'>) => void
  setPointer: (pointer: ShowPointer) => void
  /** null = Reset */
  setPenColor: (color: string | null) => void
  setLaserColor: (color: string | null) => void
  eraseInk: () => void
  end: () => void
  /** the audience window of Presenter View only */
  swapDisplays?: () => void
  useSlideShow?: () => void
  /** the full-screen show only; absent in a show that cannot hand over (rehearsal, recording) */
  usePresenterView?: () => void
}

const POINTER_LABELS = {
  arrow: 'ribbonTdAutomatic',
  hidden: 'paneShowMenuPointerHidden',
  visible: 'paneShowMenuPointerVisible',
  pen: 'paneShowMenuPointerPen',
  laser: 'paneShowMenuPointerLaser',
  highlighter: 'paneShowMenuPointerHighlighter',
  eraser: 'paneShowMenuPointerEraser',
} as const

/** PowerPoint's show menu: the rows this app has a feature behind, and the ones PowerPoint itself shows off. */
export function buildShowMenu(
  t: TFunc,
  s: ShowMenuState,
  a: ShowMenuActions,
): Array<CtxItem | null> {
  const pointer = (p: keyof typeof POINTER_LABELS, disabled = false): CtxItem => ({
    label: t(POINTER_LABELS[p]),
    checked: s.pointer === p,
    disabled,
    onClick: () => a.setPointer(p),
  })
  const colours = (
    list: typeof SHOW_PEN_COLORS,
    current: string,
    set: (color: string | null) => void,
  ): Array<CtxItem | null> => [
    ...list.map((c) => ({
      label: t(c.label),
      checked: current === c.color,
      onClick: () => set(c.color),
    })),
    null,
    { label: t('ribbonReset'), onClick: () => set(null) },
  ]
  const erasePen: CtxItem = {
    label: t('paneShowMenuErasePen'),
    hint: 'E',
    disabled: !s.hasInk,
    onClick: a.eraseInk,
  }
  return [
    {
      label: t('paneShowMenuNext'),
      disabled: s.ended || (s.pos >= s.count - 1 && !s.pending),
      onClick: a.next,
    },
    { label: t('paneShowMenuPrev'), disabled: !s.ended && s.pos <= 0, onClick: a.prev },
    { label: t('paneShowMenuLastViewed'), disabled: !s.hasLastViewed, onClick: a.lastViewed },
    null,
    {
      label: t('paneShowMenuByTitle'),
      sub: s.titles.map((title, pos) => ({
        label: title,
        checked: !s.ended && pos === s.pos,
        onClick: () => a.goTo(pos),
      })),
    },
    {
      label: t('paneShowMenuCustomShow'),
      disabled: s.customShows.length === 0,
      sub: s.customShows.map((show) => ({
        label: show.name,
        onClick: () => a.playCustomShow(show.id),
      })),
    },
    null,
    {
      label: t('paneShowMenuScreen'),
      sub: [
        {
          label: t('paneShowMenuBlack'),
          hint: 'B',
          checked: s.screen === 'black',
          disabled: s.screenOff,
          onClick: () => a.setScreen('black'),
        },
        {
          label: t('paneShowMenuWhite'),
          hint: 'W',
          checked: s.screen === 'white',
          disabled: s.screenOff,
          onClick: () => a.setScreen('white'),
        },
        erasePen,
      ],
    },
    {
      label: t('paneShowMenuPointer'),
      sub: [
        pointer('arrow'),
        pointer('hidden'),
        pointer('visible'),
        pointer('pen'),
        pointer('laser'),
        null,
        pointer('highlighter'),
        pointer('eraser', !s.hasInk),
        erasePen,
        null,
        {
          label: t('paneShowMenuPenColor'),
          sub: colours(SHOW_PEN_COLORS, s.penColor, a.setPenColor),
        },
        null,
        {
          label: t('paneShowMenuLaserColor'),
          sub: colours(SHOW_LASER_COLORS, s.laserColor, a.setLaserColor),
        },
      ],
    },
    ...(s.presenterView
      ? [
          { label: t('panePresenterSwap'), onClick: () => a.swapDisplays?.() },
          {
            label: t('panePresenterUseShow'),
            disabled: !s.presenterView.useSlideShow,
            onClick: () => a.useSlideShow?.(),
          },
        ]
      : a.usePresenterView
        ? [{ label: t('paneShowMenuUsePresenter'), onClick: a.usePresenterView }]
        : []),
    null,
    // PowerPoint keeps both rows off outside a shared presentation, which this app never has
    { label: t('paneShowMenuKeepUpdated'), disabled: true },
    { label: t('paneShowMenuUpdateSlides'), disabled: true },
    null,
    { label: t('paneShowMenuEnd'), onClick: a.end },
  ]
}
