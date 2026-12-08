import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { ContextMenu } from '../src/renderer/components/ContextMenu'
import { t } from '../src/renderer/i18n/locale'
import { buildShowMenu, type ShowMenuState } from '../src/renderer/show-menu'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const actions = {
  next: vi.fn(),
  prev: vi.fn(),
  lastViewed: vi.fn(),
  goTo: vi.fn(),
  playCustomShow: vi.fn(),
  setScreen: vi.fn(),
  setPointer: vi.fn(),
  setPenColor: vi.fn(),
  setLaserColor: vi.fn(),
  eraseInk: vi.fn(),
  end: vi.fn(),
}

const base: ShowMenuState = {
  pos: 1,
  count: 3,
  ended: false,
  pending: false,
  hasLastViewed: true,
  screen: 'none',
  pointer: 'arrow',
  hasInk: false,
  penColor: '#ff0000',
  laserColor: '#ff0000',
  titles: ['1 Intro', '2 Slide 2', '3 End'],
  customShows: [],
}

const find = (s: Partial<ShowMenuState>, key: Parameters<typeof t>[0]) =>
  buildShowMenu(t, { ...base, ...s }, actions).find((i) => i?.label === t(key))

describe('slide show context menu items', () => {
  it('lists PowerPoint items in order', () => {
    const labels = buildShowMenu(t, base, actions).map((i) => (i ? i.label : '-'))
    expect(labels).toEqual([
      t('paneShowMenuNext'),
      t('paneShowMenuPrev'),
      t('paneShowMenuLastViewed'),
      '-',
      t('paneShowMenuByTitle'),
      t('paneShowMenuCustomShow'),
      '-',
      t('paneShowMenuScreen'),
      t('paneShowMenuPointer'),
      '-',
      t('paneShowMenuKeepUpdated'),
      t('paneShowMenuUpdateSlides'),
      '-',
      t('paneShowMenuEnd'),
    ])
  })

  it('a recording shows Black Screen and White Screen off; Erase Pen still follows the ink', () => {
    const screen = (s: Partial<ShowMenuState>) =>
      find(s, 'paneShowMenuScreen')!.sub!.map((i) => [i!.label, !!i!.disabled])
    expect(screen({ screenOff: true, hasInk: true })).toEqual([
      [t('paneShowMenuBlack'), true],
      [t('paneShowMenuWhite'), true],
      [t('paneShowMenuErasePen'), false],
    ])
    expect(screen({})).toEqual([
      [t('paneShowMenuBlack'), false],
      [t('paneShowMenuWhite'), false],
      [t('paneShowMenuErasePen'), true],
    ])
  })

  it('Keep Slides Updated and Update Slides are shown off, as PowerPoint shows them', () => {
    expect(find({}, 'paneShowMenuKeepUpdated')?.disabled).toBe(true)
    expect(find({}, 'paneShowMenuUpdateSlides')?.disabled).toBe(true)
  })

  it('the full-screen show has Use Presenter View where the audience window has its two rows', () => {
    const usePresenterView = vi.fn()
    const items = buildShowMenu(t, base, { ...actions, usePresenterView })
    const labels = items.map((i) => (i ? i.label : '-'))
    const at = labels.indexOf(t('paneShowMenuUsePresenter'))
    expect(labels.slice(at - 1, at + 2)).toEqual([
      t('paneShowMenuPointer'),
      t('paneShowMenuUsePresenter'),
      '-',
    ])
    items[at]!.onClick!()
    expect(usePresenterView).toHaveBeenCalledTimes(1)
  })

  // PowerPoint's menu on the audience window of Presenter View, less Start Subtitles
  it('the audience window of Presenter View adds Swap Displays and Use Slide Show after Pointer Options', () => {
    const swapDisplays = vi.fn()
    const useSlideShow = vi.fn()
    const menu = (ok: boolean) =>
      buildShowMenu(
        t,
        { ...base, presenterView: { useSlideShow: ok } },
        { ...actions, swapDisplays, useSlideShow },
      )
    expect(menu(true).map((i) => (i ? i.label : '-'))).toEqual([
      t('paneShowMenuNext'),
      t('paneShowMenuPrev'),
      t('paneShowMenuLastViewed'),
      '-',
      t('paneShowMenuByTitle'),
      t('paneShowMenuCustomShow'),
      '-',
      t('paneShowMenuScreen'),
      t('paneShowMenuPointer'),
      t('panePresenterSwap'),
      t('panePresenterUseShow'),
      '-',
      t('paneShowMenuKeepUpdated'),
      t('paneShowMenuUpdateSlides'),
      '-',
      t('paneShowMenuEnd'),
    ])
    const row = (ok: boolean, key: Parameters<typeof t>[0]) =>
      menu(ok).find((i) => i?.label === t(key))!
    row(true, 'panePresenterSwap').onClick!()
    expect(swapDisplays).toHaveBeenCalledTimes(1)
    row(true, 'panePresenterUseShow').onClick!()
    expect(useSlideShow).toHaveBeenCalledTimes(1)
    expect(row(false, 'panePresenterUseShow').disabled).toBe(true)
    // Pointer Options is the show's own: Hidden, Visible and Laser Color are there too
    const sub = (row(true, 'paneShowMenuPointer').sub ?? []).map((i) => (i ? i.label : '-'))
    expect(sub).toEqual(
      (find({}, 'paneShowMenuPointer')!.sub ?? []).map((i) => (i ? i.label : '-')),
    )
    expect(sub).toContain(t('paneShowMenuPointerHidden'))
    expect(sub).toContain(t('paneShowMenuPointerVisible'))
    expect(sub).toContain(t('paneShowMenuLaserColor'))
  })

  it('disables Previous on the first slide and Next on the last', () => {
    expect(find({ pos: 0 }, 'paneShowMenuPrev')?.disabled).toBe(true)
    expect(find({ pos: 1 }, 'paneShowMenuPrev')?.disabled).toBe(false)
    expect(find({ pos: 2 }, 'paneShowMenuNext')?.disabled).toBe(true)
    expect(find({ pos: 1 }, 'paneShowMenuNext')?.disabled).toBe(false)
  })

  it('keeps Next enabled on the last slide while animation steps remain', () => {
    expect(find({ pos: 2, pending: true }, 'paneShowMenuNext')?.disabled).toBe(false)
  })

  it('on the end screen only Previous leads back', () => {
    expect(find({ pos: 2, ended: true }, 'paneShowMenuNext')?.disabled).toBe(true)
    expect(find({ pos: 2, ended: true }, 'paneShowMenuPrev')?.disabled).toBe(false)
  })

  it('disables Last Viewed until a slide was left behind', () => {
    expect(find({ hasLastViewed: false }, 'paneShowMenuLastViewed')?.disabled).toBe(true)
  })

  it('checks the active screen in the Screen flyout', () => {
    const sub = find({ screen: 'white' }, 'paneShowMenuScreen')?.sub ?? []
    expect(sub.map((i) => !!i?.checked)).toEqual([false, true, false])
    sub[1]?.onClick?.()
    expect(actions.setScreen).toHaveBeenCalledWith('white')
  })

  it('Erase Pen is available only with ink on the slide', () => {
    const erase = (hasInk: boolean) =>
      find({ hasInk }, 'paneShowMenuScreen')?.sub?.find(
        (i) => i?.label === t('paneShowMenuErasePen'),
      )
    expect(erase(false)?.disabled).toBe(true)
    expect(erase(true)?.disabled).toBe(false)
    erase(true)?.onClick?.()
    expect(actions.eraseInk).toHaveBeenCalled()
  })

  it('Pointer Options checks the pointer in use', () => {
    const sub = find({ pointer: 'pen' }, 'paneShowMenuPointer')?.sub ?? []
    expect(sub.filter((i) => i?.checked).map((i) => i!.label)).toEqual([
      t('paneShowMenuPointerPen'),
    ])
    sub[1]?.onClick?.()
    expect(actions.setPointer).toHaveBeenCalledWith('hidden')
  })
})

describe('slide show context menu rendering', () => {
  const roots: Array<{ root: Root; container: HTMLElement }> = []
  afterEach(() => {
    for (const { root, container } of roots.splice(0)) {
      act(() => root.unmount())
      container.remove()
    }
  })

  function mount(s: Partial<ShowMenuState>) {
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    const items = buildShowMenu(t, { ...base, ...s }, actions)
    act(() => root.render(createElement(ContextMenu, { x: 0, y: 0, items, onClose: () => {} })))
    roots.push({ root, container })
    return container
  }

  const button = (c: HTMLElement, label: string) =>
    Array.from(c.querySelectorAll<HTMLButtonElement>('.ctx-item')).find(
      (b) => b.textContent === label,
    )

  it('renders disabled buttons for the first slide', () => {
    const c = mount({ pos: 0, hasLastViewed: false })
    expect(button(c, t('paneShowMenuPrev'))?.disabled).toBe(true)
    expect(button(c, t('paneShowMenuLastViewed'))?.disabled).toBe(true)
    expect(button(c, t('paneShowMenuNext'))?.disabled).toBe(false)
    expect(button(c, t('paneShowMenuEnd'))?.disabled).toBe(false)
  })

  it('opens the Screen flyout on hover', () => {
    const c = mount({})
    expect(c.querySelector('.ctx-submenu')).toBeNull()
    const host = c.querySelector('.ctx-sub-host') as HTMLElement
    act(() => {
      host.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }))
    })
    const sub = c.querySelector('.ctx-submenu') as HTMLElement
    expect(sub).not.toBeNull()
    expect(sub.querySelectorAll('.ctx-item')).toHaveLength(3)
  })

  // PowerPoint's own menu, read in a windowed show
  it("Pointer Options has PowerPoint's rows in its order, with Pen Color and Laser Color inside", () => {
    const rows = find({ pointer: 'highlighter', hasInk: true }, 'paneShowMenuPointer')!.sub!
    expect(rows.map((r) => (r ? r.label : '-'))).toEqual([
      t('ribbonTdAutomatic'),
      t('paneShowMenuPointerHidden'),
      t('paneShowMenuPointerVisible'),
      t('paneShowMenuPointerPen'),
      t('paneShowMenuPointerLaser'),
      '-',
      t('paneShowMenuPointerHighlighter'),
      t('paneShowMenuPointerEraser'),
      t('paneShowMenuErasePen'),
      '-',
      t('paneShowMenuPenColor'),
      '-',
      t('paneShowMenuLaserColor'),
    ])
    expect(rows.filter((r) => r?.checked).map((r) => r!.label)).toEqual([
      t('paneShowMenuPointerHighlighter'),
    ])
    const row = (key: Parameters<typeof t>[0], from = rows) =>
      from.find((r) => r?.label === t(key))!
    row('paneShowMenuPointerEraser').onClick!()
    expect(actions.setPointer).toHaveBeenLastCalledWith('eraser')

    expect(row('paneShowMenuPenColor').sub!.map((c) => (c ? c.label : '-'))).toEqual([
      t('ribbonHueBlack'),
      t('ribbonHueWhite'),
      t('ribbonHueRed'),
      t('ribbonHueGreen'),
      t('ribbonHueBlue'),
      t('paneShowColorCyan'),
      t('paneShowColorMagenta'),
      t('ribbonHueYellow'),
      t('paneShowColorGrey'),
      '-',
      t('ribbonReset'),
    ])
    row('ribbonHueBlue', row('paneShowMenuPenColor').sub!).onClick!()
    expect(actions.setPenColor).toHaveBeenLastCalledWith('#0000ff')
    row('ribbonReset', row('paneShowMenuPenColor').sub!).onClick!()
    expect(actions.setPenColor).toHaveBeenLastCalledWith(null)

    const laser = row('paneShowMenuLaserColor').sub!
    expect(laser.map((c) => (c ? c.label : '-'))).toEqual([
      t('ribbonHueRed'),
      t('ribbonHueGreen'),
      t('ribbonHueBlue'),
      '-',
      t('ribbonReset'),
    ])
    expect(laser.filter((c) => c?.checked).map((c) => c!.label)).toEqual([t('ribbonHueRed')])
  })

  it('the Pen Color check is on the colour of the tool in hand: yellow with the highlighter', () => {
    const checked = (s: Partial<ShowMenuState>) =>
      find(s, 'paneShowMenuPointer')!
        .sub!.find((r) => r?.label === t('paneShowMenuPenColor'))!
        .sub!.filter((c) => c?.checked)
        .map((c) => c!.label)
    expect(checked({})).toEqual([t('ribbonHueRed')])
    expect(checked({ pointer: 'highlighter', penColor: '#ffff00' })).toEqual([t('ribbonHueYellow')])
  })

  it('Eraser and Erase Pen are greyed until the slide has ink', () => {
    const rows = (hasInk: boolean) => find({ hasInk }, 'paneShowMenuPointer')!.sub!
    const off = (hasInk: boolean, key: Parameters<typeof t>[0]) =>
      !!rows(hasInk).find((r) => r?.label === t(key))!.disabled
    expect(off(false, 'paneShowMenuPointerEraser')).toBe(true)
    expect(off(false, 'paneShowMenuErasePen')).toBe(true)
    expect(off(true, 'paneShowMenuPointerEraser')).toBe(false)
    expect(off(true, 'paneShowMenuErasePen')).toBe(false)
    expect(off(false, 'paneShowMenuPointerPen')).toBe(false)
  })

  it("By Title lists the show's slides with the one on screen ticked; Custom show is greyed without shows", () => {
    const titles = find({}, 'paneShowMenuByTitle')!.sub!
    expect(titles.map((r) => r!.label)).toEqual(['1 Intro', '2 Slide 2', '3 End'])
    expect(titles.map((r) => !!r!.checked)).toEqual([false, true, false])
    titles[2]!.onClick!()
    expect(actions.goTo).toHaveBeenLastCalledWith(2)

    expect(find({}, 'paneShowMenuCustomShow')!.disabled).toBe(true)
    const shows = find({ customShows: [{ id: '4', name: 'Short' }] }, 'paneShowMenuCustomShow')!
    expect(shows.disabled).toBe(false)
    shows.sub![0]!.onClick!()
    expect(actions.playCustomShow).toHaveBeenLastCalledWith('4')
  })
})
