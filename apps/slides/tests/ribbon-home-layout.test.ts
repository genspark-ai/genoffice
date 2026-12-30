import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  ARRANGE_ROWS,
  ARRANGE_SECTIONS,
  arrangeRowDisabled,
  arrangeRowKey,
  effectiveAlignTarget,
  isArrangeSubmenu,
  type ArrangeRow,
  type ArrangeState,
} from '../src/renderer/commands/arrange-menu'
import { runRibbonCommand, type CommandHost } from '../src/renderer/commands/menu-commands'
import * as arrangeActions from '../src/renderer/arrange-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import { FIT_ORDERS, SPACING } from '../src/renderer/components/ribbon-fit'

vi.mock('@genoffice/ui', () => ({ WORDART_PRESETS: [] }))
vi.mock('../src/renderer/insert-presets', () => ({
  CHART_GALLERY: [],
  SMARTART_GALLERY: [],
  CONVERT_SMARTART: [],
}))
vi.mock('../src/renderer/arrange-actions', () => ({
  lockTargets: vi.fn(() => []),
  toggleLock: vi.fn(),
  canReorderObjects: vi.fn(() => false),
  canReorderOverlapping: vi.fn(() => false),
  alignSelected: vi.fn(),
  reorderSelected: vi.fn(),
  groupSelected: vi.fn(),
  ungroupSelected: vi.fn(),
  regroupSelected: vi.fn(),
  rotateSelected: vi.fn(),
  flipSelected: vi.fn(),
}))
vi.mock('../src/renderer/clipboard-actions', () => ({}))
vi.mock('../src/renderer/insert-actions', () => ({}))
vi.mock('../src/renderer/file-actions', () => ({ flushActiveEdit: vi.fn(async () => {}) }))
vi.mock('../src/renderer/model3d/actions', () => ({}))
vi.mock('../src/renderer/picture-edit-actions', () => ({}))
vi.mock('../src/renderer/show-actions', () => ({}))
vi.mock('../src/renderer/slide-actions', () => ({}))
vi.mock('../src/renderer/style-actions', () => ({}))

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')
const homeSrc = read('src/renderer/components/RibbonHomeTab.tsx')
const ribbonSrc = read('src/renderer/components/Ribbon.tsx')
const css = read('src/renderer/styles.css')

const appSrc = read('src/renderer/App.tsx')
const sharedSrc = read('src/renderer/components/ribbon-shared.tsx')

const ctx = {
  slide: { nodes: [] },
  slides: [{}],
  current: 0,
  selectedIds: ['a', 'b', 'c'],
  editing: null,
  editingCell: null,
  slideShow: null,
  presenter: null,
  masterItems: null,
  cropTarget: null,
  viewMode: 'normal',
  openFormat: vi.fn(),
} as unknown as ActionCtx
const host = {} as CommandHost

/**
 * The Home tab in PowerPoint for Mac's order. The ribbon is a thousand-prop
 * component and jsdom applies no stylesheet, so the group order is pinned on
 * the source the way the other slides ribbon tests do; the Arrange menu is
 * data and runs for real.
 */
describe('slides Home tab layout', () => {
  beforeEach(() => vi.clearAllMocks())

  it('orders the groups as PowerPoint does, after the AI group', () => {
    const marks = [
      'label="Genspark"',
      "label={t('ribbonGroupClipboard')}",
      "label={t('ribbonGroupSlides')}",
      "label={t('ribbonGroupFont')}",
      '<Group label={t(\'ribbonGroupParagraph\')} groupId="paragraph">',
      "label={t('ribbonInsert')}",
      "label={t('ribbonGroupDrawing')}",
    ]
    const at = marks.map((mark) => homeSrc.indexOf(mark))
    expect(at.every((index) => index >= 0)).toBe(true)
    expect([...at].sort((a, b) => a - b)).toEqual(at)
  })

  it('keeps slide show, format pane and find on the ribbon only where the menu bar is hidden', () => {
    for (const label of ["label={t('ribbonTabSlideShow')}", "label={t('ribbonGroupEditing')}"]) {
      const group = homeSrc.indexOf(label)
      const gate = homeSrc.lastIndexOf('{!MENU_BAR_VISIBLE && (', group)
      expect(gate, label).toBeGreaterThan(-1)
      expect(homeSrc.slice(gate, group), label).not.toMatch(/\n {6}\)\}\n/)
    }
    expect(homeSrc).toMatch(/const MENU_BAR_VISIBLE = IS_MAC\n/)
  })

  it("takes the labels of Home's small rows, then folds its groups, in PowerPoint's order", () => {
    const home = FIT_ORDERS.home!.map(([group, step]) => `${group}:${step}`)
    expect(home.slice(0, 3)).toEqual(['homeInsert:icons', 'drawing:icons', 'slides:icons'])
    const folds = home.filter((step) => step.endsWith(':fold'))
    expect(home.slice(-folds.length)).toEqual(folds)
    // the text controls stay in the open longest
    expect(folds.slice(-2)).toEqual(['paragraph:fold', 'font:fold'])
  })

  it('keeps the four AI controls in the AI group: one split button, its three actions in the ⌄ menu', () => {
    const start = homeSrc.indexOf('groupId="ai"')
    const group = homeSrc.slice(start, homeSrc.indexOf('</Group>', start))
    // Docs' Genspark AI split: the glyph half toggles the assistant
    expect(group).toContain('rb-big rb-split ai-entry')
    expect(group).toContain("setInsertDrop((v) => (v === 'aiActions' ? null : 'aiActions'))")
    const at = [
      'onToggleAi()',
      "t('aiBeautifyPrompt')",
      "t('aiFactCheckPrompt')",
      "t('aiImagePrompt')",
    ].map((mark) => group.indexOf(mark))
    expect(at.every((index) => index >= 0)).toBe(true)
    expect([...at].sort((a, b) => a - b)).toEqual(at)
  })

  it("lays Paragraph out as PowerPoint's two rows on the band, not a button with a panel", () => {
    const start = homeSrc.indexOf('groupId="paragraph"')
    const group = homeSrc.slice(start, homeSrc.indexOf('</Group>', start))
    // the band's two rows (a ⌄ menu's own rows sit deeper)
    const [row1, row2] = group.split('\n          <div className="rb-row">').slice(1, 3) as [
      string,
      string,
    ]
    // row one: Bullets, Numbering, list levels, Line Spacing, Columns
    const order1 = [
      "t('ribbonBullets')",
      "t('ribbonNumbering')",
      "t('ribbonIndentDec')",
      "t('ribbonIndentInc')",
      "t('ribbonLineSpacing')",
      "t('ribbonTdColumns')",
    ].map((m) => row1.indexOf(m))
    expect(order1.every((i) => i >= 0)).toBe(true)
    expect([...order1].sort((a, b) => a - b)).toEqual(order1)
    // row two: the alignments, direction, Text Direction, Align Text, Convert to SmartArt
    const order2 = [
      "t('ribbonAlignLeft')",
      "t('ribbonAlignJustify')",
      "t('ribbonDirLtr')",
      "'ribbonTextDirection'",
      "'ribbonAlignText'",
      "t('ribbonConvertToSmartArt')",
    ].map((m) => row2.indexOf(m))
    expect(order2.every((i) => i >= 0)).toBe(true)
    expect([...order2].sort((a, b) => a - b)).toEqual(order2)
    // the bullet / numbering libraries are the ⌄ menus of their split buttons
    expect(group).toContain("'bulletLib'")
    expect(group).toContain("'numberLib'")
    expect(group).not.toContain('setParaOpen')
  })

  it('ends the first Font row with Clear All Formatting, as PowerPoint does', () => {
    const start = homeSrc.indexOf('groupId="font"')
    const group = homeSrc.slice(start, homeSrc.indexOf('</Group>', start))
    const [row1, row2] = group.split('<div className="rb-row">').slice(1, 3) as [string, string]
    expect(row1).toMatch(/fmtBtn\(\s*'removeFormat'/)
    expect(row2).not.toMatch(/fmtBtn\(\s*'removeFormat'/)
    // B / I / U / ab / x² / x₂ are glyphs with a pressed state
    for (const kind of ['bold', 'italic', 'underline'])
      expect(row2).toContain(`['${kind}', '${kind}',`)
    expect(row2).toContain('aria-pressed={!!curTextFmt?.[kind]}')
    expect(row2).toContain('aria-pressed={!!curTextFmt?.strike}')
  })

  it('names only groups the tabs have, and gives rows only to groups with buttons marked for it', () => {
    const sources = ribbonSrc + homeSrc + read('src/renderer/components/RibbonInsertTab.tsx')
    const steps = Object.values(FIT_ORDERS).flat()
    expect(steps.length).toBeGreaterThan(15)
    for (const [id, step] of steps) {
      const start = sources.indexOf(`groupId="${id}"`)
      expect(start, id).toBeGreaterThan(-1)
      const group = sources.slice(start, sources.indexOf('</Group>', start))
      if (step === 'rows') expect(/data-fit-row|\n\s+true,\n\s+\)\}/.test(group), id).toBe(true)
    }
  })

  it('gives up spacing on the band before a group shrinks, and never a big caption', () => {
    expect(SPACING).toEqual(['rb-band-tight', 'rb-band-snug'])
    const tight = css.indexOf('.ribbon-body.rb-band-tight {')
    const snug = css.indexOf('.ribbon-body.rb-band-snug > .ribbon-sep {')
    expect(tight).toBeGreaterThan(-1)
    expect(snug).toBeGreaterThan(tight)
    expect(css).not.toContain('captionless')
  })

  it('lets the tab row scroll, and the gaps give way, in a window near the minimum width', () => {
    expect(ribbonSrc).toContain('className="ribbon-tab-scroller"')
    expect(css).toMatch(/\.ribbon-tab-scroller \{[^}]*overflow-x: auto;/s)
    expect(css).toMatch(/@media \(max-width: 760px\) \{\s*\.ribbon-body \{[^}]*padding-left: 6px;/s)
  })

  it('stacks three rows in the height of one big button, and side by side in compact', () => {
    expect(css).toMatch(/\.rb-stack3 \.rb-small \{[^}]*height: 19px;/s)
    expect(css).toMatch(/\.ribbon-compact \.rb-stack3 \.rb-small \{[^}]*height: auto;/s)
  })

  it('gives stacked rows the glyph size the stylesheet paints: the shared 16px stack size', () => {
    expect(sharedSrc).toMatch(/export const STACK_ICON = FL_STACK\n/)
    expect(sharedSrc).toMatch(/export const BIG = FL_BIG\n/)
    const officeCss = read('src/renderer/ribbon-office.css')
    expect(officeCss).toMatch(
      /\.ribbon-body \.rb-small > :is\(\.fl-icon, \.wd-icon\) \{[^}]*width: 16px;[^}]*height: 16px;/s,
    )
    const stacks = homeSrc.split('<div className="rb-col rb-stack3">').slice(1)
    expect(stacks).toHaveLength(3)
    for (const stack of stacks.slice(0, 2)) {
      const rows = stack.slice(0, stack.indexOf('</Group>'))
      expect(rows.match(/className=\{?[`"]rb-small/g)).toHaveLength(3)
      expect(rows.match(/<(?:Fl|Og|Sg) name="\w+" size=\{STACK_ICON\} \/>/g)).toHaveLength(3)
    }
  })

  it('opens the shape style, fill and outline menus without taking focus from the text editor', () => {
    const trigger = ribbonSrc.slice(
      ribbonSrc.indexOf('const dropTrigger = ('),
      ribbonSrc.indexOf('const shapeStyleControl = ('),
    )
    expect(trigger).toMatch(/onMouseDown=\{\(e\) => \{[^}]*e\.preventDefault\(\)/s)
  })

  it('commits the open text edit before a style, fill or outline pick is applied', () => {
    for (const prop of ['onShapeStyle', 'onShapeFill', 'onShapeFillImage', 'onPictureStroke'])
      expect(appSrc, prop).toContain(`${prop}={afterActiveEdit(getActionCtx, (`)
  })

  it('counts an open table-cell editor as editing when it disables Arrange rows', () => {
    expect(appSrc).toMatch(/\n {8}editing=\{!!editing \|\| !!editingCell\}\n/)
    expect(appSrc).toMatch(/\n {4}editing: !!editing \|\| !!editingCell,\n/)
  })

  it('offers Rename and Remove Section only when the current slide is in a section', () => {
    expect(homeSrc).toMatch(/\['rename-section', 'appCtxRenameSection', 'current'\]/)
    expect(homeSrc).toMatch(/\['remove-section', 'appCtxRemoveSection', 'current'\]/)
    expect(homeSrc).toContain(
      "needs === 'current' ? !currentInSection : needs === 'any' && !hasSections",
    )
    expect(appSrc).toContain(
      'currentInSection={sectionOfSlide(sections, slides.length, current)?.id != null}',
    )
  })

  it('lists the Arrange menu in PowerPoint sections, Align and Rotate as submenus', () => {
    expect(ARRANGE_SECTIONS.map((section) => section.title)).toEqual([
      null,
      'ribbonOrderObjects',
      'ribbonGroupObjects',
      'ribbonPositionObjects',
    ])
    expect(ARRANGE_SECTIONS[0]!.rows.map((r) => (r as ArrangeRow).cmd)).toEqual([
      'reorder-objects',
      'reorder-overlapping-objects',
    ])
    const [alignMenu, rotateMenu, pane] = ARRANGE_SECTIONS[3]!.rows
    expect(isArrangeSubmenu(alignMenu!) && alignMenu.submenu).toBe('ribbonAlignMenu')
    expect(isArrangeSubmenu(rotateMenu!) && rotateMenu.submenu).toBe('appCtxRotate')
    expect(pane).toMatchObject({ cmd: 'selection-pane' })
    const keys = (entry: typeof alignMenu) =>
      isArrangeSubmenu(entry!) ? entry.rows.map((r) => (r ? arrangeRowKey(r) : null)) : []
    expect(keys(alignMenu)).toEqual([
      'left',
      'center-h',
      'right',
      null,
      'top',
      'center-v',
      'bottom',
      null,
      'distribute-h',
      'distribute-v',
      null,
      'align-to-slide',
      'align-selected-objects',
    ])
    expect(keys(rotateMenu)).toEqual([
      'rotate-right',
      'rotate-left',
      'flip-vertical',
      'flip-horizontal',
      null,
      'size',
    ])
  })

  it('greys Arrange rows by what is picked, and checks the align target in force', () => {
    const state: ArrangeState = {
      hasDoc: true,
      editing: false,
      hasSelection: true,
      canDistribute: false,
      picked: 1,
      canReorder: true,
      canReorderOverlap: false,
      alignTo: 'slide',
    }
    const off = (cmd: string, payload?: string, s = state) =>
      arrangeRowDisabled(
        ARRANGE_ROWS.find((r) => r.cmd === cmd && r.payload === payload)!,
        s,
      )
    expect(off('reorder-objects')).toBe(false)
    expect(off('reorder-overlapping-objects')).toBe(true)
    expect(off('align-to-slide')).toBe(false)
    expect(off('align-selected-objects')).toBe(true)
    expect(off('align-selected-objects', undefined, { ...state, picked: 2 })).toBe(false)
    expect(off('align-objects', 'distribute-h')).toBe(true)
    expect(off('bring-to-front', undefined, { ...state, editing: true })).toBe(true)
    // one object always aligns to the slide; several to each other until Align to Slide is picked
    expect(effectiveAlignTarget(null, 1)).toBe('slide')
    expect(effectiveAlignTarget('selection', 1)).toBe('slide')
    expect(effectiveAlignTarget(null, 2)).toBe('selection')
    expect(effectiveAlignTarget('slide', 3)).toBe('slide')
  })

  it('runs the action each Arrange row stands for', () => {
    const run = (cmd: string, payload?: string) => {
      const found = ARRANGE_ROWS.find((r) => r.cmd === cmd && r.payload === payload)
      expect(found, `${cmd} ${payload ?? ''}`).toBeTruthy()
      runRibbonCommand(found!.cmd, ctx, host, found!.payload)
    }
    for (const dir of ['front', 'back', 'forward', 'backward']) {
      run(
        {
          front: 'bring-to-front',
          back: 'send-to-back',
          forward: 'bring-forward',
          backward: 'send-backward',
        }[dir]!,
      )
      expect(arrangeActions.reorderSelected).toHaveBeenLastCalledWith(ctx, 'a', dir)
    }
    run('group')
    expect(arrangeActions.groupSelected).toHaveBeenCalledWith(ctx)
    run('ungroup')
    expect(arrangeActions.ungroupSelected).toHaveBeenCalledWith(ctx)
    run('regroup')
    expect(arrangeActions.regroupSelected).toHaveBeenCalledWith(ctx)
    for (const op of [
      'left',
      'center-h',
      'right',
      'top',
      'center-v',
      'bottom',
      'distribute-h',
      'distribute-v',
    ]) {
      run('align-objects', op)
      expect(arrangeActions.alignSelected).toHaveBeenLastCalledWith(ctx, op)
    }
    run('rotate-right')
    expect(arrangeActions.rotateSelected).toHaveBeenLastCalledWith(ctx, 90)
    run('rotate-left')
    expect(arrangeActions.rotateSelected).toHaveBeenLastCalledWith(ctx, -90)
    run('flip-horizontal')
    expect(arrangeActions.flipSelected).toHaveBeenLastCalledWith(ctx, 'h')
    run('flip-vertical')
    expect(arrangeActions.flipSelected).toHaveBeenLastCalledWith(ctx, 'v')
    run('format-object', 'size')
    expect(ctx.openFormat).toHaveBeenLastCalledWith('size')
  })
})
