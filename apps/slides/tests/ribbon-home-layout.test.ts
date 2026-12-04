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

/** Ribbon.tsx's FIT_ORDER table, comments and the menu-bar-only spread left out */
function fitTable(): string {
  const start = ribbonSrc.indexOf('const FIT_ORDER')
  return ribbonSrc
    .slice(start, ribbonSrc.indexOf('\n}\n', start))
    .replace(/^\s*\/\/.*$/gm, '')
    .replace(/\.\.\.\(IS_MAC[^\n]*\n/, '')
}

/** a tab's steps: `group` for a fold, `group:kind` for a layout step */
function fitOrder(tab: string): string[] {
  const table = fitTable()
  const start = table.indexOf(`\n  ${tab}: [`)
  const next = table.slice(start + 1).search(/\n {2}\w+: \[/)
  const list = table.slice(start + tab.length + 5, next < 0 ? undefined : start + 1 + next)
  return [...list.matchAll(/\[\s*'(\w+)',\s*'(\w+)',?\s*\]|'(\w+)'/g)].map(
    (m) => m[3] ?? `${m[1]}:${m[2]}`,
  )
}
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
      'label="Genspark AI"',
      "label={t('ribbonGroupClipboard')}",
      "label={t('ribbonGroupSlides')}",
      "label={t('ribbonGroupFont')}",
      "<Group label={t('ribbonGroupParagraph')}>",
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

  it("takes Home in PowerPoint's order: row labels, then Drawing, Insert, Slides and Font fold, the AI group last of all", () => {
    expect(fitOrder('home')).toEqual([
      'homeInsert:icons',
      'drawing:icons',
      'slides:icons',
      'drawing',
      'homeInsert',
      'slides',
      'font',
      'ai',
    ])
    // where the menu bar is hidden Home has three more groups, which fold before the AI group
    expect(ribbonSrc).toContain("...(IS_MAC ? [] : ['homeEditing', 'homeShow', 'clipboard']),")
    for (const id of [
      'drawing',
      'homeInsert',
      'slides',
      'font',
      'homeEditing',
      'homeShow',
      'clipboard',
      'ai',
    ])
      expect(homeSrc).toContain(`collapsed: collapsedGroups.includes('${id}')`)
  })

  it('keeps the four AI controls, in their order, inside the group that folds', () => {
    const start = homeSrc.indexOf('groupId="ai"')
    const group = homeSrc.slice(start, homeSrc.indexOf('</Group>', start))
    const at = [
      'onToggleAi()',
      "t('aiBeautifyPrompt')",
      "t('aiFactCheckPrompt')",
      "t('aiImagePrompt')",
    ].map((mark) => group.indexOf(mark))
    expect(at.every((index) => index >= 0)).toBe(true)
    expect([...at].sort((a, b) => a - b)).toEqual(at)
  })

  it('gives every group named in a fit order a foldable form, and a marked button to lay out', () => {
    const insertSrc = read('src/renderer/components/RibbonInsertTab.tsx')
    expect(fitOrder('insert')).toEqual([
      'insertText:stack',
      'insertIllustrations:rows',
      'insertSymbols',
      'insertMedia',
      'insertLinks',
      'insertText',
      'insertIllustrations',
      'insertImages',
    ])
    // Media builds its fold inline; the others go through fold()
    for (const id of fitOrder('insert').filter((s) => !s.includes(':') && s !== 'insertMedia'))
      expect(insertSrc).toContain(`fold('${id}',`)
    expect(fitOrder('view')).toEqual(['viewShow', 'viewZoom', 'viewMaster'])
    expect(fitOrder('design')).toEqual(['designCustomize', 'designThemes', 'designVariants'])
    expect(fitOrder('slideShow')).toEqual([
      'showSetUp:rows',
      'showStart:rows',
      'showStart:stack',
      'showSetUp',
    ])
    expect(fitOrder('review')).toEqual([
      'reviewProofing',
      'reviewProtect',
      'reviewComments',
      'reviewLanguage',
    ])
    expect(fitOrder('animations').at(-1)).toBe('animTiming')
    expect(fitOrder('tableLayout').at(-1)).toBe('tblRows')
    const sources = ribbonSrc + homeSrc + insertSrc
    const tabs = [...fitTable().matchAll(/\n {2}(\w+): \[/g)].map((m) => m[1]!)
    const steps = tabs.flatMap(fitOrder)
    expect(steps.length).toBeGreaterThan(30)
    for (const step of steps) {
      const [id, kind] = step.split(':') as [string, string | undefined]
      if (kind === 'rows' || kind === 'stack') {
        // the group holds tall buttons marked to become rows
        const start = sources.indexOf(`groupId="${id}"`)
        expect(start, id).toBeGreaterThan(-1)
        const group = sources.slice(start, sources.indexOf('</Group>', start))
        expect(/data-fit-row|\n\s+true,\n\s+\)\}/.test(group), id).toBe(true)
        continue
      }
      if (kind === 'icons') continue
      const foldable =
        new RegExp(`picFold\\(\\s*'${id}',`).test(sources) ||
        sources.includes(`fold('${id}',`) ||
        sources.includes(`collapsedGroups.includes('${id}')`) ||
        // the animation groups are built in a loop over their ids
        /^anim(Entr|Emph|Exit|Media)$/.test(id)
      expect(foldable, id).toBe(true)
    }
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

  it('gives stacked rows the glyph size the stylesheet paints', () => {
    expect(css).toMatch(/\.rb-small svg \{[^}]*width: 14px;[^}]*height: 14px;/s)
    expect(sharedSrc).toMatch(/export const STACK_ICON = 14\n/)
    const stacks = homeSrc.split('<div className="rb-col rb-stack3">').slice(1)
    expect(stacks).toHaveLength(3)
    for (const stack of stacks.slice(0, 2)) {
      const rows = stack.slice(0, stack.indexOf('</Group>'))
      expect(rows.match(/className=\{?[`"]rb-small/g)).toHaveLength(3)
      expect(rows.match(/<Icon\w+ size=\{STACK_ICON\} \/>/g)).toHaveLength(3)
    }
    expect(ribbonSrc.match(/size=\{small \? STACK_ICON : BIG\}/g)).toHaveLength(3)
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
      isArrangeSubmenu(entry!) ? entry.rows.map((r) => arrangeRowKey(r!)) : []
    expect(keys(alignMenu)).toEqual([
      'left',
      'center-h',
      'right',
      'top',
      'center-v',
      'bottom',
      'distribute-h',
      'distribute-v',
      'align-to-slide',
      'align-selected-objects',
    ])
    expect(keys(rotateMenu)).toEqual([
      'rotate-right',
      'rotate-left',
      'flip-vertical',
      'flip-horizontal',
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
