import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Locator,
  type Page,
} from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations, revealInGroup } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Picking a shape fill from Home while typing in the shape, as PowerPoint
 * behaves: the fill lands, the caret stays in the text, and what was typed
 * before and after the pick is one text.
 *
 * The rectangle is centred on the slide so a click at the stage centre selects
 * it without canvas coordinate arithmetic.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
    '</p:sp></p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slide)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(
  size = { width: 1700, height: 950 },
  /** a `navigator.platform` to lay the ribbon out for, e.g. the one with the menu bar hidden */
  platform?: string,
): Promise<{ app: ElectronApplication; page: Page; dir: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-style-pick-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  // the default is wide enough for Home to show its Drawing group unfolded
  await app.evaluate(({ BrowserWindow }, bounds) => {
    for (const w of BrowserWindow.getAllWindows()) w.setBounds(bounds)
  }, size)
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  if (platform) {
    await app.context().addInitScript((value) => {
      Object.defineProperty(navigator, 'platform', { get: () => value })
    }, platform)
    await page.reload()
    await expect(page.locator('.ribbon-tab-file')).toBeVisible({ timeout: 30_000 })
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  }
  return { app, page, dir }
}

/**
 * The ribbon has two layouts: with the menu bar (macOS) and without it, where
 * Home also carries Slide Show, Format Pane and Find and the row starts with
 * File. Off macOS the second is the native one; on macOS it is forced.
 */
const LAYOUTS: ReadonlyArray<{ name: string; platform?: string }> =
  process.platform === 'darwin'
    ? [{ name: 'with the menu bar' }, { name: 'menu bar hidden', platform: 'Win32' }]
    : [{ name: 'menu bar hidden' }]

const boxOf = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    const text = (node?.text?.lines ?? [])
      .map((line) => line.runs.map((run) => run.text).join(''))
      .join('\n')
    return {
      text,
      fill: node && 'fill' in node ? node.fill : undefined,
      stroke: node && 'stroke' in node ? node.stroke : undefined,
    }
  })

/**
 * A Home shape control, whatever the window width: on a narrow window Home
 * folds its Drawing group into one button, and the control sits in its dropdown.
 */
async function openShapeControl(page: Page, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page
    .locator('.ribbon-body [data-ribbon-group="drawing"] button.rb-group-fold')
    .filter({ hasText: 'Drawing' })
  await revealInGroup(control.first(), folded.first())
  await control.click({ timeout: 15_000 })
}

test('a shape fill picked from Home while typing leaves the reader in the same text', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const box = () => boxOf(page)

    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('abc')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    const pick = { timeout: 15_000 }
    await openShapeControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)

    await expect.poll(async () => (await box()).fill).not.toMatchObject({ color: '#4472C4' })
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-style-pick-editing.png' })

    await page.keyboard.type('def')
    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await box()).text).toBe('abcdef')
    expect((await box()).fill).toMatchObject({ kind: 'solid' })
    expect((await box()).fill).not.toMatchObject({ color: '#4472C4' })
    // an unsaved deck asks before closing, and nobody answers
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    // a failed step leaves the deck unsaved: quitting would ask about it and hide the failure
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('a quick style and an outline picked while typing leave the caret where it was', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('ab')
    // the caret between the two letters: a pick that took the focus would bring it back at the end
    await page.keyboard.press('ArrowLeft')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    const pick = { timeout: 15_000 }

    await openShapeControl(page, 'Quick Styles')
    await page.locator('.ctx-style-cell').nth(5).click(pick)
    await expect.poll(async () => (await boxOf(page)).fill).not.toMatchObject({ color: '#4472C4' })
    await expect(editor).toBeFocused()
    await page.keyboard.type('c')

    await openShapeControl(page, 'Shape Outline')
    await page.locator('.rb-drop.rb-menu button', { hasText: /^3 pt$/ }).click(pick)
    await expect.poll(async () => (await boxOf(page)).stroke).toMatchObject({ widthPt: 3 })
    await expect(editor).toBeFocused()
    await page.keyboard.type('d')

    await openShapeControl(page, 'Shape Outline')
    await page.locator('.rb-drop.rb-menu button', { hasText: 'No Outline' }).click(pick)
    await expect.poll(async () => (await boxOf(page)).stroke).toBeFalsy()
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('acdb')
    await page.keyboard.type('e')

    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await boxOf(page)).text).toBe('acdeb')
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('what is typed right after a pick goes in at the caret, however soon it comes', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('ab')
    await page.keyboard.press('ArrowLeft')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    // the edit closes for the change and opens again: the waits spread the key over that time
    let typed = ''
    for (const [i, wait] of [0, 10, 20, 30, 45, 60, 75, 90, 110, 140].entries()) {
      await openShapeControl(page, 'Quick Styles')
      await page
        .locator('.ctx-style-cell')
        .nth(5 + (i % 2))
        .click({ timeout: 15_000 })
      if (wait) await page.waitForTimeout(wait)
      await page.keyboard.type(String(i))
      typed += i
      await expect(editor).toHaveText(`a${typed}b`)
      await expect(editor).toBeFocused()
    }

    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await boxOf(page)).text).toBe(`a${typed}b`)
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

/** Runs `body` with "Hello world" typed in the shape and the caret after "Hello" */
async function whileTyping(
  body: (page: Page, editor: Locator, fillBy: (nth: number) => Promise<void>) => Promise<void>,
): Promise<void> {
  const { app, page, dir } = await openDeck()
  try {
    await page.locator('.stage-wrap').first().click()
    await page.keyboard.type('Hello world')
    for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowLeft')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    await body(page, editor, async (nth) => {
      await openShapeControl(page, 'Shape Fill')
      await page.locator('.gcp-standard-row .gcp-swatch').nth(nth).click({ timeout: 15_000 })
    })
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}

const selected = (page: Page) => page.evaluate(() => window.getSelection()?.toString())
const fillOf = async (page: Page) => (await boxOf(page)).fill

test('text selected when a fill is picked stays selected, and typing replaces it', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    await page.keyboard.press('ArrowRight')
    for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowRight')
    await fillBy(3)
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })
    await expect(editor).toBeFocused()
    await expect.poll(() => selected(page)).toBe('world')

    // at once after the next pick, while the edit is closed for it
    await fillBy(1)
    await page.keyboard.type('x')
    await expect(editor).toHaveText('Hello x')
  })
})

test('undo after a pick takes back what was typed since, then the pick, in the same text', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    await fillBy(3)
    await page.keyboard.type('x')
    await expect(editor).toHaveText('Hellox world')
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })

    await page.keyboard.press('ControlOrMeta+z')
    await expect(editor).toHaveText('Hello world')
    expect(await fillOf(page)).toMatchObject({ color: '#FFFF00' })

    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#4472C4' })
    await expect(editor).toBeFocused()
    await page.keyboard.type('y')
    await expect(editor).toHaveText('Helloy world')

    // a quick style sets the fill and the outline: one step all the same
    await openShapeControl(page, 'Quick Styles')
    await page.locator('.ctx-style-cell').nth(5).click({ timeout: 15_000 })
    await expect.poll(async () => (await boxOf(page)).stroke).toBeTruthy()
    await expect(editor).toBeFocused()
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => (await boxOf(page)).stroke).toBeFalsy()
    expect(await fillOf(page)).toMatchObject({ color: '#4472C4' })
    await expect(editor).toHaveText('Helloy world')
  })
})

test('a word an input method starts right after a pick is composed and goes in at the caret', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    const cdp = await page.context().newCDPSession(page)
    const compose = (text: string) =>
      cdp.send('Input.imeSetComposition', {
        text,
        selectionStart: text.length,
        selectionEnd: text.length,
      })
    await fillBy(3)
    await compose('n')
    await compose('ni')
    // longer than the edit stays closed: the word is still being composed
    await page.waitForTimeout(400)
    await cdp.send('Input.insertText', { text: '\u4f60' })
    await expect(editor).toHaveText('Hello\u4f60 world')
    await expect(editor).toBeFocused()
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })
    await page.keyboard.type('x')
    await expect(editor).toHaveText('Hello\u4f60x world')
  })
})

/** Where the selection starts and ends: the paragraph, and the characters before it there */
const selectionAt = (editor: Locator) =>
  editor.evaluate((root) => {
    const sel = window.getSelection()!
    const at = (node: Node | null, offset: number) => {
      const para = [...root.children].findIndex((p) => p.contains(node))
      const before = document.createRange()
      before.selectNodeContents(root.children[para]!)
      before.setEnd(node!, offset)
      return [para, before.toString().length]
    }
    return [at(sel.anchorNode, sel.anchorOffset), at(sel.focusNode, sel.focusOffset)]
  })

test('a key that goes by the paragraph or to the end does the same right after a pick', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    await page.keyboard.press('ControlOrMeta+a')
    for (const [i, line] of ['one two', 'three four', 'five six'].entries()) {
      if (i) await page.keyboard.press('Enter')
      await page.keyboard.type(line)
    }
    // Opening a text again lays its words out in boxes of their own: both presses are made there.
    await fillBy(3)
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })
    await expect(editor).toBeFocused()
    // the caret in the middle of the second paragraph
    const toMiddle = () =>
      editor.evaluate((root) => {
        const text = document.createTreeWalker(root.children[1]!, NodeFilter.SHOW_TEXT).nextNode()!
        window.getSelection()!.collapse(text, 3)
      })
    const mac = process.platform === 'darwin'
    const mod = mac ? 'Alt' : 'Control'
    // Option means nothing to Home and End on the Mac
    const keys = ['ArrowUp', 'ArrowDown', ...(mac ? [] : ['Home', 'End'])]
    for (const [i, key] of keys.flatMap((k) => [`${mod}+${k}`, `${mod}+Shift+${k}`]).entries()) {
      await toMiddle()
      await page.keyboard.press(key)
      const pressed = await selectionAt(editor)
      await toMiddle()
      expect(await selectionAt(editor)).not.toEqual(pressed)
      await fillBy(i % 2 ? 3 : 1)
      await page.keyboard.press(key)
      await expect(editor).toBeFocused()
      await expect.poll(() => selectionAt(editor), key).toEqual(pressed)
    }
  })
})

/** Types these lines over the whole text, a paragraph each */
async function typeLines(page: Page, lines: readonly string[]): Promise<void> {
  await page.keyboard.press('ControlOrMeta+a')
  for (const [i, line] of lines.entries()) {
    if (i) await page.keyboard.press('Enter')
    if (line) await page.keyboard.type(line)
  }
}

/** Puts the caret after so many characters of a paragraph */
const caretTo = (editor: Locator, para: number, at: number) =>
  editor.evaluate(
    (root, [para, at]) => {
      const scope = root.children[para]!
      const texts = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT)
      let left = at
      for (let n = texts.nextNode(); n; n = texts.nextNode()) {
        const { length } = n.textContent!
        if (left <= length) return window.getSelection()!.collapse(n, left)
        left -= length
      }
      window.getSelection()!.collapse(scope, 0)
    },
    [para, at] as const,
  )

/** From the left, where each place in a paragraph is, in screen pixels */
const placesOf = (editor: Locator, para: number) =>
  editor.evaluate((root, para) => {
    const texts = document.createTreeWalker(root.children[para]!, NodeFilter.SHOW_TEXT)
    const places: number[] = []
    for (let n = texts.nextNode(); n; n = texts.nextNode()) {
      // the end of one word and the start of the next are one place
      for (let i = places.length ? 1 : 0; i <= n.textContent!.length; i++) {
        const at = document.createRange()
        at.setStart(n, i)
        places.push(at.getBoundingClientRect().left)
      }
    }
    return places
  }, para)

test('up and down reach the nearest place on the next line in a text opened again', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    const lines = ['one two six ten', 'three four seven eight', '', 'iiii mmmm wwww end']
    await typeLines(page, lines)
    await fillBy(3)
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })
    await expect(editor).toBeFocused()
    await expect(editor.locator('[data-layout-fragment]').first()).toHaveCSS(
      'display',
      'inline-block',
    )
    const places = await Promise.all([0, 1, 2, 3].map((para) => placesOf(editor, para)))
    const caret = async () => (await selectionAt(editor))[1] as [number, number]
    /** how much further from `x` the caret is than the nearest place of its paragraph */
    const off = async (x: number, para: number) => {
      const [on, at] = await caret()
      expect(on).toBe(para)
      const line = places[para]!
      return Math.abs(line[at]! - x) - Math.min(...line.map((place) => Math.abs(place - x)))
    }
    for (const [from, key, to] of [
      [1, 'ArrowUp', 0],
      [0, 'ArrowDown', 1],
    ] as const) {
      for (const [at, x] of places[from]!.entries()) {
        await caretTo(editor, from, at)
        await page.keyboard.press(key)
        expect(await off(x, to), `${key} from ${at}`).toBeLessThan(1)
      }
    }

    // over the empty line, which has no such column, and back
    const x = places[1]![17]!
    await caretTo(editor, 1, 17)
    await page.keyboard.press('ArrowDown')
    expect(await caret()).toEqual([2, 0])
    await page.keyboard.press('ArrowDown')
    expect(await off(x, 3)).toBeLessThan(1)
    await page.keyboard.press('ArrowUp')
    await page.keyboard.press('ArrowUp')
    expect(await caret()).toEqual([1, 17])

    // nothing above the first line, nothing below the last
    for (const [key, para] of [
      ['ArrowUp', 0],
      ['ArrowDown', 3],
    ] as const) {
      for (const press of [key, `Shift+${key}`]) {
        await caretTo(editor, para, 6)
        await page.keyboard.press(press)
        expect(await selectionAt(editor), press).toEqual([
          [para, 6],
          [para, 6],
        ])
      }
    }

    // with Shift the text up to there is selected; without, a selection is left from its moving end
    await caretTo(editor, 1, 2)
    await page.keyboard.press('Shift+ArrowUp')
    expect((await selectionAt(editor))[0]).toEqual([1, 2])
    expect(await off(places[1]![2]!, 0)).toBeLessThan(1)
    await caretTo(editor, 1, 1)
    for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowRight')
    await page.keyboard.press('ArrowUp')
    expect(await off(places[1]![5]!, 0)).toBeLessThan(1)

    // the words are as they were laid out: moving the caret is no change to the text
    await expect(editor.locator('[data-layout-fragment]').first()).toHaveCSS(
      'display',
      'inline-block',
    )
    expect(await Promise.all([0, 1, 2, 3].map((para) => placesOf(editor, para)))).toEqual(places)

    // a paragraph over several lines, one press a line and back
    await typeLines(page, ['one two three four five six seven eight nine ten '.repeat(3).trim()])
    await fillBy(1)
    await expect.poll(() => fillOf(page)).not.toMatchObject({ color: '#FFFF00' })
    await expect(editor).toBeFocused()
    const wrapped = await placesOf(editor, 0)
    // a new line begins where the next place is to the left of the one before
    const starts = wrapped.flatMap((place, i) => (i && place < wrapped[i - 1]! ? [i] : []))
    expect(starts.length).toBeGreaterThan(1)
    const lineOf = (at: number) => starts.filter((start) => start <= at).length
    await caretTo(editor, 0, 6)
    for (const [line, start] of starts.entries()) {
      await page.keyboard.press('ArrowDown')
      const [, at] = await caret()
      expect(lineOf(at)).toBe(line + 1)
      const places = wrapped.slice(start, starts[line + 1])
      const nearest = Math.min(...places.map((place) => Math.abs(place - wrapped[6]!)))
      expect(Math.abs(wrapped[at]! - wrapped[6]!) - nearest).toBeLessThan(1)
    }
    const last = await caret()
    await page.keyboard.press('ArrowDown')
    expect(await caret()).toEqual(last)
    for (const _ of starts) await page.keyboard.press('ArrowUp')
    expect(await caret()).toEqual([0, 6])
  })
})

test('redo brings back what was typed around a pick, each time with the caret behind it', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    const undo = 'ControlOrMeta+z'
    const redo = process.platform === 'darwin' ? 'Meta+Shift+z' : 'Control+y'
    const blue = { color: '#4472C4' }
    const yellow = { color: '#FFFF00' }
    const shows = async (text: string, at: number, fill: { color: string }) => {
      await expect(editor).toHaveText(text)
      await expect.poll(() => fillOf(page)).toMatchObject(fill)
      await expect(editor).toBeFocused()
      await expect
        .poll(() => selectionAt(editor))
        .toEqual([
          [0, at],
          [0, at],
        ])
    }
    await page.keyboard.type('ab')
    await fillBy(3)
    await shows('Helloab world', 7, yellow)
    await page.keyboard.type('cd')
    await shows('Helloabcd world', 9, yellow)

    await page.keyboard.press(undo)
    await shows('Helloab world', 7, yellow)
    await page.keyboard.press(undo)
    await shows('Helloab world', 7, blue)
    await page.keyboard.press(undo)
    // all that was typed before the pick is one step
    await shows('', 0, blue)

    await page.keyboard.press(redo)
    await shows('Helloab world', 13, blue)
    await page.keyboard.press(redo)
    await shows('Helloab world', 13, yellow)
    await page.keyboard.press(redo)
    await shows('Helloabcd world', 9, yellow)

    // the whole way back and forth, the caret somewhere else in between
    for (let i = 0; i < 2; i++) {
      await page.keyboard.press(undo)
      await expect(editor).toBeFocused()
      await expect.poll(async () => (await boxOf(page)).text).toBe('Helloab world')
      await page.waitForTimeout(200)
    }
    await caretTo(editor, 0, 1)
    await page.keyboard.press(redo)
    await expect.poll(() => fillOf(page)).toMatchObject(yellow)
    await expect(editor).toBeFocused()
    await page.keyboard.press(redo)
    await shows('Helloabcd world', 9, yellow)

    // one press right after another, while the text is closed for the step before
    for (let i = 0; i < 3; i++) await page.keyboard.press(undo)
    await shows('', 0, blue)
    for (let i = 0; i < 3; i++) await page.keyboard.press(redo)
    await page.keyboard.type('e')
    await shows('Helloabcde world', 10, yellow)

    // among like letters the place is that of the step, wherever the caret went meanwhile
    await typeLines(page, ['xoxo'])
    await fillBy(1)
    await expect.poll(() => fillOf(page)).not.toMatchObject(yellow)
    const { color } = (await fillOf(page)) as { color: string }
    await fillBy(3)
    await shows('xoxo', 4, yellow)
    await page.keyboard.type('xo')
    await page.keyboard.press(undo)
    await shows('xoxo', 4, yellow)
    await page.keyboard.press(undo)
    await shows('xoxo', 4, { color })
    for (let i = 0; i < 2; i++) {
      await caretTo(editor, 0, 2)
      await page.keyboard.press(redo)
      await shows('xoxo', 2, yellow)
      await page.keyboard.press(redo)
      await shows('xoxoxo', 6, yellow)
      await caretTo(editor, 0, 2)
      await page.keyboard.press(undo)
      await shows('xoxo', 4, yellow)
      await page.keyboard.press(undo)
      await shows('xoxo', 4, { color })
    }

    // the same letters typed at another place are a step of their own
    for (let i = 0; i < 2; i++) await page.keyboard.press(redo)
    await shows('xoxoxo', 6, yellow)
    for (let i = 0; i < 2; i++) await page.keyboard.press('Backspace')
    await fillBy(1)
    await shows('xoxo', 4, { color })
    await caretTo(editor, 0, 2)
    await page.keyboard.type('xo')
    await fillBy(3)
    await shows('xoxoxo', 4, yellow)
    await page.keyboard.press(undo)
    await shows('xoxoxo', 4, { color })
    await page.keyboard.press(undo)
    await shows('xoxo', 2, { color })
  })
})

test('a caret at the start of a paragraph is still there after a pick', async () => {
  test.setTimeout(180_000)
  await whileTyping(async (page, editor, fillBy) => {
    await page.keyboard.press('Enter')
    await fillBy(3)
    await expect.poll(() => fillOf(page)).toMatchObject({ color: '#FFFF00' })
    await expect(editor).toBeFocused()
    await page.keyboard.type('x')
    await expect(editor.locator(':scope > *')).toHaveText(['Hello', /^x\s?world$/])
  })
})

for (const layout of LAYOUTS) {
  test(`in a narrow window Home keeps every group on the band, and its Font group works while typing (${layout.name})`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir } = await openDeck({ width: 1100, height: 800 }, layout.platform)
    try {
      const band = page.locator('[data-ribbon-body]')
      const bold = page.locator('.ribbon-body button[aria-label="Bold"]')
      await expect(bold).toBeVisible({ timeout: 15_000 })
      // no group folds into a button: the band fits, or it scrolls with the arrow showing at the edge that hides commands
      await expect
        .poll(
          async () =>
            (await band.evaluate((el) => el.scrollWidth - el.clientWidth)) > 1 ===
            (await page.locator('.ribbon-edge-end').isVisible()),
        )
        .toBe(true)

      const stage = page.locator('.stage-wrap').first()
      await stage.click()
      await page.keyboard.type('ab')
      const editor = page.locator('.slide-text-editor')
      await expect(editor).toBeFocused()
      await page.keyboard.press('Shift+ArrowLeft')

      // the Font group is on the band itself, a sideways scroll away at most
      await bold.scrollIntoViewIfNeeded({ timeout: 15_000 })
      await expect(editor).toBeFocused()
      await bold.click({ timeout: 15_000 })
      await expect(editor).toBeFocused()
      await expect(editor.locator('b, strong, [style*="font-weight"]')).toHaveText('b')

      // a font name and a size typed into the group's own fields
      const fontName = page.locator('.ribbon-body input.rb-font-input')
      await fontName.click()
      await page.keyboard.type('Georgia')
      await expect(fontName).toHaveValue('Georgia')
      await page.keyboard.press('Enter')
      const fontSize = page.locator('.ribbon-body input.rb-size-input:not(.rb-font-input)')
      await fontSize.click()
      await page.keyboard.type('40')
      await page.keyboard.press('Enter')
      await expect(editor.locator('[style*="Georgia"], font[face*="Georgia"]')).toHaveText('b')
      await expect(editor.locator('[style*="Georgia"] [style*="font-size"]')).toHaveText('b')

      // leave by the bottom corner of the stage, clear of anything the ribbon has open
      const stageBox = (await stage.boundingBox())!
      await stage.click({ position: { x: 5, y: stageBox.height - 5 } })
      await expect(editor).toHaveCount(0)
      await expect.poll(async () => (await boxOf(page)).text).toBe('ab')
      await page.evaluate(() => window.slidesApi.save())
    } finally {
      app.process().kill('SIGKILL')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}

for (const layout of LAYOUTS) {
  test(`at the minimum window width every tab fits or scrolls under its edge arrow, and the AI group stays on the band (${layout.name})`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir } = await openDeck({ width: 720, height: 700 }, layout.platform)
    try {
      const band = page.locator('[data-ribbon-body]')
      const aiGroup = page.locator('.ribbon-body [data-ribbon-group="ai"]')
      await expect(aiGroup.locator('button').first()).toBeVisible({ timeout: 15_000 })
      const width = await page.evaluate(() => window.innerWidth)
      expect(width).toBeLessThanOrEqual(760)

      // the tabs that switch the band: File, where there is one, opens a menu instead
      const strip = page.locator('.ribbon-tab-scroller .ribbon-tab')
      const tabs = await strip.allTextContents()
      expect(tabs[0]?.trim()).toBe('Home')
      for (const name of [...tabs.slice(1), tabs[0]!]) {
        const tab = strip.filter({ hasText: new RegExp(`^${name.trim()}$`) })
        await tab.click()
        await expect(tab).toHaveClass(/active/)
        // the strip scrolls by whole pixels: a hairline of the label may stay under its edge
        await expect(tab).toBeInViewport({ ratio: 0.95 })
        // the band fits, or it scrolls with the arrow showing at the edge that hides commands
        await expect
          .poll(
            async () =>
              (await band.evaluate((el) => el.scrollWidth - el.clientWidth)) > 1 ===
              (await page.locator('.ribbon-edge-end').isVisible()),
            { message: name },
          )
          .toBe(true)
      }
      await expect(strip.first()).toHaveClass(/active/)

      await page.locator('.stage-wrap').first().click()
      await page.keyboard.type('ab')
      const editor = page.locator('.slide-text-editor')
      await expect(editor).toBeFocused()

      // Genspark AI is one split button on the band; its ⌄ lists the one-click AI actions
      const entry = aiGroup.locator('button.rb-big.rb-split.ai-entry')
      await expect(entry).toHaveCount(1)
      await expect(entry).toContainText('Genspark')
      await entry.scrollIntoViewIfNeeded()
      await expect(entry).toBeInViewport()
      const caret = aiGroup.locator('.rb-caret-hit[aria-label="Genspark"]')
      await caret.click()
      const menu = aiGroup.locator('.rb-drop.rb-menu.rb-ai-menu')
      await expect(menu).toBeVisible()
      await expect(menu.getByRole('menuitem')).toHaveText([
        'AI Beautify',
        'AI Fact Check',
        'AI Image',
        'Create Narrated Video',
        'Generate short film',
      ])
      const beautify = menu.getByRole('menuitem', { name: 'AI Beautify' })
      await expect(beautify).toBeInViewport()
      await expect(beautify).toBeEnabled()
      await expect(editor).toBeFocused()
    } finally {
      app.process().kill('SIGKILL')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}
