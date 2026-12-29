import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Canvas and slide show keys as in PowerPoint for Mac: Tab walks the objects,
 * Option+arrow turns one, Enter and F2 open its text; in the show N / P /
 * Delete move, H plays a hidden slide, A hides the pointer, the pen takes the
 * clicks, and - ends the show.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, text: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody>` +
  '</p:sp>'

const slideXml = (boxes: string, hidden = false): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}${hidden ? ' show="0"' : ''}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

async function buildPptx(path: string): Promise<void> {
  const slides = [
    slideXml(box(4, 'One', 457200) + box(5, 'Two', 6858000)),
    slideXml(box(4, 'Second', 457200)),
    slideXml(box(4, 'Hidden', 457200), true),
    slideXml(box(4, 'Last', 457200)),
  ]
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      slides
        .map(
          (_, i) =>
            `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
        )
        .join('') +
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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst>` +
      slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      slides
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  slides.forEach((xml, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, xml))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
): Promise<{ app: ElectronApplication; page: Page }> {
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
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page }
}

/** clicks an item of the application menu, wherever it is nested under `top` */
const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<string> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === label) return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = find(menu?.submenu?.items ?? [])
      if (!item) return 'missing'
      if (!item.enabled) return 'disabled'
      item.click()
      return 'clicked'
    },
    [top, label] as const,
  )

/** slide 1's nth object: its rotation and its text */
const objectAt = (page: Page, index: number) =>
  page.evaluate(async (index) => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[index]
    return {
      rotation: node?.box.rotationDeg ?? 0,
      text: (node && 'text' in node ? (node.text?.lines ?? []) : [])
        .map((l) => l.runs.map((r) => r.text).join(''))
        .join('\n'),
    }
  }, index)

test('Tab walks the objects, Option+arrow turns one, Enter selects its text and F2 puts the caret after it', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-canvas-keys-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const { app, page } = await launch(dir, pptx)
  try {
    const stage = page.locator('.stage-wrap').first()
    const editor = page.locator('.slide-text-editor')
    const rotation = (index: number) => async () => (await objectAt(page, index)).rotation
    const text = (index: number) => async () => (await objectAt(page, index)).text
    // an empty corner of the stage: nothing selected, the keys go to the canvas
    await stage.click({ position: { x: 5, y: 5 } })

    await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(rotation(0)).toBe(15)
    await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowLeft')
    await expect.poll(rotation(1)).toBe(345)
    expect(await rotation(0)()).toBe(15)
    // past the last object the walk starts again; Shift+Tab walks back
    await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowLeft')
    await expect.poll(rotation(0)).toBe(0)
    await page.keyboard.press('Shift+Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(rotation(1)).toBe(0)

    // Enter: the whole text is selected, so typing replaces it
    await page.keyboard.press('Enter')
    await expect(editor).toBeFocused()
    await page.keyboard.type('New')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await expect.poll(text(1)).toBe('New')
    // Esc left the shape selected; F2: the caret sits after the text
    await page.keyboard.press('F2')
    await expect(editor).toBeFocused()
    await page.keyboard.type('er')
    await page.keyboard.press('F2')
    await expect(editor).toHaveCount(0)
    await expect.poll(text(1)).toBe('Newer')
    // a second Esc drops the selection: Option+arrow has nothing to turn
    await page.keyboard.press('Escape')
    await page.keyboard.press('Alt+ArrowRight')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(rotation(0)).toBe(15)
    expect(await rotation(1)()).toBe(0)
  } finally {
    // the edited deck would hold a graceful close on the save prompt
    const exited = new Promise((done) => app.process().once('exit', done))
    app.process().kill('SIGKILL')
    await exited
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('the show takes N, P, Delete, H, =, the pen chord and - as PowerPoint for Mac does', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-keys-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const { app, page } = await launch(dir, pptx)
  try {
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const show = page.locator('.slideshow')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.keyboard.press('n')
    await expect(counter).toHaveText('2 / 3')
    await page.keyboard.press('p')
    await expect(counter).toHaveText('1 / 3')
    await page.keyboard.press('n')
    await expect(counter).toHaveText('2 / 3')
    // the slide after the second is hidden: H plays it, and it stays in the show
    await page.keyboard.press('h')
    await expect(counter).toHaveText('3 / 4')
    await page.keyboard.press('h')
    await expect(counter).toHaveText('3 / 4')
    await page.keyboard.press('Backspace')
    await expect(counter).toHaveText('2 / 4')

    // A alone does nothing in PowerPoint's show; = hides the pointer and shows it again
    await page.keyboard.press('a')
    await expect(show).not.toHaveClass(/ss-pointer-hidden/)
    await page.keyboard.press('=')
    await expect(show).toHaveClass(/ss-pointer-hidden/)
    await page.keyboard.press('=')
    await expect(show).not.toHaveClass(/ss-pointer-hidden/)

    // left at rest the Automatic pointer goes away after three seconds; a move brings it back
    await expect(show).toHaveClass(/ss-pointer-idle/, { timeout: 8_000 })
    const edge = (await show.boundingBox())!
    await page.mouse.move(edge.x + 40, edge.y + 40)
    await page.mouse.move(edge.x + 60, edge.y + 60)
    await expect(show).not.toHaveClass(/ss-pointer-idle/)

    // with the pen out a click does not move the show on; the arrow chord puts the pen down
    await page.keyboard.press('ControlOrMeta+p')
    const pen = page.locator('.slideshow .ss-ink-pen')
    await expect(pen).toBeVisible()
    await pen.click()
    await expect(counter).toHaveText('2 / 4')
    // the click left a dot of ink; E wipes it, so the show ends below without asking about it
    await page.keyboard.press('e')
    await page.keyboard.press('ControlOrMeta+a')
    await expect(pen).toHaveCount(0)
    // it is the arrow again, not another tool: the same click now moves the show on
    await page.mouse.click(edge.x + edge.width / 2, edge.y + edge.height / 2)
    await expect(counter).toHaveText('3 / 4')
    await page.keyboard.press('Delete')
    await expect(counter).toHaveText('2 / 4')

    await page.keyboard.press('-')
    await expect(show).toHaveCount(0)
  } finally {
    await app.close()
    await rm(dir, { recursive: true, force: true })
  }
})
