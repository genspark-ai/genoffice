import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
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
 * Animation leftovers and equations in the notes:
 * - an effect the file builds by letter (p:iterate with a wait) keeps its bytes and plays
 *   letter after letter in the preview;
 * - the motion path of the picked effect is drawn on the slide, is moved by dragging it, and
 *   Effect Options > Path > Edit Points lets its points be dragged, each change one undo step;
 * - an equation in the speaker notes is shown as an equation in the notes pane and on the
 *   Notes Page, and typing beside it keeps it an equation in the file.
 * Positions are worked out from the slide's own box, so the window's width does not matter.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const A14 = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDE_W = 9144000
const SLIDE_H = 5143500

const sp = (id: number, name: string, x: number, y: number, fill: string, body: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="3657600" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>` +
  `<p:txBody><a:bodyPr wrap="none" anchor="t"/><a:lstStyle/>${body}</p:txBody></p:sp>`

const SHAPES =
  sp(
    2,
    'Letters',
    457200,
    228600,
    '',
    '<a:p><a:r><a:rPr lang="en-US" sz="6000" b="1"/><a:t>HHHH</a:t></a:r></a:p>',
  ) +
  sp(
    3,
    'Mover',
    457200,
    2286000,
    '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>',
    '<a:p><a:endParaRPr lang="en-US"/></a:p>',
  )

const effect = (id: number, attrs: string, iterate: string, behaviours: string): string =>
  `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
  `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
  `<p:par><p:cTn id="${id + 2}" ${attrs} fill="hold" grpId="0" nodeType="clickEffect">` +
  `<p:stCondLst><p:cond delay="0"/></p:stCondLst>${iterate}<p:childTnLst>${behaviours}</p:childTnLst>` +
  '</p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'

/** a Fade built by letter, a second and a half between letters, then a straight path to the right */
const TIMING =
  '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
  '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
  effect(
    3,
    'presetID="10" presetClass="entr" presetSubtype="0"',
    '<p:iterate type="lt"><p:tmAbs val="1500"/></p:iterate>',
    '<p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>' +
      '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>' +
      '<p:to><p:strVal val="visible"/></p:to></p:set>' +
      '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>' +
      '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:animEffect>',
  ) +
  effect(
    8,
    'presetID="0" presetClass="path" presetSubtype="0"',
    '',
    '<p:animMotion origin="layout" path="M 0 0 L 0.25 0 E" pathEditMode="relative"><p:cBhvr>' +
      '<p:cTn id="11" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl>' +
      '<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>' +
      '</p:cBhvr></p:animMotion>',
  ) +
  '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
  '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>' +
  '</p:childTnLst></p:cTn></p:par></p:tnLst>' +
  '<p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="3" grpId="0"/></p:bldLst></p:timing>'

const mr = (text: string): string => `<m:r><m:t>${text}</m:t></m:r>`
const MATH =
  `<a14:m ${A14}><m:oMath ${M}>${mr('x')}${mr('=')}` +
  `<m:f><m:num>${mr('a')}</m:num><m:den>${mr('b')}</m:den></m:f></m:oMath></a14:m>`
const note = (text: string): string => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`
const NOTES_BODY = `<a:p>${note('Recall ')}${MATH}${note(' first')}</a:p><a:p>${note('second line')}</a:p>`

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  const tree = (shapes: string): string =>
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr/>${shapes}</p:spTree></p:cSld>`
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>' +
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
      '<p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}>${tree(SHAPES)}${TIMING}</p:sld>`,
  )
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/notesSlide" Target="../notesSlides/notesSlide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/notesSlides/notesSlide1.xml',
    `<?xml version="1.0"?><p:notes ${P} ${R} ${A}>` +
      tree(
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/>' +
          '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
          '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>' +
          `<p:txBody><a:bodyPr/><a:lstStyle/>${NOTES_BODY}</p:txBody></p:sp>`,
      ) +
      '</p:notes>',
  )
  zip.file(
    'ppt/notesSlides/_rels/notesSlide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="../slides/slide1.xml"/>` +
      '</Relationships>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-anim-builds-'))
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
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
}

/** a deck left unsaved asks before closing, and nobody answers: the process is ended instead */
async function endDeck(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<boolean> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = menu?.submenu?.items.find((entry) => entry.label === label)
      item?.click()
      return !!item
    },
    [top, label] as const,
  )

/** a point given as fractions of the slide, in window coordinates */
async function slidePoint(page: Page, fx: number, fy: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]!
    // the stage is the slide plus an equal margin on every side
    const scale = (stage.width - stage.height) / (slide!.widthPx - slide!.heightPx)
    const margin = (stage.width - scale * slide!.widthPx) / 2
    return {
      x: stage.x + margin,
      y: stage.y + margin,
      w: slide!.widthPx * scale,
      h: slide!.heightPx * scale,
    }
  })
  return [r.x + fx * r.w, r.y + fy * r.h]
}

const MOVER = { x: (457200 + 1828800) / SLIDE_W, y: (2286000 + 457200) / SLIDE_H }

async function selectMover(page: Page): Promise<void> {
  const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
  await expect(async () => {
    await page.mouse.click(...(await slidePoint(page, MOVER.x, MOVER.y)))
    await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
  }).toPass({ timeout: 20_000 })
}

const openTab = (page: Page, name: string): Promise<void> =>
  page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page.locator('.ribbon-body button').filter({ hasText: label }).first()
  const folded = page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first()
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  return control
}

/** a narrow window has the folded group's panel open under the menu: one more Escape each */
async function closeRibbonPanels(page: Page): Promise<void> {
  const open = page.locator('.ribbon-body .rb-drop')
  for (let i = 0; i < 3 && (await open.count()) > 0; i++) await page.keyboard.press('Escape')
  await expect(open).toHaveCount(0)
}

async function drag(page: Page, from: [number, number], to: [number, number]): Promise<void> {
  await page.mouse.move(...from)
  await page.mouse.down()
  for (let i = 1; i <= 8; i++) {
    await page.mouse.move(
      from[0] + ((to[0] - from[0]) * i) / 8,
      from[1] + ((to[1] - from[1]) * i) / 8,
    )
  }
  await page.mouse.up()
}

const pathOf = (page: Page): Promise<number[]> =>
  page.evaluate(async () => {
    const path = (await window.slidesApi.getAnimations(0))[1]?.motionPath ?? ''
    return (path.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number)
  })

test('an effect the file builds by letter keeps its build and plays letter after letter in the preview', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const read = await page.evaluate(async () =>
      (await window.slidesApi.getAnimations(0)).map((a) => ({
        effect: a.effect,
        units: a.buildUnits ?? null,
        iterate: /<p:iterate type="lt"><p:tmAbs val="1500"\/><\/p:iterate>/.test(a.presetXml ?? ''),
      })),
    )
    expect(read).toEqual([
      { effect: 'fade', units: 4, iterate: true },
      { effect: 'motionPath', units: null, iterate: false },
    ])

    // ink under the first and under the last letter of the line, as the preview draws it
    const ink = (): Promise<{ first: number; last: number } | null> =>
      page.evaluate(async () => {
        const slide = (await window.slidesApi.getRenderSlides())?.[0]
        const canvas = document.querySelector<HTMLCanvasElement>('.anim-preview-overlay canvas')
        const node = slide?.nodes[0]
        const text = node && (node.type === 'shape' || node.type === 'text') ? node.text : undefined
        const run = text?.lines[0]?.runs[0]
        if (!slide || !canvas || !node || !text || !run) return null
        const k = canvas.width / slide.widthPx
        const line = text.lines[0]!
        const dark = (from: number, to: number): number => {
          const x = (node.box.x + text.insets.l + run.x + run.widthPx * from) * k
          const w = run.widthPx * (to - from) * k
          const y = (node.box.y + text.insets.t + line.top) * k
          const data = canvas
            .getContext('2d')!
            .getImageData(
              Math.round(x),
              Math.round(y),
              Math.round(w),
              Math.round(line.height * k),
            ).data
          let n = 0
          for (let i = 0; i < data.length; i += 4) if (data[i]! < 128 && data[i + 3]! > 128) n++
          return n
        }
        return { first: dark(0.02, 0.23), last: dark(0.77, 0.98) }
      })

    await openTab(page, 'Animations')
    await page
      .locator('.ribbon-body button.rb-split')
      .filter({ hasText: /^Preview$/ })
      .locator('.rb-split-main')
      .click({ timeout: 15_000 })
    // the overlay is first drawn as the slide stands, then the run starts with the line not in yet
    await expect
      .poll(
        async () => {
          const at = await ink()
          return at ? at.first + at.last : -1
        },
        { timeout: 20_000, intervals: [50] },
      )
      .toBe(0)
    // the first letter is in while the last, four and a half seconds behind it, is not there yet
    let seen: { first: number; last: number } | null = null
    await expect
      .poll(
        async () => {
          seen = await ink()
          return seen?.first ?? 0
        },
        { timeout: 20_000, intervals: [100] },
      )
      .toBeGreaterThan(50)
    expect(seen!.last).toBe(0)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-anim-by-letter.png' })
    await expect.poll(async () => (await ink())?.last ?? 0, { timeout: 30_000 }).toBeGreaterThan(50)
    await expect(page.locator('.anim-preview-overlay')).toHaveCount(0, { timeout: 30_000 })

    // saved as it came
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await (
      await JSZip.loadAsync(await readFile(pptx))
    )
      .file('ppt/slides/slide1.xml')!
      .async('string')
    expect(xml).toContain('<p:iterate type="lt"><p:tmAbs val="1500"/></p:iterate>')
  } finally {
    await endDeck(app, dir)
  }
})

test("the picked effect's motion path is drawn on the slide: dragging it moves it, Effect Options > Edit Points moves its points, and each change undoes", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await selectMover(page)
    await openTab(page, 'Animations')
    await expect.poll(() => pathOf(page)).toEqual([0, 0, 0.25, 0])

    // the path starts at the middle of its object: its own middle is an eighth of the slide to the right
    const mid = await slidePoint(page, MOVER.x + 0.125, MOVER.y)
    const down = await slidePoint(page, MOVER.x + 0.125, MOVER.y + 0.2)
    await drag(page, mid, down)
    await expect
      .poll(async () => (await pathOf(page)).map((v) => Math.round(v * 100) / 100))
      .toEqual([0, 0.2, 0.25, 0.2])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-motion-path-moved.png' })

    const options = await ribbonControl(page, 'animAdvanced', /^Effect Options$/)
    await options.click({ timeout: 15_000 })
    const menu = page.locator('[data-anim-effect-options]')
    await expect(menu.locator('button[data-anim-path-edit]')).toHaveText('Edit Points')
    await expect(menu.locator('button[data-anim-path-edit]')).not.toHaveClass(/active/)
    await menu.locator('button[data-anim-path-edit]').click({ timeout: 15_000 })

    // the end point alone goes up; the start stays
    const end = await slidePoint(page, MOVER.x + 0.25, MOVER.y + 0.2)
    const up = await slidePoint(page, MOVER.x + 0.25, MOVER.y + 0.05)
    await drag(page, end, up)
    await expect
      .poll(async () => (await pathOf(page)).map((v) => Math.round(v * 100) / 100))
      .toEqual([0, 0.2, 0.25, 0.05])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-motion-path-points.png' })

    await options.click({ timeout: 15_000 })
    await expect(menu.locator('button[data-anim-path-edit]')).toHaveClass(/active/)
    // Escape with the menu open closes the menu: Edit Points stays on, the selection stays as it is
    const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
    const selected = await formatTab.count()
    await page.keyboard.press('Escape')
    await expect(menu).toHaveCount(0)
    await closeRibbonPanels(page)
    await expect(formatTab).toHaveCount(selected)
    await (await ribbonControl(page, 'animAdvanced', /^Effect Options$/)).click({ timeout: 15_000 })
    await expect(menu.locator('button[data-anim-path-edit]')).toHaveClass(/active/)
    await page.keyboard.press('Escape')
    await expect(menu).toHaveCount(0)
    await closeRibbonPanels(page)
    // with no menu open Escape leaves Edit Points and the effect stays picked
    await page.keyboard.press('Escape')
    await (await ribbonControl(page, 'animAdvanced', /^Effect Options$/)).click({ timeout: 15_000 })
    await expect(menu.locator('button[data-anim-path-edit]')).not.toHaveClass(/active/)
    await page.keyboard.press('Escape')
    await expect(menu).toHaveCount(0)
    await closeRibbonPanels(page)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await (
      await JSZip.loadAsync(await readFile(pptx))
    )
      .file('ppt/slides/slide1.xml')!
      .async('string')
    const saved = /<p:animMotion\b[^>]*\bpath="([^"]*)"/.exec(xml)?.[1] ?? ''
    expect(
      (saved.match(/-?\d+(?:\.\d+)?/g) ?? []).map((v) => Math.round(Number(v) * 100) / 100),
    ).toEqual([0, 0.2, 0.25, 0.05])

    // one step back is the path before its point was dragged, another the path before it was moved
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect
      .poll(async () => (await pathOf(page)).map((v) => Math.round(v * 100) / 100))
      .toEqual([0, 0.2, 0.25, 0.2])
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(() => pathOf(page)).toEqual([0, 0, 0.25, 0])
  } finally {
    await endDeck(app, dir)
  }
})

test('an equation in the speaker notes is shown as an equation in the notes pane and on the Notes Page, and stays one when text is typed beside it', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pane = page.locator('.notes-pane')
    if ((await pane.count()) === 0) expect(await clickMenu(app, 'View', 'Notes')).toBe(true)
    const box = pane.locator('.notes-rich')
    await expect(box).toBeVisible({ timeout: 15_000 })
    await expect(box.locator('.notes-eq math')).toHaveCount(1)
    await expect(pane.locator('textarea')).toHaveCount(0)
    // the reading is not spelled out beside the equation
    await expect(box).not.toContainText('x=a/b')
    await expect(box).toContainText('Recall')
    await expect(box).toContainText('second line')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-notes-equation.png' })

    // typed at the end of the notes
    await box.evaluate((el) => {
      el.focus()
      const range = document.createRange()
      range.selectNodeContents(el)
      range.collapse(false)
      const selection = window.getSelection()!
      selection.removeAllRanges()
      selection.addRange(range)
    })
    await page.keyboard.type(' kept')
    await page.mouse.click(...(await slidePoint(page, 0.9, 0.9)))
    await expect
      .poll(() => page.evaluate(() => window.slidesApi.getNotes(0)))
      .toBe('Recall x=a/b first\nsecond line kept')
    await expect(box.locator('.notes-eq math')).toHaveCount(1)

    expect(await clickMenu(app, 'View', 'Notes Page')).toBe(true)
    const sheet = page.locator('.notes-page .notes-page-text')
    await expect(sheet).toBeVisible()
    await expect(sheet.locator('.notes-eq math')).toHaveCount(1)
    await expect(sheet).toContainText('second line kept')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-notes-page-equation.png' })
    expect(await clickMenu(app, 'View', 'Normal')).toBe(true)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const notes = await (
      await JSZip.loadAsync(await readFile(pptx))
    )
      .file('ppt/notesSlides/notesSlide1.xml')!
      .async('string')
    expect(notes.match(/<a14:m\b/g)).toHaveLength(1)
    expect(notes).toContain('second line kept')
  } finally {
    await endDeck(app, dir)
  }
})
