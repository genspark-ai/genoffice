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
 * A shape with an equation as PowerPoint writes it (the shape inside an
 * mc:AlternateContent, <a14:m> a child of the paragraph): the equation is drawn
 * as one picture in the line, is one unit in the text editor, keeps its bytes
 * through a text edit beside it (its Fallback then says the same as text), and
 * takes its wrapper with it when deleted.
 * Insert > Equation writes one the same way: a built-in or typed LaTeX, in a
 * text box of its own or at the caret of the text being edited, and a
 * double-click on it brings its formula back. Commands are sent as the menu
 * bar sends them, so the window's width does not matter.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const X = 457200
const Y = 228600
const W = 5486400
const H = 1371600
const SLIDE_W = 9144000
const SLIDE_H = 5143500

const RPR =
  '<a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math" ' +
  'panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr>'
const mr = (text: string): string => `<m:r>${RPR}<m:t>${text}</m:t></m:r>`
const MATH =
  `<a14:m><m:oMath ${M}>${mr('x')}${mr('=')}` +
  `<m:f><m:fPr><m:ctrlPr>${RPR}</m:ctrlPr></m:fPr><m:num>${mr('a')}</m:num>` +
  `<m:den>${mr('b')}</m:den></m:f></m:oMath></a14:m>`

const run = (text: string): string => `<a:r><a:rPr lang="en-US" sz="2400"/><a:t>${text}</a:t></a:r>`

const shape = (spPr: string, body: string, locks = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Formula"/>' +
  `<p:cNvSpPr>${locks}</p:cNvSpPr><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${X}" y="${Y}"/><a:ext cx="${W}" cy="${H}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</p:spPr>${body}</p:sp>`

const FORMULA =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">' +
  shape(
    '<a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill>',
    `<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p>${run('Ratio ')}${MATH}${run(' holds')}</a:p></p:txBody>`,
  ) +
  '</mc:Choice><mc:Fallback>' +
  shape(
    '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>',
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:noFill/></a:rPr>' +
      '<a:t> </a:t></a:r></a:p></p:txBody>',
    '<a:spLocks noTextEdit="1"/>',
  ) +
  '</mc:Fallback></mc:AlternateContent>'

async function buildPptx(path: string, shapes: string): Promise<void> {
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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst>` +
      '<p:sldId id="256" r:id="rId1"/>' +
      `</p:sldIdLst><p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
      `${shapes}</p:spTree></p:cSld></p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function open(
  name: string,
  shapes = FORMULA,
): Promise<{ app: ElectronApplication; page: Page; dir: string; pptx: string }> {
  const dir = await mkdtemp(join(tmpdir(), `genoffice-${name}-`))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, shapes)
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

async function close(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** a point of the slide, given in EMU, in window coordinates */
async function slidePoint(page: Page, x: number, y: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + (x / SLIDE_W) * r.w, r.y + (y / SLIDE_H) * r.h]
}

interface DrawnRun {
  text: string
  equation: boolean
  image: string
  width: number
  height: number
  x: number
}

/** the runs of the shape's first line as the main process laid them out */
const drawnRuns = (page: Page): Promise<DrawnRun[]> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const node = slide?.nodes.find((n) => n.type === 'shape' || n.type === 'text')
    const text = node && (node.type === 'shape' || node.type === 'text') ? node.text : undefined
    return (text?.lines[0]?.runs ?? []).map((r) => ({
      text: r.text,
      equation: !!r.equation,
      image: (r.image ?? '').slice(0, 26),
      width: r.widthPx,
      height: (r.ascentPx ?? 0) + (r.equation?.descentPx ?? 0),
      x: r.x,
    }))
  })

const slide1 = async (pptx: string): Promise<string> =>
  (await JSZip.loadAsync(await readFile(pptx))).file('ppt/slides/slide1.xml')!.async('string')

/** opens the selected shape for typing, the caret right after its equation */
async function editAfterEquation(page: Page): Promise<void> {
  await page.keyboard.press('F2')
  await expect(page.locator('.slide-text-editor')).toHaveCount(1)
  await expect(page.locator('.slide-text-editor [data-equation]')).toHaveCount(1)
  await page.evaluate(() => {
    const unit = document.querySelector('.slide-text-editor [data-equation]')!
    const range = document.createRange()
    range.setStartAfter(unit)
    range.collapse(true)
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
  })
}

test('an equation from PowerPoint is drawn in its line and survives a text edit beside it', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('equation-kept')
  try {
    // the Choice is the shape: its text and fill, not the Fallback's
    const runs = await drawnRuns(page)
    const at = runs.findIndex((r) => r.equation)
    expect(runs.filter((r) => r.equation)).toHaveLength(1)
    const textOf = (part: DrawnRun[]) => part.map((r) => r.text).join('')
    expect(textOf(runs.slice(0, at)).trim()).toBe('Ratio')
    expect(textOf(runs.slice(at + 1)).trim()).toBe('holds')
    const eq = runs[at]!
    expect(eq.text).toBe('x=a/b')
    expect(eq.image).toBe('data:image/svg+xml;base64,')
    // a fraction stands taller than a line of this text, and the text goes on after it
    expect(eq.height).toBeGreaterThan(eq.width / 4)
    expect(runs[at + 1]!.x).toBeGreaterThanOrEqual(eq.x + eq.width - 0.5)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-equation-drawn.png' })

    await page.mouse.click(...(await slidePoint(page, X + W / 2, Y + H * 0.85)))
    await editAfterEquation(page)
    const unit = page.locator('.slide-text-editor [data-equation]')
    await expect(unit).toHaveAttribute('contenteditable', 'false')
    await expect(unit.locator('img')).toHaveCount(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-equation-in-editor.png' })
    await page.keyboard.type(' always')
    await page.keyboard.press('Escape')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    await expect.poll(async () => (await drawnRuns(page)).filter((r) => r.equation).length).toBe(1)
    await expect
      .poll(async () =>
        (await drawnRuns(page))
          .filter((r) => !r.equation)
          .map((r) => r.text)
          .join(' '),
      )
      .toContain('always')

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    expect(xml).toContain(MATH)
    expect(xml.match(/<a14:m>/g)).toHaveLength(1)
    // typed after the equation: in a run of its own or at the head of the run that follows
    expect(xml).toMatch(/<\/a14:m><a:r>.*?<a:t> always/)
    // the Fallback now says what the Choice says, as text: the copy of the shape before
    // the edit (its red fill stands for PowerPoint's picture) is gone
    expect(xml).toMatch(/<mc:Fallback><p:sp>.*<a:t>x=a\/b<\/a:t>/)
    expect(xml).toMatch(/<mc:Fallback><p:sp>.*always/)
    expect(xml).not.toContain('FF0000')
  } finally {
    await close(app, dir)
  }
})

test('Backspace after an equation in the editor takes the whole equation', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('equation-deleted')
  try {
    await page.mouse.click(...(await slidePoint(page, X + W / 2, Y + H * 0.85)))
    await editAfterEquation(page)
    await page.keyboard.press('Backspace')
    await expect(page.locator('.slide-text-editor [data-equation]')).toHaveCount(0)
    await page.keyboard.press('Escape')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    await expect.poll(async () => (await drawnRuns(page)).some((r) => r.equation)).toBe(false)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    // a shape with no equation left is a plain shape again
    expect(xml).not.toContain('<a14:m')
    expect(xml).not.toContain('mc:AlternateContent')
    expect(xml).toContain('<a:t>Ratio </a:t>')
    expect(xml).toMatch(/<a:t> ?holds<\/a:t>/)
    expect(xml).toContain('DDEBF7')
  } finally {
    await close(app, dir)
  }
})

test('an equation copied in the text editor and pasted beside itself is two equations in the file', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('equation-copied')
  const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
  try {
    await page.mouse.click(...(await slidePoint(page, X + W / 2, Y + H * 0.85)))
    await page.keyboard.press('F2')
    const units = page.locator('.slide-text-editor [data-equation]')
    await expect(units).toHaveCount(1)
    // the equation alone is selected, copied, and pasted right after itself
    await page.evaluate(() => {
      const unit = document.querySelector('.slide-text-editor [data-equation]')!
      const range = document.createRange()
      range.selectNode(unit)
      const selection = window.getSelection()!
      selection.removeAllRanges()
      selection.addRange(range)
    })
    await page.keyboard.press(`${mod}+c`)
    await page.evaluate(() => window.getSelection()!.collapseToEnd())
    await page.keyboard.press(`${mod}+v`)
    await expect(units).toHaveCount(2)
    // where the paste put the copy differs by platform: a failure below shows it
    const pasted = await page.evaluate(() =>
      document
        .querySelector('.slide-text-editor')!
        .innerHTML.replace(/ (src|style|data-omml)="[^"]*"/g, ''),
    )
    await page.keyboard.press('Escape')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    await expect
      .poll(async () => (await drawnRuns(page)).filter((r) => r.equation).length, {
        message: `editor after the paste: ${pasted}`,
      })
      .toBe(2)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    const choice = xml.slice(0, xml.indexOf('<mc:Fallback'))
    expect(choice.split(MATH)).toHaveLength(3)
  } finally {
    await close(app, dir)
  }
})

/** a command as the menu bar and the ribbon send it */
const sendCommand = (app: ElectronApplication, cmd: string): Promise<void> =>
  app.evaluate(({ BrowserWindow }, cmd) => {
    BrowserWindow.getAllWindows()[0]?.webContents.send('slides:menu', cmd, '', false)
  }, cmd)

const BUILT_INS = [
  'Area of Circle',
  'Binomial Theorem',
  'Expansion of a sum',
  'Fourier Series',
  'Pythagorean Theorem',
  'Quadratic Formula',
  'Taylor Expansion',
  'Trig Identity 1',
  'Trig Identity 2',
]

test('Insert > Equation puts a built-in equation in a text box of its own, written as PowerPoint writes it', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('equation-new', '')
  try {
    await sendCommand(app, 'insert-equation')
    const dialog = page.getByRole('dialog', { name: 'Insert Equation' })
    await expect(dialog).toBeVisible()
    await expect(dialog.locator('.eq-item .eq-label')).toHaveText(BUILT_INS)
    const insert = dialog.getByRole('button', { name: 'Insert', exact: true })
    await expect(insert).toBeDisabled()
    await dialog.locator('.eq-item', { hasText: 'Quadratic Formula' }).click()
    await expect(dialog.locator('.eq-latex')).toHaveValue(/\\frac\{-b\\pm\\sqrt/)
    await expect(dialog.locator('.eq-live math')).toHaveCount(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-equation-dialog.png' })
    await insert.click()
    await expect(dialog).toHaveCount(0)
    await expect.poll(async () => (await drawnRuns(page)).filter((r) => r.equation).length).toBe(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-equation-inserted.png' })

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    expect(xml).toMatch(
      /<mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/,
    )
    expect(xml).toContain('<p:cNvSpPr txBox="1"/>')
    expect(xml).toMatch(
      /<a:bodyPr wrap="none"[^>]*lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit\/>/,
    )
    expect(xml).toMatch(
      /<a:p><a14:m><m:oMathPara [^>]*><m:oMathParaPr><m:jc m:val="centerGroup"\/>/,
    )
    expect(xml).toContain('<m:rad>')
    expect(xml.match(/<a14:m>/g)).toHaveLength(1)
    expect(xml).toMatch(/<mc:Fallback><p:sp>.*noTextEdit="1"/)
  } finally {
    await close(app, dir)
  }
})

const PLAIN = shape(
  '<a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill>',
  `<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p>${run('before after')}</a:p></p:txBody>`,
)

test('with text open the equation goes in at the caret; a double-click on it brings its formula back', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('equation-inline', PLAIN)
  try {
    await page.mouse.click(...(await slidePoint(page, X + W / 2, Y + H * 0.85)))
    await page.keyboard.press('F2')
    await expect(page.locator('.slide-text-editor')).toHaveCount(1)
    // the caret right after the first word
    await page.evaluate(() => {
      const word = document.querySelector('.slide-text-editor [data-layout-fragment]')!
      const range = document.createRange()
      range.setStartAfter(word)
      range.collapse(true)
      const selection = window.getSelection()!
      selection.removeAllRanges()
      selection.addRange(range)
    })
    await sendCommand(app, 'insert-equation')
    const dialog = page.getByRole('dialog', { name: 'Insert Equation' })
    await expect(dialog).toBeVisible()
    await dialog.locator('.eq-latex').fill('a^2')
    await dialog.locator('.eq-latex').press('Enter')
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(async () => {
        const runs = await drawnRuns(page)
        const at = runs.findIndex((r) => r.equation)
        const text = (part: DrawnRun[]) =>
          part
            .map((r) => r.text)
            .join('')
            .trim()
        return at < 0 ? null : [text(runs.slice(0, at)), runs[at]!.text, text(runs.slice(at + 1))]
      })
      .toEqual(['before', 'a^2', 'after'])
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)

    // open the text again and double-click the equation. The shape came back from the
    // commit under a new id, which the window may not have taken yet: a press that
    // names the old one opens nothing, so it is repeated until the editor is there
    const unit = page.locator('.slide-text-editor [data-equation]')
    await expect
      .poll(
        async () => {
          if (!(await page.locator('.slide-text-editor').count())) {
            await page.mouse.click(...(await slidePoint(page, X + W / 2, Y + H * 0.85)))
            await page.keyboard.press('F2')
          }
          return unit.count()
        },
        { timeout: 30_000 },
      )
      .toBe(1)
    await unit.dblclick()
    const edit = page.getByRole('dialog', { name: 'Edit Equation' })
    await expect(edit).toBeVisible()
    await expect(edit.locator('.eq-latex')).toHaveValue(/a.*2/)
    await edit.locator('.eq-latex').fill('\\frac{a}{b}')
    await edit.getByRole('button', { name: 'OK', exact: true }).click()
    await expect(edit).toHaveCount(0)
    await expect
      .poll(async () => (await drawnRuns(page)).find((r) => r.equation)?.text ?? null)
      .toBe('a/b')

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    expect(xml).toMatch(/<mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/)
    expect(xml).toMatch(/<a:t>before ?<\/a:t><\/a:r><a14:m><m:oMath /)
    expect(xml).toContain('<m:f>')
    expect(xml.match(/<a14:m>/g)).toHaveLength(1)
    expect(xml).toMatch(/<mc:Fallback><p:sp>.*<a:t>a\/b<\/a:t>/)
  } finally {
    await close(app, dir)
  }
})
