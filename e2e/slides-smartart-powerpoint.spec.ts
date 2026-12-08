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
 * A diagram PowerPoint made: in a layout this app also has, SmartArt Design edits it under
 * the layout part the file came with; in any other layout its text is edited in the shapes
 * the file drew and the rest of the tab is greyed. Nothing is written until an edit.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const DGM = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
const DSP = 'xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const OFFICE = 'urn:microsoft.com/office/officeart/2005/8'
const CT = 'application/vnd.openxmlformats-officedocument.drawingml'
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

const WORDS = ['Plan', 'Build', 'Ship']
const guid = (kind: string, i: number) => `{${kind.repeat(8)}-0000-4000-8000-00000000000${i}}`
const DOC = guid('D', 0)
const EMPTY = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>'

/** The data part as PowerPoint writes one: nodes, transitions, and a presentation point for each node */
const dataXml = (layout: string) =>
  `${DECL}<dgm:dataModel ${DGM} ${A}><dgm:ptLst>` +
  `<dgm:pt modelId="${DOC}" type="doc"><dgm:prSet loTypeId="${OFFICE}/layout/${layout}" loCatId="process" qsTypeId="${OFFICE}/quickstyle/simple1" qsCatId="simple" csTypeId="${OFFICE}/colors/accent1_2" csCatId="accent1"/><dgm:spPr/>${EMPTY}</dgm:pt>` +
  WORDS.map(
    (word, i) =>
      `<dgm:pt modelId="${guid('A', i)}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${word}</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></dgm:t></dgm:pt>` +
      `<dgm:pt modelId="${guid('B', i)}" type="parTrans" cxnId="${guid('C', i)}"><dgm:prSet/><dgm:spPr/>${EMPTY}</dgm:pt>` +
      `<dgm:pt modelId="${guid('E', i)}" type="sibTrans" cxnId="${guid('C', i)}"><dgm:prSet/><dgm:spPr/>${EMPTY}</dgm:pt>`,
  ).join('') +
  WORDS.map(
    (_w, i) =>
      `<dgm:pt modelId="${guid('F', i)}" type="pres"><dgm:prSet presAssocID="${guid('A', i)}" presName="node" presStyleLbl="node1" presStyleIdx="${i}" presStyleCnt="3"/><dgm:spPr/></dgm:pt>`,
  ).join('') +
  '</dgm:ptLst><dgm:cxnLst>' +
  WORDS.map(
    (_w, i) =>
      `<dgm:cxn modelId="${guid('C', i)}" srcId="${DOC}" destId="${guid('A', i)}" srcOrd="${i}" destOrd="0" parTransId="${guid('B', i)}" sibTransId="${guid('E', i)}"/>` +
      `<dgm:cxn modelId="${guid('9', i)}" type="presOf" srcId="${guid('A', i)}" destId="${guid('F', i)}" srcOrd="0" destOrd="0" presId="${OFFICE}/layout/${layout}"/>`,
  ).join('') +
  `</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt ${DSP} relId="rId6" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`

/** A drawing of three boxes named after the presentation points, as PowerPoint names its shapes */
const DRAWING =
  `${DECL}<dsp:drawing ${DGM} ${DSP} ${A}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>` +
  WORDS.map(
    (word, i) =>
      `<dsp:sp modelId="${guid('F', i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>` +
      `<dsp:spPr><a:xfrm><a:off x="${i * 2500000}" y="600000"/><a:ext cx="2000000" cy="1200000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>` +
      '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></dsp:spPr>' +
      '<dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></dsp:style>' +
      `<dsp:txBody><a:bodyPr anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2400"/><a:t>${word}</a:t></a:r><a:endParaRPr lang="en-US" sz="2400"/></a:p></dsp:txBody>` +
      `<dsp:txXfrm><a:off x="${i * 2500000}" y="600000"/><a:ext cx="2000000" cy="1200000"/></dsp:txXfrm></dsp:sp>`,
  ).join('') +
  '</dsp:spTree></dsp:drawing>'

// a part under PowerPoint's id with no definition of anyone's in it: the id is all that is read
const layoutXml = (layout: string) =>
  `${DECL}<dgm:layoutDef ${DGM} ${A} uniqueId="${OFFICE}/layout/${layout}"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="process" pri="1000"/></dgm:catLst>` +
  '<dgm:layoutNode name="stub"><dgm:alg type="sp"/><dgm:shape><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:layoutDef>'
const COLORS =
  `${DECL}<dgm:colorsDef ${DGM} ${A} uniqueId="${OFFICE}/colors/accent1_2"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst>` +
  '<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat"><a:srgbClr val="4472C4"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:srgbClr val="FFFFFF"/></dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst/><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>'
const QUICK_STYLE =
  `${DECL}<dgm:styleDef ${DGM} ${A} uniqueId="${OFFICE}/quickstyle/simple1"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>` +
  '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>' +
  '<dgm:styleLbl name="node1"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/>' +
  '<dgm:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></dgm:style></dgm:styleLbl></dgm:styleDef>'

const FRAME =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Diagram 3"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
  '<p:xfrm><a:off x="914400" y="1371600"/><a:ext cx="7315200" cy="2400000"/></p:xfrm>' +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds ${DGM} r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/></a:graphicData></a:graphic></p:graphicFrame>`

const PARTS = ['colors', 'data', 'drawing', 'layout', 'quickStyle'] as const
type Part = (typeof PARTS)[number]
const partsOf = (layout: string): Record<Part, string> => ({
  colors: COLORS,
  data: dataXml(layout),
  drawing: DRAWING,
  layout: layoutXml(layout),
  quickStyle: QUICK_STYLE,
})

async function buildPptx(path: string, layout: string, data?: string): Promise<void> {
  const zip = new JSZip()
  const kind = (part: Part) =>
    part === 'drawing'
      ? 'application/vnd.ms-office.drawingml.diagramDrawing+xml'
      : `${CT}.diagram${part === 'quickStyle' ? 'Style' : part[0]!.toUpperCase() + part.slice(1)}+xml`
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      PARTS.map(
        (part) => `<Override PartName="/ppt/diagrams/${part}1.xml" ContentType="${kind(part)}"/>`,
      ).join('') +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>` +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/></Relationships>`,
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${FRAME}</p:spTree></p:cSld></p:sld>`,
  )
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId2" Type="${OFFICE_DOC}/diagramData" Target="../diagrams/data1.xml"/>` +
      `<Relationship Id="rId3" Type="${OFFICE_DOC}/diagramLayout" Target="../diagrams/layout1.xml"/>` +
      `<Relationship Id="rId4" Type="${OFFICE_DOC}/diagramQuickStyle" Target="../diagrams/quickStyle1.xml"/>` +
      `<Relationship Id="rId5" Type="${OFFICE_DOC}/diagramColors" Target="../diagrams/colors1.xml"/>` +
      '<Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>' +
      '</Relationships>',
  )
  for (const [part, xml] of Object.entries({ ...partsOf(layout), ...(data ? { data } : {}) }))
    zip.file(`ppt/diagrams/${part}1.xml`, xml)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(
  layout: string,
  data?: string,
): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-smartart-powerpoint-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, layout, data)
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

/** Save, then the diagram parts of the saved package by kind; a part it does not have reads as empty */
async function savedParts(
  page: Page,
  pptx: string,
): Promise<Record<Part, string> & { names: string[] }> {
  await page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const names = Object.keys(zip.files)
    .filter((n) => n.startsWith('ppt/diagrams/') && n.endsWith('.xml'))
    .sort()
  const out = { names } as Record<Part, string> & { names: string[] }
  for (const part of PARTS) {
    const name = names.find((n) => n.includes(`/${part}`))
    out[part] = name ? await zip.file(name)!.async('string') : ''
  }
  return out
}
const texts = (xml: string) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])
const count = (xml: string, re: RegExp) => xml.match(re)?.length ?? 0
const pick = { timeout: 15_000 }
const ctl = (page: Page, id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)

async function selectDiagram(page: Page): Promise<void> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
  await page.keyboard.press('ControlOrMeta+a')
  const tab = page.locator('.ribbon-tab', { hasText: /^SmartArt Design$/ })
  await expect(tab).toBeVisible(pick)
  if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
}

async function selectDiagramTab(page: Page): Promise<void> {
  const tab = page.locator('.ribbon-tab', { hasText: /^SmartArt Design$/ })
  await expect(tab).toBeVisible(pick)
  if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
}

const outline = (page: Page) =>
  page
    .locator('.smartart-pane-line input')
    .evaluateAll((inputs) => inputs.map((el) => (el as HTMLInputElement).value))

const finish = async (app: ElectronApplication, dir: string) => {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test("a PowerPoint diagram in a layout this app has is edited from SmartArt Design under PowerPoint's own layout part, and is saved untouched until then", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck('process1')
  const made = partsOf('process1')
  try {
    await selectDiagram(page)
    // opened, selected and saved with no edit: every part is what the file came with
    const untouched = await savedParts(page, pptx)
    for (const part of PARTS) expect(untouched[part], part).toBe(made[part])

    await expect(ctl(page, 'saAddShape')).toBeEnabled()
    await expect(ctl(page, 'saColors')).toBeEnabled()
    await expect(ctl(page, 'smartart-reset')).toBeEnabled()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-powerpoint-tab.png' })

    // the Text Pane lists the items; text typed into one is in the data and in a new drawing
    await ctl(page, 'smartart-text-pane').click()
    await expect.poll(() => outline(page), pick).toEqual(WORDS)
    await page.locator('.smartart-pane-line input').nth(1).fill('Make')
    await expect
      .poll(async () => texts((await savedParts(page, pptx)).data), pick)
      .toEqual(['Plan', 'Make', 'Ship'])
    let now = await savedParts(page, pptx)
    expect(texts(now.drawing)).toEqual(['Plan', 'Make', 'Ship'])
    expect(now.layout).toBe(made.layout)
    expect(now.data).toContain(`loTypeId="${OFFICE}/layout/process1"`)
    // the drawing is this app's now: its steps are named after the nodes, with arrows between
    expect(now.drawing).toContain(`<dsp:sp modelId="${guid('A', 1)}">`)
    expect(count(now.drawing, /prst="rightArrow"/g)).toBe(2)
    // the points that present the nodes are kept
    expect(count(now.data, /type="pres"/g)).toBe(3)
    await page.locator('.smartart-pane-close').click()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)

    // Add Shape adds a step
    await page.keyboard.press('Escape')
    await selectDiagram(page)
    await ctl(page, 'saAddShape').click()
    await page.locator('[data-smartart-add="after"]').click(pick)
    await expect
      .poll(async () => count((await savedParts(page, pptx)).drawing, /prst="roundRect"/g), pick)
      .toBe(4)

    // Change Colors writes this app's colours part; PowerPoint's layout part still stands
    await selectDiagram(page)
    await ctl(page, 'saColors').click()
    await page.locator('[data-smartart-colors="accent2"]').click(pick)
    await expect
      .poll(async () => (await savedParts(page, pptx)).colors, pick)
      .toContain('uniqueId="urn:genoffice/officeart/colors/accent2"')
    now = await savedParts(page, pptx)
    expect(now.layout).toBe(made.layout)
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-powerpoint-edited.png',
    })

    // Change Layout to one of this app's: its own definition under its own id
    await ctl(page, 'saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="cycle"]').click(pick)
    await expect
      .poll(async () => (await savedParts(page, pptx)).layout, pick)
      .toContain('uniqueId="urn:genoffice/officeart/layout/basicCycle"')
    now = await savedParts(page, pptx)
    expect(texts(now.drawing).filter(Boolean)).toEqual(['Plan', 'Make', 'Ship'])
    expect(count(now.drawing, /prst="ellipse"/g)).toBe(4)
    expect(now.names).toHaveLength(5)

    // one Undo brings PowerPoint's layout part back
    await page.evaluate(() => window.slidesApi.undo())
    expect((await savedParts(page, pptx)).layout).toBe(made.layout)
  } finally {
    await finish(app, dir)
  }
})

test('a PowerPoint diagram in any other layout takes text from the Text Pane into the shapes the file drew, has the rest of SmartArt Design greyed, and converts to shapes', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck('default')
  const made = partsOf('default')
  try {
    await selectDiagram(page)
    for (const id of [
      'saAddShape',
      'smartart-add-bullet',
      'smartart-promote',
      'smartart-demote',
      'smartart-move-before',
      'smartart-move-after',
      'saLayouts',
      'saColors',
      'smartart-reset',
    ])
      await expect(ctl(page, id), id).toBeDisabled()
    // PowerPoint offers Right to Left on every layout
    await expect(ctl(page, 'smartart-right-to-left')).toBeEnabled()
    await expect(ctl(page, 'smartart-text-pane')).toBeEnabled()
    await expect(ctl(page, 'saConvert')).toBeEnabled()
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-powerpoint-text-only.png',
    })

    await ctl(page, 'smartart-text-pane').click()
    await expect.poll(() => outline(page), pick).toEqual(WORDS)
    const second = page.locator('.smartart-pane-line input').nth(1)
    await second.fill('Make')
    await expect
      .poll(async () => texts((await savedParts(page, pptx)).data), pick)
      .toEqual(['Plan', 'Make', 'Ship'])
    // the drawing is the file's, with the one text changed where it stood
    let now = await savedParts(page, pptx)
    expect(now.drawing).toBe(made.drawing.replace('<a:t>Build</a:t>', '<a:t>Make</a:t>'))
    expect(now.layout).toBe(made.layout)
    expect(now.colors).toBe(made.colors)
    // Enter and Tab make no item here
    await second.press('Enter')
    await second.press('Tab')
    await expect.poll(() => outline(page), pick).toEqual(['Plan', 'Make', 'Ship'])
    await page.locator('.smartart-pane-close').click()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)

    // Convert to Shapes needs the drawing alone: a group of the three boxes, no diagram part
    await page.keyboard.press('Escape')
    await selectDiagram(page)
    await ctl(page, 'saConvert').click()
    await page.locator('[data-smartart-convert="shapes"]').click(pick)
    await expect.poll(async () => (await savedParts(page, pptx)).names, pick).toEqual([])
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(count(slide, /<p:grpSp>/g)).toBe(1)
    expect(slide).not.toContain('graphicFrame')
    expect(texts(slide)).toEqual(['Plan', 'Make', 'Ship'])

    // one Undo brings the diagram back with the text it had, a second the text it came with
    await page.evaluate(() => window.slidesApi.undo())
    now = await savedParts(page, pptx)
    expect(now.names).toHaveLength(5)
    expect(texts(now.drawing)).toEqual(['Plan', 'Make', 'Ship'])
    await page.evaluate(() => window.slidesApi.undo())
    now = await savedParts(page, pptx)
    expect(now.drawing).toBe(made.drawing)
    expect(now.data).toBe(made.data)
  } finally {
    await finish(app, dir)
  }
})

/**
 * The data part of a picture list as PowerPoint writes one: a row a node with a point for
 * its picture place and one for its text, a space between two rows, all under one point.
 */
const pictureListData = (): string => {
  const layout = `${OFFICE}/layout/vList3`
  const pres = (id: string, of: string, name: string, more = ' presStyleCnt="0"') =>
    `<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${of}" presName="${name}"${more}/><dgm:spPr/></dgm:pt>`
  const cxn = (n: number, type: string, src: string, dest: string, ord: number) =>
    `<dgm:cxn modelId="${guid('8', n)}" type="${type}" srcId="${src}" destId="${dest}" srcOrd="${ord}" destOrd="0" presId="${layout}"/>`
  const row = (i: number) => `{77777777-0000-4000-8000-0000000000${i}0}`
  const place = (i: number) => `{77777777-0000-4000-8000-0000000000${i}1}`
  const text = (i: number) => `{77777777-0000-4000-8000-0000000000${i}2}`
  const gap = (i: number) => `{77777777-0000-4000-8000-0000000000${i}3}`
  const root = '{77777777-0000-4000-8000-000000000099}'
  const points =
    pres(root, DOC, 'linearFlow') +
    WORDS.map(
      (_w, i) =>
        pres(row(i), guid('A', i), 'composite') +
        pres(
          place(i),
          guid('A', i),
          'imgShp',
          ` presStyleLbl="fgImgPlace1" presStyleIdx="${i}" presStyleCnt="3"`,
        ) +
        pres(
          text(i),
          guid('A', i),
          'txShp',
          ` presStyleLbl="node1" presStyleIdx="${i}" presStyleCnt="3"`,
        ) +
        (i < WORDS.length - 1 ? pres(gap(i), guid('E', i), 'spacing') : ''),
    ).join('')
  let n = 0
  const cxns =
    cxn(n++, 'presOf', DOC, root, 0) +
    WORDS.map(
      (_w, i) =>
        cxn(n++, 'presOf', guid('A', i), text(i), 0) +
        cxn(n++, 'presParOf', root, row(i), 2 * i) +
        cxn(n++, 'presParOf', row(i), place(i), 0) +
        cxn(n++, 'presParOf', row(i), text(i), 1) +
        (i < WORDS.length - 1 ? cxn(n++, 'presParOf', root, gap(i), 2 * i + 1) : ''),
    ).join('')
  const plain = dataXml('vList3')
  return (
    plain
      // the one point a node the plain fixture has gives way to the tree
      .replace(/<dgm:pt modelId="[^"]+" type="pres">[\s\S]*?<\/dgm:pt>/g, '')
      .replace(/<dgm:cxn [^>]*type="presOf"[^>]*\/>/g, '')
      .replace('</dgm:ptLst>', `${points}</dgm:ptLst>`)
      .replace('</dgm:cxnLst>', `${cxns}</dgm:cxnLst>`)
  )
}

test("a picture list PowerPoint made takes a picture in a place of its own and keeps it through Add Shape, under PowerPoint's own layout part", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('vList3', pictureListData())
  try {
    const picture = join(dir, 'photo.png')
    await writeFile(
      picture,
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    await app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, picture)
    await selectDiagram(page)
    // the icon in the middle of the second row's round place, where this app lays the list out
    const rel = (await page.locator('.stage-rel').first().boundingBox())!
    await page.mouse.click(rel.x + rel.width * 0.2522, rel.y + rel.height * 0.5)
    const filled = `<dgm:prSet presAssocID="${guid('A', 1)}" presName="imgShp" presStyleLbl="fgImgPlace1" presStyleIdx="1" presStyleCnt="3"/><dgm:spPr><a:blipFill>`
    await expect.poll(async () => (await savedParts(page, pptx)).data, pick).toContain(filled)
    let saved = await savedParts(page, pptx)
    // PowerPoint's own points, none added or renamed, and its layout part as it came
    expect(count(saved.data, /type="pres"/g)).toBe(12)
    expect(saved.layout).toBe(layoutXml('vList3'))
    expect(count(saved.drawing, /<a:blipFill>/g)).toBe(1)

    // a shape added after the item, which stays picked: the tree is completed with a row of the same points
    await selectDiagramTab(page)
    await ctl(page, 'saAddShape').click()
    await page.locator('[data-smartart-add="after"]').click(pick)
    await expect
      .poll(async () => count((await savedParts(page, pptx)).data, /type="pres"/g), pick)
      .toBe(16)
    saved = await savedParts(page, pptx)
    expect(saved.data).toContain(filled.replace('presStyleCnt="3"', 'presStyleCnt="4"'))
    expect(count(saved.data, /presName="composite"/g)).toBe(4)
    expect(count(saved.data, /presName="spacing"/g)).toBe(3)
    expect(count(saved.data, /<a:blip /g)).toBe(1)
    expect(saved.layout).toBe(layoutXml('vList3'))
    const zip = await JSZip.loadAsync(await readFile(pptx))
    for (const part of ['data', 'drawing'])
      expect(
        await zip.file(`ppt/diagrams/_rels/${part}1.xml.rels`)?.async('string'),
        part,
      ).toContain('../media/image')
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-powerpoint-picture.png',
    })
  } finally {
    await finish(app, dir)
  }
})
