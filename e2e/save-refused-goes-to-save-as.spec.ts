/**
 * A Save the user asks for, on a file neither it nor its folder lets be
 * written: every app says what to do next in the same words and goes on to
 * Save As, which starts outside that folder and writes the copy.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { chmod, mkdtemp, readFile, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import JSZip from 'jszip'
import { onePage } from '../apps/whiteboard/tests/one-page'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

// Windows has no folder mode to refuse a new file with.
test.skip(process.platform === 'win32', 'needs POSIX permissions')

const ADVICE = 'Use Save As to save it somewhere else'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SHEET_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const SLIDE_NS =
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
  `xmlns:r="${OFFICE}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
const SLIDE_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml'

const packageRels = (target: string) =>
  `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="${target}"/></Relationships>`

async function workbook(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${SHEET_TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SHEET_TYPE}.worksheet+xml"/></Types>`,
  )
  zip.file('_rels/.rels', packageRels('xl/workbook.xml'))
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${SHEET_MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${SHEET_MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function deck(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/ppt/presentation.xml" ContentType="${SLIDE_TYPE}.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slides/slide1.xml" ContentType="${SLIDE_TYPE}.slide+xml"/></Types>`,
  )
  zip.file('_rels/.rels', `<?xml version="1.0"?>${packageRels('ppt/presentation.xml')}`)
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${SLIDE_NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>` +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE}/slide" Target="slides/slide1.xml"/></Relationships>`,
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${SLIDE_NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld></p:sld>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      getRange(a1: string): { getValue(): unknown; setValue(v: number): unknown }
    }
  } | null
}
const sheetOf = (page: Page) =>
  page.evaluate(() => {
    const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
      .__genofficeDebug
    return debug?.univerAPI.getActiveWorkbook()?.getActiveSheet().getRange('A1').getValue()
  })

/** The menu's own Save, the way the reader picks it */
const menuSave = (app: ElectronApplication) =>
  app.evaluate(({ Menu }) => {
    const all = (items: Electron.MenuItem[]): Electron.MenuItem[] =>
      items.flatMap((item) => [item, ...all(item.submenu?.items ?? [])])
    all(Menu.getApplicationMenu()!.items)
      .find((item) => /^(Cmd|Command)OrC(trl|ontrol)\+S$/i.test(String(item.accelerator ?? '')))!
      .click()
  })

interface Case {
  file: string
  url: string
  bytes: () => Promise<Buffer | string>
  /** makes one change to the open document */
  edit: (page: Page) => Promise<void>
  save: (page: Page, app: ElectronApplication) => Promise<void>
  env?: Record<string, string>
  /** the app says it in a system message box rather than on its own page */
  saysInMessageBox?: boolean
}

const key = (page: Page) => page.keyboard.press('ControlOrMeta+s')

const CASES: Record<string, Case> = {
  Docs: {
    file: 'report.docx',
    url: '://docs/',
    bytes: () => docxWith(para('alpha bravo')),
    edit: async (page) => {
      const first = page.locator('.doc-page p', { hasText: 'alpha' }).first()
      await expect(first).toBeVisible({ timeout: 30_000 })
      await first.click()
      await page.keyboard.type(' charlie')
    },
    save: key,
  },
  Sheets: {
    file: 'book.xlsx',
    url: '://sheets/',
    bytes: workbook,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
    edit: async (page) => {
      await expect.poll(() => sheetOf(page), { timeout: 30_000 }).toBe(1)
      await page.waitForTimeout(1_500)
      await page.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
          .__genofficeDebug
        debug.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A1').setValue(7)
      })
    },
    save: async (_page, app) => {
      await app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
    },
  },
  Slides: {
    file: 'deck.pptx',
    url: '://slides/',
    bytes: deck,
    edit: async (page) => {
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      await page.evaluate(() =>
        (window as unknown as { slidesApi: SlidesApi }).slidesApi.setProperties({
          core: { subject: 'changed' },
        }),
      )
    },
    save: (_page, app) => menuSave(app),
  },
  Markdown: {
    file: 'note.md',
    url: '://markdown/',
    bytes: async () => '# Note\n\nalpha\n',
    edit: async (page) => {
      const editor = page.locator('.doc-editor')
      await expect(editor).toContainText('alpha')
      await editor.click()
      await page.keyboard.press('ControlOrMeta+End')
      await page.keyboard.type(' bravo')
    },
    save: key,
  },
  HTML: {
    file: 'page.html',
    url: '://html/',
    bytes: async () => '<!doctype html><html><body><h1>Hello</h1></body></html>\n',
    edit: async (page) => {
      await expect(page.locator('[data-ribbon-body]')).toBeVisible()
      await page.locator('.rb-view', { hasText: /Split/ }).click()
      const content = page.locator('.source-editor .cm-content')
      await content.click()
      await page.keyboard.press('ControlOrMeta+End')
      await page.keyboard.type('<!-- appended -->')
      await expect(page.locator('.status-save')).toHaveText(/Unsaved/)
    },
    save: key,
  },
  Whiteboard: {
    file: 'plan.whiteboard',
    url: '://whiteboard/',
    bytes: async () => JSON.stringify(onePage([], 'plan')),
    saysInMessageBox: true,
    edit: async (board) => {
      const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
      if (await ai.count()) await ai.click()
      await board.locator('.tools button[aria-label="Shapes"]').click()
      await board
        .locator('.popup-shapes')
        .getByRole('button', { name: 'Rectangle', exact: true })
        .click()
      await board.mouse.move(420, 260)
      await board.mouse.down()
      await board.mouse.move(540, 340, { steps: 4 })
      await board.mouse.up()
      await expect(board.locator('.text-editor')).toBeFocused()
      await board.keyboard.press('Escape')
      await expect(board.locator('[data-shape]')).toHaveCount(1)
    },
    save: key,
  },
}

for (const [app, item] of Object.entries(CASES)) {
  test(`${app}: a Save the file refuses says what to do and goes on to Save As`, async () => {
    test.setTimeout(120_000)
    const locked = await mkdtemp(join(tmpdir(), 'genoffice-refused-'))
    const elsewhere = await mkdtemp(join(tmpdir(), 'genoffice-refused-out-'))
    const path = join(locked, item.file)
    const copy = join(elsewhere, item.file)
    const source = Buffer.from(await item.bytes())
    await writeFile(path, source)
    await chmod(path, 0o444)
    await chmod(locked, 0o555)

    const video = `save-refused-${app.toLowerCase()}`
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: video,
      openFile: path,
      env: item.env,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, item.url)
      await item.edit(page)
      await launched.app.evaluate(({ dialog }, out) => {
        const chosen = new Promise<void>((done) => {
          ;(globalThis as Record<string, unknown>).chooseCopy = done
        })
        const seen = ((globalThis as Record<string, unknown>).refusedSave ??= {
          starts: [],
          details: [],
        }) as { starts: string[]; details: string[] }
        dialog.showSaveDialog = async (...args: unknown[]) => {
          const options = args[args.length - 1] as { defaultPath?: string }
          seen.starts.push(options.defaultPath ?? '')
          // as open as a reader leaves it: an answer at once puts "Saved" over the advice
          await chosen
          return { canceled: false, filePath: out }
        }
        dialog.showMessageBox = async (...args: unknown[]) => {
          const options = args[args.length - 1] as { detail?: string }
          seen.details.push(options.detail ?? '')
          return { response: 0, checkboxChecked: false }
        }
      }, copy)
      const seen = () =>
        launched.app.evaluate(
          () =>
            (globalThis as Record<string, unknown>).refusedSave as {
              starts: string[]
              details: string[]
            },
        )

      await item.save(page, launched.app)

      if (item.saysInMessageBox) {
        await expect.poll(async () => (await seen()).details.join('\n')).toContain(ADVICE)
      } else {
        await expect(page.getByText(ADVICE).first()).toBeVisible({ timeout: 30_000 })
        await page.screenshot({ path: screenshotPath(video) })
      }
      await launched.app.evaluate(() =>
        (globalThis as unknown as { chooseCopy: () => void }).chooseCopy(),
      )
      await expect
        .poll(
          () =>
            stat(copy).then(
              (s) => s.size,
              () => 0,
            ),
          { timeout: 30_000 },
        )
        .toBeGreaterThan(0)
      const { starts } = await seen()
      expect(starts).toHaveLength(1)
      // outside the folder that takes no new file, under the document's own name
      expect(dirname(starts[0]!)).not.toBe(locked)
      expect(starts[0]!.endsWith(item.file)).toBe(true)
      expect(Buffer.compare(await readFile(path), source)).toBe(0)
    } finally {
      await chmod(locked, 0o755)
      await closeAndSaveVideo(launched, video)
    }
  })
}
