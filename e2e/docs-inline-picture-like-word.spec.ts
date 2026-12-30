import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync, crc32 } from 'node:zlib'
import { launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

function png(w: number, h: number): Buffer {
  const raw = Buffer.alloc((w * 4 + 1) * h)
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) raw.set([20, 110, 200, 255], y * (w * 4 + 1) + 1 + x * 4)
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4)
    len.writeUInt32BE(data.length)
    const body = Buffer.concat([Buffer.from(type), data])
    const crc = Buffer.alloc(4)
    crc.writeUInt32BE(crc32(body) >>> 0)
    return Buffer.concat([len, body, crc])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(w, 0)
  ihdr.writeUInt32BE(h, 4)
  ihdr.set([8, 6, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

const emu = (px: number) => px * 9525
const picturePara = (w: number, h: number) =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:docPr id="1" name="Picture 1"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

async function clickMenu(app: ElectronApplication, path: string[]) {
  const click = () =>
    app.evaluate(({ Menu }, path) => {
      let items = Menu.getApplicationMenu()?.items
      let item: Electron.MenuItem | undefined
      for (const label of path) {
        item = items?.find((candidate) => candidate.label === label)
        items = item?.submenu?.items
      }
      if (!item?.enabled) return false
      item.click()
      return true
    }, path)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

/** the document as text: one entry per block, pictures as <pic>, the selection marked */
const snap = (page: Page) =>
  page.evaluate(() => {
    const { editor } = (window as never as { __aidocs: { editor: any } }).__aidocs
    const { doc, selection } = editor.state
    const out: string[] = []
    doc.forEach((node: any, pos: number) => {
      let s = ''
      const mark = (p: number) => {
        if (selection.empty && selection.from === p) s += '|'
        else if (!selection.empty && selection.from === p) s += '['
        if (!selection.empty && selection.to === p) s += ']'
      }
      if (node.type.name === 'docProtected') {
        mark(pos)
        s += `{BLOCK:${node.attrs.blockType}${node.attrs.imageWrap ? ':' + node.attrs.imageWrap : ''}}`
        mark(pos + node.nodeSize)
      } else if (node.isTextblock) {
        let p = pos + 1
        mark(p)
        node.forEach((child: any) => {
          if (child.isText) {
            for (const ch of child.text) {
              s += ch
              p += 1
              mark(p)
            }
          } else {
            s +=
              child.type.name === 'docInlineImage'
                ? `<pic${child.attrs.wrap ? ':' + child.attrs.wrap : ''}>`
                : `<${child.type.name}>`
            p += child.nodeSize
            mark(p)
          }
        })
        s = `${node.type.name === 'docParagraph' ? 'P' : node.type.name}(${node.attrs.align ?? ''})"${s}"`
      } else s = node.type.name
      out.push(s)
    })
    return `${out.join(' / ')}   sel=${selection.constructor.name === 'NodeSelection' || selection.node ? 'node' : selection.empty ? 'caret' : 'range'}`
  })

async function open(body: string): Promise<{ launched: LaunchedApp; page: Page; dir: string }> {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-inline-picture-')))
  const docPath = join(dir, 'doc.docx')
  writeFileSync(docPath, await docxWith(body))
  writeFileSync(join(dir, 'photo.png'), png(200, 100))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-inline-picture-like-word',
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.doc-page p', { hasText: 'alpha' }).first()).toBeVisible({
    timeout: 30_000,
  })
  return { launched, page, dir }
}

/** caret into "alpha beta gamma" after "alpha " */
async function caretMidText(page: Page) {
  await page.locator('.doc-page p', { hasText: 'alpha' }).first().click()
  await page.keyboard.press('Home')
  for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowRight')
}

const copyBitmap = (app: ElectronApplication) =>
  app.evaluate(({ clipboard, nativeImage }) => {
    const pixels = Buffer.alloc(200 * 100 * 4, 0)
    for (let i = 0; i < pixels.length; i += 4) pixels.set([0, 120, 220, 255], i)
    clipboard.clear()
    clipboard.writeImage(nativeImage.createFromBitmap(pixels, { width: 200, height: 100 }))
  })

const TEXT = para('alpha beta gamma') + para('second paragraph here')
const close = (l: LaunchedApp) => l.app.evaluate(({ app }) => app.exit(0)).catch(() => {})

async function insertIcon(app: ElectronApplication, page: Page) {
  await clickMenu(app, ['Insert', 'Icons…'])
  const dialog = page.locator('.icons-dialog')
  await expect(dialog).toBeVisible()
  await dialog.locator('.icons-dialog-cell[data-icon="person"]').click()
  await dialog.locator('button.primary').click()
  await expect(dialog).toBeHidden()
}

async function insertFromFile(app: ElectronApplication, page: Page, dir: string) {
  await app.evaluate(
    ({ dialog }, picked) => {
      dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [picked] })) as never
    },
    join(dir, 'photo.png'),
  )
  await clickMenu(app, ['Insert', 'Pictures', 'Picture from File…'])
  const modal = page.locator('.modal, [role="dialog"]').first()
  await expect(modal).toBeVisible()
  await modal.locator('button.primary').first().click()
  await expect(modal).toBeHidden()
}

const keys = async (page: Page, ...ks: string[]) => {
  for (const k of ks) await page.keyboard.press(k)
  await page.waitForTimeout(150)
}

const REST = ' / P()"second paragraph here"'
const sel = (kind: string) => `   sel=${kind}`
const shows = (page: Page, doc: string, kind: string) =>
  expect.poll(() => snap(page), { timeout: 10_000 }).toBe(doc + sel(kind))

test('a picture goes into the caret paragraph as a character, whichever way it is inserted', async () => {
  test.setTimeout(180_000)
  const { launched, page, dir } = await open(TEXT)
  try {
    await caretMidText(page)
    await insertFromFile(launched.app, page, dir)
    // Insert > Picture leaves it selected; typing takes its place like any selection
    await shows(page, 'P()"alpha [<pic>]beta gamma"' + REST, 'node')
    await keys(page, 'ControlOrMeta+z')
    await shows(page, 'P()"alpha |beta gamma"' + REST, 'caret')

    await copyBitmap(launched.app)
    await keys(page, 'ControlOrMeta+v')
    // a paste leaves the caret after it
    await shows(page, 'P()"alpha <pic>|beta gamma"' + REST, 'caret')
    await page.keyboard.type('X')
    await shows(page, 'P()"alpha <pic>X|beta gamma"' + REST, 'caret')
    await keys(page, 'ControlOrMeta+z', 'ControlOrMeta+z')
    await shows(page, 'P()"alpha |beta gamma"' + REST, 'caret')

    await insertIcon(launched.app, page)
    await shows(page, 'P()"alpha [<pic>]beta gamma"' + REST, 'node')
  } finally {
    await close(launched)
  }
})

test('an empty paragraph keeps its place and its alignment when a picture goes into it', async () => {
  test.setTimeout(120_000)
  const { launched, page, dir } = await open(
    para('alpha beta gamma') +
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>' +
      para('second paragraph here'),
  )
  try {
    await page.locator('.doc-page p').nth(1).click()
    await insertFromFile(launched.app, page, dir)
    await shows(page, 'P()"alpha beta gamma" / P(center)"[<pic>]"' + REST, 'node')
  } finally {
    await close(launched)
  }
})

test('the caret stands before and after a picture alone in its paragraph, and the keys treat it as a character', async () => {
  test.setTimeout(180_000)
  const { launched, page } = await open(
    para('alpha beta gamma') + picturePara(200, 100) + para('second paragraph here'),
  )
  try {
    const pic = page.locator('.doc-page img:not(.ProseMirror-separator)').first()
    await expect(pic).toBeVisible()
    const ABOVE = 'P()"alpha beta gamma" / '
    await page.locator('.doc-page p', { hasText: 'alpha' }).first().click()
    await keys(page, 'End', 'ArrowRight')
    await shows(page, ABOVE + 'P()"|<pic>"' + REST, 'caret')
    // one press crosses it
    await keys(page, 'ArrowRight')
    await shows(page, ABOVE + 'P()"<pic>|"' + REST, 'caret')
    await keys(page, 'ArrowLeft')
    await page.keyboard.type('L')
    await shows(page, ABOVE + 'P()"L|<pic>"' + REST, 'caret')
    await keys(page, 'ControlOrMeta+z')

    const box = (await pic.boundingBox())!
    await page.mouse.click(box.x + box.width + 60, box.y + box.height / 2)
    await shows(page, ABOVE + 'P()"<pic>|"' + REST, 'caret')

    // Backspace at the start of the next paragraph joins it to the picture's, which stays
    await page.locator('.doc-page p', { hasText: 'second' }).first().click()
    await keys(page, 'Home', 'Backspace')
    await shows(page, ABOVE + 'P()"<pic>|second paragraph here"', 'caret')
    await keys(page, 'ControlOrMeta+z')

    // Enter takes the place of the selected picture
    await pic.click()
    await shows(page, ABOVE + 'P()"[<pic>]"' + REST, 'node')
    await keys(page, 'Enter')
    await shows(page, ABOVE + 'P()"" / P()"|"' + REST, 'caret')
    await keys(page, 'ControlOrMeta+z')

    await pic.click()
    await keys(page, 'ControlOrMeta+e')
    await shows(page, ABOVE + 'P(center)"[<pic>]"' + REST, 'node')
  } finally {
    await close(launched)
  }
})

test('a dragged picture lands at the nearest text position, also from off every line', async () => {
  test.setTimeout(180_000)
  const { launched, page } = await open(
    para('alpha beta gamma') +
      picturePara(200, 100) +
      para('second paragraph here') +
      para('last one'),
  )
  try {
    const pic = page.locator('.doc-page img:not(.ProseMirror-separator)').first()
    await expect(pic).toBeVisible()
    const drag = async (to: () => Promise<[number, number]>) => {
      const b = (await pic.boundingBox())!
      const [tx, ty] = await to()
      await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2)
      await page.mouse.down()
      await page.mouse.move(b.x + b.width / 2 + 6, b.y + b.height / 2 + 6, { steps: 2 })
      await page.mouse.move(tx, ty, { steps: 10 })
      await expect(page.locator('.doc-inline-move-caret')).toBeVisible()
      await page.mouse.up()
    }
    const boxOf = async (text: string) =>
      (await page.locator('.doc-page p', { hasText: text }).first().boundingBox())!
    const START =
      'P()"alpha beta gamma" / P()"[<pic>]" / P()"second paragraph here" / P()"last one"'

    // below the last paragraph: the end of its text; the picture's own paragraph stays, empty
    await drag(async () => {
      const t = await boxOf('last one')
      return [t.x + 300, t.y + t.height + 120]
    })
    await shows(
      page,
      'P()"alpha beta gamma" / P()"" / P()"second paragraph here" / P()"last one[<pic>]"',
      'node',
    )
    await keys(page, 'ControlOrMeta+z')
    await shows(page, START, 'node')

    // the page margin beside the first paragraph: the start of its line
    await drag(async () => {
      const t = await boxOf('alpha')
      return [t.x - 40, t.y + t.height / 2]
    })
    await shows(
      page,
      'P()"[<pic>]alpha beta gamma" / P()"" / P()"second paragraph here" / P()"last one"',
      'node',
    )
  } finally {
    await close(launched)
  }
})

test('a picture alone in its paragraph is still a character of it after a save and reopen', async () => {
  test.setTimeout(180_000)
  const { launched, page, dir } = await open(TEXT)
  try {
    await page.locator('.doc-page p', { hasText: 'alpha' }).first().click()
    await keys(page, 'End', 'Enter')
    await insertFromFile(launched.app, page, dir)
    await shows(page, 'P()"alpha beta gamma" / P()"[<pic>]"' + REST, 'node')
    await keys(page, 'ControlOrMeta+s')
    await expect
      .poll(() => page.evaluate(() => document.title), { timeout: 15_000 })
      .not.toMatch(/^[\u2022*]/)
  } finally {
    await close(launched)
  }
  const again = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-inline-picture-like-word',
    openFile: join(dir, 'doc.docx'),
  })
  try {
    const page = await waitForPageWithUrl(again.app, '://docs/')
    await expect(page.locator('.doc-page img.doc-inline-img')).toHaveCount(1, { timeout: 30_000 })
    await page.locator('.doc-page p', { hasText: 'alpha' }).first().click()
    await keys(page, 'End', 'ArrowRight')
    await page.keyboard.type('Fig')
    await shows(page, 'P()"alpha beta gamma" / P()"Fig|<pic>"' + REST, 'caret')
  } finally {
    await close(again)
  }
})
