import { createHash } from 'node:crypto'
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { parseDocx, scanBody } from '../packages/docx-engine/src'
import JSZip from 'jszip'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import {
  CHARS_PER_BLOCK,
  HUGE_DOC_REFUSE_WEIGHT,
  LARGE_DOC_READ_ONLY_WEIGHT,
} from '../apps/docs/src/renderer/large-document'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

type DocsWindow = Window & {
  __aidocs: { editor: Editor; save(): Promise<unknown> }
  __resumeOpeningParse(): void
  __failOpeningParse(): void
  __docsParseStats: { inline: number; worker: number }
  __openingParseComplete: boolean
  __openingCaretOnClick?: { text: string; offset: number }
  __openingSaveComplete?: boolean
  __openingSaveResult?: unknown
}

for (const mode of ['resume', 'worker failure', 'retry failure'] as const) {
  test(`staged import protects a pre-parse edit after ${mode}`, async () => {
    test.setTimeout(90_000)
    const dir = await mkdtemp(join(tmpdir(), 'docs-queued-open-'))
    const file = join(dir, 'opening-verification.docx')
    await copyFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'), file)
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      env: { FORAOFFICE_DOCS_TEST_HOLD_IMPORT: '1' },
      videoDir: 'docs-queued-open',
    })
    try {
      await launched.page.evaluate(
        (path) =>
          (
            window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
          ).aiOffice.openPath(path),
        file,
      )
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      const paper = page.locator('[data-model-viewport]')
      const paragraph = paper.locator('.ProseMirror p').filter({ hasText: 'FVP1-EDIT-START' })
      await expect(paragraph.first()).toBeVisible()
      const point = await paragraph.first().evaluate((el) => {
        const range = document.createRange()
        range.selectNodeContents(el)
        const last = [...range.getClientRects()].filter((rect) => rect.width > 0).at(-1)!
        document.addEventListener(
          'click',
          () => {
            const host = window as DocsWindow
            const { $head } = host.__aidocs.editor.state.selection
            host.__openingCaretOnClick = {
              text: $head.parent.textContent,
              offset: $head.parentOffset,
            }
          },
          { once: true, capture: true },
        )
        return { x: last.right - 0.25, y: (last.top + last.bottom) / 2, text: el.textContent! }
      })
      await page.mouse.click(point.x, point.y)
      const caret = () =>
        page.evaluate(() => {
          const { $head } = (window as DocsWindow).__aidocs.editor.state.selection
          return { text: $head.parent.textContent, offset: $head.parentOffset }
        })
      expect(await page.evaluate(() => (window as DocsWindow).__openingCaretOnClick)).toEqual({
        text: point.text,
        offset: point.text.length,
      })
      expect(await page.evaluate(() => (window as DocsWindow).__openingParseComplete)).toBe(false)
      expect(
        await page.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent),
      ).not.toContain('FVP1-FINAL')
      const position = await caret()
      const expected =
        position.text.slice(0, position.offset) + 'x' + position.text.slice(position.offset)
      await page.keyboard.insertText('x')
      await expect(
        paper.locator('.ProseMirror p').filter({ hasText: expected }).first(),
      ).toBeVisible()
      await paper.evaluate((host) => {
        const tally = { maxTables: 0 }
        const measure = () => {
          tally.maxTables = Math.max(
            tally.maxTables,
            host.querySelectorAll('.ProseMirror table').length,
          )
        }
        const observer = new MutationObserver(measure)
        observer.observe(host, { childList: true, subtree: true })
        Reflect.set(window, '__openingViewportTally', { tally, observer })
        measure()
      })
      const originalBytes = await readFile(file)
      await page.evaluate(() => {
        const host = window as DocsWindow
        host.__openingSaveComplete = false
        void host.__aidocs.save().then((result) => {
          host.__openingSaveResult = result
          host.__openingSaveComplete = true
        })
      })
      await page.waitForTimeout(180)
      expect(await page.evaluate(() => (window as DocsWindow).__openingSaveComplete)).toBe(false)
      expect((await readFile(file)).equals(originalBytes)).toBe(true)
      const inlineBefore = await page.evaluate(() => (window as DocsWindow).__docsParseStats.inline)
      const retry =
        mode === 'retry failure'
          ? page.waitForEvent('worker', {
              predicate: (worker) => worker.url().includes('parse-worker-'),
            })
          : undefined
      await page.evaluate((completion) => {
        const host = window as DocsWindow
        if (completion === 'resume') host.__resumeOpeningParse()
        else host.__failOpeningParse()
      }, mode)
      if (retry) {
        const replacement = await retry
        await replacement.evaluate(() => {
          setTimeout(() => {
            throw new Error('Interrupted retry for this test')
          }, 0)
        })
      }
      await expect
        .poll(() => page.evaluate(() => (window as DocsWindow).__openingSaveComplete), {
          timeout: 45_000,
        })
        .toBe(true)
      expect(await page.evaluate(() => (window as DocsWindow).__docsParseStats.inline)).toBe(
        inlineBefore,
      )
      if (mode === 'retry failure') {
        expect(await page.evaluate(() => (window as DocsWindow).__openingSaveResult)).toBe(false)
        expect((await readFile(file)).equals(originalBytes)).toBe(true)
        const visible = await page.evaluate(
          () => (window as DocsWindow).__aidocs.editor.state.doc.textContent,
        )
        expect(visible).toContain(expected)
        expect(visible).not.toContain('FVP1-FINAL')
        return
      }
      expect(await page.evaluate(() => (window as DocsWindow).__openingSaveResult)).toBe(true)
      await expect(paper).toHaveAttribute('aria-busy', 'false', { timeout: 45_000 })
      expect(
        await page.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent),
      ).toContain('FVP1-FINAL')
      const savedBytes = await readFile(file)
      const saved = await parseDocx(new Uint8Array(savedBytes))
      expect(saved.blocks.map((block) => block.runs?.map((run) => run.text).join(''))).toContain(
        expected,
      )
      expect(
        saved.blocks.some((block) => block.runs?.some((run) => run.text.includes('FVP1-FINAL'))),
      ).toBe(true)
      const original = await parseDocx(new Uint8Array(originalBytes))
      const body = (input: typeof original) =>
        input.blocks.map((block) => block.runs?.map((run) => run.text).join(''))
      const expectedBody = body(original)
      expectedBody[expectedBody.indexOf(position.text)] = expected
      expect(body(saved)).toEqual(expectedBody)
      const maxViewportTables = await page.evaluate(() => {
        const report = Reflect.get(window, '__openingViewportTally')
        report.observer.disconnect()
        return report.tally.maxTables as number
      })
      console.log('mounted tables during import', maxViewportTables)
      expect(maxViewportTables).toBeLessThan(16)
      const tailXml = (input: typeof original) =>
        createHash('sha256')
          .update(JSON.stringify(input.blocks.slice(32).map((block) => block.originalXml)))
          .digest('hex')
      expect(tailXml(saved)).toBe(tailXml(original))
      const originalZip = await JSZip.loadAsync(originalBytes)
      const savedZip = await JSZip.loadAsync(savedBytes)
      const preservedParts = Object.keys(originalZip.files).filter(
        (name) => /^word\/(?:media\/|header|footer)/.test(name) && !originalZip.files[name].dir,
      )
      for (const part of preservedParts) {
        const source = await originalZip.file(part)!.async('nodebuffer')
        const result = await savedZip.file(part)!.async('nodebuffer')
        expect(result.equals(source), part).toBe(true)
      }
      await page.evaluate(() => (window as DocsWindow).__aidocs.editor.commands.undo())
      expect(
        await page.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent),
      ).toContain(position.text)
      expect(
        await page.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent),
      ).toContain('FVP1-FINAL')
    } finally {
      await closeAndSaveVideo(launched, 'docs-queued-open')
      await rm(dir, { recursive: true, force: true })
    }
  })
}

test('staged import presents the first page when the full body arrives before layout startup', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-opening-order-'))
  const file = join(dir, 'opening-order.docx')
  await copyFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'), file)
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-opening-order',
  })
  try {
    await launched.app.evaluate(({ session }) => {
      const requests = session.defaultSession.webRequest
      requests.onBeforeRequest({ urls: ['genoffice-app://docs/layout.html*'] }, (_, allow) => {
        Reflect.set(globalThis, 'releaseOpeningLayout', () => {
          requests.onBeforeRequest(null)
          allow({})
        })
      })
    })
    await launched.page.evaluate(
      (path) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(path),
      file,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/index.html')
    await expect
      .poll(() => page.evaluate(() => (window as DocsWindow).__openingParseComplete))
      .toBe(true)
    await expect
      .poll(() =>
        launched.app.evaluate(() => typeof Reflect.get(globalThis, 'releaseOpeningLayout')),
      )
      .toBe('function')
    await launched.app.evaluate(() => {
      Reflect.get(globalThis, 'releaseOpeningLayout')()
    })

    const openOrder = () =>
      page.evaluate(() => {
        const paint = performance.getEntriesByName('open-v2:page:content')[0]
        const tail = performance.getEntriesByName('open-v2:hydrate:attached')[0]
        return paint && tail ? paint.startTime < tail.startTime : undefined
      })
    await expect.poll(openOrder).toBe(true)
    await expect(
      page
        .locator('[data-model-viewport] .ProseMirror')
        .getByText('FVP1-FIRST', { exact: false })
        .first(),
    ).toBeVisible()
    expect(
      await page.evaluate(
        () => (window as DocsWindow).__aidocs.editor.state.doc.lastChild?.textContent,
      ),
    ).toBe('FVP1-FINAL')
  } finally {
    await closeAndSaveVideo(launched, 'docs-opening-order')
    await rm(dir, { recursive: true, force: true })
  }
})

for (const admission of ['read-only', 'refused'] as const) {
  test(`staged import does not expose an editable opening for a ${admission} document`, async () => {
    test.setTimeout(65_000)
    const dir = await mkdtemp(join(tmpdir(), 'docs-opening-admission-'))
    const file = join(dir, 'Fictional oversized catalog.docx')
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const paragraph = (text: string) =>
      '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
    const bytes = await buildDocx({
      bodyXml:
        paragraph('Fictional inventory opening.').repeat(admission === 'read-only' ? 400 : 44) +
        (admission === 'read-only'
          ? paragraph(
              'q'.repeat(Math.ceil((LARGE_DOC_READ_ONLY_WEIGHT * CHARS_PER_BLOCK) / 400)),
            ).repeat(400)
          : paragraph('q'.repeat((HUGE_DOC_REFUSE_WEIGHT + 50) * CHARS_PER_BLOCK))),
    })
    await writeFile(file, bytes)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      env: { FORAOFFICE_DOCS_TEST_HOLD_IMPORT: '1' },
      videoDir: 'docs-opening-admission',
    })
    try {
      await launched.page.evaluate(
        (path) =>
          (
            window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
          ).aiOffice.openPath(path),
        file,
      )
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect
        .poll(
          () =>
            page.evaluate(() => {
              const host = window as DocsWindow
              if (host.__openingParseComplete === false) return 'editable opening exposed'
              if (performance.getEntriesByName('open-v2:parse:returned').length)
                return 'admission decided'
              return 'waiting'
            }),
          { timeout: 48_000 },
        )
        .not.toBe('waiting')
      expect(
        await page.evaluate(() => (window as DocsWindow).__openingParseComplete),
      ).toBeUndefined()
      if (admission === 'read-only') {
        await expect(page.locator('.app')).toHaveClass(/\bread-mode\b/, { timeout: 45_000 })
        await expect
          .poll(() =>
            page.evaluate(() => {
              const editor = (window as DocsWindow).__aidocs?.editor
              return editor?.state.doc.textContent.includes('Fictional inventory opening.')
                ? editor.isEditable
                : undefined
            }),
          )
          .toBe(false)
      } else {
        expect(
          await page.evaluate(() => performance.getEntriesByName('open-v2:document:commit').length),
        ).toBe(0)
      }
      expect((await readFile(file)).equals(Buffer.from(bytes))).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'docs-opening-admission')
      await rm(dir, { recursive: true, force: true })
    }
  })
}

test('staged import completes when the opening blocks do not fill one page', async () => {
  test.setTimeout(45_000)
  const dir = await mkdtemp(join(tmpdir(), 'docs-compact-opening-'))
  const file = join(dir, 'Fictional miniature catalogue.docx')
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const fixture = await readFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'))
  const zip = await JSZip.loadAsync(fixture)
  const part = 'word/document.xml'
  const xml = await zip.file(part)!.async('string')
  const { elements } = scanBody(xml)
  const compact =
    '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="160" w:lineRule="exact"/></w:pPr>' +
    '<w:r><w:t>Imaginary miniature catalogue.</w:t></w:r></w:p>'
  zip.file(part, xml.slice(0, elements[2].start) + compact.repeat(30) + xml.slice(elements[31].end))
  await writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }))
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-compact-opening',
  })
  try {
    await launched.page.evaluate(
      (path) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(path),
      file,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    // An underfilled opening has no page to paint. Its tail must still commit
    // so the compositor can produce the first page from authoritative content.
    await expect
      .poll(() =>
        page.evaluate(() => {
          const host = window as DocsWindow
          return {
            parsed: host.__openingParseComplete,
            hydrated: performance.getEntriesByName('open-v2:hydrate:attached').length,
            tail: host.__aidocs?.editor.state.doc.textContent.endsWith('FVP1-FINAL'),
          }
        }),
      )
      .toEqual({ parsed: true, hydrated: 1, tail: true })
    await expect(
      page.locator('.editor-scroll .ProseMirror').getByText('FVP1-EDIT-START', { exact: false }),
    ).toBeVisible({ timeout: 45_000 })
  } finally {
    await closeAndSaveVideo(launched, 'docs-compact-opening')
    await rm(dir, { recursive: true, force: true })
  }
})

test('staged import includes a closed cross-paragraph field in the opening revision', async () => {
  test.setTimeout(60_000)
  const dir = await mkdtemp(join(tmpdir(), 'docs-field-opening-'))
  const file = join(dir, 'Lantern inventory.docx')
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const fixture = await readFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'))
  const zip = await JSZip.loadAsync(fixture)
  const part = 'word/document.xml'
  const body = await zip.file(part)!.async('string')
  const at = scanBody(body).elements[31].start
  const across =
    '<w:p><w:r><w:t xml:space="preserve">Inventory: </w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r></w:p>' +
    '<w:p><w:r><w:instrText xml:space="preserve"> 1 = 1 </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>Two fictional lanterns.</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
  zip.file(part, body.slice(0, at) + across + body.slice(at))
  await writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }))
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    env: { FORAOFFICE_DOCS_TEST_HOLD_IMPORT: '1' },
    videoDir: 'docs-field-opening',
  })
  try {
    await launched.page.evaluate(
      (path) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(path),
      file,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const paper = page.locator('[data-model-viewport]')
    await expect(paper.getByText('FVP1-FIRST', { exact: false }).first()).toBeVisible()
    expect(await page.evaluate(() => (window as DocsWindow).__openingParseComplete)).toBe(false)
    const read = () =>
      page.evaluate(() => {
        const { doc } = (window as DocsWindow).__aidocs.editor.state
        return {
          invisible: doc.child(31).attrs.invisibleMarker,
          result: doc.child(32).attrs.fieldDisplay?.left,
          tail: doc.textContent.includes('FVP1-FINAL'),
        }
      })
    expect(await read()).toEqual({
      invisible: true,
      result: 'Inventory: Two fictional lanterns.',
      tail: false,
    })
    await page.evaluate(() => (window as DocsWindow).__resumeOpeningParse())
    await expect.poll(read).toEqual({
      invisible: true,
      result: 'Inventory: Two fictional lanterns.',
      tail: true,
    })
    await expect(paper).toHaveAttribute('aria-busy', 'false', { timeout: 45_000 })
  } finally {
    await closeAndSaveVideo(launched, 'docs-field-opening')
    await rm(dir, { recursive: true, force: true })
  }
})

for (const scenario of ['stories', 'dense page', 'ink'] as const) {
  const title =
    scenario === 'stories'
      ? 'a large document edits running margins without remounting the body'
      : scenario === 'dense page'
        ? 'a physical page with eighty paragraphs stays editable'
        : 'ink stays editable in the native drawing surface'
  test(title, async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'docs-native-handoff-'))
    const path = join(dir, 'handoff.docx')
    const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`
    const paragraph = (text: string, breakBefore = false) =>
      `<w:p>${breakBefore ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}${run(text)}</w:p>`
    const pages = ['Start here', 'Second', 'Third', 'Fourth', 'Fifth', 'Sixth']
    // Authored hidden text puts this compact fixture over the existing lite threshold.
    // Place eighty exact-height paragraphs together on one physical paper.
    const hidden = `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${'x'.repeat(445_000)}</w:t></w:r>`
    const dense = Array.from(
      { length: 80 },
      (_, i) =>
        `<w:p><w:pPr>${i ? '' : '<w:pageBreakBefore/>'}<w:spacing w:line="24" w:lineRule="exact" w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>Short ${i}</w:t></w:r></w:p>`,
    ).join('')
    await writeFile(
      path,
      await buildDocx({
        bodyXml:
          pages.map((text, i) => paragraph(text, i > 0)).join('') +
          dense +
          `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('Last')}${hidden}</w:p>`,
        sectPrXml:
          '<w:sectPr><w:pgSz w:w="10000" w:h="32000"/><w:pgMar w:top="900" w:bottom="900" w:left="900" w:right="900" w:header="360" w:footer="360"/></w:sectPr>',
        headerXml: paragraph('Authored header'),
        footerXml: paragraph('Authored footer'),
      }),
    )
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      videoDir: 'docs-native-handoff',
    })
    try {
      await launched.page.evaluate(
        (file) =>
          (
            window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
          ).aiOffice.openPath(file),
        path,
      )
      const page = await waitForPageWithUrl(launched.app, '://docs/')

      const paged = page.locator('.page-wrap[data-model-viewport][aria-busy="false"]')
      await expect(
        paged.locator('.ProseMirror p').filter({ hasText: 'Start here' }).first(),
      ).toBeVisible({ timeout: 45_000 })
      const owner = await page.evaluateHandle(() => (window as DocsWindow).__aidocs.editor)
      if (scenario === 'stories') {
        await page.locator('.editor-scroll').evaluate((el) => {
          el.scrollTop = el.scrollHeight / 7 + 100
        })
        const surface = page.locator('.page-wrap[data-model-viewport]')
        for (const kind of ['header', 'footer'] as const) {
          const strip = surface.locator(`.page-hf-${kind}[data-hf-page-idx="1"]`)
          const story = strip.locator('.page-hf-editor')
          await strip.dblclick()
          await expect(story).toBeFocused()
          await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
          await page.keyboard.insertText(` ${kind} edit`)
          await expect(story).toContainText(`Authored ${kind} ${kind} edit`)
          await page.getByRole('button', { name: 'Close Header and Footer' }).click()
          await expect(story).toHaveCount(0)
          await expect(strip).toContainText(`Authored ${kind} ${kind} edit`)
        }
        await expect(paged).toHaveCount(1)
      } else if (scenario === 'ink') {
        await page.getByRole('button', { name: 'Draw', exact: true }).first().click()
        await page
          .locator('.rb-big')
          .filter({ hasText: /^Draw$/ })
          .click()
        const native = page.locator('.page-wrap:not([data-model-viewport])')
        const overlay = native.locator('.ink-overlay.ink-active')
        await expect(overlay).toBeVisible()
        const anchor = native.locator('.ProseMirror.doc-page > p').first()
        await anchor.scrollIntoViewIfNeeded()
        const box = (await anchor.boundingBox())!
        await page.mouse.move(box.x + 16, box.y + 6)
        await page.mouse.down()
        await page.mouse.move(box.x + 40, box.y + 12, { steps: 5 })
        await page.mouse.up()
        await expect(overlay.locator('svg path').first()).toBeAttached()
      } else {
        await paged.locator('.ProseMirror p').filter({ hasText: 'Start here' }).first().click()
        await page.keyboard.insertText('EDIT')
        const savedSelection = await page.evaluate(() =>
          (window as DocsWindow).__aidocs.editor.state.selection.toJSON(),
        )
        await expect(paged).toHaveCount(1)
        await page
          .locator('.editor-scroll')
          .evaluate((el) => el.scrollTo(0, el.scrollHeight * 0.78))
        await expect(paged.getByText('Short 79', { exact: true }).last()).toBeVisible({
          timeout: 7_000,
        })
        await expect(paged).toHaveCount(1)
        await expect(
          page.locator('.page-wrap:not([data-model-viewport]) .ProseMirror.doc-page'),
        ).toHaveCount(0)
        expect(
          await page.evaluate(() =>
            (window as DocsWindow).__aidocs.editor.state.selection.toJSON(),
          ),
        ).toEqual(savedSelection)
        await page.locator('.editor-scroll').evaluate((el) => {
          el.scrollTop = 0
        })
        const first = paged.locator('.ProseMirror p').filter({ hasText: 'Start here' }).first()
        await expect(first).toContainText('EDIT')
        await expect
          .poll(() => page.evaluate(() => (window as DocsWindow).__aidocs.editor.view.hasFocus()))
          .toBe(true)
        await page.keyboard.press('ControlOrMeta+z')
        await expect(first).not.toContainText('EDIT')
        await page.keyboard.press('ControlOrMeta+Shift+z')
        await expect(first).toContainText('EDIT')
      }
      expect(
        await page.evaluate(
          (original) => (window as DocsWindow).__aidocs.editor === original,
          owner,
        ),
      ).toBe(true)
      await page.evaluate(() => (window as DocsWindow).__aidocs.save())
      const zip = await JSZip.loadAsync(await readFile(path))
      if (scenario === 'stories') {
        expect(await zip.file('word/header1.xml')!.async('string')).toContain('header edit')
        expect(await zip.file('word/footer1.xml')!.async('string')).toContain('footer edit')
      } else if (scenario === 'ink') {
        expect(await zip.file('word/document.xml')!.async('string')).toContain('aidocs-ink')
        await page.evaluate(
          (file) =>
            (
              window as DocsWindow & { __aidocs: { openPath(path: string): Promise<unknown> } }
            ).__aidocs.openPath(file),
          path,
        )
        await expect
          .poll(() =>
            page.evaluate((original) => (window as DocsWindow).__aidocs.editor !== original, owner),
          )
          .toBe(true)
        await expect(
          page.locator('.page-wrap:not([data-model-viewport]) .ink-overlay svg path').first(),
        ).toBeAttached()
      } else {
        expect(await zip.file('word/document.xml')!.async('string')).toContain('EDIT')
      }
    } finally {
      await closeAndSaveVideo(launched, 'docs-native-handoff')
      await rm(dir, { recursive: true, force: true })
    }
  })
}
