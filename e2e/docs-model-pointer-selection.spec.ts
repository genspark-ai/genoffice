import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Editor } from '@tiptap/core'
import { expect, test } from '@playwright/test'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('mouse drags select, copy and delete across editable pages in both directions', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-page-drag-'))
  const source = join(dir, 'selection.docx')
  await writeFile(
    source,
    await buildDocx({
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="8500" w:h="3600"/><w:pgMar w:top="160" w:bottom="160" w:left="400" w:right="400"/></w:sectPr>',
      bodyXml: [
        'First page anchor',
        'Intervening first',
        'Second page head',
        'Intervening second',
        'Third page end',
      ]
        .map(
          (text, i) =>
            `<w:p>${i === 2 || i === 4 ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`,
        )
        .join(''),
    }),
  )
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-page-drag',
  })
  try {
    await launched.app.context().addInitScript(() => {
      if (location.hostname === 'docs')
        sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
    })
    await launched.page.evaluate(
      (file) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(file),
      source,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/index')
    const surface = page.locator('[data-model-viewport][aria-busy=false]')
    await expect(surface.getByText('Second page head', { exact: true })).toBeInViewport()
    const snapshot = () =>
      page.evaluate(() => {
        const { doc, selection } = (window as unknown as { __aidocs: { editor: Editor } }).__aidocs
          .editor.state
        return {
          anchor: selection.anchor,
          head: selection.head,
          text: doc.textContent,
          document: doc.toJSON(),
          selected: doc.textBetween(selection.from, selection.to, '\n\n'),
        }
      })
    const point = (text: string, offset: number) =>
      page.evaluate(
        ({ text, offset }) => {
          const el = [
            ...document.querySelectorAll('[data-model-viewport] [contenteditable=true] p'),
          ].find((p) => p.textContent === text)!
          const node = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!
          const range = document.createRange()
          range.setStart(node, offset)
          range.collapse(true)
          const rect = range.getBoundingClientRect()
          const { doc } = (window as unknown as { __aidocs: { editor: Editor } }).__aidocs.editor
            .state
          let pos = -1
          doc.forEach((n, start) => {
            if (n.textContent === text) pos = start + 1 + offset
          })
          return { x: rect.left, y: (rect.top + rect.bottom) / 2, pos }
        },
        { text, offset },
      )
    const first = 'First page anchor'
    const second = 'Second page head'
    const dragAcross = async (from: string, to: string) => {
      // A separate click outside the selected text starts a fresh gesture.
      const clear = await point(first, 1)
      await page.mouse.click(clear.x, clear.y)
      await expect
        .poll(async () => {
          const { anchor, head } = await snapshot()
          return [anchor, head]
        })
        .toEqual([clear.pos, clear.pos])
      const start = await point(from, 6)
      const end = await point(to, 6)
      await page.mouse.move(start.x, start.y)
      await page.mouse.down()
      await page.mouse.move(end.x, end.y, { steps: 20 })
      await page.mouse.up()
      return [start.pos, end.pos]
    }
    const a = await point(first, 6)
    const samePage = await point(first, 10)
    await page.mouse.move(a.x, a.y)
    await page.mouse.down()
    await page.mouse.move(samePage.x, samePage.y, { steps: 5 })
    await page.mouse.up()
    await expect.poll(async () => (await snapshot()).selected).toBe('page')
    const expected = 'page anchor\n\nIntervening first\n\nSecond'
    const before = await snapshot()
    for (const [from, to] of [
      [first, second],
      [second, first],
    ]) {
      const [anchor, head] = await dragAcross(from, to)
      await expect
        .poll(async () => {
          const s = await snapshot()
          return [s.anchor, s.head, s.selected]
        })
        .toEqual([anchor, head, expected])
      await page.keyboard.press('ControlOrMeta+c')
      await expect
        .poll(() =>
          launched.app.evaluate(({ clipboard }) => clipboard.readText().replace(/\r\n/g, '\n')),
        )
        .toBe(expected)
    }
    await page.keyboard.type('AB')
    await expect
      .poll(async () => (await snapshot()).text)
      .toBe('First AB page headIntervening secondThird page end')
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => (await snapshot()).document).toEqual(before.document)
    await expect(surface.getByText('Second page head', { exact: true })).toHaveCount(1)
    await expect(surface.getByText('Second page head', { exact: true })).toBeInViewport()
    await dragAcross(first, second)
    await expect.poll(async () => (await snapshot()).selected).toBe(expected)
    await page.keyboard.press('Delete')
    await expect
      .poll(async () => (await snapshot()).text)
      .toBe('First  page headIntervening secondThird page end')
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => (await snapshot()).document).toEqual(before.document)
  } finally {
    await closeAndSaveVideo(launched, 'docs-page-drag')
    await rm(dir, { recursive: true, force: true })
  }
})
