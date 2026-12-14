import { once } from 'node:events'
import { copyFile, mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { parseDocx } from '../packages/docx-engine/src'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

type DocsWindow = Window & {
  __openingParseComplete?: boolean
  __failOpeningParse(): void
  __resumeOpeningParse(): void
  __aidocs: { editor: Editor; save(): Promise<boolean> }
  aiOffice: { openPath(path: string): Promise<void> }
  desktop: { onCloseSaveRequest(handler: () => void): () => void }
}

const edit = 'copper comet'
const boundaryEdit = ' silver orbit'
const fixture = join(__dirname, '../benchmarks/docs/fixture-v1.docx')

async function openFile(launched: LaunchedApp, file: string): Promise<Page> {
  await launched.page.evaluate((path) => (window as DocsWindow).aiOffice.openPath(path), file)
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.getByText('FVP1-EDIT-START', { exact: false }).first()).toBeVisible({
    timeout: 45_000,
  })
  return page
}

async function recordDialogChoice(launched: LaunchedApp, choice: string): Promise<void> {
  await launched.app.evaluate(({ dialog }, button) => {
    Reflect.set(globalThis, '__docxRecoveryDialogs', [])
    dialog.showMessageBox = (async (...args: unknown[]) => {
      const options = args.at(-1) as { buttons?: string[]; cancelId?: number }
      const buttons = options.buttons ?? []
      Reflect.get(globalThis, '__docxRecoveryDialogs').push(buttons)
      const index = buttons.indexOf(button)
      return { response: index < 0 ? (options.cancelId ?? 1) : index, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
  }, choice)
}

async function interruptBothWorkers(page: Page) {
  const replacement = page.waitForEvent('worker', {
    predicate: (worker) => worker.url().includes('parse-worker-'),
  })
  await page.evaluate(() => (window as DocsWindow).__failOpeningParse())
  await (
    await replacement
  ).evaluate(() => {
    setTimeout(() => {
      throw new Error('Interrupted retry for this test')
    }, 0)
  })
  await expect(page.getByText(/Open failed:.*parse worker failed/i).first()).toBeVisible()
}

for (const mode of [
  'keep on close',
  'keep on window close',
  'autosave while still opening',
  'process crash',
  'explicit discard',
  'changed source revision',
  'queued boundary input',
  'queued boundary input without a crash',
] as const) {
  test(`opening edits follow crash recovery after ${mode}`, async () => {
    test.setTimeout(90_000)
    const root = await mkdtemp(join(tmpdir(), 'fora-opening-recovery-'))
    const profile = join(root, 'profile')
    const file = join(root, 'Fictional comet register.docx')
    await mkdir(profile)
    const testBoundary = mode.startsWith('queued boundary input')
    await copyFile(fixture, file)
    const originalBytes = await readFile(file)
    const recoveryFiles = async () =>
      (await readdir(join(profile, 'docs-autosave')).catch(() => [])).filter((name) =>
        name.endsWith('.opening.json'),
      )
    let active: LaunchedApp | undefined
    try {
      active = await launchShell({
        userDataDir: profile,
        onboardingSeen: true,
        recordVideo: false,
        videoDir: 'docs-opening-recovery',
        env: { FORAOFFICE_DOCS_TEST_HOLD_IMPORT: '1' },
      })
      const page = await openFile(active, file)
      expect(await page.evaluate(() => (window as DocsWindow).__openingParseComplete)).toBe(false)
      const para = page.locator('[data-model-viewport] .ProseMirror p').filter({
        hasText: 'FVP1-EDIT-START',
      })
      await para.first().click()
      const caret = () =>
        page.evaluate(() => {
          const { $head } = (window as DocsWindow).__aidocs.editor.state.selection
          return { text: $head.parent.textContent, offset: $head.parentOffset }
        })
      await expect.poll(async () => (await caret()).text).toContain('FVP1-EDIT-START')
      const before = await caret()
      const editedText = (insertion: string) =>
        before.text.slice(0, before.offset) + insertion + before.text.slice(before.offset)
      let addition = edit
      await page.keyboard.press('ControlOrMeta+b')
      await page.keyboard.insertText(edit)
      await expect(para.first()).toContainText(editedText(addition))
      await expect.poll(recoveryFiles).toHaveLength(1)
      if (mode === 'autosave while still opening') {
        const toggle = page.locator('label.autosave-toggle')
        await toggle.click()
        await expect(toggle.locator('input')).toBeChecked()
        await recordDialogChoice(active, 'Cancel')
        await page.evaluate(() => {
          ;(window as DocsWindow).desktop.onCloseSaveRequest(() => {
            Reflect.set(window, '__testObservedCloseSave', true)
          })
        })
        await active.page.getByRole('button', { name: 'Close tab' }).click()
        await expect
          .poll(() => page.evaluate(() => Reflect.get(window, '__testObservedCloseSave')))
          .toBe(true)
        expect((await readFile(file)).equals(originalBytes)).toBe(true)
        await page.evaluate(() => (window as DocsWindow).__resumeOpeningParse())
        await expect(active.page.getByRole('button', { name: 'Close tab' })).toHaveCount(0)
        expect(
          await active.app.evaluate(() => Reflect.get(globalThis, '__docxRecoveryDialogs')),
        ).toEqual([])
        const saved = await parseDocx(new Uint8Array(await readFile(file)))
        expect(
          saved.blocks.some(
            (block) => block.runs?.map((run) => run.text).join('') === editedText(addition),
          ),
        ).toBe(true)
        expect(
          saved.blocks.some((block) => block.runs?.some((run) => run.text.includes('FVP1-FINAL'))),
        ).toBe(true)
        expect(await recoveryFiles()).toHaveLength(0)
        return
      }
      let boundary: { index: number; text: string; expected: string } | undefined
      if (testBoundary) {
        await page.getByRole('button', { name: 'Web Layout' }).click()
        await expect(page.locator('[data-model-viewport]')).toHaveCount(0)
        await page.evaluate(() => {
          const editor = (window as DocsWindow).__aidocs.editor
          editor.commands.setTextSelection(editor.state.doc.content.size - 1)
          editor.view.focus()
        })
        boundary = await page.evaluate((text) => {
          const { $head } = (window as DocsWindow).__aidocs.editor.state.selection
          const paragraph = $head.parent.textContent
          return {
            index: $head.index(0),
            text: paragraph,
            expected:
              paragraph.slice(0, $head.parentOffset) + text + paragraph.slice($head.parentOffset),
          }
        }, boundaryEdit)
        expect(boundary.text).toContain('000-04')
        await page.keyboard.insertText(boundaryEdit)
        expect(
          await page.evaluate(
            (text) => (window as DocsWindow).__aidocs.editor.state.doc.textContent.includes(text),
            boundaryEdit,
          ),
        ).toBe(false)
        await expect
          .poll(async () => {
            const [name] = await recoveryFiles()
            const saved = JSON.parse(await readFile(join(profile, 'docs-autosave', name), 'utf-8'))
            return saved.held?.text
          })
          .toBe(boundaryEdit)
      }
      if (mode === 'queued boundary input without a crash') {
        await page.evaluate(() => (window as DocsWindow).__resumeOpeningParse())
        // Web Layout mounts the full native document when the held tail arrives.
        // Wait for that commit before checking the exact paragraph that owned the input.
        await page.waitForFunction(
          () => performance.getEntriesByName('open-v2:hydrate:attached').length === 1,
          null,
          { timeout: 45_000 },
        )
        const completed = await page.evaluate((index) => {
          const host = window as DocsWindow
          const doc = host.__aidocs.editor.state.doc
          return {
            parsed: host.__openingParseComplete,
            paragraph: doc.child(index).textContent,
            tail: doc.textContent.endsWith('FVP1-FINAL'),
          }
        }, boundary!.index)
        expect(completed).toEqual({ parsed: true, paragraph: boundary!.expected, tail: true })
        expect((await readFile(file)).equals(originalBytes)).toBe(true)
        return
      }
      await interruptBothWorkers(page)
      expect((await readFile(file)).equals(originalBytes)).toBe(true)

      if (mode === 'keep on close' || mode === 'keep on window close') {
        addition += '!'
        await page.keyboard.insertText('!')
      }
      if (mode === 'process crash') {
        const child = active.app.process()
        const died = once(child, 'exit')
        child.kill('SIGKILL')
        await died
        active = undefined
      } else if (mode === 'keep on window close') {
        await recordDialogChoice(active, 'Keep Recovery Copy')
        const closed = active.page.waitForEvent('close')
        const window = await active.app.browserWindow(active.page)
        await window.evaluate((browser) => browser.close())
        await closed
        if (active.app.process().exitCode === null) {
          await closeAndSaveVideo(active, 'docs-opening-recovery').catch(() => {})
        }
        active = undefined
      } else {
        const button = mode === 'explicit discard' ? "Don't Save" : 'Keep Recovery Copy'
        await recordDialogChoice(active, button)
        await active.page.getByRole('button', { name: 'Close tab' }).click()
        await expect(active.page.getByRole('button', { name: 'Close tab' })).toHaveCount(0)
        const dialogs = await active.app.evaluate(() =>
          Reflect.get(globalThis, '__docxRecoveryDialogs'),
        )
        expect(dialogs).toContainEqual(['Keep Recovery Copy', "Don't Save", 'Cancel'])
        await closeAndSaveVideo(active, 'docs-opening-recovery')
        active = undefined
      }

      expect(await recoveryFiles()).toHaveLength(mode === 'explicit discard' ? 0 : 1)
      const launchNormally = () =>
        launchShell({
          userDataDir: profile,
          recordVideo: false,
          videoDir: 'docs-opening-recovery',
        })
      if (mode === 'changed source revision') {
        const alternate = await JSZip.loadAsync(originalBytes)
        const entry = 'word/document.xml'
        const xml = await alternate.file(entry)!.async('string')
        alternate.file(entry, xml.replace('FVP1-FINAL', 'FVP1-FINAL Alternate fictional revision'))
        await writeFile(file, await alternate.generateAsync({ type: 'nodebuffer' }))
        active = await launchNormally()
        await recordDialogChoice(active, 'Restore')
        const different = await openFile(active, file)
        const text = () =>
          different.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent)
        await expect.poll(text).toContain('Alternate fictional revision')
        expect(await text()).not.toContain(edit)
        expect(
          await active.app.evaluate(() => Reflect.get(globalThis, '__docxRecoveryDialogs')),
        ).toEqual([])
        expect(await recoveryFiles()).toHaveLength(1)
        await closeAndSaveVideo(active, 'docs-opening-recovery')
        active = undefined
        await writeFile(file, originalBytes)
      }
      active = await launchNormally()
      await recordDialogChoice(active, 'Restore')
      const reopened = await openFile(active, file)
      const dialogs = await active.app.evaluate(() =>
        Reflect.get(globalThis, '__docxRecoveryDialogs'),
      )
      const reopenedText = () =>
        reopened.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent)
      await expect.poll(reopenedText).toContain('FVP1-FINAL')
      expect((await readFile(file)).equals(originalBytes)).toBe(true)
      if (mode === 'explicit discard') {
        expect(dialogs).toEqual([])
        expect(await reopenedText()).not.toContain(edit)
        return
      }
      expect(dialogs).toContainEqual(['Restore', 'Discard'])
      expect(await reopenedText()).toContain(editedText(addition))
      expect(await reopened.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
      await expect.poll(recoveryFiles).toHaveLength(0)
      const savedBytes = await readFile(file)
      const original = await parseDocx(new Uint8Array(originalBytes))
      const saved = await parseDocx(new Uint8Array(savedBytes))
      const plain = (blocks: typeof saved.blocks) =>
        blocks.map((block) => block.runs?.map((run) => run.text).join(''))
      const texts = plain(original.blocks)
      texts[texts.indexOf(before.text)] = editedText(addition)
      if (boundary) {
        expect(await reopenedText()).toContain(boundary.expected)
        texts[texts.indexOf(boundary.text)] = boundary.expected
      }
      expect(plain(saved.blocks)).toEqual(texts)
      expect(
        saved.blocks.find((block) => block.runs?.some((run) => run.text.includes(edit)))?.runs,
      ).toEqual(expect.arrayContaining([expect.objectContaining({ text: addition, bold: true })]))
      expect(saved.blocks.slice(32).map((block) => block.originalXml)).toEqual(
        original.blocks.slice(32).map((block) => block.originalXml),
      )
      const originalZip = await JSZip.loadAsync(originalBytes)
      const savedZip = await JSZip.loadAsync(savedBytes)
      for (const name of Object.keys(originalZip.files)) {
        if (!/^word\/(?:media\/|header|footer)/.test(name) || originalZip.files[name].dir) continue
        const originalPart = await originalZip.file(name)!.async('nodebuffer')
        expect((await savedZip.file(name)!.async('nodebuffer')).equals(originalPart), name).toBe(
          true,
        )
      }
    } finally {
      if (active) await closeAndSaveVideo(active, 'docs-opening-recovery')
      await rm(root, { recursive: true, force: true })
    }
  })
}
