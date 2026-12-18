import { _electron as electron, expect, test } from '@playwright/test'
import { copyFile, mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { SHELL_DIR, waitForPageWithUrl } from './helpers'

type ConsentProbe = {
  sync: string[]
  pending: string[]
  deny(): void
}

test('cold DOCX opens without Documents access and stays usable while Home waits for consent', async () => {
  test.skip(process.platform !== 'darwin', 'macOS Documents folder consent')
  const root = await mkdtemp(join(tmpdir(), 'foraoffice-documents-consent-'))
  const profile = join(root, 'profile')
  const documentPath = join(root, 'Puddleplane Ledger.docx')
  const shellRequire = createRequire(join(SHELL_DIR, 'package.json'))
  const executablePath = shellRequire('electron') as string
  let app: Awaited<ReturnType<typeof electron.launch>> | undefined
  try {
    await mkdir(profile)
    await mkdir(join(root, 'Protected Documents'))
    await writeFile(join(profile, 'app-settings.json'), JSON.stringify({ onboardingSeen: true }))
    await writeFile(join(root, 'package.json'), JSON.stringify({ main: 'index.cjs' }))
    await copyFile(join(__dirname, 'fixtures/docs-documents-consent.cjs'), join(root, 'index.cjs'))
    await writeFile(
      documentPath,
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>Invented Puddleplane Ledger</w:t></w:r></w:p>' }),
    )
    app = await electron.launch({
      executablePath,
      args: [root, documentPath],
      chromiumSandbox: true,
      env: {
        ...process.env,
        FORAOFFICE_E2E_SHELL: SHELL_DIR,
        GENOFFICE_USER_DATA: profile,
        GENOFFICE_AUTH_DIR: join(root, 'auth'),
        XDG_BIN_HOME: join(root, 'bin'),
        GENOFFICE_LANG: 'en',
      },
    })
    const docs = await waitForPageWithUrl(app, '://docs/')
    await expect(docs.getByText('Invented Puddleplane Ledger', { exact: true })).toBeVisible({
      timeout: 6000,
    })
    const readConsent = () =>
      app!.evaluate(() => {
        const { sync, pending } = (globalThis as { documentsConsent?: ConsentProbe })
          .documentsConsent!
        return { sync, pending }
      })
    expect(await readConsent()).toEqual({ sync: [], pending: [] })

    const chrome = await waitForPageWithUrl(app, '/out/renderer/index.html')
    const requestedRoots = chrome.evaluate(() => window.aiOffice.folderRoots())
    void requestedRoots.catch(() => {})
    await expect.poll(async () => (await readConsent()).pending).toContain('mkdir')
    expect(await chrome.evaluate(() => window.aiOffice.getAppVersion())).toBeTruthy()
    const paragraph = docs.locator('.ProseMirror').getByText('Invented Puddleplane Ledger')
    await paragraph.click()
    await docs.keyboard.press('End')
    await docs.keyboard.insertText(' updated')
    await expect(paragraph).toContainText('updated')
    await app.evaluate(() =>
      (globalThis as { documentsConsent?: ConsentProbe }).documentsConsent!.deny(),
    )
    const roots = await requestedRoots
    expect(roots[0]).toMatchObject({ name: 'GenOffice', readable: false, usable: false })
    expect((await readConsent()).sync).toEqual([])
  } finally {
    if (app) {
      const child = app.process()
      const kill = setTimeout(() => child.kill('SIGKILL'), 2000)
      try {
        await app.close().catch(() => {})
      } finally {
        clearTimeout(kill)
      }
    }
    await rm(root, { recursive: true, force: true })
  }
})
