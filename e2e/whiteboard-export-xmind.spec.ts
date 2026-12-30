import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

interface Topic {
  id: string
  title: string
  notes?: { plain: { content: string } }
  children?: { attached?: Topic[]; summary?: Topic[] }
  boundaries?: { range: string }[]
  summaries?: { range: string }[]
}

const SHEET = {
  title: 'Plan',
  rootTopic: {
    id: 'r',
    title: 'Launch',
    children: {
      attached: [
        {
          id: 'a',
          title: 'Research',
          notes: { plain: { content: 'Ask five customers' } },
          children: { attached: [{ id: 'a1', title: 'Interviews' }] },
        },
        { id: 'b', title: 'Site' },
        { id: 'c', title: 'Pricing' },
        { id: 'd', title: 'Support' },
      ],
      summary: [{ id: 's', title: 'Before launch' }],
    },
    boundaries: [{ id: 'x', range: '(2,3)' }],
    summaries: [{ id: 'y', range: '(0,1)', topicId: 's' }],
  },
  relationships: [{ id: 'z', end1Id: 'a1', end2Id: 'c', title: 'feeds' }],
}

// the bytes of the next file the board offers to download
async function downloaded(board: Page, start: () => Promise<void>): Promise<Buffer> {
  await board.evaluate(() => {
    const held = window as unknown as { __saved?: Promise<number[]> }
    held.__saved = new Promise((resolve) => {
      const click = HTMLAnchorElement.prototype.click
      const made = URL.createObjectURL
      let file: Blob | undefined
      URL.createObjectURL = (source: Blob | MediaSource) => {
        if (source instanceof Blob) file = source
        return made.call(URL, source)
      }
      HTMLAnchorElement.prototype.click = function (this: HTMLAnchorElement) {
        if (!this.download || !file) return click.call(this)
        HTMLAnchorElement.prototype.click = click
        URL.createObjectURL = made
        void file.arrayBuffer().then((bytes) => resolve([...new Uint8Array(bytes)]))
      }
    })
  })
  await start()
  const bytes = await board.evaluate(
    () => (window as unknown as { __saved: Promise<number[]> }).__saved,
  )
  return Buffer.from(bytes)
}

test('a mind map that was opened and grown is exported as an XMind file', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-export-xmind-'))
  const xmind = join(dir, 'Plan.xmind')
  const zip = new JSZip()
  zip.file('content.json', JSON.stringify([SHEET]))
  await writeFile(xmind, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-export-xmind',
    openFile: xmind,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    await ai.waitFor({ timeout: 5000 }).catch(() => undefined)
    if (await ai.count()) await ai.click()
    await expect(shapes).toHaveCount(15)

    await topic('Support').click()
    await board.keyboard.press('Tab')
    await board.keyboard.type('Docs')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(shapes).toHaveCount(17)

    const file = await downloaded(board, async () => {
      await board.locator('button[aria-label="Export"]').click()
      if (process.env.SHOTS)
        await board.screenshot({ path: `${process.env.SHOTS}/xmind-1-export-panel.png` })
      await board.getByRole('button', { name: 'Export XMind (.xmind)' }).click()
    })
    // every object of the page is part of the map, so nothing is said to be left out
    await expect(board.locator('.error-banner')).toHaveCount(0)

    const packed = await JSZip.loadAsync(file)
    expect(Object.keys(packed.files).sort()).toEqual([
      'content.json',
      'manifest.json',
      'metadata.json',
    ])
    const [sheet] = JSON.parse(await packed.file('content.json')!.async('string')) as {
      title: string
      rootTopic: Topic
      relationships: { end1Id: string; end2Id: string; title: string }[]
    }[]
    const root = sheet.rootTopic
    const kids = root.children!.attached!
    expect(sheet.title).toBe('Plan')
    expect(root.title).toBe('Launch')
    expect(kids.map((kid) => kid.title)).toEqual(['Research', 'Site', 'Pricing', 'Support'])
    expect(kids[0].notes).toEqual({ plain: { content: 'Ask five customers' } })
    expect(kids[3].children!.attached!.map((kid) => kid.title)).toEqual(['Docs'])
    expect(root.boundaries!.map((boundary) => boundary.range)).toEqual(['(2,3)'])
    expect(root.summaries!.map((summary) => summary.range)).toEqual(['(0,1)'])
    expect(root.children!.summary!.map((summary) => summary.title)).toEqual(['Before launch'])
    expect(sheet.relationships).toMatchObject([
      { end1Id: kids[0].children!.attached![0].id, end2Id: kids[2].id, title: 'feeds' },
    ])
    if (process.env.OUT) await writeFile(join(process.env.OUT, 'Plan-exported.xmind'), file)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-export-xmind')
  }
})
