import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const topics = (...titles: string[]) => ({ attached: titles.map((title) => ({ title })) })
const SHEETS = [
  {
    title: 'Launch plan',
    rootTopic: {
      title: 'Launch',
      children: {
        attached: [
          { title: 'Market', children: topics('Ads', 'Event') },
          { title: 'Build', children: topics('Design', 'Engineering') },
          { title: 'Sell', href: 'https://example.com/pricing' },
          { title: 'Support' },
        ],
        detached: [{ title: 'Parking lot', children: topics('Later') }],
      },
    },
  },
  { title: 'Risks', rootTopic: { title: 'Risks', children: topics('Budget', 'Timing') } },
]

const OUTLINE = `# Reading list

## Fiction
- Novels
  - Classics
- Short stories

## Science
- Physics
- Biology
`

test('an XMind file and a Markdown outline come in as mind maps to go on with', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-import-mind-'))
  const empty = join(dir, 'empty.whiteboard')
  const xmind = join(dir, 'plan.xmind')
  const outline = join(dir, 'Reading.md')
  const broken = join(dir, 'broken.xmind')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const zip = new JSZip()
  zip.file('content.json', JSON.stringify(SHEETS))
  await writeFile(xmind, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
  await writeFile(outline, OUTLINE)
  await writeFile(broken, 'not a mind map')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-import-mind-map',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('.page-tab')
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const pick = async (file: string) => {
      await board.getByRole('button', { name: 'More', exact: true }).click()
      const chooser = board.waitForEvent('filechooser')
      await board.getByRole('button', { name: /^Import diagram/ }).click()
      await (await chooser).setFiles(file)
    }
    const shot = async (name: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${name}.png` })
    }
    const letGo = async () => {
      const canvas = (await board.locator('svg.canvas').boundingBox())!
      await board.mouse.click(canvas.x + canvas.width - 40, canvas.y + canvas.height - 40)
    }

    // an outline hangs its lists under its headings: 8 topics and the 7 lines between them
    await pick(outline)
    await expect(shapes).toHaveCount(15)
    await expect(topic('Reading list')).toBeVisible()
    await expect(topic('Classics')).toBeVisible()
    await letGo()
    await shot('1-markdown-outline')

    // every sheet is a page after the one in use; the floating topic of the first is a map
    // of its own under it: 11 topics and 9 lines
    await pick(xmind)
    await expect(tabs).toHaveCount(3)
    await expect(tabs.nth(1)).toHaveText('Launch plan')
    await expect(tabs.nth(2)).toHaveText('Risks')
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(20)
    await expect(topic('Parking lot')).toBeVisible()
    await letGo()
    await shot('2-xmind-first-sheet')

    // what came in is a mind map: Tab gives a topic a subtopic
    await topic('Support').click()
    await board.keyboard.press('Tab')
    await expect(shapes).toHaveCount(22)
    await board.keyboard.type('Docs')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Docs')).toBeVisible()
    await letGo()
    await shot('3-xmind-subtopic-added')

    await tabs.nth(2).click()
    await expect(shapes).toHaveCount(5)
    await expect(topic('Budget')).toBeVisible()

    // a file that holds no mind map is said so, in words about mind maps
    await pick(broken)
    await expect(board.locator('.error-banner')).toContainText('mind map')
    await expect(shapes).toHaveCount(5)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-import-mind-map')
  }
})

const EXTRAS = [
  {
    title: 'Plan',
    rootTopic: {
      id: 'r',
      title: 'Launch',
      children: {
        attached: [
          {
            id: 'a',
            title: 'Research',
            markers: [{ markerId: 'priority-1' }],
            labels: ['urgent'],
            notes: { plain: { content: 'Ask five customers' } },
            children: { attached: [{ id: 'a1', title: 'Interviews' }] },
          },
          { id: 'b', title: 'Site', image: { src: 'xap:resources/a.png' } },
          { id: 'c', title: 'Pricing' },
          { id: 'd', title: 'Support' },
        ],
        summary: [{ id: 's', title: 'Before launch' }],
      },
      boundaries: [{ id: 'x', range: '(2,3)', title: 'Later' }],
      summaries: [{ id: 'y', range: '(0,1)', topicId: 's' }],
    },
    relationships: [{ id: 'z', end1Id: 'a1', end2Id: 'c', title: 'feeds' }],
  },
]

test('an XMind file opens on its own as a board, with what its topics carry', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-open-mind-'))
  const xmind = join(dir, 'Launch plan.xmind')
  const zip = new JSZip()
  zip.file('content.json', JSON.stringify(EXTRAS))
  await writeFile(xmind, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-open-mind-map',
    openFile: xmind,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const box = async (text: string) => (await topic(text).boundingBox())!
    const holds = async (frame: string, text: string) => {
      const [around, inner] = [await box(frame), await box(text)]
      return (
        inner.x >= around.x &&
        inner.y >= around.y &&
        inner.x + inner.width <= around.x + around.width &&
        inner.y + inner.height <= around.y + around.height
      )
    }

    // 6 topics and 5 lines, two frames, the relationship and the note's card
    await expect(shapes).toHaveCount(15)
    await expect(board.locator('.page-tab').first()).toHaveText('Plan')
    await expect(topic('Research').locator('[data-marker="priority-1"]')).toHaveCount(1)
    await expect(topic('Research').locator('[data-labels]')).toHaveText('urgent')
    await expect(topic('Ask five customers')).toBeVisible()
    await expect(topic('feeds')).toBeVisible()
    expect(await holds('Later', 'Support')).toBe(true)
    // the summary is a brace beside its topics, as tall as they are
    const [brace, inner] = [await box('Before launch'), await box('Interviews')]
    expect(brace.x).toBeGreaterThanOrEqual(inner.x + inner.width)
    expect(brace.y).toBeLessThanOrEqual(inner.y + 1)
    expect(brace.y + brace.height).toBeGreaterThanOrEqual(inner.y + inner.height - 1)
    // the picture of a topic has no place on the board, and the board says so
    await expect(board.locator('.error-banner.notice')).toContainText('(1)')
    if (process.env.SHOTS)
      await board.screenshot({ path: `${process.env.SHOTS}/4-xmind-opened.png` })

    // the frame goes on around its topics when one of them takes a subtopic
    await topic('Support').click()
    await board.keyboard.press('Tab')
    await board.keyboard.type('Docs')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(shapes).toHaveCount(17)
    expect(await holds('Later', 'Docs')).toBe(true)
    expect(await holds('Later', 'Pricing')).toBe(true)
    expect(await holds('Later', 'Site')).toBe(false)
    if (process.env.SHOTS)
      await board.screenshot({ path: `${process.env.SHOTS}/5-xmind-topic-added.png` })
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-open-mind-map')
  }
})
