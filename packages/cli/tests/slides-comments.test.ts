import { writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { defaultRegistry } from '../src/cli'
import { buildArgv, resolveTool, toolShape, TOOLS } from '../src/mcp/tools'
import { run, tempDir } from './helpers'

const INCH = 914400

async function plainDeck(): Promise<string> {
  const dir = tempDir()
  const ops = join(dir, 'create.json')
  writeFileSync(
    ops,
    JSON.stringify([
      {
        op: 'addElement',
        target: { slide: 0 },
        kind: 'textbox',
        offset: { x: INCH, y: INCH / 2, cx: 4 * INCH, cy: 1.2 * INCH },
        paragraphs: [{ runs: [{ text: 'Hello' }] }],
      },
    ]),
  )
  const out = join(dir, 'deck.pptx')
  expect((await run(['create', '--type', 'pptx', '--ops', ops, '--out', out, '--json'])).code).toBe(
    0,
  )
  return out
}

async function deckWithComments(): Promise<string> {
  const deck = await plainDeck()
  const ops = join(dirname(deck), 'comments.json')
  writeFileSync(
    ops,
    JSON.stringify([
      { op: 'addComment', target: { slide: 0 }, text: 'Tighten the title', author: 'Reviewer One' },
      { op: 'addComment', target: { slide: 0 }, text: 'Check the numbers', author: 'Reviewer One' },
      { op: 'addBlankSlide', target: { slide: 0 } },
      { op: 'addComment', target: { slide: 1 }, text: 'Closing remark', author: 'Ada Lovelace' },
    ]),
  )
  const applied = await run(['slides', 'apply', deck, '--ops', ops, '--json'])
  expect(applied.code).toBe(0)
  return deck
}

async function readJson(file: string, ...flags: string[]) {
  const r = await run(['slides', 'read', file, ...flags, '--json'])
  expect(r.code).toBe(0)
  return r.json()
}

describe('slides read: comments', () => {
  it('counts comments per page and lists them with the deleteComment targets', async () => {
    const deck = await deckWithComments()
    const plain = await readJson(deck)
    const pages = plain.detail.pages
    expect(pages.map((p: { commentCount?: number }) => p.commentCount)).toEqual([2, 1])
    expect(plain.detail.comments).toBeUndefined()

    const detail = (await readJson(deck, '--comments')).detail
    expect(detail.comments).toHaveLength(3)
    expect(detail.comments[0]).toMatchObject({
      slide: 0,
      slideId: pages[0].id,
      authorId: expect.any(Number),
      idx: expect.any(Number),
      author: 'Reviewer One',
      initials: 'RO',
      text: 'Tighten the title',
    })
    expect(typeof detail.comments[0].date).toBe('string')
    expect(detail.comments[1]).toMatchObject({ slide: 0, text: 'Check the numbers' })
    expect(detail.comments[2]).toMatchObject({
      slide: 1,
      slideId: pages[1].id,
      author: 'Ada Lovelace',
      text: 'Closing remark',
    })

    // the authorId / idx the read reports delete exactly that comment
    const target = detail.comments[0]
    const del = join(tempDir(), 'delete.json')
    writeFileSync(
      del,
      JSON.stringify([
        {
          op: 'deleteComment',
          target: { slide: 0 },
          authorId: target.authorId,
          idx: target.idx,
        },
      ]),
    )
    expect((await run(['slides', 'apply', deck, '--ops', del, '--json'])).code).toBe(0)
    const after = (await readJson(deck, '--comments')).detail
    expect(after.comments.map((c: { text: string }) => c.text)).toEqual([
      'Check the numbers',
      'Closing remark',
    ])
    expect(after.pages[0].commentCount).toBe(1)
  })

  it('leaves commentCount off clean slides and lists comments as an empty array', async () => {
    const deck = await plainDeck()
    const detail = (await readJson(deck, '--comments')).detail
    expect(detail.pages[0].commentCount).toBeUndefined()
    expect(detail.comments).toEqual([])
  })

  it('exposes comments on the slides_read MCP tool', () => {
    const tool = resolveTool(
      TOOLS.find((t) => t.name === 'slides_read')!,
      defaultRegistry(),
    )
    const shape = toolShape(tool)
    expect(shape.comments!.safeParse(true).success).toBe(true)
    expect(shape.comments!.safeParse('yes').success).toBe(false)
    expect(shape.comments!.safeParse(undefined).success).toBe(true)
    expect(buildArgv(tool, { file: 'deck.pptx', comments: true }).argv).toContain('--comments')
  })
})
