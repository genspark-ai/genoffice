import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { boardSchema } from '../../../apps/whiteboard/src/shared/board'
import { OP_CATALOG, PAGE_OP_CATALOG } from '../../../apps/whiteboard/src/ops'
import { boardSummary } from '../src/formats/whiteboard'
import { run, tempDir } from './helpers'

function opsFile(dir: string, name: string, ops: unknown): string {
  const path = join(dir, name)
  writeFileSync(path, JSON.stringify(ops))
  return path
}

const BUILD = [
  { op: 'add', shape: 'note', x: 0, y: 0, text: 'Collect', id: 'a' },
  { op: 'add', shape: 'rectangle', x: 400, y: 0, text: 'Review', id: 'b' },
  { op: 'add', shape: 'note', x: 0, y: 400, text: 'Obsolete', id: 'c' },
  { op: 'connect', from: 'a', to: 'b', label: 'then' },
]

async function board(dir: string): Promise<string> {
  const out = join(dir, 'plan.whiteboard')
  const r = await run([
    'create',
    '--type',
    'whiteboard',
    '--ops',
    opsFile(dir, 'build.json', BUILD),
    '--out',
    out,
    '--json',
  ])
  expect(r.code).toBe(0)
  return out
}

type Obj = { id: string; type: string; x: number; y: number; text?: string; from?: string }

async function objects(file: string): Promise<Obj[]> {
  return (await run(['whiteboard', 'read', file, '--json'])).json().detail.objects
}

const saved = (file: string) => boardSchema.parse(JSON.parse(readFileSync(file, 'utf8')))
const firstPage = (file: string) => saved(file).pages[0]!.shapes

describe('whiteboard files', () => {
  it('creates a blank board the app parser accepts, titled after the file or --title', async () => {
    const dir = tempDir()
    const out = join(dir, 'empty.board')
    expect((await run(['create', '--type', 'whiteboard', '--out', out])).code).toBe(0)
    expect(saved(out)).toMatchObject({ title: 'empty', version: 2, pages: [{ shapes: [] }] })
    const named = join(dir, 'named.whiteboard')
    await run(['create', '--type', 'whiteboard', '--title', 'Launch', '--out', named])
    expect(saved(named).title).toBe('Launch')
    const info = (await run(['info', named, '--json'])).json()
    expect(info.detail).toMatchObject({ format: 'whiteboard', title: 'Launch', objects: 0 })
    const fresh = (await run(['info', out, '--json'])).json()
    expect(fresh.detail).toMatchObject({ format: 'whiteboard', title: 'empty', objects: 0 })
  })

  it('builds a board from ops, with later ops using the ids add names', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const list = await objects(file)
    expect(list.map((o) => o.type)).toEqual(['note', 'rectangle', 'note', 'arrow'])
    const [a, b, , arrow] = list
    expect(arrow).toMatchObject({ from: a!.id, to: b!.id, text: 'then' })
    expect(firstPage(file)).toHaveLength(4)
  })

  it('refuses create when an op does not apply and writes nothing', async () => {
    const dir = tempDir()
    const out = join(dir, 'bad.whiteboard')
    const ops = opsFile(dir, 'bad.json', [{ op: 'move', id: 'nope', x: 1, y: 1 }])
    const r = await run(['create', '--type', 'whiteboard', '--ops', ops, '--out', out, '--json'])
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('target_not_found')
    expect(() => readFileSync(out)).toThrow()
  })

  it('keeps ids stable between reads and clips long text unless --full', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const first = await objects(file)
    expect((await objects(file)).map((o) => o.id)).toEqual(first.map((o) => o.id))
    const long = 'x'.repeat(900)
    const ops = opsFile(dir, 'long.json', [{ op: 'update', id: first[0]!.id, text: long }])
    expect((await run(['whiteboard', 'apply', file, '--ops', ops])).code).toBe(0)
    expect((await objects(file))[0]!.text).toMatch(/…\(\+600 chars\)$/)
    const full = (await run(['whiteboard', 'read', file, '--full', '--json'])).json()
    expect(full.detail.objects[0].text).toBe(long)
  })
})

describe('whiteboard apply', () => {
  it('moves, deletes and reports the ids each op touched', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const [a, , c] = await objects(file)
    const startY = () => {
      const arrow = firstPage(file).find((shape) => shape.type === 'arrow')!
      return arrow.type === 'arrow' ? arrow.points[0]!.y : NaN
    }
    const before = startY()
    const ops = opsFile(dir, 'edit.json', [
      { op: 'move', id: a!.id, dx: 0, dy: 300 },
      { op: 'delete', id: c!.id },
    ])
    const r = (await run(['whiteboard', 'apply', file, '--ops', ops, '--json'])).json()
    expect(r.status).toBe('ok')
    expect(r.detail.batch).toEqual({ total: 2, applied: 2, failed: 0, skipped: 0 })
    expect(r.detail.applied).toEqual([`0: move ${a!.id}`, `1: delete ${c!.id}`])
    const after = await objects(file)
    expect(after.map((o) => o.text)).toEqual(['Collect', 'Review', 'then'])
    expect(after[0]).toMatchObject({ x: 0, y: 300 })
    // the connector followed the note it starts at
    expect(startY()).toBeGreaterThan(before + 100)
  })

  // op 1 names an object that does not exist; op 2 is fine again
  const mixed = (dir: string, id: string) =>
    opsFile(dir, 'mixed.json', [
      { op: 'update', id, text: 'one' },
      { op: 'move', id: 'missing', x: 5, y: 5 },
      { op: 'update', id, color: '#bfdbfe' },
    ])

  it('atomic: one rejected op leaves the file untouched and exits 1', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const before = readFileSync(file)
    const [a] = await objects(file)
    const r = await run(['whiteboard', 'apply', file, '--ops', mixed(dir, a!.id), '--json'])
    expect(r.code).toBe(1)
    expect(r.json()).toMatchObject({ status: 'error', error: 'target_not_found' })
    expect(r.json().detail.failures[0]).toMatchObject({ index: 1, op: 'move' })
    expect(readFileSync(file).equals(before)).toBe(true)
  })

  it('best effort writes what applied; stop on error keeps only the ops before the rejection', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const [a] = await objects(file)
    const ops = mixed(dir, a!.id)
    const stop = join(dir, 'stop.whiteboard')
    const s = await run([
      'whiteboard',
      'apply',
      file,
      '--ops',
      ops,
      '--stop-on-error',
      '--out',
      stop,
      '--json',
    ])
    expect(s.json().status).toBe('partial')
    expect(s.json().detail.batch).toEqual({ total: 3, applied: 1, failed: 1, skipped: 1 })
    expect(firstPage(stop)[0]).toMatchObject({ text: 'one', color: '#fef08a' })

    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--best-effort', '--json'])
    expect(r.code).toBe(0)
    expect(r.json().status).toBe('partial')
    expect(r.json().detail.batch).toEqual({ total: 3, applied: 2, failed: 1, skipped: 0 })
    expect(firstPage(file)[0]).toMatchObject({ text: 'one', color: '#bfdbfe' })
  })

  it('names an unknown op with a suggestion and an invalid one with its usage line', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const [a] = await objects(file)
    const typo = opsFile(dir, 'typo.json', [{ op: 'mvoe', id: a!.id, x: 1, y: 1 }])
    const t = (await run(['whiteboard', 'apply', file, '--ops', typo, '--json'])).json()
    expect(t.detail.failures[0]).toMatchObject({ reason: 'unknown_op', did_you_mean: 'move' })
    const bad = opsFile(dir, 'bad.json', [{ op: 'resize', id: a!.id, width: -4, height: 10 }])
    const b = (await run(['whiteboard', 'apply', file, '--ops', bad, '--json'])).json()
    expect(b.detail.failures[0].usage).toBe('Usage: {"op":"resize", id, width, height}')
  })

  it('refuses a locked object until it is unlocked in the same batch', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const [a] = await objects(file)
    const lock = opsFile(dir, 'lock.json', [{ op: 'lock', id: a!.id }])
    expect((await run(['whiteboard', 'apply', file, '--ops', lock])).code).toBe(0)
    const move = [{ op: 'move', id: a!.id, x: 50, y: 50 }]
    const refused = await run([
      'whiteboard',
      'apply',
      file,
      '--ops',
      opsFile(dir, 'm.json', move),
      '--json',
    ])
    expect(refused.code).toBe(1)
    expect(refused.json().detail.failures[0].error).toContain('locked')
    const ok = opsFile(dir, 'u.json', [{ op: 'unlock', id: a!.id }, ...move])
    expect((await run(['whiteboard', 'apply', file, '--ops', ok])).code).toBe(0)
    expect((await objects(file))[0]).toMatchObject({ x: 50, y: 50 })
  })

  it('dry run validates without writing', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const before = readFileSync(file)
    const [a] = await objects(file)
    const ops = opsFile(dir, 'd.json', [{ op: 'delete', id: a!.id }])
    const r = (await run(['whiteboard', 'apply', file, '--ops', ops, '--dry-run', '--json'])).json()
    expect(r.summary).toBe('dry run: 1 of 1 ops validated')
    expect(readFileSync(file).equals(before)).toBe(true)
  })

  it('rejects a file that is not a board', async () => {
    const dir = tempDir()
    const file = join(dir, 'broken.whiteboard')
    writeFileSync(file, '{"format":"other"}')
    const r = await run(['whiteboard', 'read', file, '--json'])
    expect(r.code).toBe(2)
    expect(r.json().message).toContain('not a whiteboard file')
  })
})

describe('whiteboard files of several pages, and of the version before pages', () => {
  const note = (id: string, text: string) => ({
    id,
    type: 'note',
    x: 0,
    y: 0,
    width: 180,
    height: 150,
    color: '#fef08a',
    text,
  })
  const base = { format: 'genoffice-whiteboard', title: 'Plan' }

  it('reads and changes the first page and writes the others back as they were', async () => {
    const dir = tempDir()
    const file = join(dir, 'pages.board')
    const later = [
      { id: 'two', name: 'Risks', lineJumps: { style: 'arc' }, shapes: [note('b', 'Second')] },
      { id: 'three', size: { width: 800, height: 600 }, shapes: [] },
    ]
    const pages = [{ id: 'one', name: 'Flow', shapes: [note('a', 'First')] }, ...later]
    writeFileSync(file, JSON.stringify({ ...base, version: 2, pages }))

    const read = (await run(['whiteboard', 'read', file, '--json'])).json().detail
    expect(read).toMatchObject({ title: 'Plan', page: 1, pages: 3, count: 1 })
    expect(read.objects.map((o: Obj) => o.text)).toEqual(['First'])
    const info = (await run(['info', file, '--json'])).json().detail
    expect(info).toMatchObject({ format: 'whiteboard', title: 'Plan', pages: 3, objects: 2 })

    const ops = opsFile(dir, 'edit.json', [
      { op: 'update', id: 'a', text: 'Changed' },
      { op: 'add', shape: 'note', x: 400, y: 0, text: 'New' },
    ])
    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.objects).toBe(2)
    const after = saved(file)
    expect(after.pages[0]).toMatchObject({ id: 'one', name: 'Flow' })
    expect(after.pages[0]!.shapes.map((shape) => 'text' in shape && shape.text)).toEqual([
      'Changed',
      'New',
    ])
    expect(after.pages.slice(1)).toEqual(later)
    expect(boardSummary(after)).toMatchObject({ pages: 3, objects: 3 })

    // an object on another page is not there for an op to find
    const other = opsFile(dir, 'other.json', [{ op: 'delete', id: 'b' }])
    const refused = await run(['whiteboard', 'apply', file, '--ops', other, '--json'])
    expect(refused.code).toBe(1)
    expect(refused.json().error).toBe('target_not_found')
    expect(saved(file).pages.slice(1)).toEqual(later)
  })

  it('reads and changes the page --page names, and lists the pages', async () => {
    const dir = tempDir()
    const file = join(dir, 'pages.board')
    const pages = [
      { id: 'one', name: 'Flow', shapes: [note('a', 'First')] },
      { id: 'two', shapes: [note('b', 'Second'), note('c', 'Third')] },
    ]
    writeFileSync(file, JSON.stringify({ ...base, version: 2, pages }))

    const first = (await run(['whiteboard', 'read', file, '--json'])).json().detail
    expect(first.pageName).toBe('Flow')
    expect(first.pageList).toEqual([
      { page: 1, name: 'Flow', objects: 1 },
      { page: 2, objects: 2 },
    ])
    const second = await run(['whiteboard', 'read', file, '--page', '2', '--json'])
    expect(second.json().detail).toMatchObject({ page: 2, pages: 2, count: 2 })
    expect(second.json().detail.objects.map((o: Obj) => o.text)).toEqual(['Second', 'Third'])

    const ops = opsFile(dir, 'edit.json', [{ op: 'delete', id: 'b' }])
    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--page', '2', '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail).toMatchObject({ page: 2, pages: 2, objects: 1 })
    expect(saved(file).pages[0]).toEqual(pages[0])

    for (const page of ['3', '0', 'x']) {
      const gone = await run(['whiteboard', 'read', file, '--page', page, '--json'])
      expect(gone.code).toBe(1)
    }
  })

  it('adds, names, turns to and deletes pages with ops in the list', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const before = firstPage(file).length
    const ops = opsFile(dir, 'pages.json', [
      { op: 'rename_page', name: 'Start' },
      { op: 'add_page', name: 'Risks' },
      { op: 'add', shape: 'note', x: 0, y: 0, text: 'On the new page' },
      { op: 'add_page' },
      { op: 'delete_page' },
      { op: 'use_page', page: 1 },
      { op: 'add', shape: 'note', x: 900, y: 0, text: 'Back on the first' },
    ])
    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail).toMatchObject({ page: 1, pages: 2, objects: before + 1 })
    const after = saved(file)
    expect(after.pages.map((page) => page.name)).toEqual(['Start', 'Risks'])
    expect(after.pages[1]!.shapes).toHaveLength(1)

    // a board keeps one page, and nothing is written when the list is refused
    const last = opsFile(dir, 'last.json', [{ op: 'delete_page' }, { op: 'delete_page' }])
    const refused = await run(['whiteboard', 'apply', file, '--ops', last, '--json'])
    expect(refused.code).toBe(1)
    expect(refused.json().message).toContain('a board keeps one page')
    expect(saved(file).pages).toHaveLength(2)

    const made = join(dir, 'made.board')
    const build = opsFile(dir, 'build.json', [
      { op: 'add', shape: 'note', x: 0, y: 0, text: 'One' },
      { op: 'add_page', name: 'Two' },
      { op: 'add', shape: 'note', x: 0, y: 0, text: 'Two' },
    ])
    const created = await run([
      'create',
      '--type',
      'whiteboard',
      '--ops',
      build,
      '--out',
      made,
      '--json',
    ])
    expect(created.code).toBe(0)
    expect(created.json().detail.pages).toBe(2)
    expect(saved(made).pages.map((page) => page.shapes.length)).toEqual([1, 1])
  })

  it('leaves the page count out for a board of one page', async () => {
    const dir = tempDir()
    const read = (await run(['whiteboard', 'read', await board(dir), '--json'])).json().detail
    expect(read).not.toHaveProperty('page')
    expect(read).not.toHaveProperty('pages')
  })

  it('opens a version 1 file and saves it as one page', async () => {
    const dir = tempDir()
    const file = join(dir, 'old.whiteboard')
    const shapes = [note('a', 'First'), note('b', 'Second')]
    writeFileSync(file, JSON.stringify({ ...base, version: 1, shapes }))
    expect(() => saved(file)).toThrow()

    const read = (await run(['whiteboard', 'read', file, '--json'])).json().detail
    expect(read).toMatchObject({ title: 'Plan', count: 2 })
    expect(read.objects.map((o: Obj) => o.id)).toEqual(['a', 'b'])
    const info = (await run(['info', file, '--json'])).json().detail
    expect(info).toMatchObject({ format: 'whiteboard', title: 'Plan', objects: 2 })

    const ops = opsFile(dir, 'move.json', [{ op: 'move', id: 'b', x: 500, y: 0 }])
    expect((await run(['whiteboard', 'apply', file, '--ops', ops])).code).toBe(0)
    const after = saved(file)
    expect(after.version).toBe(2)
    expect(after.pages).toEqual([{ id: 'page-1', shapes: [shapes[0], { ...shapes[1], x: 500 }] }])
  })
})

describe('guide whiteboard', () => {
  it('lists every op of the app catalog once, with the schema its validator accepts', async () => {
    const guide = (await run(['guide', 'whiteboard', '--json'])).json()
    const ops = guide.detail.ops as {
      op: string
      signature: string
      schema: { required: string[] }
    }[]
    const all = [...OP_CATALOG, ...PAGE_OP_CATALOG]
    expect(ops.map((o) => o.op)).toEqual(all.map((e) => e.name))
    expect(guide.detail.groups.flatMap((g: { ops: string[] }) => g.ops).sort()).toEqual(
      all.map((e) => e.name).sort(),
    )
    expect(ops.find((o) => o.op === 'use_page')!.schema.required).toEqual(['op', 'page'])
    const connect = ops.find((o) => o.op === 'connect')!
    expect(connect.signature).toBe('{from, to, label?, route?, avoid?, color?}')
    expect(connect.schema.required).toEqual(['op', 'from', 'to'])
    const text = (await run(['guide', 'whiteboard'])).stdout
    for (const entry of OP_CATALOG) expect(text).toContain(`  ${entry.name} {${entry.fields}}`)
    expect((await run(['guide', 'whiteboard', 'move'])).stdout).toContain('move {id, x, y')
  })

  it('counts an op refused on some of its objects as failed and says it changed the others', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const [a, b] = await objects(file)
    await run([
      'whiteboard',
      'apply',
      file,
      '--ops',
      opsFile(dir, 'lock.json', [{ op: 'lock', id: b!.id }]),
    ])
    const ops = opsFile(dir, 'both.json', [{ op: 'move', id: [a!.id, b!.id], dx: 50, dy: 0 }])
    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--best-effort', '--json'])
    const out = r.json()
    expect(out.status).toBe('partial')
    expect(out.detail.batch).toEqual({ total: 1, applied: 0, failed: 1, skipped: 0 })
    expect(out.detail.failures).toHaveLength(1)
    expect(out.detail.partly_applied).toEqual([0])
    expect(out.summary).toContain('applied 0 of 1 ops')
    expect(out.summary).toContain('1 failed')
    expect(out.detail.note).toContain('changed the objects they could')
    const after = await objects(file)
    expect(after[0]!.x).toBe(a!.x + 50)
    expect(after[1]!.x).toBe(b!.x)
  })

  it('marks a clipped text on its object', async () => {
    const dir = tempDir()
    const file = await board(dir)
    const cut = (await run(['whiteboard', 'read', file, '--max-chars', '3', '--json'])).json()
    expect(cut.detail.objects[0]).toMatchObject({
      text: 'Col…(+4 chars)',
      textTruncated: true,
      textLength: 7,
    })
    const whole = (await run(['whiteboard', 'read', file, '--full', '--json'])).json()
    expect(whole.detail.objects[0].text).toBe('Collect')
    expect(whole.detail.objects[0]).not.toHaveProperty('textTruncated')
  })
})
