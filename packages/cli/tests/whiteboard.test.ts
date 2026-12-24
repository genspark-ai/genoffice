import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { boardSchema } from '../../../apps/whiteboard/src/shared/board'
import { OP_CATALOG } from '../../../apps/whiteboard/src/ops'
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

describe('whiteboard files', () => {
  it('creates a blank board the app parser accepts, titled after the file or --title', async () => {
    const dir = tempDir()
    const out = join(dir, 'empty.board')
    expect((await run(['create', '--type', 'whiteboard', '--out', out])).code).toBe(0)
    expect(saved(out)).toMatchObject({ title: 'empty', shapes: [] })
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
    expect(saved(file).shapes).toHaveLength(4)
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
      const arrow = saved(file).shapes.find((shape) => shape.type === 'arrow')!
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
    expect(saved(stop).shapes[0]).toMatchObject({ text: 'one', color: '#fef08a' })

    const r = await run(['whiteboard', 'apply', file, '--ops', ops, '--best-effort', '--json'])
    expect(r.code).toBe(0)
    expect(r.json().status).toBe('partial')
    expect(r.json().detail.batch).toEqual({ total: 3, applied: 2, failed: 1, skipped: 0 })
    expect(saved(file).shapes[0]).toMatchObject({ text: 'one', color: '#bfdbfe' })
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

describe('guide whiteboard', () => {
  it('lists every op of the app catalog once, with the schema its validator accepts', async () => {
    const guide = (await run(['guide', 'whiteboard', '--json'])).json()
    const ops = guide.detail.ops as {
      op: string
      signature: string
      schema: { required: string[] }
    }[]
    expect(ops.map((o) => o.op)).toEqual(OP_CATALOG.map((e) => e.name))
    expect(guide.detail.groups.flatMap((g: { ops: string[] }) => g.ops).sort()).toEqual(
      OP_CATALOG.map((e) => e.name).sort(),
    )
    const connect = ops.find((o) => o.op === 'connect')!
    expect(connect.signature).toBe('{from, to, label?, route?, color?}')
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
