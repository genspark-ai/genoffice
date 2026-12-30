import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { run, tempDir } from './helpers'

const MAP = [
  {
    op: 'diagram',
    layout: 'mindmap',
    nodes: ['Plan', 'Build', 'Ship', 'API', 'App'].map((id) => ({
      id,
      text: id,
      shape: 'rounded',
    })),
    edges: [
      { from: 'Plan', to: 'Build' },
      { from: 'Plan', to: 'Ship' },
      { from: 'Build', to: 'API' },
      { from: 'Build', to: 'App' },
    ],
  },
  { op: 'mark', id: 'API', markers: ['task-done'] },
  { op: 'label', id: 'Ship', labels: ['q3'] },
]

interface Read {
  objects: { id: string; type: string; text?: string; parent?: string; markers?: string[] }[]
}

async function made(dir: string, name: string, ops: unknown[]): Promise<string> {
  const out = join(dir, name)
  writeFileSync(join(dir, 'ops.json'), JSON.stringify(ops))
  const r = await run([
    'create',
    '--type',
    'whiteboard',
    '--ops',
    join(dir, 'ops.json'),
    '--out',
    out,
  ])
  expect(r.code).toBe(0)
  return out
}

async function read(path: string): Promise<Read['objects']> {
  const r = await run(['whiteboard', 'read', path, '--json'])
  expect(r.code).toBe(0)
  return (JSON.parse(r.stdout).detail as Read).objects
}

async function converted(dir: string, name: string, body: string | Uint8Array): Promise<string> {
  const input = join(dir, name)
  writeFileSync(input, body)
  const out = join(dir, `${name}.board`)
  const r = await run(['convert', input, '--to', 'board', '--out', out])
  expect(r.stderr + r.stdout).toContain('converted')
  expect(r.code).toBe(0)
  return out
}

const texts = (objects: Read['objects']) =>
  objects.flatMap((object) => (object.type !== 'arrow' && object.text ? [object.text] : [])).sort()

describe('genoffice convert, drawings of other apps and whiteboards', () => {
  it('writes the mind map of a board as an XMind file and reads it back as one', async () => {
    const dir = tempDir()
    const board = await made(dir, 'plan.board', MAP)
    const xmind = join(dir, 'plan.xmind')
    expect((await run(['convert', board, '--to', 'xmind', '--out', xmind])).code).toBe(0)
    const back = await read(await converted(dir, 'back.xmind', readFileSync(xmind)))
    expect(texts(back)).toEqual(['API', 'App', 'Build', 'Plan', 'Ship'])
    const named = (text: string) => back.find((object) => object.text === text)!
    expect(named('API').parent).toBe(named('Build').id)
    expect(named('API').markers).toEqual(['task-done'])
    // a board that came from a file is edited as any other
    const ops = join(dir, 'grow.json')
    writeFileSync(ops, JSON.stringify([{ op: 'topic', under: named('Ship').id, text: 'Announce' }]))
    const grown = await run(['whiteboard', 'apply', join(dir, 'back.xmind.board'), '--ops', ops])
    expect(grown.code).toBe(0)
  })

  it('reads a FreeMind map, an OPML outline, a draw.io drawing and a Mermaid flow', async () => {
    const dir = tempDir()
    const mm = await read(
      await converted(
        dir,
        'notes.mm',
        '<map version="1.0.1"><node TEXT="Root"><node TEXT="One"/><node TEXT="Two"><node TEXT="Deep"/></node></node></map>',
      ),
    )
    expect(texts(mm)).toEqual(['Deep', 'One', 'Root', 'Two'])
    expect(mm.find((object) => object.text === 'Deep')!.parent).toBe(
      mm.find((object) => object.text === 'Two')!.id,
    )
    const opml = await read(
      await converted(
        dir,
        'list.opml',
        '<opml version="2.0"><head><title>List</title></head><body><outline text="First"><outline text="Inner"/></outline><outline text="Second"/></body></opml>',
      ),
    )
    expect(texts(opml)).toEqual(expect.arrayContaining(['First', 'Inner', 'Second']))
    const drawio = await read(
      await converted(
        dir,
        'flow.drawio',
        '<mxfile><diagram name="Page-1"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>' +
          '<mxCell id="a" value="Start" style="rounded=1;" vertex="1" parent="1"><mxGeometry x="40" y="40" width="120" height="60" as="geometry"/></mxCell>' +
          '<mxCell id="b" value="End" style="rounded=0;" vertex="1" parent="1"><mxGeometry x="240" y="40" width="120" height="60" as="geometry"/></mxCell>' +
          '<mxCell id="e" edge="1" source="a" target="b" parent="1"><mxGeometry relative="1" as="geometry"/></mxCell>' +
          '</root></mxGraphModel></diagram></mxfile>',
      ),
    )
    expect(texts(drawio)).toEqual(['End', 'Start'])
    expect(drawio.filter((object) => object.type === 'arrow')).toHaveLength(1)
    const mermaid = await read(
      await converted(
        dir,
        'flow.mmd',
        'flowchart LR\n  A[Draft] --> B{Good?}\n  B -->|yes| C[Send]\n',
      ),
    )
    expect(texts(mermaid)).toEqual(['Draft', 'Good?', 'Send'])
  })

  it('writes a board as a Visio drawing and reads a Visio drawing as a board', async () => {
    const dir = tempDir()
    const board = await made(dir, 'flow.board', [
      { op: 'add', shape: 'rectangle', x: 0, y: 0, text: 'Collect', id: 'a' },
      { op: 'add', shape: 'diamond', x: 400, y: 0, text: 'Review', id: 'b' },
      { op: 'connect', from: 'a', to: 'b' },
    ])
    const vsdx = join(dir, 'flow.vsdx')
    const out = await run(['convert', board, '--to', 'vsdx', '--out', vsdx, '--json'])
    expect(out.code).toBe(0)
    expect(readFileSync(vsdx).subarray(0, 2).toString()).toBe('PK')
    const back = await read(await converted(dir, 'again.vsdx', readFileSync(vsdx)))
    expect(texts(back)).toEqual(['Collect', 'Review'])
  })

  it('says what to do with a board that has no mind map, a file that is no drawing, and a picture', async () => {
    const dir = tempDir()
    const board = await made(dir, 'plain.board', [
      { op: 'add', shape: 'note', x: 0, y: 0, text: 'Alone' },
    ])
    const none = await run(['convert', board, '--to', 'xmind', '--json'])
    expect(none.code).not.toBe(0)
    expect(none.stdout + none.stderr).toContain('no mind map')
    writeFileSync(join(dir, 'empty.drawio'), '<mxfile></mxfile>')
    const empty = await run(['convert', join(dir, 'empty.drawio'), '--to', 'board', '--json'])
    expect(empty.code).not.toBe(0)
    const picture = await run(['convert', board, '--to', 'png', '--json'])
    expect(picture.stdout + picture.stderr).toContain('genoffice render')
    writeFileSync(join(dir, 'map.xmind'), 'PK\u0003\u0004')
    const asBoard = await run(['whiteboard', 'read', join(dir, 'map.xmind'), '--json'])
    expect(asBoard.stdout + asBoard.stderr).toContain('--to board')
  })
})

describe('whiteboard ops that name a file', () => {
  it('reads a picture and a table from the paths the ops give', async () => {
    const dir = tempDir()
    // 2 x 1 px
    const gif = Buffer.from('R0lGODlhAgABAIAAAAAAAP///ywAAAAAAgABAAACAkQBADs=', 'base64')
    writeFileSync(join(dir, 'dot.gif'), gif)
    writeFileSync(join(dir, 'steps.csv'), 'ID,Text,Next\n1,Start,2\n2,Check,3\n3,Done,\n')
    const board = await made(dir, 'files.board', [
      { op: 'picture', file: join(dir, 'dot.gif'), x: 0, y: 0, width: 40, height: 20 },
      { op: 'table', file: join(dir, 'steps.csv'), x: 0, y: 200 },
    ])
    const objects = await read(board)
    expect(objects[0]).toMatchObject({ type: 'image', width: 40, height: 20 })
    expect(texts(objects)).toEqual(expect.arrayContaining(['Start', 'Check', 'Done']))
    // a picture in a topic of a mind map goes out to XMind and comes back
    const map = await made(dir, 'pictured.board', [
      ...MAP,
      { op: 'picture', on: 'Ship', file: join(dir, 'dot.gif') },
    ])
    const shown = { picture: { width: 2, height: 1 } }
    expect((await read(map)).find((o) => o.text === 'Ship')).toMatchObject(shown)
    const xmind = join(dir, 'pictured.xmind')
    expect((await run(['convert', map, '--to', 'xmind', '--out', xmind])).code).toBe(0)
    const again = await read(await converted(dir, 'pictured-back.xmind', readFileSync(xmind)))
    expect(again.find((o) => o.text === 'Ship')).toMatchObject(shown)
    writeFileSync(
      join(dir, 'bad.json'),
      JSON.stringify([{ op: 'picture', file: join(dir, 'steps.csv'), x: 0, y: 0 }]),
    )
    const bad = await run(['whiteboard', 'apply', board, '--ops', join(dir, 'bad.json'), '--json'])
    expect(bad.code).not.toBe(0)
    expect(bad.stdout + bad.stderr).toContain('not a picture')
  })
})
