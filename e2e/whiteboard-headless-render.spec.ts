import { test, expect } from '@playwright/test'
import { execFile } from 'node:child_process'
import { createRequire } from 'node:module'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { SHELL_DIR } from './helpers'

test('a board is exported to a PDF without a window, a sheet for each page', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-headless-'))
  const source = join(dir, 'flow.board')
  const out = join(dir, 'flow.pdf')
  const box = (id: string, x: number, text: string) => ({
    id,
    type: 'rectangle',
    x,
    y: 0,
    width: 120,
    height: 60,
    color: '#dbeafe',
    text,
  })
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'flow',
      pages: [
        { id: 'one', shapes: [box('a', 0, 'First'), box('b', 300, 'Second')] },
        // an empty page keeps its place: sheet n is page n
        { id: 'two', shapes: [] },
        { id: 'three', shapes: [box('c', 0, 'Third')] },
      ],
    }),
  )
  const { ELECTRON_RUN_AS_NODE: _, ...env } = process.env
  const args = process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []
  const { stdout } = await promisify(execFile)(
    createRequire(join(SHELL_DIR, 'package.json'))('electron') as string,
    [...args, SHELL_DIR, '--headless-export', source, '--to', 'pdf', '--out', out, '--json'],
    {
      env: { ...env, GENOFFICE_USER_DATA: join(dir, 'profile'), GENOFFICE_E2E: '1' },
      timeout: 90_000,
    },
  )
  expect(JSON.parse(stdout.trim().split('\n').pop()!)).toMatchObject({
    status: 'ok',
    output_path: out,
  })
  const pdf = (await readFile(out)).toString('latin1')
  expect(pdf.startsWith('%PDF-')).toBe(true)
  expect(pdf.match(/\/Type\s*\/Page\b/g)).toHaveLength(3)
  // each sheet is its page's objects and the margin round them, in points: the first is 484 by
  // 200 pixels, an empty one the least a picture is
  const sizes = [...pdf.matchAll(/\/MediaBox\s*\[\s*0 0 ([\d.]+) ([\d.]+)\s*\]/g)].map((box) => [
    Math.round(Number(box[1])),
    Math.round(Number(box[2])),
  ])
  expect(sizes).toEqual([
    [363, 150],
    [240, 150],
    [240, 150],
  ])
})
