// genspark-ai/genoffice#3170: the themes folder as the menu and the editor read it
import { mkdtemp, mkdir, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import {
  USER_THEME_MAX_BYTES,
  listUserThemes,
  readUserTheme,
  userThemeExists,
} from '../src/main/user-themes'

let root: string
let dir: string
beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'md-user-themes-'))
  dir = join(root, 'markdown-themes')
  await mkdir(dir)
})
afterEach(async () => {
  await rm(root, { recursive: true, force: true })
})

describe('listUserThemes', () => {
  it('lists the CSS files by name, with a name header when there is one', async () => {
    await writeFile(join(dir, 'brief.css'), '/* name: Legal brief */\n.doc-page {}')
    await writeFile(join(dir, 'Company memo.css'), '.doc-page {}')
    await writeFile(join(dir, 'notes.txt'), 'not a theme')
    expect(await listUserThemes(dir)).toEqual([
      { id: 'user:Company memo.css', name: 'Company memo' },
      { id: 'user:brief.css', name: 'Legal brief' },
    ])
  })

  it('skips folders, symlinks, oversized files and unsafe names', async () => {
    await mkdir(join(dir, 'folder.css'))
    const outside = join(root, 'outside.css')
    await writeFile(outside, '.doc-page {}')
    await symlink(outside, join(dir, 'linked.css'))
    await writeFile(join(dir, 'huge.css'), 'a'.repeat(USER_THEME_MAX_BYTES + 1))
    await writeFile(join(dir, "it's.css"), '.doc-page {}')
    await writeFile(join(dir, 'ok.css'), '.doc-page {}')
    expect((await listUserThemes(dir)).map((t) => t.id)).toEqual(['user:ok.css'])
  })

  it('is empty when the folder does not exist', async () => {
    expect(await listUserThemes(join(root, 'missing'))).toEqual([])
  })
})

describe('readUserTheme', () => {
  it('reads a listed theme', async () => {
    await writeFile(join(dir, 'brief.css'), '.doc-page { --text: #111; }')
    expect(await readUserTheme(dir, 'user:brief.css')).toBe('.doc-page { --text: #111; }')
    expect(await userThemeExists(dir, 'user:brief.css')).toBe(true)
  })

  it('reads nothing outside the folder or that is not a theme', async () => {
    await writeFile(join(root, 'secret.css'), 'secret')
    expect(await readUserTheme(dir, 'user:../secret.css')).toBeNull()
    expect(await readUserTheme(dir, 'nord')).toBeNull()
    expect(await readUserTheme(dir, 'user:missing.css')).toBeNull()
    expect(await userThemeExists(dir, 'user:missing.css')).toBe(false)
  })
})
