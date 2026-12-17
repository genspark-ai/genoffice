import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { createHash } from 'node:crypto'
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs'
import { join, sep } from 'node:path'
import { tmpdir } from 'node:os'
import { ProjectStore, canonicalPathKey } from '../src/store.js'

function withDotSegment(filePath: string): string {
  const cut = filePath.lastIndexOf(sep)
  return `${filePath.slice(0, cut)}${sep}.${sep}${filePath.slice(cut + 1)}`
}

function readIndex(tmpDir: string): {
  fileMap: Record<string, string>
  chatIdByPath?: Record<string, string>
} {
  return JSON.parse(readFileSync(join(tmpDir, 'projects', 'index.json'), 'utf8'))
}

describe('canonical path identity', () => {
  let tmpDir: string
  let store: ProjectStore

  beforeEach(() => {
    tmpDir = mkdtempSync(join(tmpdir(), 'project-store-canonical-'))
    store = new ProjectStore(tmpDir)
    store.ensureDefaultProject()
  })

  afterEach(() => {
    rmSync(tmpDir, { recursive: true, force: true })
  })

  describe('canonicalPathKey', () => {
    it('resolves an existing file to its real path', () => {
      const filePath = join(tmpDir, 'exists.docx')
      writeFileSync(filePath, 'doc', 'utf8')
      expect(canonicalPathKey(filePath)).toBe(canonicalPathKey(withDotSegment(filePath)))
      expect(canonicalPathKey(filePath)).not.toBe(withDotSegment(filePath))
    })

    it('keys a missing file under its resolved directory', () => {
      const missing = join(tmpDir, 'missing.docx')
      expect(canonicalPathKey(missing)).toBe(join(canonicalPathKey(tmpDir), 'missing.docx'))
    })

    it('uses the given path when neither it nor its directory resolve', () => {
      const missing = join(tmpDir, 'no-such-dir', 'missing.docx')
      expect(canonicalPathKey(missing)).toBe(missing)
    })

    it('maps Unicode-normalization variants of one name to one key', () => {
      const nfc = join(tmpDir, 'caf\u00e9.docx')
      const nfd = join(tmpDir, 'cafe\u0301.docx')
      expect(nfc).not.toBe(nfd)
      expect(canonicalPathKey(nfc)).toBe(canonicalPathKey(nfd))
    })
  })

  it('resolves equivalent spellings of one file to a single membership and chat', () => {
    const filePath = join(tmpDir, 'plan.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const dotted = withDotSegment(filePath)

    const first = store.resolveChatForFile(filePath)
    store.appendChatMessage(first.projectId, first.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(first.projectId, first.chatId, { role: 'assistant', text: 'a' })

    const second = store.resolveChatForFile(dotted)
    expect(second.projectId).toBe(first.projectId)
    expect(second.chatId).toBe(first.chatId)

    const index = readIndex(tmpDir)
    expect(Object.keys(index.fileMap)).toHaveLength(1)
    expect(Object.keys(index.chatIdByPath ?? {})).toHaveLength(1)
    expect(store.getProject('default')?.files).toHaveLength(1)
  })

  it('appends through either spelling land in the same transcript', () => {
    const filePath = join(tmpDir, 'plan.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const dotted = withDotSegment(filePath)

    const first = store.resolveChatForFile(filePath)
    store.appendChatMessage(first.projectId, first.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(first.projectId, first.chatId, { role: 'assistant', text: 'a' })

    const viaDotted = store.chatIdForPath(dotted, first.projectId)
    store.appendChatMessage(first.projectId, viaDotted, { role: 'user', text: 'q2' })

    expect(store.loadChat(first.projectId, first.chatId).map((m) => m.text)).toEqual([
      'q',
      'a',
      'q2',
    ])
  })

  it('finds a chat an older version wrote under the raw path hash', () => {
    const filePath = join(tmpDir, 'legacy.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const dotted = withDotSegment(filePath)

    // How the previous version derived the id: sha256 of the raw spelling
    const legacyId = createHash('sha256').update(dotted).digest('hex').slice(0, 16)
    expect(legacyId).not.toBe(ProjectStore.chatIdForFile(dotted))
    const chatsDir = join(tmpDir, 'projects', 'default', 'chats')
    mkdirSync(chatsDir, { recursive: true })
    writeFileSync(
      join(chatsDir, `${legacyId}.jsonl`),
      `${JSON.stringify({ seq: 0, ts: new Date().toISOString(), role: 'user', text: 'old' })}\n`,
      'utf8',
    )

    expect(store.chatIdForPath(dotted, 'default')).toBe(legacyId)
    const resolved = store.resolveChatForFile(dotted)
    expect(resolved.chatId).toBe(legacyId)
    expect(store.loadChat(resolved.projectId, resolved.chatId).map((m) => m.text)).toEqual(['old'])
  })

  describe('index entries an older macOS version keyed under the NFD spelling', () => {
    const nfdName = 'cafe\u0301.docx'
    const nfcName = 'caf\u00e9.docx'

    /** index.json and project.json as the previous version wrote them: raw NFD keys */
    function seedLegacyIndex(nfd: string, chatId: string | undefined): string {
      const legacyId = createHash('sha256').update(nfd).digest('hex').slice(0, 16)
      const indexPath = join(tmpDir, 'projects', 'index.json')
      const index = JSON.parse(readFileSync(indexPath, 'utf8'))
      index.fileMap[nfd] = 'default'
      if (chatId !== undefined) index.chatIdByPath = { [nfd]: chatId }
      writeFileSync(indexPath, JSON.stringify(index), 'utf8')
      const projectPath = join(tmpDir, 'projects', 'default', 'project.json')
      const project = JSON.parse(readFileSync(projectPath, 'utf8'))
      project.files = [nfd]
      writeFileSync(projectPath, JSON.stringify(project), 'utf8')
      const chatsDir = join(tmpDir, 'projects', 'default', 'chats')
      mkdirSync(chatsDir, { recursive: true })
      writeFileSync(
        join(chatsDir, `${legacyId}.jsonl`),
        `${JSON.stringify({ seq: 0, ts: new Date().toISOString(), role: 'user', text: 'old' })}\n`,
        'utf8',
      )
      return legacyId
    }

    function expectSingleLegacyIdentity(nfd: string, nfc: string, legacyId: string): void {
      const viaNfd = store.resolveChatForFile(nfd)
      expect(viaNfd.projectId).toBe('default')
      expect(viaNfd.chatId).toBe(legacyId)
      const viaNfc = store.resolveChatForFile(nfc)
      expect(viaNfc.projectId).toBe('default')
      expect(viaNfc.chatId).toBe(legacyId)
      expect(store.loadChat('default', legacyId).map((m) => m.text)).toEqual(['old'])

      const index = readIndex(tmpDir)
      expect(Object.keys(index.fileMap)).toHaveLength(1)
      expect(Object.keys(index.chatIdByPath ?? {})).toHaveLength(1)
      expect(index.chatIdByPath?.[canonicalPathKey(nfd)]).toBe(legacyId)
      expect(store.getProject('default')?.files).toHaveLength(1)
    }

    it('finds the registered chat through the NFD and the NFC spelling', () => {
      const nfd = join(tmpDir, nfdName)
      const nfc = join(tmpDir, nfcName)
      writeFileSync(nfd, 'doc', 'utf8')
      expect(canonicalPathKey(nfd)).not.toBe(nfd)
      const legacyId = createHash('sha256').update(nfd).digest('hex').slice(0, 16)
      seedLegacyIndex(nfd, legacyId)

      expectSingleLegacyIdentity(nfd, nfc, legacyId)
    })

    it('finds an unregistered chat written under the raw NFD path hash', () => {
      const nfd = join(tmpDir, nfdName)
      const nfc = join(tmpDir, nfcName)
      writeFileSync(nfd, 'doc', 'utf8')
      const legacyId = seedLegacyIndex(nfd, undefined)
      expect(legacyId).not.toBe(ProjectStore.chatIdForFile(nfd))

      expect(store.chatIdForPath(nfd, 'default')).toBe(legacyId)
      expectSingleLegacyIdentity(nfd, nfc, legacyId)
    })
  })

  it('rename through an equivalent spelling keeps the same chat', () => {
    const filePath = join(tmpDir, 'before.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const ids = store.resolveChatForFile(filePath)
    store.appendChatMessage(ids.projectId, ids.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(ids.projectId, ids.chatId, { role: 'assistant', text: 'a' })

    const renamed = join(tmpDir, 'after.docx')
    renameFile(filePath, renamed)
    store.fileRenamed(withDotSegment(filePath), renamed)

    const after = store.resolveChatForFile(renamed)
    expect(after.chatId).toBe(ids.chatId)
    expect(store.loadChat(after.projectId, after.chatId).map((m) => m.text)).toEqual(['q', 'a'])
  })

  it('moves a file into another project through an equivalent spelling', () => {
    const filePath = join(tmpDir, 'movable.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const dotted = withDotSegment(filePath)
    const ids = store.resolveChatForFile(filePath)
    store.appendChatMessage(ids.projectId, ids.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(ids.projectId, ids.chatId, { role: 'assistant', text: 'a' })

    const project = store.createProject('Target')
    store.moveFileToProject(dotted, project.id)

    expect(store.resolveProjectForFile(filePath)).toBe(project.id)
    expect(store.loadChat(project.id, ids.chatId)).toHaveLength(2)
    expect(store.getProject('default')?.files).toHaveLength(0)
    expect(store.getProject(project.id)?.files).toHaveLength(1)
  })

  it('derives a stable 16 hex chat id from the canonical key', () => {
    const filePath = join(tmpDir, 'stable.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    expect(ProjectStore.chatIdForFile(filePath)).toMatch(/^[0-9a-f]{16}$/)
    expect(ProjectStore.chatIdForFile(filePath)).toBe(
      ProjectStore.chatIdForFile(withDotSegment(filePath)),
    )
  })
})

describe('canonical path identity for symlinks', () => {
  let tmpDir: string
  let store: ProjectStore
  let canSymlink = false

  beforeAll(() => {
    const probe = mkdtempSync(join(tmpdir(), 'project-store-symlink-probe-'))
    try {
      const target = join(probe, 'target.docx')
      writeFileSync(target, 'doc', 'utf8')
      symlinkSync(target, join(probe, 'link.docx'), 'file')
      canSymlink = true
    } catch {
      canSymlink = false
    } finally {
      rmSync(probe, { recursive: true, force: true })
    }
  })

  beforeEach(() => {
    tmpDir = mkdtempSync(join(tmpdir(), 'project-store-symlink-'))
    store = new ProjectStore(tmpDir)
    store.ensureDefaultProject()
  })

  afterEach(() => {
    rmSync(tmpDir, { recursive: true, force: true })
  })

  afterAll(() => {
    canSymlink = false
  })

  it.skipIf(!canSymlink)('resolves a symlink to the same identity as its target', () => {
    const target = join(tmpDir, 'target.docx')
    writeFileSync(target, 'doc', 'utf8')
    const link = join(tmpDir, 'link.docx')
    symlinkSync(target, link, 'file')

    const real = store.resolveChatForFile(target)
    store.appendChatMessage(real.projectId, real.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(real.projectId, real.chatId, { role: 'assistant', text: 'a' })

    const viaLink = store.resolveChatForFile(link)
    expect(viaLink.projectId).toBe(real.projectId)
    expect(viaLink.chatId).toBe(real.chatId)
    expect(Object.keys(readIndex(tmpDir).fileMap)).toHaveLength(1)
    expect(store.getProject('default')?.files).toHaveLength(1)
  })
})

describe.skipIf(process.platform !== 'win32')('canonical path identity for case variants', () => {
  let tmpDir: string
  let store: ProjectStore

  beforeEach(() => {
    tmpDir = mkdtempSync(join(tmpdir(), 'project-store-case-'))
    store = new ProjectStore(tmpDir)
    store.ensureDefaultProject()
  })

  afterEach(() => {
    rmSync(tmpDir, { recursive: true, force: true })
  })

  it('resolves Windows case variants of one file to a single identity', () => {
    const filePath = join(tmpDir, 'MixedCase.docx')
    writeFileSync(filePath, 'doc', 'utf8')
    const shouted = filePath.toUpperCase()
    expect(shouted).not.toBe(filePath)
    expect(existsSync(shouted)).toBe(true)

    const real = store.resolveChatForFile(filePath)
    store.appendChatMessage(real.projectId, real.chatId, { role: 'user', text: 'q' })
    store.appendChatMessage(real.projectId, real.chatId, { role: 'assistant', text: 'a' })

    const viaShout = store.resolveChatForFile(shouted)
    expect(viaShout.projectId).toBe(real.projectId)
    expect(viaShout.chatId).toBe(real.chatId)
    expect(Object.keys(readIndex(tmpDir).fileMap)).toHaveLength(1)
    expect(store.getProject('default')?.files).toHaveLength(1)
  })
})

describe.skipIf(process.platform !== 'win32')('canonical path identity for network paths', () => {
  let tmpDir: string
  let store: ProjectStore

  /** A host that cannot resolve: any realpath on it waits for the SMB timeout. */
  const unc = String.raw`\\offline-share.invalid\docs\plan.docx`

  beforeEach(() => {
    tmpDir = mkdtempSync(join(tmpdir(), 'project-store-unc-'))
    store = new ProjectStore(tmpDir)
    store.ensureDefaultProject()
  })

  afterEach(() => {
    rmSync(tmpDir, { recursive: true, force: true })
  })

  it('keys a share path without resolving it over the network', () => {
    const started = performance.now()
    const key = canonicalPathKey(unc)
    const elapsed = performance.now() - started

    expect(key).toBe(unc)
    // An unresolved share costs the SMB timeout (tens of seconds), so anything
    // near that means realpath got called.
    expect(elapsed).toBeLessThan(1_000)
  })

  it('folds dot segments in a share path without resolving it', () => {
    const dotted = String.raw`\\offline-share.invalid\docs\.\plan.docx`
    expect(canonicalPathKey(dotted)).toBe(unc)
    expect(canonicalPathKey(String.raw`\\offline-share.invalid\docs\sub\..\plan.docx`)).toBe(unc)
  })

  it('keeps one membership and one chat for a share document', () => {
    const first = store.resolveChatForFile(unc)
    const second = store.resolveChatForFile(String.raw`\\offline-share.invalid\docs\.\plan.docx`)

    expect(second).toEqual(first)
    expect(store.getProject('default')?.files).toEqual([unc])
  })

  it('treats the long-path UNC form as a share as well', () => {
    const longUnc = String.raw`\\?\UNC\offline-share.invalid\docs\plan.docx`
    expect(canonicalPathKey(longUnc)).toBe(unc)
  })
})

describe('network path identity, wherever the suite runs', () => {
  let tmpDir: string
  let store: ProjectStore
  const platform = process.platform
  const unc = String.raw`\\offline-share.invalid\Docs\Plan.docx`

  beforeEach(() => {
    Object.defineProperty(process, 'platform', { value: 'win32' })
    tmpDir = mkdtempSync(join(tmpdir(), 'project-store-unc-'))
    store = new ProjectStore(tmpDir)
    store.ensureDefaultProject()
  })

  afterEach(() => {
    Object.defineProperty(process, 'platform', { value: platform })
    rmSync(tmpDir, { recursive: true, force: true })
  })

  it('keys the forward-slash and long-path spellings as the share path', () => {
    expect(canonicalPathKey('//offline-share.invalid/Docs/Plan.docx')).toBe(unc)
    expect(canonicalPathKey(String.raw`\\?\UNC\offline-share.invalid\Docs\Plan.docx`)).toBe(unc)
    expect(canonicalPathKey(String.raw`\\.\COM1`)).not.toBe(String.raw`\\COM1`)
  })

  it('keeps one membership and one chat across casings of a share path', () => {
    const first = store.resolveChatForFile(unc)
    const second = store.resolveChatForFile(unc.toLowerCase())
    const third = store.resolveChatForFile('//OFFLINE-SHARE.INVALID/docs/plan.docx')

    expect(second).toEqual(first)
    expect(third).toEqual(first)
    expect(store.getProject('default')?.files).toEqual([unc])
    const index = readIndex(tmpDir)
    expect(Object.keys(index.fileMap).filter((k) => /plan\.docx$/i.test(k))).toHaveLength(1)
    expect(Object.keys(index.chatIdByPath ?? {})).toHaveLength(1)
  })

  it('finds a chat written before the mapping under the casing realpath reported', () => {
    const legacyId = createHash('sha256').update(unc).digest('hex').slice(0, 16)
    const projects = join(tmpDir, 'projects')
    const index = readIndex(tmpDir)
    writeFileSync(
      join(projects, 'index.json'),
      JSON.stringify({ ...index, fileMap: { ...index.fileMap, [unc]: 'default' } }),
    )
    mkdirSync(join(projects, 'default', 'chats'), { recursive: true })
    writeFileSync(join(projects, 'default', 'chats', `${legacyId}.jsonl`), '')

    expect(store.resolveChatForFile(unc.toLowerCase()).chatId).toBe(legacyId)
  })

  it('a case-only rename keeps the chat when both casings were already stored', () => {
    const lower = unc.toLowerCase()
    const index = readIndex(tmpDir)
    writeFileSync(
      join(tmpDir, 'projects', 'index.json'),
      JSON.stringify({
        ...index,
        fileMap: { ...index.fileMap, [unc]: 'default', [lower]: 'default' },
        chatIdByPath: { [unc]: 'chat-upper', [lower]: 'chat-lower' },
      }),
    )
    const chats = join(tmpDir, 'projects', 'default', 'chats')
    mkdirSync(chats, { recursive: true })
    writeFileSync(join(chats, 'chat-upper.jsonl'), '')
    writeFileSync(join(chats, 'chat-lower.jsonl'), '')

    store.fileRenamed(unc, lower)

    expect(existsSync(join(chats, 'chat-lower.jsonl'))).toBe(true)
    expect(existsSync(join(chats, 'chat-upper.jsonl'))).toBe(true)
    const after = readIndex(tmpDir)
    expect(after.chatIdByPath).toEqual({ [lower]: 'chat-upper' })
    expect(Object.keys(after.fileMap).filter((k) => /plan\.docx$/i.test(k))).toEqual([lower])
  })

  it('a case-only rename takes the file off the project that listed the other casing', () => {
    const lower = unc.toLowerCase()
    const other = store.createProject('Other')
    const projects = join(tmpDir, 'projects')
    const index = readIndex(tmpDir)
    writeFileSync(
      join(projects, 'index.json'),
      JSON.stringify({
        ...index,
        fileMap: { ...index.fileMap, [unc]: 'default', [lower]: other.id },
      }),
    )
    for (const [id, file] of [
      ['default', unc],
      [other.id, lower],
    ] as const) {
      const projectFile = join(projects, id, 'project.json')
      const data = JSON.parse(readFileSync(projectFile, 'utf8'))
      writeFileSync(projectFile, JSON.stringify({ ...data, files: [file] }))
    }

    store.fileRenamed(unc, lower)

    expect(store.getProject(other.id)?.files).toEqual([])
    expect(store.getProject('default')?.files).toEqual([lower])
    expect(readIndex(tmpDir).fileMap[lower]).toBe('default')
  })

  it('a case-only rename lists the file in the owner when only the other project listed it', () => {
    const lower = unc.toLowerCase()
    const other = store.createProject('Other')
    const projects = join(tmpDir, 'projects')
    const index = readIndex(tmpDir)
    writeFileSync(
      join(projects, 'index.json'),
      JSON.stringify({
        ...index,
        fileMap: { ...index.fileMap, [unc]: 'default', [lower]: other.id },
      }),
    )
    const projectFile = join(projects, other.id, 'project.json')
    const data = JSON.parse(readFileSync(projectFile, 'utf8'))
    writeFileSync(projectFile, JSON.stringify({ ...data, files: [lower] }))

    store.fileRenamed(unc, lower)

    expect(store.getProject(other.id)?.files).toEqual([])
    expect(store.getProject('default')?.files).toEqual([lower])
    expect(readIndex(tmpDir).fileMap[lower]).toBe('default')
  })

  it('follows a share document renamed under another casing', () => {
    const { chatId } = store.resolveChatForFile(unc)
    const renamed = String.raw`\\offline-share.invalid\Docs\Final.docx`
    store.fileRenamed(unc.toUpperCase(), renamed)

    expect(store.resolveChatForFile(renamed).chatId).toBe(chatId)
    expect(store.getProject('default')?.files).toEqual([renamed])
  })
})

function renameFile(from: string, to: string): void {
  writeFileSync(to, readFileSync(from))
  rmSyncFile(from)
}

function rmSyncFile(path: string): void {
  rmSync(path, { force: true })
}
