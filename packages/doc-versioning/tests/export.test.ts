/**
 * exportHistory (design: docs/versions-export-design.md, interview 2026-12-25):
 * whole-history zip with one file per version + manifest.json.
 *
 * Coverage note: the name-collision branch and the unreadable-version skip are
 * implemented but not force-tested here — oids are unique per archive (a
 * collision needs two versions with the same second AND the same 7-hex prefix)
 * and an unreadable blob needs object-database surgery; both paths degrade to
 * a manifest `errors` entry without failing the export.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest'
import JSZip from 'jszip'
import { mkdtemp, rm, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ensureRepo, commitVersion, exportHistory } from '../src/index.js'

let userData: string

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-export-'))
})

afterAll(async () => {
  await rm(userData, { recursive: true, force: true })
})

describe('exportHistory', () => {
  it('writes one file per version plus a manifest (Cyrillic path sanitizes)', async () => {
    const docPath = join(tmpdir(), 'docs', 'Отчет Q4.docx')
    const zipPath = join(userData, 'export.zip')
    const opts = { userDataDir: userData, docPath }
    await ensureRepo(opts)
    for (let i = 0; i < 3; i++) {
      const res = await commitVersion({
        ...opts,
        bytes: Buffer.from(`v-${i}`),
        source: 'manual',
        message: `msg-${i}`,
      })
      expect(res.ok).toBe(true)
    }
    const result = await exportHistory({ ...opts, zipPath })
    expect(result.ok).toBe(true)
    expect(result.versions).toBe(3)

    const zip = await JSZip.loadAsync(await readFile(zipPath))
    const names = Object.keys(zip.files)
    expect(names).toContain('manifest.json')
    const versionFiles = names.filter((n) => n !== 'manifest.json')
    expect(versionFiles).toHaveLength(3)
    // shape: <yyyy-MM-dd HH-mm-ss>_<short-oid>.<ext>, Windows-safe
    for (const f of versionFiles) {
      expect(f).toMatch(/^\d{4}-\d{2}-\d{2} \d{2}-\d{2}-\d{2}_[0-9a-f]{7}\.docx$/)
    }

    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    expect(manifest.format).toBe('genoffice-versions-v1')
    expect(manifest.document).toBe(docPath)
    expect(typeof manifest.exportedAt).toBe('string')
    expect(manifest.versions).toHaveLength(3)
    expect(manifest.errors).toEqual([])

    const v0 = manifest.versions.find(
      (v: { message: string }) => v.message === 'msg-0',
    )
    expect(v0).toBeDefined()
    expect(v0.source).toBe('manual')
    expect(versionFiles).toContain(v0.file)
    expect(v0.sizeBytes).toBe(3)
    // the exported bytes round-trip through the archive
    const bytes = await zip.file(v0.file)!.async('nodebuffer')
    expect(bytes.toString('utf8')).toBe('v-0')
  })

  it('returns no-history for a document without a branch', async () => {
    const res = await exportHistory({
      userDataDir: userData,
      docPath: join(tmpdir(), 'docs', 'never-versioned-export.docx'),
      zipPath: join(userData, 'no-history.zip'),
    })
    expect(res).toEqual({ ok: false, error: 'no-history' })
  })
})
