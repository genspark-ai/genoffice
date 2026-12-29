// @vitest-environment node
/**
 * D-fallback coverage for lazy-media (residual-hole doc §4/§5): when the
 * on-disk source cannot serve a lazy-media placeholder (deleted/locked file,
 * part renamed between versions, dangling artifact), materializeLazyDocx
 * with `headFallback` serves the media from the version store's HEAD blob —
 * the independent copy of the document's latest media.
 *
 * The on-disk document file never exists in these tests: the store is the
 * only source, which is exactly the "file gone" case of the hole.
 */
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, expect, it, vi } from 'vitest'
import { createHash } from 'node:crypto'
import { crc32, inflateRawSync } from 'node:zlib'

const state = vi.hoisted(() => ({ userData: '' }))

vi.mock('electron', () => ({
  protocol: {
    isProtocolHandled: () => false,
    handle: vi.fn(),
    registerSchemesAsPrivileged: vi.fn(),
  },
  app: { getPath: () => state.userData },
}))

import { materializeLazyDocx } from '../src/main/lazy-media'
import { commitVersion, ensureRepo } from '@genoffice/doc-versioning'
import { lazyMediaPlaceholder } from '@genoffice/docx-engine/lazy-media'
import { bufferSource, readZipEntries, writeZip } from '@genoffice/docx-engine/zip-splice'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

state.userData = mkdtempSync(join(tmpdir(), 'lazy-media-head-'))
afterAll(() => rmSync(state.userData, { recursive: true, force: true }))

const REAL_MEDIA = Buffer.from('real-media-bytes-from-the-head-blob')
const HASH = createHash('sha256').update('some-old-session-file').digest('hex')

/** a saved archive whose media part is a placeholder naming HASH */
function slimBytes(): Buffer {
  const placeholder = Buffer.from(lazyMediaPlaceholder(HASH))
  return writeZip([
    {
      meta: {
        name: 'word/media/image1.jpg',
        nameBytes: Buffer.from('word/media/image1.jpg'),
        flags: 0,
        method: 0,
        time: 0,
        date: 0,
        crc: crc32(placeholder),
        csize: placeholder.length,
        usize: placeholder.length,
        verMade: 20,
        verNeed: 20,
        intAttr: 0,
        extAttr: 0,
      },
      data: placeholder,
    },
  ])
}

async function mediaOf(bytes: Buffer, name: string): Promise<Buffer | null> {
  const entries = await readZipEntries(bufferSource(bytes))
  const entry = entries.find((e) => e.name === name)
  if (!entry) return null
  const raw = await bufferSource(bytes).read(entry.dataOffset, entry.csize)
  // buildDocx stores binary parts deflated; materialize copies the entry
  // with its method/crc intact, so the saved part must inflate back to the
  // original bytes
  return entry.method === 8 ? Buffer.from(inflateRawSync(raw)) : Buffer.from(raw)
}

it('serves placeholders from the version store HEAD when no disk source exists', async () => {
  const docPath = join(state.userData, 'doc-head.docx')
  await ensureRepo({ userDataDir: state.userData, docPath })
  const head = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>head</w:t></w:r></w:p>',
    binaryParts: [
      {
        path: 'word/media/image1.jpg',
        base64: REAL_MEDIA.toString('base64'),
        extension: 'jpg',
        contentType: 'image/jpeg',
      },
    ],
  })
  await commitVersion({
    userDataDir: state.userData,
    docPath,
    bytes: Buffer.from(head),
    source: 'manual',
  })

  const result = await materializeLazyDocx(slimBytes(), {
    headFallback: { userDataDir: state.userData, docPath },
  })
  expect(await mediaOf(result.bytes, 'word/media/image1.jpg')).toEqual(REAL_MEDIA)
})

it('throws when the HEAD blob lacks the part too — no silent blanks', async () => {
  const docPath = join(state.userData, 'doc-no-media.docx')
  await ensureRepo({ userDataDir: state.userData, docPath })
  const head = await buildDocx({ bodyXml: '<w:p><w:r><w:t>plain</w:t></w:r></w:p>' })
  await commitVersion({
    userDataDir: state.userData,
    docPath,
    bytes: Buffer.from(head),
    source: 'manual',
  })
  await expect(
    materializeLazyDocx(slimBytes(), { headFallback: { userDataDir: state.userData, docPath } }),
  ).rejects.toThrow(/source unavailable/)
})

it('without headFallback the old contract holds: throws when nothing is registered', async () => {
  const docPath = join(state.userData, 'doc-no-fallback.docx')
  await ensureRepo({ userDataDir: state.userData, docPath })
  await expect(materializeLazyDocx(slimBytes())).rejects.toThrow(/source unavailable/)
})
