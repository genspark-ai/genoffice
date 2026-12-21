import { mkdir, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import type { VoiceFile, VoiceFileRejection } from '../../shared/voice-api'

export const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
}

// what the assistant panels read, so a file taken here is one they can open
const FILE_EXTS = new Set([
  ...Object.keys(IMAGE_MIME),
  ...['doc', 'docx', 'pdf', 'ppt', 'pptx', 'xls', 'xlsx', 'xlsm'],
  ...['txt', 'md', 'markdown', 'csv', 'tsv', 'json', 'yaml', 'yml', 'xml', 'html', 'htm', 'log'],
  ...[
    'js',
    'ts',
    'tsx',
    'jsx',
    'py',
    'java',
    'c',
    'h',
    'cpp',
    'go',
    'rs',
    'rb',
    'sh',
    'sql',
    'css',
  ],
])
const MAX_BYTES = 50 * 1024 * 1024
const MAX_IMAGE_BYTES = 5 * 1024 * 1024
export const MAX_FILES = 10

export const isImage = (file: VoiceFile): boolean => file.ext in IMAGE_MIME

export async function describeFile(
  path: string,
): Promise<{ file: VoiceFile } | { rejected: VoiceFileRejection }> {
  const name = basename(path)
  const ext = extname(name).slice(1).toLowerCase()
  const info = await stat(path).catch(() => null)
  if (!FILE_EXTS.has(ext) || !info?.isFile()) return { rejected: { name, reason: 'type' } }
  if (info.size > (ext in IMAGE_MIME ? MAX_IMAGE_BYTES : MAX_BYTES)) {
    return { rejected: { name, reason: 'size' } }
  }
  return { file: { path, name, ext, sizeBytes: info.size } }
}

let pastedSeq = 0
const PASTED_KEPT_MS = 7 * 24 * 60 * 60 * 1000
const pruned = new Set<string>()

/** Once a run: pasted bitmaps a week old are no longer waiting for anything. */
async function prunePasted(dir: string, now: number): Promise<void> {
  if (pruned.has(dir)) return
  pruned.add(dir)
  for (const name of await readdir(dir).catch(() => [])) {
    const path = join(dir, name)
    const info = await stat(path).catch(() => null)
    if (info?.isFile() && info.mtimeMs < now - PASTED_KEPT_MS) await rm(path, { force: true })
  }
}

/** A pasted bitmap has no file behind it: it becomes one, named by when it was pasted. */
export async function savePasted(
  dir: string,
  data: Uint8Array,
  mime: string,
  now = new Date(),
): Promise<string | null> {
  const ext = Object.keys(IMAGE_MIME).find((key) => IMAGE_MIME[key] === mime)
  if (!ext || data.byteLength === 0) return null
  await mkdir(dir, { recursive: true })
  await prunePasted(dir, now.getTime())
  const stamp = now.toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '-')
  const path = join(dir, `clipboard-${stamp}-${++pastedSeq}.${ext}`)
  await writeFile(path, data)
  return path
}

export async function dataUrl(file: VoiceFile): Promise<string> {
  return `data:${IMAGE_MIME[file.ext]};base64,${(await readFile(file.path)).toString('base64')}`
}
