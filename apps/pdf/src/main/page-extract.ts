import { closeSync, fstatSync, openSync, readSync } from 'node:fs'
import { readFile, stat } from 'node:fs/promises'
import { PdfFileReader } from './pdf-file-reader'
import { chainPdfium, loadPdfium, saveDoc } from './text-edit'
import type { Pdfium } from './text-edit'

interface OnDemandPdfium extends Pdfium {
  HEAPU32: Uint32Array
  addFunction(fn: (...args: number[]) => number, signature: string): number
  removeFunction(pointer: number): void
  _FPDF_LoadCustomDocument(fileAccess: number, password: number): number
  _FPDF_CreateNewDocument(): number
  _FPDF_ImportPagesByIndex(
    dest: number,
    src: number,
    indices: number,
    length: number,
    insertAt: number,
  ): number
}

/**
 * The given pages of the PDF at `path`, as a document of their own (in the
 * order given). The engine reads the file from disk block by block and only
 * touches what those pages reference, so the cost follows the pages and not
 * the file: a page-local operation on a document of any size then runs on a
 * small one. Null when the engine cannot open the file this way (protected
 * with a password this call was not given, or damaged).
 */
export function extractPages(
  path: string,
  pageIndices: readonly number[],
  password?: string,
): Promise<Uint8Array | null> {
  return chainPdfium(async () => {
    const m = (await loadPdfium()) as OnDemandPdfium
    const fd = openSync(path, 'r')
    const pointers: number[] = []
    const alloc = (size: number): number => {
      const pointer = m._malloc(size)
      pointers.push(pointer)
      return pointer
    }
    // int (*m_GetBlock)(void* param, unsigned long position, unsigned char* buf, unsigned long size)
    const getBlock = m.addFunction(
      (_param, position, buffer, size) =>
        readSync(fd, m.HEAPU8, buffer, size, position >>> 0) === size ? 1 : 0,
      'iiiii',
    )
    let source = 0
    let target = 0
    try {
      // FPDF_FILEACCESS { unsigned long m_FileLen; m_GetBlock; void* m_Param }
      const access = alloc(12)
      m.HEAPU32[access >> 2] = fstatSync(fd).size
      m.HEAPU32[(access >> 2) + 1] = getBlock
      m.HEAPU32[(access >> 2) + 2] = 0
      let passwordPointer = 0
      if (password) {
        const bytes = Buffer.from(password, 'utf8')
        passwordPointer = alloc(bytes.length + 1)
        m.HEAPU8.set(bytes, passwordPointer)
        m.HEAPU8[passwordPointer + bytes.length] = 0
      }
      source = m._FPDF_LoadCustomDocument(access, passwordPointer)
      if (!source) return null
      const pageCount = m._FPDF_GetPageCount(source)
      if (pageIndices.some((i) => !Number.isInteger(i) || i < 0 || i >= pageCount)) return null
      target = m._FPDF_CreateNewDocument()
      const indices = alloc(4 * pageIndices.length)
      pageIndices.forEach((pageIndex, i) => {
        m.HEAP32[(indices >> 2) + i] = pageIndex
      })
      if (!m._FPDF_ImportPagesByIndex(target, source, indices, pageIndices.length, 0)) return null
      return saveDoc(m, target)
    } finally {
      if (target) m._FPDF_CloseDocument(target)
      if (source) m._FPDF_CloseDocument(source)
      for (const pointer of pointers) m._free(pointer)
      m.removeFunction(getBlock)
      closeSync(fd)
    }
  })
}

/**
 * extractPages for a file whose pages can also be written back in place
 * (appendPageContentUpdate): null when either side cannot handle the file, so
 * the checks made while editing and the save that follows always agree on
 * which form of the document they work on.
 */
export async function extractEditablePages(
  path: string,
  pageIndices: readonly number[],
): Promise<Uint8Array | null> {
  try {
    const reader = new PdfFileReader(path)
    try {
      for (const pageIndex of pageIndices) reader.pageRef(pageIndex)
    } finally {
      reader.close()
    }
  } catch {
    return null
  }
  return extractPages(path, pageIndices)
}

const RECENT_PAGES = 4
const recentPages = new Map<string, Promise<Uint8Array | null>>()

/**
 * What a check or preview local to one page should run on: that page as a
 * document of its own (pageIndex 0), or the whole file where it cannot be
 * taken out. The last few pages are kept, since an edit asks about the same
 * page many times over.
 */
export async function pageScopedSource(
  path: string,
  pageIndex: number,
): Promise<{ bytes: Uint8Array; pageIndex: number }> {
  const { mtimeMs, size } = await stat(path)
  const key = JSON.stringify([path, mtimeMs, size, pageIndex])
  let pending = recentPages.get(key)
  recentPages.delete(key)
  pending ??= extractEditablePages(path, [pageIndex]).catch(() => null)
  recentPages.set(key, pending)
  for (const stale of [...recentPages.keys()].slice(0, -RECENT_PAGES)) recentPages.delete(stale)
  const page = await pending
  return page
    ? { bytes: page, pageIndex: 0 }
    : { bytes: new Uint8Array(await readFile(path)), pageIndex }
}
