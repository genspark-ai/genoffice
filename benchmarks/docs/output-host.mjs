/* global document */
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { DOMParser } from '@xmldom/xmldom'
import { PDFDocument } from 'pdf-lib'

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const hash = (data) => createHash('sha256').update(data).digest('hex')
const compact = (value) => value.replace(/\s/gu, '')

export async function docxOutput(bytes, manifest, before, inserted) {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true })
  const xml = await zip.file('word/document.xml')?.async('string')
  assert.ok(xml, 'Saved DOCX has no document.xml')
  const root = new DOMParser().parseFromString(xml, 'application/xml')
  const text = Array.from(root.getElementsByTagNameNS(word, 't'), (node) => node.textContent).join(
    '',
  )
  assert.equal(
    root.getElementsByTagNameNS(word, 'drawing').length,
    manifest.structure.drawingPlacements,
    'Saved DOCX changed the number of drawing placements',
  )
  const expectedEdit = before + inserted
  assert.equal(text.split(expectedEdit).length, 2, 'Saved edit is missing or repeated')
  assert.equal(
    hash(text.replace(expectedEdit, before)),
    manifest.bodyTextSha256,
    'Saved DOCX did not preserve the complete fixture body plus the intended edit',
  )
  const media = await Promise.all(
    Object.keys(zip.files)
      .filter((name) => name.startsWith('word/media/') && !zip.files[name].dir)
      .map((name) => zip.files[name].async('nodebuffer').then(hash)),
  )
  assert.deepEqual(
    [...new Set(media)].sort(),
    [...new Set(Object.values(manifest.mediaSha256))].sort(),
    'Saved DOCX changed the fixture image bytes',
  )
  return {
    bytes: bytes.length,
    sha256: hash(bytes),
    bodySha256: hash(text),
    uniqueMedia: new Set(media).size,
  }
}

const printMarkers = [
  'FVP1-FIRST',
  'FVP1-TABLE-TOP',
  'FVP1-EDIT-MIDDLE',
  'FVP1-MEDIA',
  'FVP1-EDIT-TAIL',
  'FVP1-FINAL',
]
const editSuffix = 'Spool-ribbonentrytwo.x'

export async function checkPdf(bytes, printPages) {
  const { getDocument, OPS } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const loading = getDocument({ data: Uint8Array.from(bytes), verbosity: 0 })
  try {
    const pdf = await loading.promise
    assert.equal(pdf.numPages, printPages.length, 'PDF lost, gained or duplicated a rendered page')
    const pages = {}
    let images = 0
    for (let ix = 0; ix < pdf.numPages; ix++) {
      const page = await pdf.getPage(ix + 1)
      const expected = printPages[ix]
      assert.equal(expected.index, ix, 'Print groups omitted or reordered a preview page')
      const viewport = page.getViewport({ scale: 1 })
      assert.ok(
        Math.abs(viewport.width - expected.width) <= 2 &&
          Math.abs(viewport.height - expected.height) <= 2,
        `PDF page ${ix + 1} has wrong geometry: ${viewport.width}×${viewport.height} (expected ${expected.width}×${expected.height})`,
      )
      const layer = await page.getTextContent()
      const text = compact(layer.items.map((item) => item.str ?? '').join(''))
      for (const anchor of printMarkers) {
        if (expected.markers.includes(anchor)) {
          assert.ok(text.includes(anchor), `PDF page ${ix + 1} is missing ${anchor}`)
          assert.ok(!Object.hasOwn(pages, anchor), `Duplicate preview marker: ${anchor}`)
          pages[anchor] = ix + 1
        } else assert.ok(!text.includes(anchor), `Unexpected page for ${anchor}: ${ix + 1}`)
      }
      if (expected.bodyTokens.length)
        assert.ok(
          expected.bodyTokens.some((token) => text.includes(token)),
          `PDF page ${ix + 1} is missing its distinctive body text`,
        )
      if (expected.markers.includes('FVP1-EDIT-MIDDLE'))
        assert.ok(text.includes(editSuffix), 'PDF omitted the unsaved edit')
      if (expected.hasImage) {
        const ops = await page.getOperatorList()
        assert.ok(
          ops.fnArray.some((op) =>
            [
              OPS.paintImageXObject,
              OPS.paintInlineImageXObject,
              OPS.paintImageXObjectRepeat,
              OPS.paintInlineImageXObjectGroup,
            ].includes(op),
          ),
          `PDF page ${ix + 1} omitted an expected image`,
        )
        images++
      }
      page.cleanup()
    }
    assert.deepEqual(
      Object.keys(pages).sort(),
      [...printMarkers].sort(),
      'Incomplete PDF landmark coverage',
    )
    assert.ok(
      pages['FVP1-FIRST'] === 1 &&
        pages['FVP1-FIRST'] <= pages['FVP1-TABLE-TOP'] &&
        pages['FVP1-TABLE-TOP'] <= pages['FVP1-MEDIA'] &&
        pages['FVP1-MEDIA'] < pages['FVP1-EDIT-MIDDLE'] &&
        pages['FVP1-EDIT-MIDDLE'] < pages['FVP1-EDIT-TAIL'] &&
        pages['FVP1-EDIT-TAIL'] <= pages['FVP1-FINAL'] &&
        pages['FVP1-FINAL'] === pdf.numPages &&
        images > 0,
      'PDF landmark order or image coverage is inconsistent with the full fixture',
    )
    return {
      bytes: bytes.length,
      sha256: hash(bytes),
      pageCount: pdf.numPages,
      pages,
      imagePagesVerified: images,
    }
  } finally {
    await loading.destroy()
  }
}

function visiblePrintGroup(markers) {
  // Print preview uses clipped clones. Only record landmarks and images actually in
  // the visible window of the current sheet, not hidden copies in neighboring sheets.
  function onSheet(el, boxes, sheet) {
    if (!el.checkVisibility({ visibilityProperty: true, opacityProperty: true })) return false
    const paper = sheet.getBoundingClientRect()
    const clip = el.closest('.pv-clip')?.getBoundingClientRect() ?? paper
    return [...boxes].some((box) => {
      const midY = (box.top + box.bottom) / 2
      return (
        box.width > 0 &&
        box.height > 0 &&
        midY >= Math.max(paper.top, clip.top) &&
        midY <= Math.min(paper.bottom, clip.bottom) &&
        box.right > Math.max(paper.left, clip.left) &&
        box.left < Math.min(paper.right, clip.right)
      )
    })
  }

  return [...document.querySelectorAll('.pv-page')].flatMap((sheet, index) => {
    if (sheet.classList.contains('pv-print-skip')) return []
    const found = []
    const tokens = []
    for (const el of sheet.querySelectorAll('.pv-content :is(p,h1,h2,h3,h4,h5,h6)')) {
      const content = el.textContent.replace(/\s/gu, '')
      const candidates = markers.filter((marker) => content.includes(marker))
      const bodyTokens =
        tokens.length < 24 ? content.match(/Prism-[0-9]{2}\/[0-4]|token[0-9]{3}\.[0-9]{2}/g) : null
      if (!candidates.length && !bodyTokens?.length) continue
      const range = document.createRange()
      range.selectNodeContents(el)
      if (!onSheet(el, range.getClientRects(), sheet)) continue
      found.push(...candidates)
      if (bodyTokens) tokens.push(...bodyTokens)
    }
    return [
      {
        index,
        width: parseFloat(sheet.style.width) * 0.75,
        height: parseFloat(sheet.style.height) * 0.75,
        markers: [...new Set(found)],
        bodyTokens: [...new Set(tokens)],
        hasImage: [...sheet.querySelectorAll('.pv-content img')].some(
          (img) => img.naturalWidth > 0 && onSheet(img, img.getClientRects(), sheet),
        ),
      },
    ]
  })
}

export async function attachOutputHost(page, directory) {
  const info = { printPages: [], printAttempts: 0 }
  const fragments = []
  await page.exposeBinding('docsPerfHost', async (_, name, arg) => {
    try {
      if (name === 'save') {
        await mkdir(directory, { recursive: true })
        const path = join(directory, 'roundtrip.docx')
        await writeFile(path, Buffer.from(arg, 'base64'), { flag: 'wx' })
        info.docx = await readFile(path)
        return { ok: true }
      }
      if (name === 'print') {
        info.printAttempts++
        const { w, h, scale } = arg
        const pages = await page.evaluate(visiblePrintGroup, printMarkers)
        const bytes = await page.pdf({
          width: `${w / 1440}in`,
          height: `${h / 1440}in`,
          printBackground: true,
          scale: scale ?? 1,
          timeout: 60_000,
        })
        const part = await PDFDocument.load(bytes)
        assert.equal(
          part.getPageCount(),
          pages.length,
          'Chromium output page count differs from the requested preview group',
        )
        fragments.push(bytes)
        info.printPages.push(...pages)
        return { ok: true, base64: bytes.toString('base64') }
      }
      if (name === 'merge') {
        assert.equal(
          arg.length,
          fragments.length,
          'Unexpected number of PDF fragments at the host boundary',
        )
        const merged = await PDFDocument.create()
        for (const [i, base64] of arg.entries()) {
          const bytes = Buffer.from(base64, 'base64')
          assert.ok(bytes.equals(fragments[i]), 'Renderer changed print fragment bytes or order')
          const part = await PDFDocument.load(bytes)
          const copies = await merged.copyPages(part, part.getPageIndices())
          for (const sheet of copies) merged.addPage(sheet)
        }
        await mkdir(directory, { recursive: true })
        const path = join(directory, 'fixture-v1.pdf')
        await writeFile(path, await merged.save(), { flag: 'wx' })
        info.pdf = await readFile(path)
        return { ok: true, path: 'benchmark-output.pdf' }
      }
      if (name === 'validatePdf') {
        assert.ok(info.pdf, 'Production export did not deliver PDF bytes')
        return { ok: true, ...(await checkPdf(info.pdf, info.printPages)) }
      }
      throw new Error(`Unknown output host operation: ${name}`)
    } catch (error) {
      info.lastError = error.message
      return { ok: false, error: error.message }
    }
  })
  return { info, cleanup: () => rm(directory, { recursive: true, force: true }) }
}
