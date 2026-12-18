import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import test from 'node:test'
import JSZip from 'jszip'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { docxOutput, checkPdf } from './output-host.mjs'

const load = (name) => readFile(new URL(name, import.meta.url))
const manifest = JSON.parse(await load('./fixture-v1.manifest.json'))
const before = 'FVP1-EDIT-MIDDLE 模拟中点。Spool-ribbon entry two.'

test('the saved-output oracle accepts the precise edit and refuses an unchanged or damaged DOCX', async () => {
  const original = await load('./fixture-v1.docx')
  await assert.rejects(docxOutput(original, manifest, before, 'x'), /Saved edit is missing/)
  const zip = await JSZip.loadAsync(original)
  const xml = await zip.file('word/document.xml').async('string')
  zip.file('word/document.xml', xml.replace(before, before + 'x'))
  const saved = await zip.generateAsync({ type: 'nodebuffer' })
  const result = await docxOutput(saved, manifest, before, 'x')
  assert.equal(result.uniqueMedia, 9)
  assert.notEqual(result.bodySha256, manifest.bodyTextSha256)
  zip.remove('word/media/synthetic-00.png')
  const lostMedia = await zip.generateAsync({ type: 'nodebuffer' })
  await assert.rejects(
    docxOutput(lostMedia, manifest, before, 'x'),
    /changed the fixture image bytes/,
  )
})

test('fewer printable pages can never become a successful PDF observation', async () => {
  const shortened = await PDFDocument.create()
  shortened.addPage()
  await assert.rejects(
    checkPdf(await shortened.save(), [{ index: 0 }, { index: 1 }]),
    /omitted|lost, gained or duplicated/,
  )
})

test('the PDF oracle checks ordered marker pages, the unsaved edit, and an actual PDF image', async () => {
  const pdf = await PDFDocument.create()
  const font = await pdf.embedFont(StandardFonts.Helvetica)
  const fixture = await JSZip.loadAsync(await load('./fixture-v1.docx'))
  const png = await pdf.embedPng(
    await fixture.file('word/media/synthetic-00.png').async('nodebuffer'),
  )
  const content = [
    ['FVP1-FIRST', 'FVP1-TABLE-TOP'],
    ['FVP1-MEDIA'],
    ['FVP1-EDIT-MIDDLE'],
    ['FVP1-EDIT-TAIL', 'FVP1-FINAL'],
  ]
  const expected = []
  for (const [index, markers] of content.entries()) {
    const page = pdf.addPage([612, 792])
    page.drawText(markers.join(' ') + (index === 2 ? ' Spool-ribbon entry two.x' : ''), {
      x: 12,
      y: 700,
      font,
    })
    if (index === 1) page.drawImage(png, { x: 12, y: 620, width: 60, height: 40 })
    expected.push({
      index,
      width: 612,
      height: 792,
      markers,
      bodyTokens: [],
      hasImage: index === 1,
    })
  }
  const bytes = await pdf.save()
  const result = await checkPdf(bytes, expected)
  assert.equal(result.pageCount, 4)
  assert.equal(result.imagePagesVerified, 1)
  assert.equal(result.pages['FVP1-FINAL'], 4)
  await assert.rejects(checkPdf(bytes, [...expected].reverse()), /reordered/)
})
