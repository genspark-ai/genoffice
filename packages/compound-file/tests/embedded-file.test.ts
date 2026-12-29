import { describe, expect, it } from 'vitest'
import * as CFB from 'cfb'
import { embeddedFileName, readEmbeddedFile, writePackageObject } from '../src/index'

const MAX = 1 << 20
const ZIP = Uint8Array.of(0x50, 0x4b, 3, 4, 20, 0, 0, 0)
const PDF = new TextEncoder().encode('%PDF-1.4\n1 0 obj\n')

function compound(streams: Record<string, Uint8Array>): Uint8Array {
  const cfb = CFB.utils.cfb_new()
  for (const [name, content] of Object.entries(streams)) CFB.utils.cfb_add(cfb, name, content)
  return new Uint8Array(CFB.write(cfb, { type: 'buffer' }) as Uint8Array)
}

const BODY = Uint8Array.from({ length: 600 }, (_, i) => i % 200)

describe('readEmbeddedFile', () => {
  it('takes a 2007-format part as the file it is, whatever the object is called', () => {
    expect(
      readEmbeddedFile('xl/embeddings/Microsoft_Word_Document1.docx', 'Document', ZIP, MAX),
    ).toEqual({
      fileName: 'Document.docx',
      data: ZIP,
      packaged: false,
    })
    const names = (part: string) => readEmbeddedFile(part, 'x', ZIP, MAX)?.fileName
    expect(names('xl/embeddings/Sheet1.XLSX')).toBe('Worksheet.xlsx')
    expect(names('xl/embeddings/a.xlsm')).toBe('Worksheet.xlsm')
    expect(names('xl/embeddings/a.pptx')).toBe('Presentation.pptx')
    expect(names('xl/embeddings/oleObject1.bin')).toBeUndefined()
    expect(names('xl/embeddings/a.zip')).toBeUndefined()
  })

  it('takes a 97-2003 document as the compound file it already is', () => {
    const doc = compound({ WordDocument: BODY, '1Table': BODY })
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Word.Document.8', doc, MAX)).toEqual({
      fileName: 'Document.doc',
      data: doc,
      packaged: false,
    })
    // a localized progId, with the extension on the part
    expect(readEmbeddedFile('xl/embeddings/a.doc', 'Dokument', doc, MAX)?.fileName).toBe(
      'Document.doc',
    )
    const xls = compound({ Workbook: BODY })
    const sheet = (part: string, progId: string) =>
      readEmbeddedFile(part, progId, xls, MAX)?.fileName
    expect(sheet('xl/embeddings/oleObject1.bin', 'Excel.Sheet.8')).toBe('Worksheet.xls')
    expect(sheet('xl/embeddings/oleObject1.bin', 'Worksheet')).toBe('Worksheet.xls')
    expect(sheet('xl/embeddings/Microsoft_Excel_97-2003_Worksheet1.xls', 'Planilha')).toBe(
      'Worksheet.xls',
    )
    expect(sheet('xl/embeddings/oleObject1.bin', 'MSGraph.Chart.8')).toBeUndefined()
    const ppt = compound({ 'PowerPoint Document': BODY })
    expect(
      readEmbeddedFile('xl/embeddings/oleObject2.bin', 'PowerPoint.Show.8', ppt, MAX)?.fileName,
    ).toBe('Presentation.ppt')
  })

  it("takes the PDF out of Acrobat's object", () => {
    const bin = compound({ CONTENTS: PDF, '\u0001Ole': BODY })
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Acrobat Document', bin, MAX)).toEqual({
      fileName: 'Document.pdf',
      data: PDF,
      packaged: false,
    })
    const other = compound({ CONTENTS: BODY })
    expect(
      readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Acrobat Document', other, MAX),
    ).toBeNull()
  })

  it('takes the file out of a Package object under its own name, without the path', () => {
    const bin = writePackageObject({ fileName: 'C:\\Users\\me\\report.pdf', data: PDF })
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Package', bin, MAX)).toEqual({
      fileName: 'report.pdf',
      data: PDF,
      packaged: true,
    })
    expect(
      readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Packager Shell Object', bin, MAX)?.fileName,
    ).toBe('report.pdf')
    const hidden = writePackageObject({ fileName: '.bashrc', data: PDF })
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Package', hidden, MAX)).toBeNull()
  })

  it('reads nothing out of what is not a file: other objects, other bytes, too many bytes', () => {
    const equation = compound({ 'Equation Native': BODY })
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Equation.3', equation, MAX)).toBeNull()
    // an Ole10Native stream that is not a Package's (a picture kept by its application)
    const picture = compound({ '\u0001Ole10Native': BODY })
    expect(
      readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Paint.Picture', picture, MAX),
    ).toBeNull()
    expect(readEmbeddedFile('xl/embeddings/oleObject1.bin', 'Package', picture, MAX)).toBeNull()
    expect(readEmbeddedFile('xl/embeddings/a.docx', 'Word.Document.12', BODY, MAX)).toBeNull()
    expect(readEmbeddedFile('xl/embeddings/a.docx', 'Word.Document.12', ZIP, 4)).toBeNull()
  })
})

describe('embeddedFileName', () => {
  it('keeps the last component and nothing a file system reads as structure', () => {
    expect(embeddedFileName('notes.txt')).toBe('notes.txt')
    expect(embeddedFileName('..\\..\\Start Menu\\run.cmd')).toBe('run.cmd')
    expect(embeddedFileName('/etc/../a:b?.txt')).toBe('a_b_.txt')
    expect(embeddedFileName('a\u0000b\n.txt')).toBe('a_b_.txt')
    expect(embeddedFileName('\u62a5\u544a 2026.pdf')).toBe('\u62a5\u544a 2026.pdf')
  })

  it('drops the trailing dots and spaces that would hide the real extension', () => {
    expect(embeddedFileName('setup.exe. ')).toBe('setup.exe')
    expect(embeddedFileName('setup.exe...')).toBe('setup.exe')
    expect(embeddedFileName('setup.exe\u00a0')).toBe('setup.exe')
    expect(embeddedFileName('setup.exe.\u3000.')).toBe('setup.exe')
    expect(embeddedFileName('invoice\u202excod.exe')).toBe('invoicexcod.exe')
    expect(embeddedFileName(`${'a'.repeat(195)}.exe.txt`)).toBe(`${'a'.repeat(195)}.exe`)
    expect(embeddedFileName(`${'a'.repeat(195)}.exe .txt`)).toBe(`${'a'.repeat(195)}.exe`)
  })

  it('refuses a hidden file and a name with nothing in it', () => {
    for (const name of ['.profile', '..', '.', '', 'dir/', '   ', '...'])
      expect(embeddedFileName(name), name).toBeNull()
  })
})
