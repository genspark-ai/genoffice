import { describe, expect, it } from 'vitest'
import { isOpenableLinkSource, isProgramFile, opensAsProgram } from '../src/program-files'

describe('isOpenableLinkSource', () => {
  it('takes the documents and pictures a link can name', () => {
    for (const name of ['a.docx', 'A.PDF', '/tmp/b.xlsx', 'C:\\docs\\c.pptx', 'd.odt', 'e.jpeg'])
      expect(isOpenableLinkSource(name), name).toBe(true)
  })

  it('leaves out everything else, a program or not', () => {
    for (const name of [
      'run',
      'a.docm',
      'b.xlsm',
      'c.pptm',
      'd.py',
      'e.chm',
      'f.tool',
      'g.inetloc',
      'h.exe',
      'i.docx.',
      'j.docx ',
      'k.docx::$DATA',
      'Report.docx.app',
    ])
      expect(isOpenableLinkSource(name), name).toBe(false)
    expect(isProgramFile('h.exe')).toBe(true)
  })
})

describe('opensAsProgram', () => {
  it('names what the system would run, install or mount', () => {
    for (const name of [
      'run.command',
      'Setup.EXE',
      'x.app',
      'a.sh',
      'go.webloc',
      'help.chm',
      'tool.appref-ms',
      'x.SettingContent-ms',
      'disk.iso',
      'addin.xll',
      'a.pdf.js',
      'desk.rdp',
      'find.search-ms',
      'box.wsb',
      'addin.xlam',
      'query.iqy',
      'wifi.mobileconfig',
      'Pane.prefPane',
      'disk.sparsebundle',
    ])
      expect(opensAsProgram(name), name).toBe(true)
  })

  it('leaves documents, pictures, text and archives alone', () => {
    for (const name of ['a.docx', 'b.pdf', 'c.xlsm', 'd.txt', 'e.zip', 'f.png', 'g.html', 'noext'])
      expect(opensAsProgram(name), name).toBe(false)
  })
})
