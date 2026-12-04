import { describe, expect, it } from 'vitest'
import type { execFile } from 'node:child_process'

import {
  STANDARD_PAPERS,
  defaultPrinterName,
  parsePpdPaperSizes,
  queryPaperSizes,
  standardPapers,
} from '../src/paper-sizes'

const PPD = `*PPD-Adobe: "4.3"
*OpenUI *PageSize/Media Size: PickOne
*DefaultPageSize: A4
*PageSize A4/A4: "<</PageSize[595 842]>>setpagedevice"
*PageSize 4x6.Fullbleed/4 x 6 in (Borderless): "<</PageSize[288 432]>>setpagedevice"
*CloseUI: *PageSize
*PaperDimension A4/A4: "595 842"
*PaperDimension Letter/US Letter: "612 792"
*PaperDimension 4x6.Fullbleed: "288 432"
*PaperDimension Bad Name/Nope: "1 1"
`

const fakeExec = (stdout: string | null) =>
  ((_cmd: string, _args: string[], cb: (err: Error | null, stdout: string) => void) => {
    if (stdout === null) cb(new Error('no queue'), '')
    else cb(null, stdout)
  }) as unknown as typeof execFile

describe('parsePpdPaperSizes', () => {
  it('reads each paper with its size and label, and the default', () => {
    const { sizes, defaultName } = parsePpdPaperSizes(PPD)
    expect(defaultName).toBe('A4')
    expect(sizes.map((s) => s.name)).toEqual(['A4', 'Letter', '4x6.Fullbleed'])
    expect(sizes[1]).toEqual({ name: 'Letter', label: 'US Letter', width: 612, height: 792 })
    expect(sizes[2]!.label).toBe('4 x 6 in (Borderless)')
  })
})

describe('queryPaperSizes', () => {
  it("prefers the queue's PPD", async () => {
    const r = await queryPaperSizes('EPSON_L3250', async () => PPD, fakeExec(null))
    expect(r.sizes).toHaveLength(3)
    expect(r.defaultName).toBe('A4')
  })

  it('falls back to the PageSize keywords lpoptions lists', async () => {
    const r = await queryPaperSizes(
      'EPSON_L3250',
      async () => {
        throw new Error('no ppd')
      },
      fakeExec('ColorModel/Color: *RGB Gray\nPageSize/Media Size: Letter *A4 A5 Weird\n'),
    )
    expect(r.sizes.map((s) => s.name)).toEqual(['Letter', 'A4', 'A5'])
    expect(r.defaultName).toBe('A4')
  })

  it('offers the standard papers for anything else', async () => {
    expect((await queryPaperSizes('bad queue!')).sizes).toEqual([...STANDARD_PAPERS])
    const none = await queryPaperSizes(
      'HP',
      async () => {
        throw new Error('no ppd')
      },
      fakeExec(null),
    )
    expect(none.sizes).toEqual([...STANDARD_PAPERS])
  })
})

describe('defaultPrinterName and standardPapers', () => {
  it("reads the system's default queue from lpstat -d", async () => {
    expect(
      await defaultPrinterName(fakeExec('system default destination: EPSON_L3250_Series\n')),
    ).toBe('EPSON_L3250_Series')
    expect(await defaultPrinterName(fakeExec('no system default destination\n'))).toBeUndefined()
    expect(await defaultPrinterName(fakeExec(null))).toBeUndefined()
  })

  it('defaults to A4, and to Letter where Letter is the usual paper', () => {
    expect(standardPapers('id').defaultName).toBe('A4')
    expect(standardPapers('en-GB').defaultName).toBe('A4')
    expect(standardPapers('en-US').defaultName).toBe('Letter')
  })
})
