/** settings.xml w:compatSetting compatibilityMode: attribute order is generator-specific */
import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const SETTINGS_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const URI = 'w:uri="http://schemas.microsoft.com/office/word"'

async function compatOf(compatSetting: string) {
  const doc = await parseDocx(
    await buildDocx({
      bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      extraParts: [
        {
          path: 'word/settings.xml',
          xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${SETTINGS_NS}><w:compat>${compatSetting}</w:compat></w:settings>`,
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
        },
      ],
    }),
  )
  return doc.compatibilityMode
}

describe('parseCompatibilityMode', () => {
  it('reads w:name before w:val', async () => {
    expect(await compatOf(`<w:compatSetting w:name="compatibilityMode" ${URI} w:val="15"/>`)).toBe(
      15,
    )
  })

  it('reads w:val before w:name', async () => {
    expect(await compatOf(`<w:compatSetting w:val="15" w:name="compatibilityMode" ${URI}/>`)).toBe(
      15,
    )
    expect(await compatOf(`<w:compatSetting ${URI} w:val="14" w:name="compatibilityMode"/>`)).toBe(
      14,
    )
  })

  it('reads overrideTableStyleFontSizeAndJustification', async () => {
    const parsed = async (compat: string) =>
      parseDocx(
        await buildDocx({
          bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
          extraParts: [
            {
              path: 'word/settings.xml',
              xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${SETTINGS_NS}><w:compat>${compat}</w:compat></w:settings>`,
              contentType:
                'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
            },
          ],
        }),
      )
    expect(
      (
        await parsed(
          `<w:compatSetting w:val="1" w:name="overrideTableStyleFontSizeAndJustification" ${URI}/>`,
        )
      ).overrideTableStyleFontSizeAndJustification,
    ).toBe(true)
    expect(
      (
        await parsed(
          `<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" ${URI} w:val="0"/>`,
        )
      ).overrideTableStyleFontSizeAndJustification,
    ).toBeUndefined()
  })

  it('reads useWord2013TrackBottomHyphenation and allowHyphenationAtTrackBottom', async () => {
    const parsed = async (compat: string) =>
      parseDocx(
        await buildDocx({
          bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
          extraParts: [
            {
              path: 'word/settings.xml',
              xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${SETTINGS_NS}><w:compat>${compat}</w:compat></w:settings>`,
              contentType:
                'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
            },
          ],
        }),
      )
    expect(
      (
        await parsed(
          `<w:compatSetting w:name="useWord2013TrackBottomHyphenation" ${URI} w:val="1"/>`,
        )
      ).trackBottomHyphenation,
    ).toBe(true)
    expect(
      (
        await parsed(
          `<w:compatSetting w:val="0" w:name="useWord2013TrackBottomHyphenation" ${URI}/>`,
        )
      ).trackBottomHyphenation,
    ).toBeUndefined()
    // [MS-DOCX] 2.3.8: absent counts as true; 2.3.7: allowHyphenationAtTrackBottom overrides it
    expect((await parsed('')).trackBottomHyphenation).toBe(true)
    expect(
      (
        await parsed(
          `<w:compatSetting w:name="allowHyphenationAtTrackBottom" ${URI} w:val="1"/>` +
            `<w:compatSetting w:name="useWord2013TrackBottomHyphenation" ${URI} w:val="1"/>`,
        )
      ).trackBottomHyphenation,
    ).toBeUndefined()
    expect(
      (await parsed(`<w:compatSetting w:name="allowHyphenationAtTrackBottom" ${URI} w:val="0"/>`))
        .trackBottomHyphenation,
    ).toBe(true)
  })

  it('ignores other settings and defaults to 0', async () => {
    expect(
      await compatOf(
        `<w:compatSetting w:val="1" w:name="overrideTableStyleFontSizeAndJustification" ${URI}/>` +
          `<w:compatSetting w:val="0" w:name="enableOpenTypeFeatures" ${URI}/>`,
      ),
    ).toBe(0)
  })
})
