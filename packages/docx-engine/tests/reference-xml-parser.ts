// The parsers src/xml-utils.ts exported before .docx parts were read through
// the wasm core (packages/core-wasm/src/markup.ts), kept verbatim so the
// differential test can compare them.

import { XMLParser } from 'fast-xml-parser'

const parserOptions = {
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '',
  trimValues: false,
  parseTagValue: false,
  parseAttributeValue: false,
} as const

export const xmlParser = new XMLParser(parserOptions)

export const deepXmlParser = new XMLParser({ ...parserOptions, maxNestedTags: 100_000 })
