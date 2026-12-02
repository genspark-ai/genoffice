/**
 * File > Properties and File > Always Open Read-Only: the deck's docProps
 * parts (core, app, custom) and the read-only recommendation in presProps.
 */
import {
  APP_PROPERTIES_CONTENT_TYPE,
  APP_PROPERTIES_PATH,
  APP_PROPERTIES_REL_TYPE,
  APP_PROPERTY_KEYS,
  appElementXml,
  CORE_PROPERTIES_CONTENT_TYPE,
  CORE_PROPERTIES_PATH,
  CORE_PROPERTIES_REL_TYPE,
  CORE_PROPERTY_KEYS,
  customPropertyKind,
  parseAppPropertiesXml,
  parseCorePropertiesXml,
  parseCustomPropertiesXml,
  parseCustomPropertyTypesXml,
  patchAppPropertiesXml,
  patchCorePropertiesXml,
  patchCustomPropertiesXml,
  setAppElementXml,
  type CustomPropertyKind,
  type PropertyValue,
} from '@genoffice/docx-engine/doc-properties'
import {
  addContentTypeOverride,
  appendRelationship,
  escapeXmlText,
  listReplaceableFonts,
  patchSlideXml,
  readReadOnlyRecommended,
  setReadOnlyRecommended,
  unescapeXml,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { GuidedError, register, type OpRecord } from './registry'

const CUSTOM_PATH = 'docProps/custom.xml'
const CUSTOM_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.custom-properties+xml'
const CUSTOM_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties'

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const VT = 'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"'
const BLANK = {
  core:
    DECL +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '</cp:coreProperties>',
  app: `${DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ${VT}></Properties>`,
  custom: `${DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" ${VT}></Properties>`,
}

export interface DeckContents {
  fonts: string[]
  themes: string[]
  /** one per slide, in deck order; a slide with no title text has PowerPoint's stand-in */
  titles: string[]
}

export interface DeckProperties {
  core: Record<string, string>
  app: Record<string, string>
  /** in the file's order; `kind` is null for a stored type the dialog has no type for */
  custom: Array<{ name: string; value: string; kind: CustomPropertyKind | null }>
  /** the Content tab: what the deck holds now, unsaved edits included */
  contents: DeckContents
}

const UNTITLED = 'PowerPoint Presentation'
/** the text of a slide's title placeholder, its lines joined */
export function slideTitle(xml: string): string {
  for (const shape of xml.match(/<p:sp[\s>][\s\S]*?<\/p:sp>/g) ?? []) {
    if (!/<p:ph\b[^>]*\btype="(?:title|ctrTitle)"/.test(shape)) continue
    const paragraphs = shape.match(/<a:p[\s>][\s\S]*?<\/a:p>/g) ?? []
    const lines = paragraphs.map((p) =>
      [...p.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) => unescapeXml(m[1]!)).join(''),
    )
    return lines.join(' ').replace(/\s+/g, ' ').trim()
  }
  return ''
}

/** the themes of the slide masters, in master order; notes and handout masters have their own */
function masterThemeNames(opened: OpenedPptx): string[] {
  const { archive } = opened
  const number = (path: string) => Number(/(\d+)\.xml\.rels$/.exec(path)?.[1] ?? 0)
  const rels = [...archive.entries.keys()]
    .filter((path) => /^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/.test(path))
    .sort((a, b) => number(a) - number(b))
  const names: string[] = []
  for (const path of rels) {
    const target = /Target="(?:\.\.\/|\/ppt\/)?(theme\/[^"]+)"/.exec(archive.readText(path) ?? '')
    const theme = target ? archive.readText(`ppt/${target[1]}`) : null
    const name = /<a:theme\b[^>]*\bname="([^"]*)"/.exec(theme ?? '')?.[1]
    if (name) names.push(unescapeXml(name))
  }
  return [...new Set(names)]
}

export function readDeckContents(opened: OpenedPptx): DeckContents {
  const slides = opened.deck.slides.map(patchSlideXml)
  return {
    fonts: listReplaceableFonts(opened, slides),
    themes: masterThemeNames(opened),
    titles: slides.map((xml) => slideTitle(xml) || UNTITLED),
  }
}

const HEADINGS = { fonts: 'Fonts Used', themes: 'Theme', titles: 'Slide Titles' } as const
const lpstrs = (xml: string): string[] =>
  [...xml.matchAll(/<vt:lpstr>([\s\S]*?)<\/vt:lpstr>|<vt:lpstr\/>/g)].map((m) => m[1] ?? '')

/**
 * HeadingPairs and TitlesOfParts of app.xml brought in line with the deck: the
 * three groups PowerPoint lists on the Content tab are rewritten, any other
 * group (embedded servers, custom shows) keeps its entries. A part whose
 * headings are in another language is left as it is: its groups cannot be told apart.
 */
export function patchAppContentsXml(xml: string, contents: DeckContents): string {
  if (!xml.includes('xmlns:vt=')) return xml
  const pairs = appElementXml(xml, 'HeadingPairs')
  const parts = lpstrs(appElementXml(xml, 'TitlesOfParts') ?? '')
  const groups: Array<{ heading: string; titles: string[] }> = []
  if (pairs !== null) {
    const headings = lpstrs(pairs)
    const counts = [...pairs.matchAll(/<vt:i4>(\d+)<\/vt:i4>/g)].map((m) => Number(m[1]))
    let at = 0
    for (const [i, heading] of headings.entries()) {
      groups.push({ heading, titles: parts.slice(at, at + (counts[i] ?? 0)) })
      at += counts[i] ?? 0
    }
    const ours = Object.values(HEADINGS).map(escapeXmlText)
    if (pairs.trim() && !groups.some((g) => ours.includes(g.heading))) return xml
  }
  for (const key of ['fonts', 'themes', 'titles'] as const) {
    const heading = escapeXmlText(HEADINGS[key])
    const titles = contents[key].map(escapeXmlText)
    const group = groups.find((g) => g.heading === heading)
    if (group) group.titles = titles
    else if (key === 'titles') groups.push({ heading, titles })
    else groups.splice(key === 'fonts' ? 0 : Math.min(1, groups.length), 0, { heading, titles })
  }
  const kept = groups.filter((g) => g.titles.length > 0)
  const all = kept.flatMap((g) => g.titles)
  const headingPairs =
    `<vt:vector size="${kept.length * 2}" baseType="variant">` +
    kept
      .map(
        (g) =>
          `<vt:variant><vt:lpstr>${g.heading}</vt:lpstr></vt:variant>` +
          `<vt:variant><vt:i4>${g.titles.length}</vt:i4></vt:variant>`,
      )
      .join('') +
    '</vt:vector>'
  const titlesOfParts =
    `<vt:vector size="${all.length}" baseType="lpstr">` +
    all.map((title) => `<vt:lpstr>${title}</vt:lpstr>`).join('') +
    '</vt:vector>'
  return setAppElementXml(
    setAppElementXml(xml, 'HeadingPairs', headingPairs),
    'TitlesOfParts',
    titlesOfParts,
  )
}

export function readDeckProperties(opened: OpenedPptx): DeckProperties {
  const { archive } = opened
  const core = archive.readText(CORE_PROPERTIES_PATH)
  const app = archive.readText(APP_PROPERTIES_PATH)
  const custom = archive.readText(CUSTOM_PATH) ?? ''
  const types = parseCustomPropertyTypesXml(custom)
  return {
    core: core ? parseCorePropertiesXml(core) : {},
    app: app ? parseAppPropertiesXml(app) : {},
    custom: Object.entries(parseCustomPropertiesXml(custom)).map(([name, value]) => ({
      name,
      value,
      kind: customPropertyKind(types[name]),
    })),
    contents: readDeckContents(opened),
  }
}

type Section = 'core' | 'app' | 'custom'
const KINDS: readonly string[] = ['text', 'number', 'bool', 'date']

function sectionValues(op: Record<string, unknown>, section: Section) {
  const values = op[section]
  if (values === undefined) return undefined
  if (!values || typeof values !== 'object' || Array.isArray(values)) {
    throw new GuidedError(`op "setProperties": "${section}" is an object of property values.`)
  }
  const known =
    section === 'core' ? CORE_PROPERTY_KEYS : section === 'app' ? APP_PROPERTY_KEYS : null
  for (const [key, value] of Object.entries(values)) {
    if (known && !known.includes(key)) {
      throw new GuidedError(
        `op "setProperties": unknown ${section} property "${key}" (known: ${known.join(', ')}).`,
      )
    }
    const typed = section === 'custom' && (typeof value === 'number' || typeof value === 'boolean')
    if (value !== null && typeof value !== 'string' && !typed) {
      throw new GuidedError(
        `op "setProperties": "${section}.${key}" must be a string${section === 'custom' ? ', number, boolean' : ''} or null.`,
      )
    }
    if (section === 'custom' && !key.trim()) {
      throw new GuidedError('op "setProperties": a custom property needs a name.')
    }
  }
  return values as Record<string, PropertyValue | null>
}

function writePart(
  opened: OpenedPptx,
  path: string,
  blank: string,
  contentType: string,
  relType: string,
  patch: (xml: string) => string,
  creates: boolean,
): boolean {
  const { archive } = opened
  const existing = archive.readText(path)
  if (existing === null && !creates) return false
  const next = patch(existing ?? blank)
  if (next === existing) return false
  archive.entries.set(path, Buffer.from(next, 'utf8'))
  if (existing === null) {
    addContentTypeOverride(archive, path, contentType)
    appendRelationship(archive, '', relType, path)
  }
  return true
}

const setsValue = (values: Record<string, unknown> | undefined): boolean =>
  !!values && Object.values(values).some((v) => v !== null)

register({
  name: 'setProperties',
  validate(op) {
    const sections = (['core', 'app', 'custom'] as const).map((s) => sectionValues(op, s))
    if (sections.every((s) => !s || Object.keys(s).length === 0)) {
      throw new GuidedError('op "setProperties" needs "core", "app" or "custom".')
    }
    const kinds = op.customKinds
    if (
      kinds !== undefined &&
      !(
        !!kinds &&
        typeof kinds === 'object' &&
        Object.values(kinds).every((k) => KINDS.includes(k as string))
      )
    ) {
      throw new GuidedError(
        'op "setProperties": "customKinds" maps a custom property to "text", "number", "bool" or "date".',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const core = sectionValues(op, 'core') as Record<string, string | null> | undefined
    const app = sectionValues(op, 'app') as Record<string, string | null> | undefined
    const custom = sectionValues(op, 'custom')
    const kinds = (op.customKinds ?? {}) as Record<string, CustomPropertyKind>
    let changed = false
    if (core)
      changed =
        writePart(
          ctx.opened,
          CORE_PROPERTIES_PATH,
          BLANK.core,
          CORE_PROPERTIES_CONTENT_TYPE,
          CORE_PROPERTIES_REL_TYPE,
          (xml) => patchCorePropertiesXml(xml, core),
          setsValue(core),
        ) || changed
    if (app)
      changed =
        writePart(
          ctx.opened,
          APP_PROPERTIES_PATH,
          BLANK.app,
          APP_PROPERTIES_CONTENT_TYPE,
          APP_PROPERTIES_REL_TYPE,
          (xml) => {
            const next = patchAppPropertiesXml(xml, app)
            return next === xml ? xml : patchAppContentsXml(next, readDeckContents(ctx.opened))
          },
          setsValue(app),
        ) || changed
    if (custom)
      changed =
        writePart(
          ctx.opened,
          CUSTOM_PATH,
          BLANK.custom,
          CUSTOM_CONTENT_TYPE,
          CUSTOM_REL_TYPE,
          (xml) => patchCustomPropertiesXml(xml, custom, kinds),
          setsValue(custom),
        ) || changed
    if (!changed) {
      throw new GuidedError('op "setProperties": nothing changed (same properties as before).')
    }
    return { op, after: readDeckProperties(ctx.opened) }
  },
})

register({
  name: 'setReadOnlyRecommended',
  validate(op) {
    if (typeof op.on !== 'boolean') {
      throw new GuidedError('op "setReadOnlyRecommended" needs "on": true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    if (!setReadOnlyRecommended(ctx.opened, op.on as boolean)) {
      throw new GuidedError('op "setReadOnlyRecommended": nothing changed (already set so).')
    }
    return { op, after: { on: readReadOnlyRecommended(ctx.opened) } }
  },
})
