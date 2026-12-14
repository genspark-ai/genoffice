import type { Editor } from '@tiptap/core'
import type { CommentInfo, ParsedDocFull } from '@genoffice/docx-engine'
import { setBodyLanguage } from './editor/document-presentation'
import { setStaticAsciiResolver } from './editor/protected-render'
import { setLazyMediaHashes } from './editor/extensions'
import { setNoteNumFmts } from './note-format'
import { documentTextContext } from './text-layout/document-context'
import { collectDocFonts } from './font-check'
import { prefetchFaces } from './font-resolve'
import {
  setAdditiveParagraphSpacing,
  setBalancedSpaceWidening,
  setLatinViaEastAsiaSlot,
  setDocFontTable,
  loadBundledStandIns,
} from './line-metrics'
import { adoptEmbeddedFonts } from './embedded-fonts'
import { getLang, setModuleLang } from './i18n/locale'
import { revisionDisplayState } from './editor/marks'
import { setInlineComments } from './editor/balloon-markers'

type ReviewLayout = Pick<typeof revisionDisplayState, 'mode' | 'balloons' | 'balloonsActive'> & {
  comments?: CommentInfo[]
}

type ImportedDocumentSettings = Pick<
  ParsedDocFull,
  | 'styles'
  | 'numbering'
  | 'docDefaults'
  | 'balanceDbcsSpacing'
  | 'defaultTabStopTwips'
  | 'indentNotNumberingTabStop'
  | 'compatibilityMode'
  | 'doNotExpandShiftReturn'
  | 'compressPunctuation'
  | 'autoHyphenation'
  | 'footnoteProps'
  | 'endnoteProps'
  | 'doNotUseHTMLParagraphAutoSpacing'
  | 'fontTable'
  | 'embeddedFonts'
>

/** doc-level layout inputs living outside CSS: default tab grid + hyphenation lang */
function applyDocLayoutSettings(editor: Editor, parsed: ImportedDocumentSettings): void {
  editor.storage.balancedSpacing.enabled = parsed.balanceDbcsSpacing === true
  editor.storage.tabStops.defaultTabStopTwips = parsed.defaultTabStopTwips ?? null
  editor.storage.listNumbering.defaultTabTwips = parsed.defaultTabStopTwips ?? 720
  editor.storage.listNumbering.indentNotTabStop = parsed.indentNotNumberingTabStop === true
  // Word 2013+ justified lines pull words up by shrinking spaces; legacy
  // compatibility modes (and new blank docs) never do
  editor.storage.justifyShrink.enabled = (parsed.compatibilityMode ?? 0) >= 15
  // Word stretches a justified line that ends in a line break (w:br / w:cr)
  // unless the document opts out with doNotExpandShiftReturn
  editor.storage.justifyShrink.expandBreakLines = parsed.doNotExpandShiftReturn !== true
  editor.storage.cjkPunctShrink.enabled = parsed.compressPunctuation === true
  editor.storage.cjkPunctShrink.hangPunct = parsed.compressPunctuation !== true
  editor.storage.cjkPunctShrink.legacyLayout = (parsed.compatibilityMode ?? 0) < 15
  editor.storage.cjkPunctShrink.docEastAsiaLang = parsed.docDefaults?.eastAsiaLang ?? null
  // Chromium only hyphenates under an explicit lang (the app shell is zh-CN);
  // scoped to autoHyphenation docs so CJK font fallback is untouched elsewhere
  const lang = parsed.autoHyphenation ? parsed.docDefaults?.lang : undefined
  setBodyLanguage(editor, lang)
}

/** Renderer-wide state switches only when the new document is committed. */
export function applyDocumentGlobals(editor: Editor, parsed: ParsedDocFull): void {
  applyTextGlobals(editor, parsed, documentTextContext(parsed))
}

function applyTextGlobals(
  editor: Editor,
  parsed: ImportedDocumentSettings,
  textCtx: ReturnType<typeof documentTextContext>,
): void {
  setNoteNumFmts({ footnote: parsed.footnoteProps, endnote: parsed.endnoteProps })
  setAdditiveParagraphSpacing(parsed.doNotUseHTMLParagraphAutoSpacing === true)
  setBalancedSpaceWidening(textCtx.balancedSpaces)
  setLatinViaEastAsiaSlot(textCtx.latinViaEaSlot, textCtx.bodyEaSlot)
  setStaticAsciiResolver(() => editor.storage.listNumbering)
}

export function configureImportedEditor(editor: Editor, parsed: ImportedDocumentSettings): void {
  editor.storage.listNumbering.styles = parsed.styles
  editor.storage.listNumbering.docDefaults = parsed.docDefaults
  editor.storage.listNumbering.defs = parsed.numbering
  applyDocLayoutSettings(editor, parsed)
}

/** Clone only the document's presentation inputs across the process boundary. */
export function modelLayoutEnvironment(
  parsed: ParsedDocFull,
  review: ReviewLayout = { ...revisionDisplayState },
) {
  return {
    styles: parsed.styles,
    numbering: parsed.numbering,
    docDefaults: parsed.docDefaults,
    balanceDbcsSpacing: parsed.balanceDbcsSpacing,
    defaultTabStopTwips: parsed.defaultTabStopTwips,
    indentNotNumberingTabStop: parsed.indentNotNumberingTabStop,
    compatibilityMode: parsed.compatibilityMode,
    doNotExpandShiftReturn: parsed.doNotExpandShiftReturn,
    compressPunctuation: parsed.compressPunctuation,
    autoHyphenation: parsed.autoHyphenation,
    footnoteProps: parsed.footnoteProps,
    endnoteProps: parsed.endnoteProps,
    doNotUseHTMLParagraphAutoSpacing: parsed.doNotUseHTMLParagraphAutoSpacing,
    fontTable: parsed.fontTable,
    embeddedFonts: parsed.embeddedFonts,
    textContext: documentTextContext(parsed),
    fontNames: collectDocFonts(parsed),
    lazyMediaHashes: [...parsed.extras.lazyMediaHashes],
    language: getLang(),
    review,
  }
}
export type ModelLayoutEnvironment = ReturnType<typeof modelLayoutEnvironment>

export async function configureLayoutEnvironment(
  editor: Editor,
  environment: ModelLayoutEnvironment,
) {
  setModuleLang(environment.language)
  setLazyMediaHashes(environment.lazyMediaHashes)
  await adoptEmbeddedFonts(environment.embeddedFonts)
  setDocFontTable(environment.fontTable)
  await prefetchFaces(environment.fontNames)
  await loadBundledStandIns(environment.fontNames)
  configureImportedEditor(editor, environment)
  applyTextGlobals(editor, environment, environment.textContext)
  const { comments, ...display } = environment.review
  Object.assign(revisionDisplayState, display)
  setInlineComments(comments ?? [])
}
