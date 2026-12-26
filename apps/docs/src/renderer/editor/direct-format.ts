import type { Mark as PmMark, Node as PmNode } from '@tiptap/pm/model'
import type { EditorState } from '@tiptap/pm/state'
import type { DocDefaults, StyleDisplay } from '@genoffice/docx-engine'
import type { StringKey, TFunc } from '../i18n/locale'
import { blockStyleId, type StyleMap } from '../style-gallery'
import { allSelectedRanges } from './multi-select'
import { runFonts } from './text-style-resolve'

const ALIGN_LABEL: Record<string, StringKey> = {
  left: 'appAlignLeft',
  center: 'appAlignCenter',
  right: 'appAlignRight',
  justify: 'appAlignJustify',
  distribute: 'ribbonDistributed',
}

const points = (n: number, t: TFunc) => t('ribbonPtValue', { n: String(Math.round(n * 10) / 10) })

/** what a run sets for itself that its styles do not already say */
function runFormatting(
  marks: readonly PmMark[],
  para: StyleDisplay,
  paraId: string | undefined,
  styles: StyleMap,
  defaults: DocDefaults | undefined,
  t: TFunc,
): string[] {
  const has = (name: string) => marks.some((m) => m.type.name === name)
  const attrs = marks.find((m) => m.type.name === 'docTextStyle')?.attrs ?? {}
  const char = styles.get(String(attrs.styleId ?? ''))?.display ?? {}
  const out: string[] = []

  const fonts = runFonts(attrs, paraId, styles, defaults)
  const styled = runFonts({ styleId: attrs.styleId }, paraId, styles, defaults)
  for (const slot of ['fontLatin', 'fontEastAsia'] as const) {
    const face = fonts[slot]
    if (face && face !== styled[slot] && !out.includes(face)) out.push(face)
  }
  const size = Number(attrs.sizeHalfPoints)
  const styleSize = char.sizeHalfPoints ?? para.sizeHalfPoints ?? defaults?.sizeHalfPoints
  if (size > 0 && size !== styleSize) out.push(points(size / 2, t))

  const bold = char.bold ?? para.bold ?? defaults?.bold ?? false
  if (has('bold')) {
    if (!bold) out.push(t('appFontBold'))
  } else if (attrs.boldOff && bold) out.push(t('ribbonNotBold'))
  const italic = char.italic ?? para.italic ?? defaults?.italic ?? false
  if (has('italic')) {
    if (!italic) out.push(t('appFontItalic'))
  } else if (attrs.italicOff && italic) out.push(t('ribbonNotItalic'))
  if (has('underline') && !(char.underline ?? para.underline)) out.push(t('appUnderline'))
  if (has('strike') && !(char.strike ?? para.strike)) out.push(t('appStrikethrough'))
  if (attrs.vertAlign === 'superscript') out.push(t('appSuperscript'))
  if (attrs.vertAlign === 'subscript') out.push(t('appSubscript'))

  const color = (v: unknown) =>
    typeof v === 'string' && v !== 'auto' ? v.replace('#', '').toUpperCase() : ''
  if (attrs.color && color(attrs.color) !== color(char.color ?? para.color ?? defaults?.color))
    out.push(t('appFontColor'))
  if (attrs.highlight) out.push(t('ribbonTextHighlightColor'))
  return out
}

/** what a paragraph sets for itself that its style does not already say */
function paragraphFormatting(
  attrs: Record<string, unknown>,
  style: StyleDisplay,
  defaults: DocDefaults | undefined,
  t: TFunc,
): string[] {
  const out: string[] = []
  const align = typeof attrs.align === 'string' ? attrs.align : null
  if (align && ALIGN_LABEL[align] && align !== (style.align ?? 'left'))
    out.push(t(ALIGN_LABEL[align]))

  const twips = (value: unknown, styled: number | undefined, key: StringKey) => {
    if (typeof value === 'number' && value !== (styled ?? 0))
      out.push(`${t(key)} ${points(value / 20, t)}`)
  }
  twips(attrs.indentLeft, style.indentLeftTwips ?? defaults?.indentLeftTwips, 'appIndentLeft')
  twips(attrs.indentRight, style.indentRightTwips ?? defaults?.indentRightTwips, 'appIndentRight')
  twips(attrs.spaceBefore, style.spaceBeforeTwips ?? defaults?.spaceBeforeTwips, 'appSpaceBefore')
  twips(attrs.spaceAfter, style.spaceAfterTwips ?? defaults?.spaceAfterTwips, 'appSpaceAfter')

  const exact = attrs.lineRule === 'exact' || attrs.lineRule === 'atLeast'
  if (exact && typeof attrs.lineRawTwips === 'number') {
    if (attrs.lineRawTwips !== (style.lineRawTwips ?? defaults?.lineRawTwips))
      out.push(`${t('appLineSpacingLabel')} ${points(attrs.lineRawTwips / 20, t)}`)
  } else if (typeof attrs.lineSpacing === 'number') {
    const styled = style.lineSpacing ?? defaults?.lineSpacing ?? 1
    if (Math.abs(attrs.lineSpacing - styled) > 0.005)
      out.push(`${t('appLineSpacingLabel')} ${Math.round(attrs.lineSpacing * 100) / 100}`)
  }
  return out
}

/**
 * The formatting set by hand on top of the current style, as Word's Styles pane
 * adds it to the style's name ("Normal + SimSun, Bold"). A selection names only
 * what all of it shares.
 */
export function directFormatting(
  state: EditorState,
  styles: StyleMap,
  defaults: DocDefaults | undefined,
  t: TFunc,
): string[] {
  const { selection, doc, storedMarks } = state
  let runs: string[] | null = null
  let paras: string[] | null = null
  const share = (all: string[] | null, own: string[]) =>
    all ? all.filter((label) => own.includes(label)) : own
  const addPara = (node: PmNode) => {
    const style = styles.get(blockStyleId(node, styles) ?? '')?.display ?? {}
    paras = share(paras, paragraphFormatting(node.attrs, style, defaults, t))
  }
  const addRun = (marks: readonly PmMark[], para: PmNode) => {
    const id = blockStyleId(para, styles)
    const style = styles.get(id ?? '')?.display ?? {}
    runs = share(runs, runFormatting(marks, style, id, styles, defaults, t))
  }

  if (selection.empty) {
    const { $from } = selection
    if (!$from.parent.isTextblock) return []
    addRun(storedMarks ?? $from.marks(), $from.parent)
    addPara($from.parent)
  } else {
    const added = allSelectedRanges(state)
    for (const { from, to } of added.length > 0 ? added : [selection]) {
      doc.nodesBetween(from, to, (node, _pos, parent) => {
        if (node.isTextblock) addPara(node)
        else if (node.isText && parent) addRun(node.marks, parent)
        return true
      })
    }
  }
  return [...(runs ?? []), ...(paras ?? [])]
}
