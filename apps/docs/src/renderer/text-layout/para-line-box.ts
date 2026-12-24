/**
 * The line box of a text paragraph: the strut factor, the declared strut face,
 * the smallest run size and the mixed-face / mixed-script classes. One
 * function for the live decoration, the static DOM of protected tables and
 * textboxes; the flags name what each emitter has always added on top (the
 * differences are recorded, not decided, here).
 */
import type { Run } from '@genoffice/docx-engine'
import {
  declaredCjkStrutClass,
  eaStrutClass,
  isSpaceOnlyParagraph,
  layoutParaOfRuns,
  paraCsMixedClass,
  paraCutAdjustedClass,
  paraDeclaredFontFamily,
  paraLineFactor,
  paraMixedFaceClass,
  paraPositionBasePt,
  paraStrutEaFace,
  STRUT_MIXED_CLASS,
  strutHalfPoints,
  type LayoutPara,
} from '../editor/para-layout-spec'
import { fontBoxCss, strutFontCss, textHasCjk } from '../line-metrics'
import { declaredStrutFace } from './strut-face'

/** descent of a Latin or CJK strut under its baseline (Calibri 0.268, SimSun 0.29, Times New Roman 0.24) */
const RAISED_LINE_DESCENT_EM = 0.27

export interface TextLineBoxOptions {
  /** --doc-line-factor value; defaults to paraLineFactor (the live path passes the per-line strut) */
  factor?: string
  /** strut face of a paragraph whose minority runs inherit theirs (perLineFactors) */
  face?: string
  /** apply the smallest-run strut size (notes keep their reservation size) */
  strut?: boolean
}

export interface TextLineBox {
  styles: string[]
  classes: string[]
}

export function textParaLineBox(para: LayoutPara, opts: TextLineBoxOptions = {}): TextLineBox {
  const { strut: applyStrut = true } = opts
  const factor = opts.factor ?? paraLineFactor(para)
  const styles = [`--doc-line-factor:${factor}`]
  const classes: string[] = []
  if (textHasCjk(para.text)) styles.push('--doc-lead-gap:0px')
  const fam = paraDeclaredFontFamily(para) ?? opts.face ?? null
  if (fam) {
    // the declared face's box places the glyphs (Word probe 2026-11-05: a Times /
    // Georgia / Arial / Cambria paragraph under a Calibri Normal rests its own
    // hhea descent on the line bottom, the style's face and the mark do not count)
    styles.push(`font-family:${fam}`, `--doc-grid-strut-tail:${fam}`, ...fontBoxCss(fam))
  }
  const strutCls = fam
    ? (paraMixedFaceClass(para, factor) ?? declaredCjkStrutClass(para))
    : eaStrutClass(para)
  if (strutCls) classes.push(strutCls)
  if (strutCls === 'doc-grid-strut') {
    // the runs' own East Asian face leads the strut and the spans (strut-face.ts)
    const ea = paraStrutEaFace(para)
    const face = ea ? declaredStrutFace(ea) : null
    if (face) styles.push(`--doc-strut-face:'${face}'`)
  }
  const posBase = paraPositionBasePt(para)
  // a line raised as a whole grows by what the raise exceeds its descent (Word)
  if (posBase !== null)
    styles.push(
      `--doc-pos-base:${posBase > 0 ? `min(${posBase}pt, ${RAISED_LINE_DESCENT_EM}em)` : `${posBase}pt`}`,
    )
  const csMixed = paraCsMixedClass(para)
  if (csMixed) classes.push(csMixed)
  const cutAdjusted = paraCutAdjustedClass(para)
  if (cutAdjusted) classes.push(cutAdjusted)
  const strut = applyStrut ? strutHalfPoints(para) : null
  if (strut) {
    styles.push(...strutFontCss(strut.halfPoints, strut.mixed))
    if (strut.mixed) classes.push(STRUT_MIXED_CLASS)
  }
  return { styles, classes }
}

/**
 * The anchor paragraph's own text beside its floating drawings is a paragraph
 * like any other in Word: its line box is the one the same runs take in a text
 * paragraph. A space-only line keeps the paragraph mark's box.
 */
export function strayLineBox(runs: Run[], lineRule: LayoutPara['lineRule']): TextLineBox | null {
  const text = runs.map((r) => r.text).join('')
  const para = layoutParaOfRuns(runs, text, lineRule)
  if (!text || isSpaceOnlyParagraph(para)) return null
  // the line keeps the mark's size: its static runs lay their own boxes around it
  return textParaLineBox(para, { strut: false })
}
