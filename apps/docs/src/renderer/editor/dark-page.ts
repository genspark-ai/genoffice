/**
 * Word-style dark page: the paper renders dark and authored document colors
 * are remapped for contrast — on screen only. The file model is never touched.
 *
 * Mechanism. Every site that writes an authored color inline keeps the
 * authored declaration and appends the remapped twin as a `--dk-*` custom
 * property (dkColor / dkBackground / dkBorder / dkTableBorders). Under
 * `.workspace.page-dark`, screen-only rules in styles.css switch the painted
 * property to the twin. Because the authored value stays the real inline
 * declaration:
 *   - the light theme / white page render exactly as before,
 *   - the pagination preview (outside `.page-dark`), printToPDF (print media)
 *     and clipboard HTML keep the authored colors,
 *   - toggling the page needs no editor redraw (pure CSS switch).
 *
 * Mapping. Univer's hue-preserving luminance inversion (RGB matrix: black ↔
 * white, mid-gray fixed, colored text keeps its hue), then compressed onto the
 * dark paper tone so authored white lands exactly on the paper color.
 */

import { DARK_PAPER_HEX, darkPageColor } from '@genoffice/ui/dark-page-color'

/** `--docs-paper` under `.page-dark` must equal DARK_PAPER_HEX */
export { DARK_PAPER_HEX, darkPageColor }

/** `1px solid #000` → `1px solid #ffffff` (every color token inside a CSS border value) */
export function darkPageBorderCss(borderCss: string): string {
  return borderCss.replace(/#[0-9a-f]{3,8}\b|rgba?\([^)]*\)/gi, (m) => darkPageColor(m))
}

// ---- inline emission helpers: authored declaration + `--dk-*` twin -----------

/** text color twin (`color:#…` stays the authored declaration) */
export function dkColor(hex: string): string {
  return `--dk-c:${darkPageColor(hex)}`
}

/** background / shading / highlight / cell fill twin */
export function dkBackground(css: string): string {
  return `--dk-bg:${darkPageColor(css)}`
}

/** cell diagonal lines (background-image gradients) twin */
export function dkBackgroundImage(css: string): string {
  return `--dk-bgi:${darkPageBorderCss(css)}`
}

export type DkBorderSide = 't' | 'r' | 'b' | 'l'

/** element border twin (paragraph borders, cell borders) */
export function dkBorder(side: DkBorderSide, borderCss: string): string {
  return `--dk-b-${side}:${darkPageBorderCss(borderCss)}`
}

/**
 * Table-level border variables: `--doc-b-*` (authored) get `--dk-tb-*` twins
 * that the `.page-dark` cell rules read instead. Input is the authored
 * `--doc-b-x:value` declaration list from tableBordersCss.
 */
export function dkTableBorders(docBorderDecls: string[]): string[] {
  const out: string[] = []
  for (const decl of docBorderDecls) {
    const m = /^--doc-b-([trblhv]):(.*)$/.exec(decl)
    if (m) out.push(`--dk-tb-${m[1]}:${darkPageBorderCss(m[2])}`)
  }
  return out
}

/** side name → dkBorder side key */
export const DK_SIDE: Record<'top' | 'right' | 'bottom' | 'left', DkBorderSide> = {
  top: 't',
  right: 'r',
  bottom: 'b',
  left: 'l',
}

// ---- imperative-DOM counterparts (header/footer clones, footnote rows) --------

export function setDkColor(el: HTMLElement, hex: string): void {
  el.style.setProperty('--dk-c', darkPageColor(hex))
}

export function setDkBackground(el: HTMLElement, css: string): void {
  el.style.setProperty('--dk-bg', darkPageColor(css))
}

export function setDkBorder(el: HTMLElement, side: DkBorderSide, borderCss: string): void {
  el.style.setProperty(`--dk-b-${side}`, darkPageBorderCss(borderCss))
}

export function setDkBackgroundImage(el: HTMLElement, css: string): void {
  el.style.setProperty('--dk-bgi', darkPageBorderCss(css))
}

/** React style-object twins (HeaderFooterArea): spread into the element style */
export function dkStyleProps(twins: {
  color?: string
  background?: string
  backgroundImage?: string
  borders?: Partial<Record<DkBorderSide, string>>
}): Record<string, string> {
  const out: Record<string, string> = {}
  if (twins.color) out['--dk-c'] = darkPageColor(twins.color)
  if (twins.background) out['--dk-bg'] = darkPageColor(twins.background)
  if (twins.backgroundImage) out['--dk-bgi'] = darkPageBorderCss(twins.backgroundImage)
  for (const [side, css] of Object.entries(twins.borders ?? {})) {
    if (css) out[`--dk-b-${side}`] = darkPageBorderCss(css)
  }
  return out
}
