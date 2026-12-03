let sheet: CSSStyleSheet | null = null
let current: string | null = null

const canAdopt = () =>
  typeof CSSStyleSheet === 'function' &&
  'replaceSync' in CSSStyleSheet.prototype &&
  'adoptedStyleSheets' in document

/**
 * The editor root's box down to the last page's paper bottom. Set by a rule,
 * not inline: a style attribute changing on the root makes every
 * `[style*=…] descendant` rule restyle all of its descendants, a third of a
 * second per pass in a 330-page document. The selector outranks the view
 * modes' own min-height as the inline style did, and still yields to the
 * !important print rules.
 */
export function setPaperBox(pm: HTMLElement, minHeightPx: number | null, pinHeight = false): void {
  if (!canAdopt()) {
    if (minHeightPx == null) pm.style.removeProperty('min-height')
    else pm.style.minHeight = `${minHeightPx}px`
    if (minHeightPx != null && pinHeight) pm.style.height = `${minHeightPx}px`
    else pm.style.removeProperty('height')
    return
  }
  if (!pm.hasAttribute('data-paper-box')) pm.setAttribute('data-paper-box', '')
  const decl =
    minHeightPx == null
      ? ''
      : `min-height:${minHeightPx}px;${pinHeight ? `height:${minHeightPx}px;` : ''}`
  if (decl === current) return
  if (!sheet) {
    sheet = new CSSStyleSheet()
    document.adoptedStyleSheets = [...document.adoptedStyleSheets, sheet]
  }
  sheet.replaceSync(decl ? `.editor-scroll .ProseMirror.doc-page[data-paper-box]{${decl}}` : '')
  current = decl
}
