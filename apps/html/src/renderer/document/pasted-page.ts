import type { Lang } from '@genoffice/i18n'
import { documentSkeleton } from './skeleton'

/**
 * The page a pasted piece of HTML becomes: a whole document stays as it is, a
 * fragment goes into the skeleton's body. `null` when the text has no markup.
 * Line ends become `\n`, the only one the editor counts source offsets in.
 */
export function pastedPage(text: string, lang: Lang): string | null {
  const html = text.replace(/\r\n?/g, '\n').trim()
  if (!/<[a-z][a-z0-9-]*(?:\s[^>]*)?\/?>/i.test(html)) return null
  // a comment or a script may mention these tags without the text being a document
  const markup = html.replace(/<!--[\s\S]*?-->|<(script|style)\b[\s\S]*?<\/\1\s*>/gi, '')
  if (/<(?:!doctype|html|head|body)\b/i.test(markup)) return `${html}\n`
  return documentSkeleton(lang, html)
}
