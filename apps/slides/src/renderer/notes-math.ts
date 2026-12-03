import { ommlToMathML } from '@genoffice/docx-engine/math'
import type { NotesEquation } from '@genoffice/pptx-engine'
import type { NotesMath } from '../shared/notes-math'

/** The equations of a page's notes as MathML set in the line (not on a line of their own). */
export function notesMathOf(equations: readonly NotesEquation[] | null | undefined): NotesMath[] {
  return (equations ?? []).flatMap((eq) => {
    let mathml = ''
    try {
      mathml = ommlToMathML(eq.omml).replaceAll('<math display="block">', '<math>')
    } catch {
      // an equation that cannot be converted keeps showing as its reading
    }
    return mathml ? [{ line: eq.line, reading: eq.reading, mathml }] : []
  })
}

/** The text a notes box holds: an equation counts as its reading. */
export function notesBoxText(root: Node): string {
  let out = ''
  const walk = (node: Node): void => {
    if (node.nodeType === Node.TEXT_NODE) out += node.nodeValue ?? ''
    else if (node instanceof HTMLElement && node.dataset.reading != null)
      out += node.dataset.reading
    else if (node.nodeName === 'BR') out += '\n'
    else node.childNodes.forEach(walk)
  }
  walk(root)
  // the last line break of an editable box is doubled so that the empty line shows
  return out.endsWith('\n') ? out.slice(0, -1) : out
}
