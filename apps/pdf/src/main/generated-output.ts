import { basename } from 'node:path'

/** A safe PDF file name for a document the editor makes (merged, extracted or split pages). */
export function generatedPdfName(suggestedName: string): string {
  // Control characters are intentionally rejected from generated file names.
  // eslint-disable-next-line no-control-regex
  const invalidFileNameCharacters = /[/\\:*?"<>|\u0000-\u001f]/g
  let fileName = basename(String(suggestedName || 'merged.pdf').replace(/:/g, '_'))
    .replace(invalidFileNameCharacters, '_')
    .trim()
  if (!fileName || fileName === '.' || fileName === '..') fileName = 'merged.pdf'
  if (!/\.pdf$/i.test(fileName)) fileName += '.pdf'
  return fileName
}
