// Authored paths are often percent-encoded (`%E5%9B%BE.png`, as every
// docx→md exporter writes CJK names); without decoding first the segment
// encoder doubles the escapes and the handler looks up a literal `%E5…` file.
export function decodePath(path: string): string {
  try {
    return decodeURIComponent(path)
  } catch {
    return path
  }
}

/**
 * The file an authored picture source names, a relative one against the
 * document's folder. Null for a URL, or a relative source with no folder.
 * Forward slashes throughout. The canvas and the DOCX export both resolve
 * through this.
 */
export function localImagePath(src: string, baseDir: string | null): string | null {
  // a Windows drive path would also match the URL-scheme regex — check it first
  const absolute = src.startsWith('/') || /^[a-zA-Z]:[\\/]/.test(src)
  if (!absolute && (/^[a-z][a-z0-9+.-]*:/i.test(src) || !baseDir)) return null
  const path = absolute ? decodePath(src) : `${baseDir!.replace(/[\\/]$/, '')}/${decodePath(src)}`
  return path.replace(/\\/g, '/')
}
