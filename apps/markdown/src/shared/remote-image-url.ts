const PREFIX = 'md-remote:///'

/**
 * Display URL of an authored `http(s)://` picture: the renderer never requests
 * a remote host itself, the main process downloads it behind the SSRF guard.
 */
export function toRemoteImageUrl(url: string): string {
  return PREFIX + encodeURIComponent(url)
}

export function fromRemoteImageUrl(src: string): string | null {
  if (!src.startsWith(PREFIX)) return null
  let url: string
  try {
    url = decodeURIComponent(src.slice(PREFIX.length))
  } catch {
    return null
  }
  return /^https?:\/\//i.test(url) ? url : null
}
