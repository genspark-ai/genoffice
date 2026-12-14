const APP_ID = /^[\w-]{1,128}$/

function normalize(raw: unknown): string | null {
  if (typeof raw !== 'string') return null
  const id = raw.trim()
  return APP_ID.test(id) ? id : null
}

/** Read the build-injected Genspark app id from packaged app metadata. */
export function extractGskAppId(pkg: unknown): string | null {
  if (!pkg || typeof pkg !== 'object') return null
  const raw = (pkg as Record<string, unknown>).genofficeGskApp
  if (!raw || typeof raw !== 'object') return null
  return normalize((raw as Record<string, unknown>).id)
}

/** Packaged apps trust only their metadata; source runs may opt in through the environment. */
export function resolveGskAppId(
  isPackaged: boolean,
  readPackage: () => unknown,
  env: Record<string, string | undefined>,
): string | null {
  if (!isPackaged) return normalize(env.GENOFFICE_GSK_APP_ID)
  try {
    return extractGskAppId(readPackage())
  } catch {
    return null
  }
}
