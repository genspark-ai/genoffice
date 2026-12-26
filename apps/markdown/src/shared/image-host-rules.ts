import type { ImageHostConfig, ImageHostKind } from './ipc'

export type ImageHostField = Exclude<keyof ImageHostConfig, 'kind'>

export interface ImageHostProblem {
  field: ImageHostField
  reason: 'required' | 'https' | 'address'
}

const REQUIRED: Record<ImageHostKind, readonly ImageHostField[]> = {
  s3: ['endpoint', 'bucket', 'accessKeyId', 'secretAccessKey'],
  smms: ['token'],
  github: ['token', 'owner', 'repo'],
}

/** The one field of each service that is a secret: it is encrypted on disk and scrubbed from every message. */
export const IMAGE_HOST_SECRET_FIELD = {
  s3: 'secretAccessKey',
  smms: 'token',
  github: 'token',
} as const satisfies Record<ImageHostKind, ImageHostField>

/** `https:///x` is refused too: URL would take the path for the host */
function hasHost(url: string): boolean {
  try {
    return new URL(url).host !== '' && !/^https:\/\/[/\\]/i.test(url)
  } catch {
    return false
  }
}

/** Everything that keeps a configuration from being saved, in the order of the dialog's fields. */
export function imageHostProblems(config: ImageHostConfig): ImageHostProblem[] {
  return REQUIRED[config.kind].flatMap((field): ImageHostProblem[] => {
    const value = config[field]?.trim()
    if (!value) return [{ field, reason: 'required' }]
    if (field !== 'endpoint') return []
    if (!/^https:\/\//i.test(value)) return [{ field, reason: 'https' }]
    return hasHost(value) ? [] : [{ field, reason: 'address' }]
  })
}
