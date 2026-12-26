// Nothing an upload says may carry the host's key. A failure message quotes
// whatever the host or `fetch` hands back, and both can quote the credential:
// `fetch` names a header value it refuses, a host may echo the token it was
// sent. So every message leaves the upload path through one scrubber, built
// from the configuration before any adapter runs, and no adapter has to
// remember it.
import type { ImageHostConfig } from '../shared/ipc'
import { IMAGE_HOST_SECRET_FIELD } from '../shared/image-host-rules'

/** stands where a secret was */
export const REDACTED = '[redacted]'

/** a message is a line in a toast; it is cut only after the scrub, so a cut never leaves half a key */
const MAX_MESSAGE_CHARS = 240

/** request headers whose value is a credential, or is derived from one */
const CREDENTIAL_HEADER = /auth|token|secret|signature|credential|api-?key|cookie/i

/** the word a credential header starts with; a host may echo the value without it */
const AUTH_SCHEME = /^\s*(?:Bearer|Basic|Token)\s+/i

/** an identifier shorter than this is left alone: masking it would only chew up ordinary words */
const MIN_IDENTIFIER_CHARS = 4

/** the same for one line of a key that was pasted with a line break in it */
const MIN_LINE_CHARS = 8

const attempt = (make: () => string): string => {
  try {
    return make()
  } catch {
    return ''
  }
}

/** One secret as a message may spell it: as it is, and as a request or a host may encode it. */
function spellings(secret: string): string[] {
  const bytes = Buffer.from(secret, 'utf8')
  return [
    secret,
    secret.trim(),
    // percent-encoded; a lone surrogate cannot be
    attempt(() => encodeURIComponent(secret)),
    attempt(() => encodeURI(secret)),
    // form-encoded: a space is a plus sign
    attempt(() => new URLSearchParams({ v: secret }).toString().slice(2)),
    // escaped, as JSON and most error formatters print a string
    attempt(() => JSON.stringify(secret).slice(1, -1)),
    bytes.toString('base64'),
    bytes.toString('base64url'),
    // a key with a line break in it may be quoted a line at a time
    ...secret
      .split(/[\r\n]+/)
      .map((line) => line.trim())
      .filter((line) => line.length >= MIN_LINE_CHARS),
  ]
}

export interface SecretScrubber {
  /** What a request carries in its credential headers is scrubbed as well, whatever the adapter put there. */
  noteRequest(headers: Record<string, string> | undefined): void
  /** The text with every secret taken out, then cut to a message's length. */
  clean(text: string): string
}

export function createSecretScrubber(config: ImageHostConfig | null): SecretScrubber {
  const needles = new Set<string>()
  const add = (value: string | undefined, minChars = 1): void => {
    if (value && value.length >= minChars) needles.add(value)
  }
  if (config) {
    const secret = config[IMAGE_HOST_SECRET_FIELD[config.kind]]
    if (secret) for (const spelling of spellings(secret)) add(spelling)
    // an identifier rather than a secret, masked all the same
    add(config.accessKeyId?.trim(), MIN_IDENTIFIER_CHARS)
  }
  return {
    noteRequest(headers) {
      for (const [name, value] of Object.entries(headers ?? {})) {
        if (typeof value !== 'string' || !CREDENTIAL_HEADER.test(name)) continue
        add(value)
        add(value.trim())
        add(value.replace(AUTH_SCHEME, '').trim())
        // a SigV4 signature is made from the secret key: a host echoes it on a mismatch
        for (const match of value.matchAll(/Signature=([0-9a-f]+)/gi)) add(match[1])
      }
    },
    clean(text) {
      let out = text
      // longest first: a spelling that holds another goes as a whole
      for (const needle of [...needles].sort((a, b) => b.length - a.length))
        out = out.split(needle).join(REDACTED)
      // any SigV4 signature, also one this request did not send
      out = out.replace(/(Signature(?:Provided)?\W{1,3})[0-9a-f]{32,}/gi, `$1${REDACTED}`)
      return out.slice(0, MAX_MESSAGE_CHARS)
    },
  }
}
