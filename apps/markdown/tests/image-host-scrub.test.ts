// @vitest-environment node
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { uploadImageToHost } from '../src/main/image-host'
import { REDACTED, createSecretScrubber } from '../src/main/image-host-scrub'
import type { ImageHostConfig } from '../src/shared/ipc'

/**
 * An upload that fails says why, in a toast, and what it says comes from the
 * host or from `fetch`. Neither may get the host's key onto the screen or into
 * a log: every message leaves the upload path scrubbed. All keys here are made
 * up.
 */

const SECRET = 'fake-token-000'
/** a key pasted with a line break in it: no header can carry that value */
const BROKEN = 'fake-token\n000'
const ACCESS_ID = 'fake-access-id-000'

const S3: ImageHostConfig = {
  kind: 's3',
  endpoint: 'https://host.example',
  bucket: 'pics',
  accessKeyId: ACCESS_ID,
  secretAccessKey: SECRET,
}
const SMMS: ImageHostConfig = { kind: 'smms', token: SECRET }
const GITHUB: ImageHostConfig = { kind: 'github', token: SECRET, owner: 'me', repo: 'pics' }

type Init = { headers?: Record<string, string> }
type Fetch = NonNullable<Parameters<typeof uploadImageToHost>[1]['fetchImpl']>

const respond = (status: number, body: string) => ({
  ok: status >= 200 && status < 300,
  status,
  headers: { get: () => null },
  text: async () => body,
})

const upload = (config: ImageHostConfig, fetchImpl: Fetch) =>
  uploadImageToHost(config, {
    bytes: Buffer.from('pngdata'),
    ext: 'png',
    now: new Date('2026-09-30T08:09:00Z'),
    fetchImpl,
  })

const LOGS = ['log', 'info', 'warn', 'error', 'debug', 'trace'] as const
let logged: unknown[][] = []

beforeEach(() => {
  logged = []
  for (const method of LOGS)
    vi.spyOn(console, method).mockImplementation((...args: unknown[]) => void logged.push(args))
})

afterEach(() => {
  vi.restoreAllMocks()
})

/** neither the failure handed back nor anything logged on the way carries the text */
function expectClean(result: { ok: boolean; error?: string }, ...secrets: string[]) {
  expect(result.ok).toBe(false)
  expect(result.error).toEqual(expect.any(String))
  const said = `${result.error}\n${logged.flat().map(String).join('\n')}`
  for (const secret of secrets) {
    expect(said).not.toContain(secret)
    expect(said).not.toContain(encodeURIComponent(secret))
    expect(said).not.toContain(Buffer.from(secret, 'utf8').toString('base64'))
  }
}

/** fetch, as far as the headers go: it refuses a value no header can carry, and quotes it */
const realHeaderCheck: Fetch = async (_url, init) => {
  new Headers(init?.headers)
  return respond(500, '')
}

describe('a key that is not a legal header value', () => {
  it('is quoted in full by the error fetch throws', () => {
    // what the scrub is there for: without it this text is the toast
    let message = ''
    try {
      new Headers({ Authorization: `Bearer ${BROKEN}` })
    } catch (error) {
      message = (error as Error).message
    }
    expect(message).toContain(BROKEN)
  })

  it('GitHub: the failure does not contain the token', async () => {
    const result = await upload({ ...GITHUB, token: BROKEN }, realHeaderCheck)
    expectClean(result, BROKEN, 'fake-token', `Bearer ${BROKEN}`)
    expect(result.error).toContain(REDACTED)
  })

  it('SM.MS: the failure does not contain the token', async () => {
    const result = await upload({ kind: 'smms', token: BROKEN }, realHeaderCheck)
    expectClean(result, BROKEN, 'fake-token')
    expect(result.error).toContain(REDACTED)
  })

  it('S3: a header that is refused does not get its signature or access key ID out', async () => {
    let authorization = ''
    const result = await upload(
      { ...S3, accessKeyId: 'fake-access\nid-000' },
      async (url, init) => {
        authorization = (init as Init).headers!.Authorization!
        return realHeaderCheck(url, init)
      },
    )
    const signature = /Signature=([0-9a-f]{64})/.exec(authorization)![1]!
    expectClean(result, SECRET, signature, 'fake-access\nid-000', 'fake-access')
  })

  it('is scrubbed in the wording of the error too, whatever runtime throws it', async () => {
    for (const config of [{ ...GITHUB, token: BROKEN }, { kind: 'smms', token: BROKEN } as const]) {
      const result = await upload(config, async (_url, init) => {
        throw new TypeError(
          `Headers.append: "${(init as Init).headers!.Authorization}" is an invalid header value.`,
        )
      })
      expectClean(result, BROKEN, 'fake-token')
      expect(result.error).toBe(`Headers.append: "${REDACTED}" is an invalid header value.`)
    }
  })
})

describe('a host that echoes the key', () => {
  const echoes = (secret: string) => [
    secret,
    `Bearer ${secret}`,
    encodeURIComponent(`${secret} &=`),
    Buffer.from(secret, 'utf8').toString('base64'),
  ]

  it('GitHub: the message of a rejection is scrubbed', async () => {
    for (const echo of echoes(SECRET)) {
      const body = JSON.stringify({ message: `Bad credentials: ${echo}` })
      const result = await upload(GITHUB, async () => respond(401, body))
      expectClean(result, SECRET)
      expect(result.error).toContain('GitHub 401: Bad credentials')
    }
  })

  it('SM.MS: the message of a rejection is scrubbed', async () => {
    for (const echo of echoes(SECRET)) {
      const body = JSON.stringify({ success: false, message: `Unauthorized token ${echo}` })
      const result = await upload(SMMS, async () => respond(200, body))
      expectClean(result, SECRET)
      expect(result.error).toContain('SM.MS: Unauthorized token')
    }
  })

  it('S3: the body of a rejection loses the secret key, the signature and the access key ID', async () => {
    let signature = ''
    const result = await upload(S3, async (_url, init) => {
      const authorization = (init as Init).headers!.Authorization!
      signature = /Signature=([0-9a-f]{64})/.exec(authorization)![1]!
      return respond(
        403,
        '<Error><Code>SignatureDoesNotMatch</Code>' +
          `<AWSAccessKeyId>${ACCESS_ID}</AWSAccessKeyId>` +
          `<SignatureProvided>${signature}</SignatureProvided>` +
          `<Sent>${authorization}</Sent><Key>${SECRET}</Key></Error>`,
      )
    })
    expect(signature).toMatch(/^[0-9a-f]{64}$/)
    expectClean(result, SECRET, signature, ACCESS_ID)
    expect(result.error).toContain('S3 403: <Error><Code>SignatureDoesNotMatch</Code>')
  })

  it('every host: an error that fetch throws with the request in it is scrubbed', async () => {
    for (const config of [S3, SMMS, GITHUB]) {
      const result = await upload(config, async (_url, init) => {
        throw new Error(`request failed: ${JSON.stringify((init as Init).headers)} ${SECRET}`)
      })
      expectClean(result, SECRET)
      expect(result.error).not.toMatch(/Signature=[0-9a-f]{8}/)
    }
  })

  it('cuts the message only after the scrub, so that no part of a key is left at the cut', async () => {
    // the echo starts just before the place a message used to be cut at
    for (const lead of [180, 190, 195, 199, 230, 235]) {
      const body = JSON.stringify({ success: false, message: `${'x'.repeat(lead)}${SECRET} tail` })
      const result = await upload(SMMS, async () => respond(200, body))
      expectClean(result, SECRET, SECRET.slice(0, 6))
      expect(result.error!.length).toBeLessThanOrEqual(240)
    }
  })

  it('leaves a message without a key as the host wrote it', async () => {
    const body = JSON.stringify({ success: false, message: 'image upload repeated limit exceeded' })
    const result = await upload(SMMS, async () => respond(200, body))
    expect(result).toEqual({ ok: false, error: 'SM.MS: image upload repeated limit exceeded' })
    expect(logged).toEqual([])
  })
})

describe('the scrubber', () => {
  it('finds a key in the encodings a request or a host may put it in', () => {
    const secret = 'fake/secret+key "000"\n='
    const scrubber = createSecretScrubber({ kind: 'smms', token: secret })
    const spellings = [
      secret,
      encodeURIComponent(secret),
      encodeURI(secret),
      new URLSearchParams({ v: secret }).toString().slice(2),
      JSON.stringify(secret).slice(1, -1),
      Buffer.from(secret, 'utf8').toString('base64'),
      Buffer.from(secret, 'utf8').toString('base64url'),
    ]
    for (const spelling of spellings)
      expect(scrubber.clean(`rejected <${spelling}> here`)).toBe(`rejected <${REDACTED}> here`)
  })

  it('finds one line of a key that was pasted with a line break in it', () => {
    const scrubber = createSecretScrubber({ kind: 'smms', token: BROKEN })
    expect(scrubber.clean('invalid value "fake-token"')).toBe(`invalid value "${REDACTED}"`)
    // too short to tell from ordinary text
    expect(scrubber.clean('error 000')).toBe('error 000')
  })

  it('takes out what went into a credential header, with and without its scheme word', () => {
    const scrubber = createSecretScrubber(GITHUB)
    const basic = Buffer.from(`me:${SECRET}`, 'utf8').toString('base64')
    scrubber.noteRequest({
      Authorization: `Basic ${basic}`,
      'X-Upload-Token': 'fake-upload-token-111',
      Accept: 'application/vnd.github+json',
    })
    expect(scrubber.clean(`bad header "Basic ${basic}"`)).toBe(`bad header "${REDACTED}"`)
    expect(scrubber.clean(`bad credentials ${basic}`)).toBe(`bad credentials ${REDACTED}`)
    expect(scrubber.clean('token fake-upload-token-111 expired')).toBe(`token ${REDACTED} expired`)
    // a header that is no credential is left in the message
    expect(scrubber.clean('cannot serve application/vnd.github+json')).toBe(
      'cannot serve application/vnd.github+json',
    )
  })

  it('masks the S3 access key ID, but not one so short that it is part of ordinary words', () => {
    expect(createSecretScrubber(S3).clean(`unknown key ${ACCESS_ID}`)).toBe(
      `unknown key ${REDACTED}`,
    )
    expect(createSecretScrubber({ ...S3, accessKeyId: 'AK' }).clean('S3 403: AKTIV')).toBe(
      'S3 403: AKTIV',
    )
  })

  it('takes out any SigV4 signature, also one it has not seen', () => {
    const signature = 'ab'.repeat(32)
    const scrubber = createSecretScrubber(S3)
    expect(scrubber.clean(`Credential=x, Signature=${signature}`)).toBe(
      `Credential=x, Signature=${REDACTED}`,
    )
    expect(scrubber.clean(`<SignatureProvided>${signature}</SignatureProvided>`)).toBe(
      `<SignatureProvided>${REDACTED}</SignatureProvided>`,
    )
  })

  it('still cuts a message to a line when there is no key to look for', () => {
    expect(createSecretScrubber(null).clean('x'.repeat(1000))).toHaveLength(240)
  })
})
