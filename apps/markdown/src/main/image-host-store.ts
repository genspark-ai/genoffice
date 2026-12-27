// The image host as the settings file holds it. Its key (an S3 secret access
// key, an SM.MS or GitHub token) is never written as plain text: it is stored
// encrypted with the operating system's secure storage, under
// `imageHost.encryptedSecret`, next to the fields that are no secret and stay
// readable:
//
//   "imageHost": {
//     "kind": "smms",
//     "encryptedSecret": { "scheme": "safeStorage", "v": 1, "data": "<base64>" }
//   }
//
// `data` is the base64 of what the system's encryption returns for the key
// with a fixed prefix in front of it (see ENVELOPE).
//
// Earlier versions wrote the key in the clear (`token` / `secretAccessKey`).
// Such a file is moved to the encrypted form the first time it is read, and
// where the system cannot encrypt, the store says so instead of quietly
// keeping or writing plain text.
import type {
  ImageHostConfig,
  ImageHostKeyStorage,
  ImageHostSaveResult,
  ImageHostState,
} from '../shared/ipc'
import { IMAGE_HOST_SECRET_FIELD, imageHostProblems } from '../shared/image-host-rules'
import { coerceImageHostConfig, normalizeImageHostConfig } from './image-host'
import type { SecretCipher } from './secret-cipher'
import type { SettingsFile, SettingsRecord } from './settings-file'

/**
 * The file an unpackaged run (development, tests, screenshots) keeps its image
 * host in, beside the settings file, in place of that file's `imageHost`.
 *
 * Such a run does not encrypt with the keychain of the installed app: on macOS
 * it uses Chromium's mock keychain (see the shell's main process), whose one
 * key every such run has and the installed app has not. Its profile folder is
 * its own by default, but GENOFFICE_USER_DATA points it at any folder, the
 * installed app's included. Reading the settings file there, it would move a
 * plaintext key to a form the installed app cannot decrypt and then remove the
 * plaintext, or replace the installed app's encrypted key with its own. With a
 * file of its own it neither reads nor writes the `imageHost` of the settings
 * file, wherever it runs, and the installed app never opens this one.
 */
export const DEV_IMAGE_HOST_FILE = 'markdown-image-host.dev.json'

/** where the encrypted key sits inside `imageHost` */
const ENCRYPTED_KEY = 'encryptedSecret'
/** how `data` was made: lets the format change later and an older file still be told apart */
const SCHEME = 'safeStorage'
const VERSION = 1
/**
 * Goes in front of the key before it is encrypted. Decrypting with a system
 * key that was lost and made anew does not always fail: now and then it hands
 * back bytes. Those do not start with this, so they are not taken for the key.
 */
const ENVELOPE = 'image-host-key:'

interface SealedSecret {
  scheme: typeof SCHEME
  v: typeof VERSION
  /** base64 of what the system's encryption returned */
  data: string
}

type SecretField = (typeof IMAGE_HOST_SECRET_FIELD)[keyof typeof IMAGE_HOST_SECRET_FIELD]

const NO_HOST: ImageHostState = { config: null, usable: false, storage: 'none' }

const isRecord = (value: unknown): value is SettingsRecord =>
  typeof value === 'object' && value !== null && !Array.isArray(value)

/** the `imageHost` entry as it is on disk, and the same as a configuration */
function storedHost(
  file: SettingsRecord,
): { host: SettingsRecord; config: ImageHostConfig } | null {
  const host = file.imageHost
  const config = isRecord(host) ? coerceImageHostConfig(host) : null
  return isRecord(host) && config ? { host, config } : null
}

const stateOf = (config: ImageHostConfig, storage: ImageHostKeyStorage): ImageHostState => ({
  config,
  usable: imageHostProblems(config).length === 0,
  storage,
})

export interface ImageHostStore {
  /**
   * The stored host and how its key is held. Never throws: a key that cannot
   * be read leaves the host unusable, and says so in `storage`.
   */
  load(): Promise<ImageHostState>
  /** Validate and store a configuration (null clears it); throws only when the file cannot be written. */
  save(raw: unknown): Promise<ImageHostSaveResult>
}

export function createImageHostStore(deps: {
  settings: SettingsFile
  cipher: SecretCipher
}): ImageHostStore {
  const { settings, cipher } = deps
  /** a move to the encrypted form that did not go through is not tried again before a restart */
  let moveGivenUp = false

  const available = (): boolean => {
    try {
      return cipher.isAvailable()
    } catch {
      return false
    }
  }

  /** The secret, encrypted and shown to decrypt back to itself; null when the system lets us down. */
  const seal = (secret: string): SealedSecret | null => {
    try {
      const data = cipher.encrypt(ENVELOPE + secret)
      if (typeof data !== 'string' || !data) return null
      if (cipher.decrypt(data) !== ENVELOPE + secret) return null
      return { scheme: SCHEME, v: VERSION, data }
    } catch {
      return null
    }
  }

  /** The secret inside a stored entry; null when it cannot be read, whatever the reason. */
  const unseal = (sealed: unknown): string | null => {
    if (!isRecord(sealed) || sealed.scheme !== SCHEME || sealed.v !== VERSION) return null
    if (typeof sealed.data !== 'string' || !sealed.data) return null
    try {
      if (!cipher.isAvailable()) return null
      const opened = cipher.decrypt(sealed.data)
      if (typeof opened !== 'string' || !opened.startsWith(ENVELOPE)) return null
      return opened.slice(ENVELOPE.length) || null
    } catch {
      return null
    }
  }

  /**
   * A key that an earlier version left in the clear is moved to its encrypted
   * form, in steps that each leave a usable copy on disk:
   *
   * 1. the encrypted form is written next to the plaintext;
   * 2. the file is read back from disk and the encrypted form decrypted: only
   *    when that returns the very key does the move go on;
   * 3. the plaintext is removed.
   *
   * Cut short after step 1, the file holds both forms and the next read takes
   * it from there. When step 2 fails, the plaintext stays the one copy and the
   * encrypted form that proved unusable is taken out again. Every write
   * replaces the file as a whole. Where the system cannot encrypt, the proof
   * fails or the file cannot be written, the move is not tried again in the
   * same run, and the key is reported as unencrypted, which it then is.
   */
  const moveToEncrypted = async (
    file: SettingsRecord,
    host: SettingsRecord,
    config: ImageHostConfig,
    field: SecretField,
    plain: string,
  ): Promise<ImageHostState> => {
    // the key keeps working as it is, and is reported for what it is
    const asItIs = stateOf(config, 'unencrypted')
    if (moveGivenUp || !available()) return asItIs
    const { [ENCRYPTED_KEY]: sealedBefore, ...plainHost } = host
    let onDisk = file
    // both forms are there when an earlier move was cut short
    let proven = unseal(sealedBefore) === plain ? host : null
    if (!proven) {
      const sealed = seal(plain)
      if (!sealed) {
        moveGivenUp = true
        return asItIs
      }
      try {
        await settings.write({ ...file, imageHost: { ...plainHost, [ENCRYPTED_KEY]: sealed } })
      } catch {
        // nothing was replaced; a file that cannot be written is left alone until the next run
        moveGivenUp = true
        return asItIs
      }
      onDisk = await settings.read()
      const back = storedHost(onDisk)
      if (
        back &&
        back.config.kind === config.kind &&
        back.config[field] === plain &&
        unseal(back.host[ENCRYPTED_KEY]) === plain
      )
        proven = back.host
    }
    if (!proven) {
      moveGivenUp = true
      await settings.write({ ...file, imageHost: plainHost }).catch(() => {})
      return asItIs
    }
    const { [field]: _plain, ...encryptedHost } = proven
    try {
      await settings.write({ ...onDisk, imageHost: encryptedHost })
    } catch {
      // The first write went through, so this is a passing failure: both forms
      // stay on disk and the next read finishes the move from there.
      return asItIs
    }
    // an interrupted write may have left a copy of the file with the plaintext in it
    await settings.sweepLeftovers()
    return stateOf(config, 'encrypted')
  }

  const load = (): Promise<ImageHostState> =>
    settings.exclusive(async () => {
      const file = await settings.read()
      const stored = storedHost(file)
      if (!stored) return NO_HOST
      const { host, config } = stored
      const field = IMAGE_HOST_SECRET_FIELD[config.kind]
      const plain = config[field]
      if (plain) return moveToEncrypted(file, host, config, field, plain)
      const sealed = host[ENCRYPTED_KEY]
      if (sealed === undefined || sealed === null) return stateOf(config, 'none')
      const secret = unseal(sealed)
      // the entry is left where it is: the keychain may be back on a later run
      if (secret === null) return { config, usable: false, storage: 'unreadable' }
      const withKey: ImageHostConfig = { ...config }
      withKey[field] = secret
      return stateOf(withKey, 'encrypted')
    })

  const save = async (raw: unknown): Promise<ImageHostSaveResult> => {
    const config = normalizeImageHostConfig(raw)
    // an incomplete form is rejected without touching the stored host
    if (config === null && raw !== null) return { ok: false, reason: 'invalid' }
    return settings.exclusive(async (): Promise<ImageHostSaveResult> => {
      const file = await settings.read()
      if (config === null) {
        // null clears the host: pastes return to the local-assets behaviour
        await settings.write({ ...file, imageHost: null })
        await settings.sweepLeftovers()
        return { ok: true, usable: false, storage: 'none' }
      }
      const field = IMAGE_HOST_SECRET_FIELD[config.kind]
      const { [field]: secret, ...openFields } = config
      if (!available()) {
        // A new or changed key is not written at all: there is no way to
        // protect it here, and the stored host stays as it was. Only the
        // plaintext key an earlier version left may stay, unchanged, so that
        // the other fields can still be edited.
        const before = storedHost(file)
        const legacy = before?.config.kind === config.kind ? before.config[field] : undefined
        if (!secret || legacy !== secret) return { ok: false, reason: 'encryption-unavailable' }
        await settings.write({ ...file, imageHost: { ...openFields, [field]: legacy } })
        return { ok: true, usable: true, storage: 'unencrypted' }
      }
      const sealed = secret ? seal(secret) : null
      if (!sealed) return { ok: false, reason: 'encryption-unavailable' }
      await settings.write({ ...file, imageHost: { ...openFields, [ENCRYPTED_KEY]: sealed } })
      await settings.sweepLeftovers()
      return { ok: true, usable: true, storage: 'encrypted' }
    })
  }

  return { load, save }
}
