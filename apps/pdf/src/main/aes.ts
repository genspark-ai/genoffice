import forge from 'node-forge'

/**
 * AES for PDF encryption (CBC for streams and keys, ECB for /Perms), with
 * node-forge: the page has no synchronous cipher of its own (Web Crypto's is
 * asynchronous, and has no ECB). `pad`: add PKCS#7 padding when encrypting;
 * decryption never removes it (the caller checks it).
 */
export function aesCrypt(
  mode: 'encrypt' | 'decrypt',
  chaining: 'CBC' | 'ECB',
  key: Uint8Array,
  iv: Uint8Array | null,
  data: Uint8Array,
  pad: boolean,
): Uint8Array {
  if (!pad && data.length % 16 !== 0) throw new Error('data is not a whole number of blocks')
  const keyBuffer = forge.util.createBuffer(binary(key))
  const cipher =
    mode === 'encrypt'
      ? forge.cipher.createCipher(`AES-${chaining}`, keyBuffer)
      : forge.cipher.createDecipher(`AES-${chaining}`, keyBuffer)
  cipher.start(iv ? { iv: forge.util.createBuffer(binary(iv)) } : {})
  cipher.update(forge.util.createBuffer(binary(data)))
  // a pad function that does nothing: forge pads (and unpads) PKCS#7 by default
  const finish = cipher.finish as (pad?: () => boolean) => boolean
  const ok = mode === 'encrypt' && pad ? finish.call(cipher) : finish.call(cipher, () => true)
  if (!ok) throw new Error('bad padding')
  const out = cipher.output.getBytes()
  const bytes = new Uint8Array(out.length)
  for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i)
  return bytes
}

function binary(bytes: Uint8Array): string {
  let out = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    out += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return out
}
