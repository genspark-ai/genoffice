import forge from 'node-forge'

/**
 * The part of Node's X509Certificate (and crypto.verify) the signature checks
 * use, for the page: certificates are read with node-forge's ASN.1 parser, so
 * RSA and EC certificates both load, and signatures are verified with Web
 * Crypto. A certificate signed with an EC key cannot be checked synchronously
 * (forge has no ECDSA), so `verify` reports false for one; that only affects
 * building the chain, which a page cannot anchor in a trusted root anyway.
 */

const OID_RSA = '1.2.840.113549.1.1.1'
const OID_EC = '1.2.840.10045.2.1'
const CURVES: Record<string, { node: string; web: string; bytes: number }> = {
  '1.2.840.10045.3.1.7': { node: 'prime256v1', web: 'P-256', bytes: 32 },
  '1.3.132.0.34': { node: 'secp384r1', web: 'P-384', bytes: 48 },
  '1.3.132.0.35': { node: 'secp521r1', web: 'P-521', bytes: 66 },
}
/** RSA signature algorithm → the digest it signs */
const RSA_SIGNATURE_DIGESTS: Record<string, 'sha1' | 'sha256' | 'sha384' | 'sha512'> = {
  '1.2.840.113549.1.1.5': 'sha1',
  '1.2.840.113549.1.1.11': 'sha256',
  '1.2.840.113549.1.1.12': 'sha384',
  '1.2.840.113549.1.1.13': 'sha512',
}

/** a certificate's public key, as far as the checks need it */
export interface PublicKeyInfo {
  asymmetricKeyType: 'rsa' | 'ec' | 'unknown'
  asymmetricKeyDetails?: { modulusLength?: number; namedCurve?: string }
  /** the SubjectPublicKeyInfo, DER */
  spki: Uint8Array
  /** RSA keys: forge's key, for synchronous certificate checks */
  rsa?: forge.pki.rsa.PublicKey
  /** EC keys: the curve's Web Crypto name and coordinate size */
  curve?: { web: string; bytes: number }
}

const binary = (bytes: Uint8Array): string => {
  let out = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    out += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return out
}
const fromBinary = (text: string): Uint8Array => {
  const out = new Uint8Array(text.length)
  for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) & 0xff
  return out
}
const derOf = (node: forge.asn1.Asn1): Uint8Array => fromBinary(forge.asn1.toDer(node).getBytes())
const children = (node: forge.asn1.Asn1): forge.asn1.Asn1[] =>
  Array.isArray(node.value) ? (node.value as forge.asn1.Asn1[]) : []
const oidOf = (node: forge.asn1.Asn1 | undefined): string =>
  node && typeof node.value === 'string' ? forge.asn1.derToOid(node.value) : ''

function timeOf(node: forge.asn1.Asn1): Date {
  const text = String(node.value)
  return node.type === forge.asn1.Type.UTCTIME
    ? forge.asn1.utcTimeToDate(text)
    : forge.asn1.generalizedTimeToDate(text)
}

/** forge leaves a name's string as raw bytes: UTF8String and BMPString need decoding */
function attributeText(value: unknown, tag: number | undefined): string {
  const raw = String(value)
  try {
    if (tag === forge.asn1.Type.UTF8) return forge.util.decodeUtf8(raw)
    if (tag === forge.asn1.Type.BMPSTRING) {
      let out = ''
      for (let i = 0; i + 1 < raw.length; i += 2)
        out += String.fromCharCode((raw.charCodeAt(i) << 8) | raw.charCodeAt(i + 1))
      return out
    }
  } catch {
    // not valid UTF-8: show the bytes as they are
  }
  return raw
}

/** Node's form of a distinguished name: one `KEY=value` per line, in certificate order */
function nameOf(node: forge.asn1.Asn1): string {
  // in forge, not in its typings
  const pki = forge.pki as unknown as { RDNAttributesAsArray(node: forge.asn1.Asn1): unknown }
  const attributes = pki.RDNAttributesAsArray(node) as Array<{
    type: string
    shortName?: string
    name?: string
    value: unknown
    valueTagClass?: number
  }>
  return attributes
    .map((a) => {
      const key = a.shortName === 'E' ? 'emailAddress' : (a.shortName ?? a.name ?? a.type)
      return `${key}=${attributeText(a.value, a.valueTagClass)}`
    })
    .join('\n')
}

function publicKeyOf(spkiNode: forge.asn1.Asn1): PublicKeyInfo {
  const spki = derOf(spkiNode)
  const [algorithm] = children(spkiNode)
  const [algOid, params] = algorithm ? children(algorithm) : []
  const oid = oidOf(algOid)
  if (oid === OID_RSA) {
    try {
      const rsa = forge.pki.publicKeyFromAsn1(spkiNode) as forge.pki.rsa.PublicKey
      return {
        asymmetricKeyType: 'rsa',
        asymmetricKeyDetails: { modulusLength: rsa.n.bitLength() },
        spki,
        rsa,
      }
    } catch {
      return { asymmetricKeyType: 'rsa', spki }
    }
  }
  if (oid === OID_EC) {
    const curve = CURVES[oidOf(params)]
    return {
      asymmetricKeyType: 'ec',
      asymmetricKeyDetails: curve ? { namedCurve: curve.node } : {},
      spki,
      ...(curve ? { curve: { web: curve.web, bytes: curve.bytes } } : {}),
    }
  }
  return { asymmetricKeyType: 'unknown', spki }
}

export class X509Certificate {
  readonly raw: Uint8Array
  readonly subject: string
  readonly issuer: string
  /** upper-case hex, as Node gives it */
  readonly serialNumber: string
  readonly validFrom: string
  readonly validTo: string
  /** SHA-256 of the DER, upper-case hex pairs joined by colons */
  readonly fingerprint256: string
  readonly publicKey: PublicKeyInfo
  private readonly tbs: Uint8Array
  private readonly signatureOid: string
  private readonly signature: Uint8Array

  constructor(input: Uint8Array | string) {
    const der =
      typeof input === 'string'
        ? fromBinary(forge.pem.decode(input)[0]?.body ?? '')
        : new Uint8Array(input)
    const root = forge.asn1.fromDer(binary(der))
    const [tbsNode, sigAlg, sigValue] = children(root)
    if (!tbsNode || !sigAlg || !sigValue) throw new Error('not a certificate')
    const fields = children(tbsNode)
    // [0] version is optional: the serial is the first universal INTEGER
    const offset = fields[0]?.tagClass === forge.asn1.Class.CONTEXT_SPECIFIC ? 1 : 0
    const serial = fields[offset]
    const issuer = fields[offset + 2]
    const validity = fields[offset + 3]
    const subject = fields[offset + 4]
    const spki = fields[offset + 5]
    if (!serial || !issuer || !validity || !subject || !spki) throw new Error('not a certificate')
    const [notBefore, notAfter] = children(validity)
    if (!notBefore || !notAfter) throw new Error('not a certificate')
    this.raw = der
    this.tbs = derOf(tbsNode)
    this.signatureOid = oidOf(children(sigAlg)[0])
    // a BIT STRING: the first byte counts unused bits
    this.signature = fromBinary(String(sigValue.value).slice(1))
    this.serialNumber = forge.util.bytesToHex(String(serial.value)).toUpperCase()
    this.issuer = nameOf(issuer)
    this.subject = nameOf(subject)
    this.validFrom = timeOf(notBefore).toUTCString()
    this.validTo = timeOf(notAfter).toUTCString()
    this.publicKey = publicKeyOf(spki)
    const md = forge.md.sha256.create()
    md.update(binary(der))
    this.fingerprint256 = (md.digest().toHex().match(/../g) ?? []).join(':').toUpperCase()
  }

  /** was this certificate signed by `key`? (RSA signers only; see above) */
  verify(key: PublicKeyInfo): boolean {
    const digestName = RSA_SIGNATURE_DIGESTS[this.signatureOid]
    if (!digestName || !key.rsa) return false
    const md = forge.md[digestName].create()
    md.update(binary(this.tbs))
    try {
      return key.rsa.verify(md.digest().bytes(), binary(this.signature))
    } catch {
      return false
    }
  }
}

const WEB_HASHES: Record<string, string> = {
  sha1: 'SHA-1',
  sha256: 'SHA-256',
  sha384: 'SHA-384',
  sha512: 'SHA-512',
}

/** an ECDSA signature as DER SEQUENCE { r, s } → the fixed-width r‖s Web Crypto wants */
function ecdsaRaw(der: Uint8Array, size: number): Uint8Array | null {
  try {
    const [r, s] = children(forge.asn1.fromDer(binary(der)))
    if (!r || !s) return null
    const out = new Uint8Array(size * 2)
    for (const [i, part] of [r, s].entries()) {
      const bytes = fromBinary(String(part.value)).filter(
        (_b, j, all) => j >= all.length - size, // drop the sign byte
      )
      out.set(bytes, i * size + (size - bytes.length))
    }
    return out
  } catch {
    return null
  }
}

/**
 * a copy in an ArrayBuffer of its own: Buffer#slice is a view into a shared
 * pool, so `.buffer` of one is not just these bytes
 */
const ownBuffer = (bytes: Uint8Array): ArrayBuffer => new Uint8Array(bytes).buffer as ArrayBuffer

/** crypto.verify for the signature checks: RSA PKCS#1 v1.5 or ECDSA over `data` */
export async function verifySignature(
  hashName: string,
  data: Uint8Array,
  key: PublicKeyInfo,
  signature: Uint8Array,
): Promise<boolean> {
  const hash = WEB_HASHES[hashName.toLowerCase()]
  const subtle = globalThis.crypto?.subtle
  if (!hash || !subtle) return false
  const spki = ownBuffer(key.spki)
  const signed = ownBuffer(data)
  if (key.asymmetricKeyType === 'rsa') {
    const imported = await subtle.importKey(
      'spki',
      spki,
      { name: 'RSASSA-PKCS1-v1_5', hash },
      false,
      ['verify'],
    )
    return subtle.verify('RSASSA-PKCS1-v1_5', imported, ownBuffer(signature), signed)
  }
  if (key.asymmetricKeyType === 'ec' && key.curve) {
    const raw = ecdsaRaw(signature, key.curve.bytes)
    if (!raw) return false
    const imported = await subtle.importKey(
      'spki',
      spki,
      { name: 'ECDSA', namedCurve: key.curve.web },
      false,
      ['verify'],
    )
    return subtle.verify({ name: 'ECDSA', hash }, imported, ownBuffer(raw), signed)
  }
  return false
}
