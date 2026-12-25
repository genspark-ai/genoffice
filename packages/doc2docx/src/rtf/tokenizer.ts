/**
 * RTF tokens over the raw bytes: groups, control words with their numeric
 * parameter, control symbols, \'xx bytes, \binN payloads and runs of text
 * bytes. Text stays bytes because its code page depends on reader state.
 */
export type RtfToken =
  | { type: 'open' }
  | { type: 'close' }
  | { type: 'word'; name: string; param?: number }
  | { type: 'symbol'; char: string }
  | { type: 'hex'; byte: number }
  | { type: 'text'; start: number; end: number }
  | { type: 'bin'; start: number; end: number }

const BACKSLASH = 0x5c
const MAX_PARAM = 0x7fffffff
const OPEN = 0x7b
const CLOSE = 0x7d
const CR = 0x0d
const LF = 0x0a

const isLetter = (byte: number): boolean =>
  (byte >= 0x61 && byte <= 0x7a) || (byte >= 0x41 && byte <= 0x5a)
const isDigit = (byte: number): boolean => byte >= 0x30 && byte <= 0x39

function hexValue(byte: number): number {
  if (isDigit(byte)) return byte - 0x30
  const lower = byte | 0x20
  return lower >= 0x61 && lower <= 0x66 ? lower - 0x61 + 10 : -1
}

export class RtfTokenizer {
  private at = 0

  constructor(readonly bytes: Uint8Array) {}

  next(): RtfToken | null {
    const { bytes } = this
    while (this.at < bytes.length) {
      const byte = bytes[this.at]!
      if (byte === CR || byte === LF || byte === 0) {
        this.at++
        continue
      }
      if (byte === OPEN) {
        this.at++
        return { type: 'open' }
      }
      if (byte === CLOSE) {
        this.at++
        return { type: 'close' }
      }
      if (byte === BACKSLASH) {
        const token = this.control()
        if (token === undefined) continue
        return token
      }
      const start = this.at
      while (this.at < bytes.length) {
        const here = bytes[this.at]!
        if (here === BACKSLASH || here === OPEN || here === CLOSE || here === CR || here === LF)
          break
        this.at++
      }
      return { type: 'text', start, end: this.at }
    }
    return null
  }

  /** undefined when the escape held nothing and reading goes on behind it */
  private control(): RtfToken | null | undefined {
    const { bytes } = this
    this.at++
    if (this.at >= bytes.length) return null
    const first = bytes[this.at]!
    if (!isLetter(first)) {
      this.at++
      if (first === 0x27) {
        const high = hexValue(bytes[this.at] ?? 0)
        const low = hexValue(bytes[this.at + 1] ?? 0)
        // a truncated escape is dropped with the one digit it has
        if (high < 0 || low < 0) {
          if (high >= 0) this.at++
          return undefined
        }
        this.at += 2
        return { type: 'hex', byte: high * 16 + low }
      }
      // a backslash before a line end is a paragraph mark
      if (first === CR || first === LF) return { type: 'word', name: 'par' }
      return { type: 'symbol', char: String.fromCharCode(first) }
    }
    const nameStart = this.at
    while (this.at < bytes.length && isLetter(bytes[this.at]!) && this.at - nameStart < 32)
      this.at++
    let name = ''
    for (let i = nameStart; i < this.at; i++) name += String.fromCharCode(bytes[i]!)
    let param: number | undefined
    let negative = false
    if (bytes[this.at] === 0x2d && isDigit(bytes[this.at + 1] ?? 0)) {
      negative = true
      this.at++
    }
    if (isDigit(bytes[this.at] ?? 0)) {
      let value = 0
      let digits = 0
      while (this.at < bytes.length && isDigit(bytes[this.at]!) && digits < 10) {
        value = value * 10 + (bytes[this.at]! - 0x30)
        this.at++
        digits++
      }
      value = Math.min(value, MAX_PARAM)
      param = negative ? -value : value
    }
    if (bytes[this.at] === 0x20) this.at++
    if (name === 'bin' && param !== undefined && param >= 0) {
      const start = this.at
      this.at = Math.min(bytes.length, start + param)
      return { type: 'bin', start, end: this.at }
    }
    return param === undefined ? { type: 'word', name } : { type: 'word', name, param }
  }
}
