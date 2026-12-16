import type { Plugin } from 'vite'

/**
 * Univer's published builds set every class field through Babel's
 * `_defineProperty(this, "name", value)` helper. The helper stores with a
 * computed key (`e[r] = t`), one generic store site shared by every class,
 * so a formula pass that builds millions of value objects (each range a
 * SUM reads becomes one object per cell) spent ~10 s of a 24 s calculation
 * in it.
 *
 * Each one-line field statement becomes
 *   if ("name" in this) _defineProperty(this, "name", value); else this.name = value;
 * which is what the helper does for a string key (toPropertyKey of a string
 * is the string), with the common case as a plain property store.
 */

/** a field statement on a line of its own: `_defineProperty(this, "name", value);` */
const FIELD_STATEMENT = /^(\s*)_defineProperty(\$?\w*)\(this, "([A-Za-z_$][\w$]*)", (.+)\);$/gm

/**
 * Whether `text` is one argument: brackets balanced and no top-level `,` or
 * `;` (a line holding two statements, or a call with more arguments, stays
 * as it is). Strings are skipped; a template literal or a regular expression
 * makes it answer no.
 */
export function isSingleArgument(text: string): boolean {
  const stack: string[] = []
  const close: Record<string, string> = { ')': '(', ']': '[', '}': '{' }
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (ch === '"' || ch === "'") {
      const quote = ch
      for (i++; i < text.length && text[i] !== quote; i++) if (text[i] === '\\') i++
      if (i >= text.length) return false
    } else if (ch === '`' || ch === '/') return false
    else if (ch === '(' || ch === '[' || ch === '{') stack.push(ch)
    else if (ch in close) {
      if (stack.pop() !== close[ch]) return false
    } else if ((ch === ',' || ch === ';') && stack.length === 0) return false
  }
  return stack.length === 0
}

export function rewriteFieldStatements(code: string): { code: string; count: number } {
  let count = 0
  const out = code.replace(
    FIELD_STATEMENT,
    (all: string, indent: string, suffix: string, name: string, value: string) => {
      if (!isSingleArgument(value)) return all
      count++
      return `${indent}if ("${name}" in this) _defineProperty${suffix}(this, "${name}", ${value}); else this.${name} = ${value};`
    },
  )
  return { code: out, count }
}

/** applies rewriteFieldStatements to Univer's ES builds */
export function univerFieldStores(): Plugin {
  return {
    name: 'genoffice:univer-field-stores',
    enforce: 'pre',
    transform(code, id) {
      if (!/[\\/]node_modules[\\/]@univerjs[\\/][^\\/]+[\\/]lib[\\/]es[\\/][^?]*\.js$/.test(id))
        return null
      if (!code.includes('_defineProperty')) return null
      const { code: out, count } = rewriteFieldStatements(code)
      return count > 0 ? { code: out, map: null } : null
    },
  }
}
