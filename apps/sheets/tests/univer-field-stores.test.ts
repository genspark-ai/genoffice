import { describe, expect, it } from 'vitest'
import { isSingleArgument, rewriteFieldStatements } from '../vite-univer-fields'

/** Babel's helper, as Univer's builds ship it */
function _defineProperty(e: Record<string, unknown>, r: string, t: unknown) {
  return r in e
    ? Object.defineProperty(e, r, {
        value: t,
        enumerable: true,
        configurable: true,
        writable: true,
      })
    : ((e[r] = t), e)
}

/** run a class body's constructor statements, before and after the rewrite */
function construct(body: string, proto: object = {}): Record<string, unknown> {
  const make = new Function('_defineProperty', 'proto', `return function () {\n${body}\n}`)(
    _defineProperty,
    proto,
  ) as new () => Record<string, unknown>
  make.prototype = Object.create(proto)
  return new make()
}

describe('univer field stores', () => {
  it('rewrites one-line field statements and leaves the rest', () => {
    const code = [
      '\t\t_defineProperty(this, "_value", 0);',
      '\t\t_defineProperty(this, "_cache", new Map([[1, 2]]));',
      '\t\t_defineProperty(this, "a", 1); _defineProperty(this, "b", 2);',
      '\t\t_defineProperty(this, "c", f(1), 3);',
      '\t\t_defineProperty(this, "d", `x${1}`);',
      '\t\t_defineProperty(this, "e", "a,b);c");',
      '\t\t_defineProperty(Static, "f", 1);',
    ].join('\n')
    const { code: out, count } = rewriteFieldStatements(code)
    expect(count).toBe(3)
    const lines = out.split('\n')
    expect(lines[0]).toBe(
      '\t\tif ("_value" in this) _defineProperty(this, "_value", 0); else this._value = 0;',
    )
    expect(lines.slice(2)).toEqual(code.split('\n').slice(2, 5).concat(lines.slice(5)))
    expect(lines[5]).toContain('else this.e = "a,b);c";')
    expect(lines[6]).toBe('\t\t_defineProperty(Static, "f", 1);')
  })

  it('builds the same objects as the helper', () => {
    const body = [
      '_defineProperty(this, "_customData", void 0);',
      '_defineProperty(this, "_value", 0);',
      '_defineProperty(this, "_items", [1, { a: (2) }]);',
      '_defineProperty(this, "shadowed", 5);',
    ].join('\n')
    // a setter up the chain: the helper defines an own property past it
    const proto = {
      set shadowed(_v: number) {
        throw new Error('the setter must not run')
      },
    }
    const before = construct(body, proto)
    const after = construct(rewriteFieldStatements(body).code, proto)
    expect(Object.getOwnPropertyDescriptors(after)).toEqual(
      Object.getOwnPropertyDescriptors(before),
    )
    expect(Object.keys(after)).toEqual(Object.keys(before))
  })

  it('tells one argument from several', () => {
    expect(isSingleArgument('new LRUMap(cacheCount)')).toBe(true)
    expect(isSingleArgument('{ a: 1, b: [2, 3] }')).toBe(true)
    expect(isSingleArgument("'it''s'")).toBe(true)
    expect(isSingleArgument('a, b')).toBe(false)
    expect(isSingleArgument('f(1)); g(')).toBe(false)
    expect(isSingleArgument('a / b')).toBe(false)
    expect(isSingleArgument('(1')).toBe(false)
  })
})
