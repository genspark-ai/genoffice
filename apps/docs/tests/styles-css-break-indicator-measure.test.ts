/** the break indicator's margin is left out of the paginator's measuring state */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const css = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)
const rule = (selector: RegExp) => {
  const m = new RegExp(`(?:^|\\n)(${selector.source})\\s*\\{([^}]*)\\}`).exec(css)
  return m ? { index: m.index, selector: m[1], body: m[2] } : null
}
// classes and attributes outside :where() are what the cascade weighs
const specificity = (selector: string) => {
  let bare = selector
  while (/:where\((?:[^()]|\([^()]*\))*\)/.test(bare))
    bare = bare.replace(/:where\((?:[^()]|\([^()]*\))*\)/g, '')
  return (bare.match(/\.[\w-]+|\[[^\]]+\]/g) ?? []).length
}

const indicator = rule(/\.doc-page \.page-break-before/)
const measuring = rule(/:where\(\.app:not\(\.read-mode\) \.view-print\)[^{]*~ \.page-break-before/)

describe('styles.css break indicator while measuring', () => {
  it('drops the indicator margin for blocks after the first', () => {
    expect(indicator?.body).toMatch(/margin-top:\s*14pt/)
    expect(measuring?.body).toMatch(/margin-top:\s*0\b/)
    expect(measuring?.selector).toMatch(/\.doc-page:where\(\.measuring-natural\)\s*>/)
    expect(measuring?.selector).toMatch(/:where\(:not\(\.ProseMirror-widget\)\)\s*~/)
  })

  it('weighs the same as the indicator rule, so a style-declared space before still wins', () => {
    expect(specificity(measuring!.selector)).toBe(specificity(indicator!.selector))
    expect(measuring!.index).toBeGreaterThan(indicator!.index)
  })
})
