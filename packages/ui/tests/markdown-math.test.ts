import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import { Markdown } from '../src/Markdown'

const html = (text: string): string => renderToStaticMarkup(createElement(Markdown, { text }))
const mathCount = (s: string): number => s.split('class="ai-md-math').length - 1

describe('Markdown math', () => {
  it('typesets $…$ and \\(…\\) inline', () => {
    for (const src of ['Let $x^2$ hold', 'Let \\(x^2\\) hold']) {
      const out = html(src)
      expect(out).toContain('class="ai-md-math"')
      expect(out).toContain('class="katex"')
      expect(out).not.toContain('class="katex-display"')
    }
  })

  it('typesets $$…$$ and \\[…\\] as display math, on one line or several', () => {
    for (const src of ['$$x^2$$', '\\[x^2\\]', '$$\nx^2\n$$', '\\[\n x^2\n\\]', 'a $$x$$ b']) {
      const out = html(src)
      expect(out).toContain('ai-md-math-display')
      expect(out).toContain('class="katex-display"')
    }
  })

  it('does not treat * or _ inside math as emphasis', () => {
    const out = html('$a*b*c$ and $x_1 + y_2$')
    expect(out).not.toContain('<em>')
    expect(mathCount(out)).toBe(2)
  })

  it('still applies emphasis around math', () => {
    const out = html('**sum $x$**')
    expect(out).toContain('<strong>')
    expect(out).toContain('class="katex"')
  })

  it('keeps an escaped dollar sign literal', () => {
    const out = html('pay \\$5 and \\$10')
    expect(out).toContain('pay $5 and $10')
    expect(out).not.toContain('katex')
  })

  it('does not turn prices into math', () => {
    for (const src of ['costs $5 and $10', 'costs $5 and $ 10', 'a $ b $ c']) {
      const out = html(src)
      expect(out).not.toContain('katex')
      expect(out).toContain(src)
    }
  })

  it('keeps shell variables and glued dollars as text', () => {
    for (const src of ['Run $HOME/bin:$PATH now', 'echo $HOME/x $PATH/y', '$a$b']) {
      const out = html(src)
      expect(out).not.toContain('katex')
      expect(out).toContain(src)
    }
  })

  it('still typesets common math next to punctuation', () => {
    for (const src of ['$x^2$', '$a+b$.', '($\\alpha$)', '$E=mc^2$,', 'the value $n$-th']) {
      const out = html(src)
      expect(out).toContain('class="katex"')
      expect(out).not.toContain('$')
    }
  })

  it('counts backslashes before a dollar sign', () => {
    expect(html('a\\\\$b$')).toContain('class="katex"')
    expect(html('a\\\\$b$')).not.toContain('a$')
    expect(html('pay \\$5')).toContain('pay $5')
  })

  it('typesets math in list items and headings', () => {
    const out = html('# Title $x^2$\n\n- item $y$\n- \\(z\\)')
    expect(mathCount(out)).toBe(3)
    expect(out).toContain('ai-md-h1')
    expect(out).toContain('<li')
  })

  it('scans long runs of unclosed openers quickly', () => {
    const t = Date.now()
    html('\\('.repeat(50000))
    html('$$'.repeat(25000))
    expect(Date.now() - t).toBeLessThan(5000)
  })

  it('leaves $ in inline code and fenced code literal', () => {
    const inline = html('use `$x$` here')
    expect(inline).toContain('<code dir="ltr">$x$</code>')
    expect(inline).not.toContain('katex')
    const fenced = html('```\n$$\nx\n$$\n$y$\n```')
    expect(fenced).toContain('$$\nx\n$$\n$y$')
    expect(fenced).not.toContain('katex')
  })

  it('typesets math in table cells', () => {
    const out = html('| f | value |\n| - | - |\n| $x^2$ | \\(y\\) |')
    expect(out).toContain('<table')
    expect(mathCount(out)).toBe(2)
  })

  it('keeps unclosed or streaming formulas as raw text', () => {
    for (const src of [
      '$$ x^2',
      '$$\nx^2',
      '\\[ x^2',
      '\\[\nx^2\n\nnext paragraph',
      'a $x^2',
      'a \\(x',
    ]) {
      const out = html(src)
      expect(out).not.toContain('katex')
      expect(out).not.toContain('class="ai-md-math')
    }
    expect(html('\\[ x^2')).toContain('\\[ x^2')
    expect(html('$$\nx^2')).toContain('$$<br/>x^2')
  })

  it('falls back to the source when KaTeX rejects the formula', () => {
    const out = html('see $\\frac{1$ and $$\\badcmd{x}$$')
    expect(out).not.toContain('katex')
    expect(out).toContain('$\\frac{1$')
    expect(out).toContain('$$\\badcmd{x}$$')
  })

  it('never injects markup from the text', () => {
    const out = html('$<img src=x onerror=alert(1)>$')
    expect(out).not.toContain('<img')
  })
})
