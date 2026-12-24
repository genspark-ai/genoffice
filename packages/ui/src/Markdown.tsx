import { Fragment, type ReactNode } from 'react'
import katex from 'katex'
// Every chat host renders through this component, so the KaTeX stylesheet
// rides along here instead of being repeated in each app's entry.

/**
 * Minimal markdown for chat bubbles: paragraphs, ul/ol, headings, pipe
 * tables, fenced code, **bold**, *italic*, `inline code`, and LaTeX math
 * (`$…$`, `\(…\)` inline; `$$…$$`, `\[…\]` display, also across lines),
 * typeset with KaTeX — KaTeX is its only dependency and the only HTML this
 * component injects. Tolerates partial (streaming) input — anything
 * unrecognized, an unclosed formula or a formula KaTeX rejects renders as
 * plain text.
 *
 * Markdown links stay literal text unless the host passes a nav (single `nav`
 * prop or a `navs` list) whose scheme the href carries — then they become
 * in-app navigation links. External URLs never turn into clickable links here.
 *
 * Every text block takes its direction from its own text (`dir="auto"`), so an
 * Arabic paragraph and an English one in the same reply each read their own
 * way. Code and math are always left-to-right.
 */

export interface MarkdownNav {
  /** href prefix that renders as an in-app navigation link (e.g. 'docnav://') */
  scheme: string
  onNavigate: (href: string) => void
}

export interface MarkdownImage {
  /** Resolve an image href from `![alt](href)`; return undefined to skip the image */
  resolve?: (href: string) => string | undefined
}

/** first nav whose scheme prefixes href; undefined keeps the link dead text */
function matchNav(navs: readonly MarkdownNav[], href: string): MarkdownNav | undefined {
  return navs.find((n) => href.startsWith(n.scheme))
}

// Hrefs may carry one level of balanced parens (sheet names like `Data (2)`
// arrive as sheetnav://Data%20(2)!B2), so the href cannot simply stop at ')'.
const HREF = /(?:[^\s()]|\([^\s()]*\))+/.source
// Math spans, tried at the same position as the markdown tokens below so that
// `*` and `_` inside a formula are never emphasis. A `\$` is a literal dollar.
// `$…$` follows the pandoc rule that keeps prices like `$5 and $10` text: the
// opening `$` is not followed by whitespace, the closing `$` is not preceded
// by whitespace and not followed by a word character; the opening `$` is not
// preceded by one either (a `\$` escape is its own token). That keeps shell
// variables like `$HOME/bin:$PATH` and `$a$b` text. Bodies are length-capped so a long run of unclosed openers
// cannot make the scan quadratic. A `\\` pair is its own token so that the
// backslash before a `$` is only an escape when it is not itself escaped.
const MATH = [
  /\\\\/,
  /\\\$/,
  /\$\$.{1,2000}?\$\$/,
  /\\\[.{1,2000}?\\\]/,
  /\\\(.{1,2000}?\\\)/,
  /(?<!\w)\$(?![\s$])(?:\\.|[^$\\\n]){1,2000}?(?<!\s)\$(?!\w)/,
]
  .map((r) => r.source)
  .join('|')
const INLINE_RE = new RegExp(
  `(\`[^\`\\n]+\`|\\*\\*[^*\\n]+?\\*\\*|\\*[^*\\n]+?\\*|${MATH}|!\\[[^\\]\\n]*\\]\\(${HREF}\\)|\\[[^\\]\\n]+\\]\\(${HREF}\\))`,
  'g',
)
const LINK_RE = new RegExp(`^\\[([^\\]]+)\\]\\((${HREF})\\)$`)
const IMG_RE = new RegExp(`^!\\[([^\\]]*)\\]\\((${HREF})\\)$`)
/** a whole line that is nothing but an image, the manual's figure syntax */
const IMG_LINE_RE = new RegExp(`^\\s*!\\[([^\\]]*)\\]\\((${HREF})\\)$`)

/**
 * KaTeX markup for a formula, or null when KaTeX rejects it (caller keeps the
 * source). `maxSize` and `maxExpand` keep a reply from typesetting a box wider
 * than the bubble or expanding macros without end.
 */
function typeset(tex: string, displayMode: boolean): string | null {
  try {
    return katex.renderToString(tex, {
      throwOnError: true,
      displayMode,
      strict: 'ignore',
      maxSize: 20,
      maxExpand: 1000,
    })
  } catch {
    return null
  }
}

/** a math token without its n-character delimiters on each side */
const unwrap = (tok: string, n: number): string => tok.slice(n, -n)

function renderMath(tok: string, tex: string, displayMode: boolean, key: number): ReactNode {
  const html = tex.trim() ? typeset(tex, displayMode) : null
  if (html === null) return tok
  return (
    <span
      key={key}
      dir="ltr"
      className={displayMode ? 'ai-md-math ai-md-math-display' : 'ai-md-math'}
      dangerouslySetInnerHTML={{ __html: html }}
    />
  )
}

function renderInline(
  text: string,
  navs: readonly MarkdownNav[],
  images?: MarkdownImage,
): ReactNode[] {
  const out: ReactNode[] = []
  let last = 0
  let key = 0
  for (const m of text.matchAll(INLINE_RE)) {
    const i = m.index ?? 0
    if (i > last) out.push(text.slice(last, i))
    const tok = m[0] ?? ''
    if (tok.startsWith('`'))
      out.push(
        <code key={key++} dir="ltr">
          {tok.slice(1, -1)}
        </code>,
      )
    else if (tok === '\\\\') out.push(tok)
    else if (tok === '\\$') out.push('$')
    else if (tok.startsWith('$$')) out.push(renderMath(tok, unwrap(tok, 2), true, key++))
    else if (tok.startsWith('\\[')) out.push(renderMath(tok, unwrap(tok, 2), true, key++))
    else if (tok.startsWith('\\(')) out.push(renderMath(tok, unwrap(tok, 2), false, key++))
    else if (tok.startsWith('$')) out.push(renderMath(tok, unwrap(tok, 1), false, key++))
    else if (tok.startsWith('**'))
      // emphasis wraps inline content, so a cite link inside it still navigates
      out.push(<strong key={key++}>{renderInline(tok.slice(2, -2), navs, images)}</strong>)
    else if (tok.startsWith('![')) {
      // An image sharing a line with prose, a list step or a table cell — not
      // just a line of its own. parseBlocks only ever made a *whole* line an
      // image block, so anything with text around it reached this pass, and
      // this pass had no image case and printed the source. Without a resolver
      // — every chat panel passes none — the literal stands, which is exactly
      // what those panels rendered before.
      const img = IMG_RE.exec(tok)
      const src = img ? images?.resolve?.(img[2] ?? '') : undefined
      if (img && src) {
        out.push(
          <img key={key++} className="ai-md-img" src={src} alt={img[1] ?? ''} loading="lazy" />,
        )
      } else out.push(tok)
    } else if (tok.startsWith('[')) {
      const link = LINK_RE.exec(tok)
      const href = link?.[2] ?? ''
      const hit = link ? matchNav(navs, href) : undefined
      if (link && hit) {
        out.push(
          <a
            key={key++}
            className="ai-md-nav"
            href={href}
            onClick={(e) => {
              e.preventDefault()
              hit.onNavigate(href)
            }}
          >
            {link[1]}
          </a>,
        )
      } else {
        out.push(tok) // non-nav links keep today's literal rendering
      }
    } else out.push(<em key={key++}>{renderInline(tok.slice(1, -1), navs, images)}</em>)
    last = i + tok.length
  }
  if (last < text.length) out.push(text.slice(last))
  return out
}

type CellAlign = 'left' | 'center' | 'right' | undefined

type MdBlock =
  | { kind: 'p'; lines: string[] }
  | { kind: 'ul'; items: string[] }
  | { kind: 'ol'; items: string[] }
  | { kind: 'h'; text: string; level: number }
  | { kind: 'table'; align: CellAlign[]; head: string[]; rows: string[][] }
  | { kind: 'code'; lines: string[] }
  | { kind: 'img'; alt: string; href: string }
  | { kind: 'math'; tex: string; source: string[] }

const FENCE_RE = /^\s*(`{3,}|~{3,})/
/** a line that opens a display formula and leaves it open: `$$` or `\[` */
const MATH_OPEN_RE = /^\s*(\$\$|\\\[)(.*)$/

/**
 * A display formula that opens on `lines[start]` and closes at the end of a
 * later line. Null when the opener is already closed on its own line (the
 * inline pass takes that one) or no closer turns up before a blank line — a
 * formula still streaming in stays plain text.
 */
function matchMathBlock(lines: string[], start: number): { end: number; block: MdBlock } | null {
  const open = MATH_OPEN_RE.exec((lines[start] ?? '').trimEnd())
  if (!open) return null
  const closer = open[1] === '$$' ? '$$' : '\\]'
  if ((open[2] ?? '').includes(closer)) return null
  const source = [lines[start] ?? '']
  const body = [open[2] ?? '']
  for (let j = start + 1; j < lines.length; j++) {
    const ln = (lines[j] ?? '').trimEnd()
    if (!ln.trim()) return null
    source.push(ln)
    if (ln.endsWith(closer)) {
      body.push(ln.slice(0, -closer.length))
      return { end: j, block: { kind: 'math', tex: body.join('\n'), source } }
    }
    body.push(ln)
  }
  return null
}

const DELIM_CELL_RE = /^\s*:?-+:?\s*$/

/** Splits a table row on pipes that are neither escaped nor inside inline code. */
function splitCells(line: string): string[] {
  const cells: string[] = []
  let cur = ''
  let inCode = false
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]
    if (ch === '\\' && line[i + 1] === '|') {
      cur += '|'
      i++
    } else if (ch === '`') {
      inCode = !inCode
      cur += ch
    } else if (ch === '|' && !inCode) {
      cells.push(cur)
      cur = ''
    } else cur += ch
  }
  cells.push(cur)
  if (cells.length && !cells[0]?.trim()) cells.shift()
  if (cells.length && !cells[cells.length - 1]?.trim()) cells.pop()
  return cells.map((c) => c.trim())
}

function parseDelimiterRow(line: string): CellAlign[] | null {
  if (!line.includes('-')) return null
  const cells = splitCells(line)
  if (!cells.length || !cells.every((c) => DELIM_CELL_RE.test(c))) return null
  return cells.map((c) => {
    const l = c.startsWith(':')
    const r = c.endsWith(':')
    if (l && r) return 'center'
    if (r) return 'right'
    if (l) return 'left'
    return undefined
  })
}

function parseBlocks(text: string): MdBlock[] {
  const blocks: MdBlock[] = []
  let cur: MdBlock | null = null
  const flush = (): void => {
    if (cur) {
      blocks.push(cur)
      cur = null
    }
  }
  const lines = text.split('\n')
  for (let idx = 0; idx < lines.length; idx++) {
    const raw = lines[idx] ?? ''
    const line = raw.trimEnd()
    if (cur?.kind === 'code') {
      if (FENCE_RE.test(line)) flush()
      else cur.lines.push(raw)
      continue
    }
    if (!line.trim()) {
      flush()
      continue
    }
    // Standalone image line: ![alt](href) — the manual's figure syntax, and a
    // thing an AI reply can contain on its own. It is a *block* only when the
    // host can resolve it; see the render side, which falls back to the literal
    // text rather than dropping the line.
    const img = IMG_LINE_RE.exec(line)
    if (img) {
      flush()
      blocks.push({ kind: 'img', alt: img[1] ?? '', href: img[2] ?? '' })
      continue
    }
    if (FENCE_RE.test(line)) {
      flush()
      cur = { kind: 'code', lines: [] }
      continue
    }
    if (cur?.kind === 'table') {
      if (line.includes('|')) {
        const width = cur.head.length
        const cells = splitCells(line).slice(0, width)
        while (cells.length < width) cells.push('')
        cur.rows.push(cells)
        continue
      }
      flush()
    }
    if (line.includes('|')) {
      const align = parseDelimiterRow(lines[idx + 1] ?? '')
      if (align) {
        const head = splitCells(line)
        if (head.length === align.length) {
          flush()
          cur = { kind: 'table', align, head, rows: [] }
          idx++
          continue
        }
      }
    }
    const math = matchMathBlock(lines, idx)
    if (math) {
      flush()
      blocks.push(math.block)
      idx = math.end
      continue
    }
    const h = /^(#{1,6})\s+(.*)$/.exec(line)
    if (h) {
      flush()
      blocks.push({ kind: 'h', text: h[2] ?? '', level: (h[1] ?? '#').length })
      continue
    }
    const ul = /^\s*[-*•]\s+(.*)$/.exec(line)
    if (ul) {
      if (cur?.kind !== 'ul') {
        flush()
        cur = { kind: 'ul', items: [] }
      }
      cur.items.push(ul[1] ?? '')
      continue
    }
    const ol = /^\s*\d+[.、)]\s+(.*)$/.exec(line)
    if (ol) {
      if (cur?.kind !== 'ol') {
        flush()
        cur = { kind: 'ol', items: [] }
      }
      cur.items.push(ol[1] ?? '')
      continue
    }
    if (cur?.kind !== 'p') {
      flush()
      cur = { kind: 'p', lines: [] }
    }
    cur.lines.push(line)
  }
  flush()
  return blocks
}

const RTL_LETTER =
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}]/u

/**
 * Column order of a table: the first letter of its header, else of its body.
 * Worked out here because the cells carry their own `dir`, and `dir="auto"`
 * on the table would skip them all.
 */
function tableDir(b: { head: string[]; rows: string[][] }): 'rtl' | 'ltr' {
  for (const ch of [...b.head, ...b.rows.flat()].join(' ').replace(/`[^`]*`/g, ''))
    if (/\p{L}/u.test(ch)) return RTL_LETTER.test(ch) ? 'rtl' : 'ltr'
  return 'ltr'
}

export function Markdown({
  text,
  nav,
  navs,
  images,
}: {
  text: string
  nav?: MarkdownNav
  navs?: readonly MarkdownNav[]
  images?: MarkdownImage
}): React.JSX.Element {
  // the legacy single nav rides along with the newer list; first scheme
  // match wins, and hosts never pass overlapping schemes anyway
  const navList: readonly MarkdownNav[] = nav ? [nav, ...(navs ?? [])] : (navs ?? [])
  return (
    <div className="ai-md">
      {parseBlocks(text).map((b, i) => {
        if (b.kind === 'h') {
          // level class lets hosts scale heading sizes (chat keeps them equal;
          // the manual styles h2/h3 distinctly)
          return (
            <p key={i} dir="auto" className={`ai-md-h ai-md-h${b.level}`}>
              {renderInline(b.text, navList, images)}
            </p>
          )
        }
        if (b.kind === 'img') {
          const src = images?.resolve?.(b.href)
          // No resolver, or one that misses: render the line as written. Six of
          // the AI panels pass no resolver at all, and swallowing a line
          // because a host cannot draw it loses whatever the model actually
          // said there.
          if (!src)
            return (
              <p key={i} dir="auto">
                {`![${b.alt}](${b.href})`}
              </p>
            )
          return <img key={i} className="ai-md-img" src={src} alt={b.alt} loading="lazy" />
        }
        if (b.kind === 'math') {
          const node = renderMath(b.source.join('\n'), b.tex, true, 0)
          return typeof node === 'string' ? (
            <p key={i} dir="auto">
              {b.source.map((ln, j) => (
                <Fragment key={j}>
                  {j > 0 && <br />}
                  {ln}
                </Fragment>
              ))}
            </p>
          ) : (
            <div key={i} className="ai-md-math-block">
              {node}
            </div>
          )
        }
        if (b.kind === 'ul' || b.kind === 'ol') {
          const items = b.items.map((it, j) => <li key={j}>{renderInline(it, navList, images)}</li>)
          // the items carry no dir of their own: one list keeps its markers on one side
          return b.kind === 'ul' ? (
            <ul key={i} dir="auto">
              {items}
            </ul>
          ) : (
            <ol key={i} dir="auto">
              {items}
            </ol>
          )
        }
        if (b.kind === 'code') {
          return (
            <pre key={i} dir="ltr" className="ai-md-pre">
              <code>{b.lines.join('\n')}</code>
            </pre>
          )
        }
        if (b.kind === 'table') {
          const cellStyle = (j: number): React.CSSProperties | undefined =>
            b.align[j] ? { textAlign: b.align[j] } : undefined
          return (
            <div key={i} className="ai-md-table-wrap">
              <table className="ai-md-table" dir={tableDir(b)}>
                <thead>
                  <tr>
                    {b.head.map((c, j) => (
                      <th key={j} dir="auto" style={cellStyle(j)}>
                        {renderInline(c, navList, images)}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {b.rows.map((row, r) => (
                    <tr key={r}>
                      {row.map((c, j) => (
                        <td key={j} dir="auto" style={cellStyle(j)}>
                          {renderInline(c, navList, images)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
        }
        return (
          <p key={i} dir="auto">
            {b.lines.map((ln, j) => (
              <Fragment key={j}>
                {j > 0 && <br />}
                {renderInline(ln, navList, images)}
              </Fragment>
            ))}
          </p>
        )
      })}
    </div>
  )
}
