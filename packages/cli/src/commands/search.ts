import { mkdirSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { imageSearchTool, webSearchTool } from '@genoffice/ai-search'
import { flagBool, flagString } from '../args'
import { aiSettingsPath, prepareCloud } from '../cloud'
import { readImageSource } from '../formats/image-source'
import { assertAllowed } from '../fs'
import type { CommandDef } from '../registry'
import { CliError, EXIT } from '../result'

export const searchCommand: CommandDef = {
  name: 'search',
  summary:
    'Web or image search through the provider configured in GenOffice (Genspark, Serper, Serply, SearchApi, Tavily, Parallel).',
  usage: 'search <query> [--images [--out <dir>]] [--max <n>] [--objective <text>]',
  options: [
    { name: 'images', description: 'search images instead of web pages' },
    {
      name: 'out',
      value: 'dir',
      description:
        'with --images: download every result into this folder (01.jpg, 02.png, …) so it can be looked at before it is used',
    },
    { name: 'max', value: 'n', description: 'result count (default 6 web, 8 images; at most 20)' },
    {
      name: 'objective',
      value: 'text',
      description:
        'web search with Keenable only: two or three sentences of public task context (no personal or confidential details) that help rank results; ignored by other providers',
    },
  ],
  async run(args, ctx) {
    const query = args.positionals.join(' ').trim()
    if (!query)
      throw new CliError(EXIT.usage, 'missing <query>', undefined, { reason: 'missing_argument' })
    const max = resultCount(flagString(args, 'max'))
    await prepareCloud(ctx.env)
    const settings = aiSettingsPath(ctx.env)
    if (flagBool(args, 'images')) {
      const r = await imageSearchTool(settings, query, max ?? 8)
      if (r.method === 'error') throw new CliError(EXIT.app, r.error ?? 'image search failed')
      const out = flagString(args, 'out')
      if (out === undefined) {
        return {
          summary: `${r.images.length} images for "${query}" via ${r.method}`,
          detail: { method: r.method, images: r.images },
        }
      }
      const dir = assertAllowed(resolve(ctx.cwd, out), ctx.env, 'write')
      mkdirSync(dir, { recursive: true })
      // `file` is the picture as downloaded; null for a result that did not load
      const images = await Promise.all(
        r.images.map(async (image, i) => {
          // a result is a picture on the web: a path or data: answer is not read from this machine
          const source = /^https?:\/\//i.test(image.imageUrl)
            ? await readImageSource(image.imageUrl, ctx).catch(() => null)
            : null
          if (!source || !/^[a-z0-9]{2,5}$/.test(source.ext)) return { ...image, file: null }
          const file = join(dir, `${String(i + 1).padStart(2, '0')}.${source.ext}`)
          writeFileSync(file, source.bytes)
          return { ...image, file }
        }),
      )
      const saved = images.filter((image) => image.file).length
      return {
        summary: `${r.images.length} images for "${query}" via ${r.method}, ${saved} saved to ${dir}`,
        outputPath: dir,
        detail: { method: r.method, images },
      }
    }
    // The CLI does not know which model is calling it, so it sends no model id.
    const r = await webSearchTool(settings, query, max ?? 6, {
      objective: flagString(args, 'objective'),
      clientModel: '',
    })
    if (r.method === 'error') throw new CliError(EXIT.app, r.error ?? 'search failed')
    return {
      summary: `${r.results.length} results for "${query}" via ${r.method}`,
      detail: {
        method: r.method,
        ...(r.answer ? { answer: r.answer } : {}),
        results: r.results,
      },
    }
  },
}

/** `--max` clamped to 1..20; undefined when absent so each mode keeps its own default. */
export function resultCount(raw: string | undefined): number | undefined {
  if (raw === undefined) return undefined
  const n = Number(raw)
  if (!Number.isFinite(n))
    throw new CliError(EXIT.usage, `--max must be a number, got "${raw}"`, undefined, {
      reason: 'invalid_argument',
    })
  return Math.min(20, Math.max(1, Math.floor(n)))
}
