import {
  activeMediaProvider,
  activeSearchProvider,
  cloudToolsEnabled,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
} from '@genoffice/ai-provider'
import { hasGskAuth, readAiSettingsFile } from '@genoffice/ai-search'
import { aiSettingsPath, prepareCloud } from '../cloud'
import { installedFontMenu } from '../formats/font-menu'
import type { CommandDef } from '../registry'
import { appLaunch } from '../resources'

/**
 * What the cloud commands can do on this machine, decided from GenOffice's
 * own settings without a network call: a Genspark login with cloud tools on,
 * a BYOK key, or explicitly selected free Parallel search. Unkeyed fallbacks in the
 * default chain (free Parallel MCP, DuckDuckGo) do not count as configured, but
 * `search` still answers through them: `fallback` says so, so `available: false`
 * never reads as "the search command fails". Agents check this once before
 * planning work that needs photos or web facts.
 */
const KEYLESS_FALLBACK = 'keyless'

export const capabilitiesCommand: CommandDef = {
  name: 'capabilities',
  summary:
    'Report which cloud features (search, image search, image generation, media analysis) are configured in GenOffice, whether the app is installed, and the font families a deck style can name. An unconfigured search or image search reports `fallback: "keyless"`: the search command still answers through free public backends, best effort.',
  usage: 'capabilities',
  async run(_args, ctx) {
    await prepareCloud(ctx.env)
    const settings = readAiSettingsFile(aiSettingsPath(ctx.env))
    const gsk = hasGskAuth() && cloudToolsEnabled(settings)
    const searchProvider = activeSearchProvider(settings)
    const gskSearch = gsk && searchProvider === 'genspark'
    const customSearch = searchProvider !== 'genspark'
    const search = gskSearch || customSearch
    const keyedImageSearch =
      searchProvider === 'serper' || searchProvider === 'serply' || searchProvider === 'searchapi'
    const imageSearch = gskSearch || keyedImageSearch
    // a selected Gen Search answers image search with nothing, not through the keyless chain
    const imageFallback = searchProvider === 'gensearch' ? {} : { fallback: KEYLESS_FALLBACK }
    const imageGeneration = imageGenerationAvailable(settings, hasGskAuth())
    const mediaAnalysis = mediaAnalysisAvailable(settings, hasGskAuth())
    const via = (byok: string | null | undefined) => (byok ? byok : gsk ? 'genspark' : null)
    const detail = {
      search: {
        available: search,
        via: customSearch ? searchProvider : gskSearch ? 'genspark' : null,
        ...(search ? {} : { fallback: KEYLESS_FALLBACK }),
      },
      image_search: {
        available: imageSearch,
        via: keyedImageSearch ? searchProvider : gskSearch ? 'genspark' : null,
        ...(imageSearch ? {} : imageFallback),
      },
      image_generation: {
        available: imageGeneration,
        via: imageGeneration ? via(activeMediaProvider(settings, 'image')) : null,
      },
      media_analysis: {
        available: mediaAnalysis,
        via: mediaAnalysis ? via(activeMediaProvider(settings, 'analysis')) : null,
      },
      app: { available: appLaunch(ctx.env) !== null },
      fonts: installedFontMenu(),
      settings_path: aiSettingsPath(ctx.env),
    }
    const on = Object.entries(detail)
      .filter(([, v]) => (v as { available?: boolean }).available === true)
      .map(([k]) => k)
    return {
      summary: on.length
        ? `configured: ${on.join(', ')}`
        : 'no cloud feature configured; the app is not installed',
      detail,
    }
  },
}
