import type { AiProviderId } from '@genoffice/ai-provider/browser'

/** Model-name families and the vendor whose mark stands for them. Display
 *  only: it picks the logo beside a model name and takes no part in choosing
 *  or calling a model. */
const VENDOR_BY_MODEL: readonly (readonly [RegExp, AiProviderId])[] = [
  [/^claude/, 'anthropic'],
  [/^(gpt|chatgpt|codex|o[1-9](-|$))/, 'openai'],
  [/^gemini/, 'gemini'],
  [/^deep-?seek/, 'deepseek'],
  [/^(kimi|moonshot)/, 'kimi'],
  [/^glm/, 'glm'],
  [/^(qwen|qwq)/, 'qwen'],
  [/^doubao/, 'doubao'],
  [/^(minimax|abab)/, 'minimax'],
  [/^grok/, 'xai'],
  [/^(mistral|codestral|devstral|magistral|ministral|pixtral)/, 'mistral'],
  [/^hunyuan/, 'hunyuan'],
]

/** The vendor that makes `model`, read off its name, or undefined when the
 *  name gives no clue (the caller then shows the mark of the service the
 *  model is reached through). */
export function modelVendorLogoId(model: string): AiProviderId | undefined {
  // an aggregator prefixes the vendor ("anthropic/claude-…"): the name is the last segment
  const name = model.trim().toLowerCase().split('/').pop() ?? ''
  return VENDOR_BY_MODEL.find(([family]) => family.test(name))?.[1]
}
