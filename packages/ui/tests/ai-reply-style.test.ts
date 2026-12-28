import { describe, expect, it } from 'vitest'
import {
  AI_REPLY_STYLES,
  DEFAULT_AI_PANEL_PREFS,
  isAiReplyStyle,
  normalizeAiPanelPrefs,
  toneDirective,
} from '../src/ai-panel-prefs'
import { AI_REPLY_STYLE_LABELS } from '../src/ai-reply-style'
import { applyAiPanelPrefs, aiReplyStyleSuffix } from '../src/ai-panel-prefs-store'
import { LANGS } from '@genoffice/i18n'

describe('AI reply style preference', () => {
  it('defaults to default and rejects malformed values', () => {
    expect(DEFAULT_AI_PANEL_PREFS.replyStyle).toBe('default')
    expect(normalizeAiPanelPrefs({}).replyStyle).toBe('default')
    expect(normalizeAiPanelPrefs({ replyStyle: 'sarcastic' }).replyStyle).toBe('default')
    expect(normalizeAiPanelPrefs({ replyStyle: 'humorous' }).replyStyle).toBe('humorous')
    expect(normalizeAiPanelPrefs({ replyStyle: 'professional' }).replyStyle).toBe('professional')
    expect(isAiReplyStyle('humorous')).toBe(true)
    expect(isAiReplyStyle('sarcastic')).toBe(false)
    expect(AI_REPLY_STYLES).toEqual(['default', 'humorous', 'professional'])
  })

  it('only adds a suffix for non-default styles and guards tool output', () => {
    expect(toneDirective('default')).toBe('')
    for (const style of ['humorous', 'professional'] as const) {
      const directive = toneDirective(style)
      expect(directive).toContain('Only the reply’s voice changes')
      expect(directive).toContain('never alter tool calls, document edits')
    }
    expect(toneDirective('humorous')).toContain('witty')
    expect(toneDirective('professional')).toContain('formal')
  })

  it('appends the active style to a base systemSuffix', () => {
    applyAiPanelPrefs({ replyStyle: 'default' })
    expect(aiReplyStyleSuffix(() => 'LANG')).toBe('LANG')
    applyAiPanelPrefs({ replyStyle: 'professional' })
    expect(aiReplyStyleSuffix(() => 'LANG')).toBe(`LANG${toneDirective('professional')}`)
    applyAiPanelPrefs({ replyStyle: 'default' })
  })

  it('has compact labels for every UI language', () => {
    for (const lang of LANGS) {
      const labels = AI_REPLY_STYLE_LABELS[lang]
      expect(labels.title.length).toBeGreaterThan(0)
      for (const style of AI_REPLY_STYLES) expect(labels[style].length).toBeGreaterThan(0)
    }
  })
})
