import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import type { ChatMessage } from '@genoffice/project-store'
import {
  buildConversationExport,
  buildConversationsZip,
  safeExportBase,
  timestampStamp,
  type ExportIndex,
} from '../src/main/kb-export'

const ts = '2026-12-27T10:00:00.000Z'

function message(seq: number, role: 'user' | 'assistant', text: string): ChatMessage {
  return { seq, ts, role, text }
}

describe('knowledge-base conversation export', () => {
  it('sanitizes a first question into a safe file base', () => {
    expect(safeExportBase('  what / is: this?  ', 'kb-ask')).toBe('what is this')
    expect(safeExportBase('///', 'kb-ask-123')).toBe('kb-ask-123')
    expect(safeExportBase('x'.repeat(120), 'fallback').length).toBeLessThanOrEqual(60)
  })

  it('stamps an ISO date as YYYYMMDD-HHmm', () => {
    expect(timestampStamp(ts)).toMatch(/^\d{8}-\d{4}$/)
    expect(timestampStamp('not-a-date')).toBe('export')
  })

  it('builds a self-contained JSON export for one conversation', () => {
    const messages = [message(1, 'user', 'hello'), message(2, 'assistant', 'hi there')]
    const out = buildConversationExport({
      projectId: 'default',
      chatId: 'kb-ask-1',
      title: 'hello',
      updatedAt: ts,
      messages,
      exportedAt: ts,
    })
    expect(out.app).toBe('GenOffice')
    expect(out.type).toBe('knowledge-base-conversation')
    expect(out.version).toBe(1)
    expect(out.exportedAt).toBe(ts)
    expect(out.messageCount).toBe(2)
    expect(out.messages).toEqual(messages)
  })

  it('builds a ZIP with one JSON per conversation, an index and a README', async () => {
    const buffer = await buildConversationsZip({
      projectId: 'default',
      exportedAt: ts,
      conversations: [
        {
          chatId: 'kb-ask-2',
          title: 'same title',
          updatedAt: ts,
          messages: [message(1, 'user', 'second')],
        },
        {
          chatId: 'kb-ask-1',
          title: 'same title',
          updatedAt: '2026-12-26T10:00:00.000Z',
          messages: [message(1, 'user', 'first'), message(2, 'assistant', 'answer')],
        },
      ],
    })

    const zip = await JSZip.loadAsync(buffer)
    const index = JSON.parse(await zip.file('index.json')!.async('string')) as ExportIndex
    expect(index.count).toBe(2)
    expect(index.conversations[0].file).toBe('conversations/001-same title.json')
    expect(index.conversations[1].file).toBe('conversations/002-same title-2.json')
    expect(index.conversations[0].messageCount).toBe(1)
    expect(index.conversations[1].messageCount).toBe(2)
    expect(await zip.file('README.md')!.async('string')).toContain('Conversations: 2')

    const second = JSON.parse(
      await zip.file(index.conversations[1].file)!.async('string'),
    ) as ReturnType<typeof buildConversationExport>
    expect(second.chatId).toBe('kb-ask-1')
    expect(second.messages.map((m) => m.text)).toEqual(['first', 'answer'])
  })
})
