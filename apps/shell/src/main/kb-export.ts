/**
 * Export helpers for the Home screen's knowledge-base Ask conversations.
 *
 * One conversation is a self-contained JSON document; exporting all of them
 * produces a ZIP with one JSON per conversation plus an index and a short
 * README (DeepSeek-style pack, so a reader can browse or archive their whole
 * history in one file). The store's own JSONL is append-only and includes
 * metadata; the export keeps every message field, in a stable, readable form.
 */

import JSZip from 'jszip'
import type { ChatMessage } from '@genoffice/project-store'

export interface ExportedConversation {
  chatId: string
  title: string
  updatedAt: string
  messages: ChatMessage[]
}

export interface ConversationExport {
  app: 'GenOffice'
  type: 'knowledge-base-conversation'
  version: 1
  exportedAt: string
  projectId: string
  chatId: string
  title: string
  updatedAt: string
  messageCount: number
  messages: ChatMessage[]
}

export interface ConversationIndexEntry {
  file: string
  chatId: string
  title: string
  updatedAt: string
  messageCount: number
}

export interface ExportIndex {
  app: 'GenOffice'
  type: 'knowledge-base-export'
  version: 1
  exportedAt: string
  projectId: string
  count: number
  conversations: ConversationIndexEntry[]
}

/** A file-name-safe base derived from a conversation's first question. */
export function safeExportBase(label: string, fallback: string): string {
  const reserved = '<>:"/\\|?*'
  const clean = Array.from(label, (ch) =>
    ch.charCodeAt(0) < 32 || reserved.includes(ch) ? ' ' : ch,
  )
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 60)
    .replace(/[. ]+$/, '')
    .trim()
  return clean || safeFallback(fallback)
}

function safeFallback(fallback: string): string {
  const clean = fallback.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 60)
  return clean || 'conversation'
}

export function buildConversationExport(input: {
  projectId: string
  chatId: string
  title: string
  updatedAt: string
  messages: ChatMessage[]
  exportedAt?: string
}): ConversationExport {
  return {
    app: 'GenOffice',
    type: 'knowledge-base-conversation',
    version: 1,
    exportedAt: input.exportedAt ?? new Date().toISOString(),
    projectId: input.projectId,
    chatId: input.chatId,
    title: input.title,
    updatedAt: input.updatedAt,
    messageCount: input.messages.length,
    messages: input.messages,
  }
}

export function timestampStamp(iso: string): string {
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return 'export'
  const pad = (n: number): string => String(n).padStart(2, '0')
  return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}`
}

/** DeepSeek-style archive: conversations/*.json + index.json + README.md. */
export async function buildConversationsZip(input: {
  projectId: string
  conversations: ExportedConversation[]
  exportedAt?: string
}): Promise<Buffer> {
  const exportedAt = input.exportedAt ?? new Date().toISOString()
  const zip = new JSZip()
  const used = new Set<string>()
  const conversations: ConversationIndexEntry[] = []

  input.conversations.forEach((conv, i) => {
    const base = safeExportBase(conv.title, conv.chatId)
    let stem = base
    for (let n = 2; used.has(stem); n++) stem = `${base}-${n}`
    used.add(stem)
    const name = `${String(i + 1).padStart(3, '0')}-${stem}.json`

    const file = `conversations/${name}`
    const payload = buildConversationExport({
      projectId: input.projectId,
      chatId: conv.chatId,
      title: conv.title,
      updatedAt: conv.updatedAt,
      messages: conv.messages,
      exportedAt,
    })
    zip.file(file, `${JSON.stringify(payload, null, 2)}\n`)
    conversations.push({
      file,
      chatId: conv.chatId,
      title: conv.title,
      updatedAt: conv.updatedAt,
      messageCount: conv.messages.length,
    })
  })

  const index: ExportIndex = {
    app: 'GenOffice',
    type: 'knowledge-base-export',
    version: 1,
    exportedAt,
    projectId: input.projectId,
    count: conversations.length,
    conversations,
  }
  zip.file('index.json', `${JSON.stringify(index, null, 2)}\n`)
  zip.file(
    'README.md',
    [
      '# GenOffice knowledge-base conversations',
      '',
      `Exported at: ${exportedAt}`,
      `Conversations: ${conversations.length}`,
      '',
      'Each file under `conversations/` is one conversation in JSON, newest first.',
      '`index.json` lists every conversation with its file name, title, update time and message count.',
      '',
    ].join('\n'),
  )

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}
