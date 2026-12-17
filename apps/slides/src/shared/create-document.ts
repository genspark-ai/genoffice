export const CREATE_DOCUMENT_CHANNEL = 'slides:create-document'

export const CREATE_DOCUMENT_TYPES = ['docx', 'pdf', 'md', 'html'] as const

export type CreateDocumentType = (typeof CREATE_DOCUMENT_TYPES)[number]

export interface CreateDocumentRequest {
  type: CreateDocumentType
  /** file name stem (sanitized main-side) */
  title: string
  /** docx/pdf: simple HTML; md: Markdown source; html: a complete page */
  content: string
}

export interface CreateDocumentResult {
  ok: boolean
  /** the created file, when it is written directly; docx opens as a new tab that saves itself */
  path?: string
  error?: string
}

export const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
export const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

export function isCreateDocumentType(value: unknown): value is CreateDocumentType {
  return (CREATE_DOCUMENT_TYPES as readonly unknown[]).includes(value)
}

export function parseCreateDocumentRequest(request: unknown): CreateDocumentRequest | null {
  if (!request || typeof request !== 'object') return null
  const { type, title, content } = request as Record<string, unknown>
  if (!isCreateDocumentType(type)) return null
  if (
    typeof title !== 'string' ||
    title.trim() === '' ||
    title.length > MAX_CREATE_DOCUMENT_TITLE_CHARS
  )
    return null
  if (
    typeof content !== 'string' ||
    content.trim() === '' ||
    content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
  )
    return null
  return { type, title: title.trim(), content }
}
