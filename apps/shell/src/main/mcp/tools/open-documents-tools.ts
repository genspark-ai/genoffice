import { realpathSync } from 'node:fs'
import { resolve } from 'node:path'
import { z } from 'zod'
import type { OpenDocumentTab, TabKind } from '../../../shared/tabs-api'
import type { McpToolDefinition } from '../mcp-server'
import { formatFamily, familyLabel, type EditorFamily } from './formats'
import { sanitizeFileBase, uniquePathIn } from './document-tools'
import { WHITEBOARD_NAME } from '../../../../../whiteboard/src/shared/name'

/**
 * MCP access to the documents the *user* has open — the tab-manager's list of
 * editor tabs, not the single blank session `create_session` owns. The actions
 * share one tool because they are steps of one workflow: discover, read or
 * commit the file, then act on what was discovered.
 *
 * The control object is injected so this module never imports Electron: the
 * shell implements it over TabManager and the per-family bridges, tests pass
 * a fake.
 */

/** tab kind -> format family (the registry's vocabulary, for the type label) */
const FAMILY_BY_KIND: Record<Exclude<TabKind, 'home' | 'help' | 'whiteboard'>, EditorFamily> = {
  docs: 'docx',
  sheets: 'xlsx',
  slides: 'pptx',
  markdown: 'md',
  html: 'html',
  pdf: 'pdf',
}

/** families whose live content can be read back over MCP */
const READABLE_KINDS: ReadonlySet<TabKind> = new Set<TabKind>([
  'docs',
  'sheets',
  'slides',
  'markdown',
  'html',
  'whiteboard',
])

export interface OpenDocumentsControl {
  /** every editor tab the user can see (Home and chrome-free Present tabs excluded) */
  list: () => Promise<OpenDocumentTab[]>
  /** live content of one open document, unsaved edits included */
  read: (tab: OpenDocumentTab) => Promise<unknown>
  /**
   * Settle the document's unsaved changes and close its tab. `unsaved: 'save'`
   * writes first (to the document's own path, or into the default save folder
   * when it has never been saved); `'discard'` drops the edits.
   */
  close: (
    tab: OpenDocumentTab,
    options: { unsaved: 'save' | 'discard' },
  ) => Promise<{ savedPath?: string }>
  /**
   * Write the document's live content back to its own file, or into the default
   * save folder when it has never been saved. Unlike `close`, the tab stays open,
   * so the user can keep editing after the agent commits the file to disk.
   */
  save: (tab: OpenDocumentTab) => Promise<{ savedPath: string }>
}

export interface OpenDocumentsDeps {
  control?: OpenDocumentsControl
  /** folder an untitled dirty document is saved into before closing */
  defaultSaveDir: () => string
}

/**
 * The extension a family's document carries on disk (`.docx`, `.md`, `.html`, …).
 *
 * Read from the registry's `editorSave` rather than `generateExtension`: the
 * latter only answers for the three families that have a headless `create_*`
 * tool, so asking it about html/md/pdf throws. A close-save needs the family's
 * own save format, which every family has.
 */
function extensionFor(family: EditorFamily): string {
  const primary = formatFamily(family).editorSave[0]
  if (!primary) throw new Error(`family "${family}" has no save format`)
  return `.${primary}`
}

/**
 * Match a caller's target against the open documents: an exact tab id wins,
 * then a path (compared after resolving; case-insensitively on Windows).
 */
export function resolveOpenDocument(
  documents: readonly OpenDocumentTab[],
  target: string,
): OpenDocumentTab | undefined {
  const byId = documents.find((doc) => doc.id === target)
  if (byId) return byId
  const wanted = normalizePath(target)
  return documents.find(
    (doc) => doc.filePath !== undefined && normalizePath(doc.filePath) === wanted,
  )
}

function normalizePath(value: string): string {
  let resolved = resolve(value)
  try {
    resolved = realpathSync.native(resolved)
  } catch {
    // unsaved or moved file: compare the resolved path as-is
  }
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved
}

/**
 * Resolve an open document addressed by tab id or path, requiring it to belong
 * to `family`. This is the shared lookup behind the content tools' optional
 * `document` argument, so "point this edit at a tab the user opened" behaves
 * exactly like `open_documents` — same matching rules, same guided errors.
 */
export function resolveOpenDocumentOfFamily(
  documents: readonly OpenDocumentTab[],
  target: string,
  family: EditorFamily,
): OpenDocumentTab {
  const doc = resolveOpenDocument(documents, target)
  if (!doc) throw noMatch(target, documents)
  if (doc.kind === 'whiteboard') {
    throw new Error(
      `"${doc.title}" is a ${WHITEBOARD_NAME} document: read it with read_whiteboard and edit it with apply_whiteboard_ops`,
    )
  }
  const actual = FAMILY_BY_KIND[doc.kind]
  if (actual !== family) {
    throw new Error(
      `"${doc.title}" is a ${familyLabel(actual)}, but this tool edits ${familyLabel(family)} documents`,
    )
  }
  return doc
}

/**
 * The open whiteboard a caller means: by tab id or path, or with no target the
 * only one open.
 */
export function resolveOpenWhiteboard(
  documents: readonly OpenDocumentTab[],
  target: string | undefined,
): OpenDocumentTab {
  const boards = documents.filter((doc) => doc.kind === 'whiteboard')
  if (target === undefined) {
    if (boards.length === 1) return boards[0]!
    if (!boards.length) throw new Error('no whiteboard is open in GenOffice')
    const listing = boards
      .map((doc) => `  ${doc.id}  ${doc.filePath ?? '(never saved)'}  — ${doc.title}`)
      .join('\n')
    throw new Error(`several whiteboards are open; pass document. Currently open:\n${listing}`)
  }
  const doc = resolveOpenDocument(documents, target)
  if (!doc) throw noMatch(target, documents)
  if (doc.kind !== 'whiteboard') {
    throw new Error(
      `"${doc.title}" is a ${typeLabel(doc)}, but this tool works on ${WHITEBOARD_NAME} documents`,
    )
  }
  return doc
}

/** a guided "no such document" error listing what is actually open */
function noMatch(target: string, documents: readonly OpenDocumentTab[]): Error {
  if (documents.length === 0) {
    return new Error(`no document is open in GenOffice, so "${target}" cannot be resolved`)
  }
  const listing = documents
    .map((doc) => `  ${doc.id}  ${doc.filePath ?? '(never saved)'}  — ${typeLabel(doc)}`)
    .join('\n')
  return new Error(`no open document matches "${target}". Currently open:\n${listing}`)
}

function typeLabel(doc: OpenDocumentTab): string {
  return doc.kind === 'whiteboard' ? WHITEBOARD_NAME : familyLabel(FAMILY_BY_KIND[doc.kind])
}

/** one row of the `list` action */
function describeDocument(doc: OpenDocumentTab): Record<string, unknown> {
  return {
    id: doc.id,
    type: typeLabel(doc),
    kind: doc.kind,
    title: doc.title,
    path: doc.filePath ?? null,
    saved: doc.filePath !== undefined,
    dirty: doc.dirty,
    active: doc.active,
  }
}

/**
 * Where a dialog-free save should land: the document's own file when it has
 * one, else a unique name derived from its title inside the default folder.
 */
export function closeSavePath(doc: OpenDocumentTab, defaultSaveDir: () => string): string {
  if (doc.filePath) return doc.filePath
  const extension =
    doc.kind === 'whiteboard' ? '.whiteboard' : extensionFor(FAMILY_BY_KIND[doc.kind])
  const name = `${sanitizeFileBase(doc.title)}${extension}`
  return uniquePathIn(defaultSaveDir(), name)
}

export function createOpenDocumentTools(deps: OpenDocumentsDeps): McpToolDefinition[] {
  const control = deps.control

  return [
    {
      name: 'open_documents',
      description:
        'Work with the documents the user currently has open in GenOffice tabs — not just the ' +
        'one a session opened. Actions: "list" (no target) returns every open document with its ' +
        'id, type, path, title, whether it has ever been saved, and whether it has unsaved ' +
        'changes; "read" returns one document\'s live content including unsaved edits; "save" ' +
        "writes that live content back to the document's own file (or a fresh file in the " +
        'default save folder when it has never been saved) and leaves the tab open; "close" ' +
        'closes one, saving it first by default (pass unsaved:"discard" to drop the changes). ' +
        'Both "save" and "close" write over the document\'s own file when it has a path — they ' +
        'do not stop to ask, so the saved file replaces whatever was on disk. ' +
        'Identify a document by its path, or by the id from "list" when it has never been saved. ' +
        'To *edit* one of these documents, pass its id (or path) as the `document` argument of the ' +
        'family content tools (insert_content / apply_ops / apply_sheet_ops / apply_slide_ops / ' +
        'apply_whiteboard_ops): no session is needed, and the UI switches to that tab so the user ' +
        'sees the change land. A whiteboard reads as its title and object list (a long text is cut and marked textTruncated; read_whiteboard {full:true} returns it whole). ' +
        'PDF tabs are listed and can be closed, but this tool does not read or save them: the ' +
        'pdf app is a viewer, so an open PDF has no live editable content. Read a PDF with ' +
        'read_pdf; it cannot be written back. Closing one just ' +
        'drops the tab — a PDF with unsaved annotations (its only unsaved state) must be closed ' +
        'with unsaved:"discard".',
      inputSchema: {
        action: z.enum(['list', 'read', 'save', 'close']).describe('what to do'),
        target: z
          .string()
          .optional()
          .describe('path or tab id of the document; required for "read" and "close"'),
        unsaved: z
          .enum(['save', 'discard'])
          .optional()
          .describe('"close" only: save before closing (default), or discard the changes'),
      },
      handler: async (args) => {
        if (!control) {
          throw new Error('GenOffice is not running, so its open documents are unreachable')
        }
        const action = String(args.action ?? '')
        if (action === 'list') {
          const documents = await control.list()
          return { documents: documents.map(describeDocument) }
        }

        const target = typeof args.target === 'string' ? args.target.trim() : ''
        if (!target) throw new Error(`"${action}" needs a target (a path, or an id from "list")`)

        const documents = await control.list()
        const doc = resolveOpenDocument(documents, target)
        if (!doc) throw noMatch(target, documents)

        if (action === 'read') {
          if (!READABLE_KINDS.has(doc.kind)) {
            throw new Error(
              `"${doc.title}" is a PDF: the pdf app is a viewer, so this tool cannot read it — ` +
                'read_pdf returns its text',
            )
          }
          return {
            id: doc.id,
            type: typeLabel(doc),
            kind: doc.kind,
            title: doc.title,
            path: doc.filePath ?? null,
            dirty: doc.dirty,
            content: await control.read(doc),
          }
        }

        if (action === 'save') {
          if (doc.kind === 'pdf') {
            throw new Error(
              `"${doc.title}" is a PDF: the pdf app is a viewer, so an open PDF has nothing ` +
                'to save through this tool',
            )
          }
          const { savedPath } = await control.save(doc)
          return {
            saved: true,
            id: doc.id,
            type: typeLabel(doc),
            title: doc.title,
            path: doc.filePath ?? null,
            savedTo: savedPath,
          }
        }

        if (action === 'close') {
          const unsaved = args.unsaved === 'discard' ? 'discard' : 'save'
          const { savedPath } = await control.close(doc, { unsaved })
          return {
            closed: true,
            id: doc.id,
            type: typeLabel(doc),
            title: doc.title,
            path: doc.filePath ?? null,
            ...(savedPath ? { savedTo: savedPath } : {}),
            ...(unsaved === 'discard' && doc.dirty ? { discardedUnsavedChanges: true } : {}),
          }
        }

        throw new Error(`unknown action "${action}" — use "list", "read", "save" or "close"`)
      },
    },
  ]
}
