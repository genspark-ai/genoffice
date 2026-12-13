import type { Editor } from '@tiptap/core'
import type { AgentToolCall } from '@genoffice/agent-core'
import { t } from '../i18n/locale'
import type { ToolExecution } from './tools'
import { withAiScopeEnforced } from '../editor/ai-scope-guard'

/**
 * "Selection only" runs (genspark-ai/genoffice#3161): what the agent may do
 * while the request is limited to the user's selection.
 *
 * Edits to the document body go through the editor and are held inside the
 * selected blocks by the scope guard (editor/ai-scope-guard.ts). These tools
 * change what lies outside the body (headers and footers, page setup and
 * sections, the watermark, the style catalog, comment threads, note bodies) or
 * rewrite the whole document, so they are not offered in a scoped run.
 */
export const SCOPE_OFF_TOOLS: ReadonlySet<string> = new Set([
  'write_document',
  'set_header_footer',
  'set_page_setup',
  'insert_section_break',
  'set_watermark',
  'define_style',
  'reply_comment',
  'resolve_comment',
  'delete_comment',
  'edit_note',
  'delete_note',
])

export const SCOPE_TOOL_ERROR =
  'Nothing was changed: this request is limited to the user’s selection, and this tool changes the document outside it. Make the change inside the selected blocks, or tell the user to turn off "Selection only" for it.'
export const SCOPE_EDIT_ERROR =
  'Nothing was changed: this request is limited to the user’s selection, and the edit reached outside the selected blocks. Change only the selected blocks.'
export const SCOPE_EDIT_PARTIAL =
  'Part of this edit reached outside the selected blocks and was not applied; check the result with read_blocks before reporting it.'

const refused = (output: string): ToolExecution => ({
  output,
  isError: true,
  mutated: false,
  summary: t('aiSumScopeBlocked'),
})

/** the outcome of a tool call made with the scope guard on: a refused edit is reported to the model */
function settle(
  editor: Editor,
  exec: ToolExecution,
  blockedBefore: number,
  appliedBefore: number,
): ToolExecution {
  const storage = editor.storage.aiScopeGuard
  const blocked = (storage?.blocked ?? 0) > blockedBefore
  if (!blocked || exec.isError) return exec
  if ((storage?.applied ?? 0) === appliedBefore) return refused(SCOPE_EDIT_ERROR)
  return { ...exec, output: `${exec.output}\n${SCOPE_EDIT_PARTIAL}` }
}

/**
 * Run one tool call of a scoped run: tools outside the body are refused, and
 * every edit the call makes is held inside the selected blocks. The guard is
 * on for the call's synchronous part only; a tool that writes after an await
 * turns it on again around that write (withAiScopeEnforced).
 */
export function runScopedTool(
  editor: Editor,
  call: AgentToolCall,
  run: () => ToolExecution | Promise<ToolExecution>,
): ToolExecution | Promise<ToolExecution> {
  if (SCOPE_OFF_TOOLS.has(call.name)) return refused(SCOPE_TOOL_ERROR)
  const storage = editor.storage.aiScopeGuard
  if (!storage?.range) return run()
  const blockedBefore = storage.blocked
  const appliedBefore = storage.applied
  const result = withAiScopeEnforced(editor, run)
  if (result instanceof Promise) {
    return result.then((exec) => settle(editor, exec, blockedBefore, appliedBefore))
  }
  return settle(editor, result, blockedBefore, appliedBefore)
}
