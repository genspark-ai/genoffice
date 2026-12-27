/// Hard cap on journaled cell edits (and recalculated formula cached
/// values) carried inline in one save request. Bulk actions — pasting,
/// sorting, or moving a large range — journal every affected cell, so this
/// must accommodate whole-sheet-scale edit sets. Shared by the zod save
/// schema and the preload's hand-rolled validator (which stays zod-free).
export const MAX_SAVE_EDITS = 1_000_000

/// Hard cap on the row, column and merge operations of one save. Deleting the
/// rows that a filter shows journals one for each block of them, at most every
/// second row of a sheet. The gateway replays such a run in one pass, and any
/// other operation in one of its own.
export const MAX_SAVE_STRUCTURAL_OPS = 524_288

/// Above this, the renderer stages edits through the chunked transfer
/// instead of the inline request: live object graphs cross the context
/// bridge property by property (~38s for a million edits measured on an M-
/// series laptop), while the transfer's JSON-string chunks cross as flat
/// strings in milliseconds.
export const SAVE_EDITS_INLINE_MAX = 10_000

/// Chunked save-edit transfer: the renderer uploads the edits as
/// JSON-serialized slices of SAVE_EDITS_CHUNK_MAX edits (a flat string per
/// IPC message instead of a structured-clone spike), then sends the save
/// request with an editsTransferId instead of an inline edits array. The
/// absolute ceiling is MAX_SAVE_EDITS_TOTAL — roughly "one bulk action over
/// an entire very large sheet"; past that the bottleneck is main-process
/// memory, not transport.
export const SAVE_EDITS_CHUNK_MAX = 100_000
export const MAX_SAVE_EDITS_TOTAL = 10_000_000
/// Byte-scale sanity cap on one serialized chunk (typical 100k-edit chunks
/// serialize to ~10–20MB; styles and rich runs can grow them further).
export const SAVE_EDITS_CHUNK_JSON_MAX = 256_000_000

/// Upper bound on one CSV export's serialized text (shared by the zod schema
/// and the preload validator, like MAX_SAVE_EDITS above).
export const MAX_CSV_EXPORT_CHARS = 64_000_000

/// AI create_document caps (shared by the zod schema and the preload
/// validator). xlsx/csv content carries a worksheet's serialized CSV and is
/// bounded by MAX_CSV_EXPORT_CHARS instead; docx/pdf/md content is
/// AI-authored HTML/Markdown and mirrors the docs/pdf apps' 2M cap.
export const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
export const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

/// One PDF-export header/footer template (shared by the zod schema and the
/// preload validator). `&G` pictures ride along as base64 data URLs — the
/// sidecar skips pictures over 2 MiB, so three slots fit under this cap.
export const MAX_PDF_TEMPLATE_CHARS = 12_000_000
/// Laid-out HTML one print or PDF export request may carry (the IPC schema and the
/// preload validator).
export const MAX_PRINT_HTML_CHARS = 20_000_000
/// Parts one PDF export may be split into (`part.count`): a job too large
/// for one request goes in consecutive parts, each under the html cap.
export const MAX_PDF_EXPORT_PARTS = 10_000

/// VML shape id of a header/footer picture slot: left/center/right ×
/// header/footer, with an EVEN or FIRST suffix for the page variants.
export const HEADER_FOOTER_PICTURE_POSITION = /^[LCR][HF](EVEN|FIRST)?$/

export const IPC_CHANNELS = {
  selectWorkbook: 'workbook:select',
  openEncryptedWorkbook: 'workbook:open-encrypted',
  updateWorkbookPassword: 'workbook:update-password',
  /** Multi-file picker + sidecar sessions for merging into the current workbook */
  selectWorkbooksForMerge: 'workbook:select-for-merge',
  /** Open explicit paths (chat attachments) as merge-source sessions — no dialog */
  openWorkbooksForMerge: 'workbook:open-for-merge',
  readWorkbookRange: 'workbook:read-range',
  filterWorkbookRows: 'workbook:filter-rows',
  readWorkbookFormulas: 'workbook:read-formulas',
  /** Sidecar-side Find over the file's chunk index (streamed workbooks) */
  findWorkbookCells: 'workbook:find-cells',
  /// The sidecar process died; every session id the renderer holds is gone.
  /// A positive crash signal, so recovery never has to infer a crash from a
  /// session guard's error text (the Save swap and closeWorkbook reject ids
  /// with that same text on purpose).
  sidecarCrashed: 'workbook:sidecar-crashed',
  /// Re-open an already-known path through the normal open path (the same
  /// pipeline selectWorkbook runs), for recovering from a sidecar crash.
  reopenWorkbook: 'workbook:reopen',
  /// How far a delimited import (a .csv/.tsv opened as a workbook) is
  importProgress: 'workbook:import-progress',
  /// Stop the delimited import that is running for this tab
  cancelImport: 'workbook:cancel-import',
  readWorkbookRowOutline: 'workbook:read-row-outline',
  recalcWorkbook: 'workbook:recalc',
  listExternalLinks: 'workbook:list-external-links',
  updateExternalLinks: 'workbook:update-external-links',
  readExternalLinkUsage: 'workbook:read-external-link-usage',
  selectExternalLinkSource: 'workbook:select-external-link-source',
  /// Cross-workbook range picking (genoffice#2109): the tab editing a formula
  /// arms a pick, the user clicks a range in another workbook's tab, main
  /// relays the selection back and re-activates the editing tab.
  listWorkbookTabs: 'workbook:list-tabs',
  armWorkbookPick: 'workbook:pick-arm',
  sendWorkbookPickSelection: 'workbook:pick-select',
  cancelWorkbookPick: 'workbook:pick-cancel',
  workbookPickArmed: 'workbook:pick-armed',
  workbookPickSelected: 'workbook:pick-selected',
  workbookPickCancelled: 'workbook:pick-cancelled',
  revealLinkSource: 'shell:reveal-link-source',
  readWorkbookMedia: 'workbook:read-media',
  openEmbeddedObject: 'workbook:open-embedded-object',
  readPivotDefinition: 'workbook:read-pivot-definition',
  /** Slicer/timeline controls the file carries (xl/slicers, xl/timelines) */
  readSlicerState: 'workbook:read-slicer-state',
  /** The cells the reader withheld from the model (xl/gxRedactions.json) */
  readWorkbookRedactions: 'workbook:read-redactions',
  /** Data › Queries & Connections: the workbook's connections, read-only (xl/connections.xml) */
  readWorkbookQueries: 'workbook:read-queries',
  readLocalImage: 'shell:read-local-image',
  closeWorkbook: 'workbook:close',
  saveWorkbook: 'workbook:save',
  /** The workbook's refreshable data connections (web queries for now). */
  listWorkbookConnections: 'workbook:list-connections',
  /** Fetch a web query's table; main resolves the URL from the connection id. */
  refreshWorkbookConnection: 'workbook:refresh-connection',
  /** Chunked upload of a large save's cell edits, consumed by the next save */
  saveEditsBegin: 'workbook:save-edits-begin',
  saveEditsChunk: 'workbook:save-edits-chunk',
  saveEditsAbort: 'workbook:save-edits-abort',
  /** Crash-recovery copy of a dirty workbook, written under userData */
  writeWorkbookRecovery: 'workbook:write-recovery',
  /** Main found a newer recovery copy while opening; renderer shows the styled prompt */
  recoveryPrompt: 'workbook:recovery-prompt',
  recoveryPromptReply: 'workbook:recovery-prompt-reply',
  autoRenameWorkbook: 'workbook:auto-rename',
  workbookRenamed: 'workbook:renamed',
  pendingEditsChanged: 'workbook:pending-edits',
  closeSaveRequest: 'workbook:close-save-request',
  closeSaveResult: 'workbook:close-save-result',
  exportPdf: 'workbook:export-pdf',
  printWorkbook: 'workbook:print',
  listPrinters: 'workbook:list-printers',
  exportCsv: 'workbook:export-csv',
  csvSaveConfirm: 'workbook:csv-save-confirm',
  /** AI create_document: new standalone file in the default folder (no dialog) */
  createDocument: 'workbook:create-document',
  openExternal: 'shell:open-external',
  menuAction: 'menu:action',
  userDisplayName: 'user:display-name',
  aiGetSettings: 'ai:get-settings',
  aiSetSettings: 'ai:set-settings',
  aiSettingsChanged: 'ai:settings-changed',
  aiOpenModelSettings: 'ai:open-model-settings',
  aiChat: 'ai:chat',
  aiStream: 'ai:stream',
  aiStreamCancel: 'ai:stream-cancel',
  aiStreamChunk: 'ai:stream-chunk',
  aiGskStatus: 'ai:gsk-status',
  aiGskLogin: 'ai:gsk-login',
  aiGskLoginLanded: 'ai:gsk-login-landed',
  aiImageSearch: 'ai:image-search',
  aiFetchImage: 'ai:fetch-image',
  // sheets: prefix — slides' ai:generate-image only registers once a slides view exists
  aiGenerateImage: 'sheets:ai-generate-image',
  // MCP visible-grid bridge: shell pushes one command, the renderer that owns
  // the Univer workbook executes it with the built-in AI's executors
  mcpCommand: 'sheets:mcp-command',
  mcpResult: 'sheets:mcp-result',
  mcpReady: 'sheets:mcp-ready',
  // Chat attachments (sheets: prefix — docs already registers global files:* in
  // the shell; avoids collisions)
  captureScreenSources: 'sheets:capture-screen-sources',
  captureScreenSource: 'sheets:capture-screen-source',
  filesPick: 'sheets:files-pick',
  filesAdd: 'sheets:files-add',
  filesAddPastedImage: 'sheets:files-add-pasted-image',
  filesRead: 'sheets:files-read',
  filesReadImage: 'sheets:files-read-image',
  /** Windows clipboard helper: append the copied range's EMF rendering */
  appendCopyEmf: 'sheets:append-copy-emf',
  copyEmfAvailable: 'sheets:copy-emf-available',
} as const
