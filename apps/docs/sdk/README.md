# ForaOffice Docs SDK

Project-level architecture, compatibility, versioning and delivery policy are
maintained in the [ForaOffice repository](https://github.com/lanbingtech/foraoffice).
This guide is the authoritative reference for the package's public interfaces;
the repository introduction distinguishes the inherited desktop and file-level
CLI consumers from this live editor SDK.

This package embeds the Word editor and exposes its live editing runtime. It does
not configure a model or run an Agent. An external caller supplies instructions
and content, invokes tools, and consumes their results.

Source baseline: GenOffice `v0.12.852`, commit
`4b55db9ed1994575a695160ffc6cfd0bfc866211`. `build-info.json` records the source
checkout and whether it contained uncommitted changes. This is a development SDK;
the existence of a package does not declare the complete Docs milestone accepted.

## Build and install

From the repository root:

```sh
npm run build:sdk --workspace @genoffice/docs
```

The generated directory is `apps/docs/out/sdk`. It contains the complete renderer
assets, bundled Node services, TypeScript declarations, examples and Qt widget
sources. Copy that directory to another project, then install it locally:

```sh
npm install ./vendor/docs-sdk
```

The Node services require Node 24 or later. The package includes the Office CLI,
its external dependency closure and PDFium WASM; `npm pack` retains the bundled
dependencies. The standard MCP SDK is a peer dependency for
typed transport integration. A TypeScript Node consumer also needs `@types/node`.
The renderer includes React and its editor dependencies and has no dependency on
the original workspace packages.

## Embed the editor

Import `@foraoffice/docs-sdk/editor.css` and use the exported
`mountDocsEditor(container, { host, language?, signal? })`. Construct the host with
`createExternalDocsHost(kind, services, harness?, resources?)`; `kind` is
`electron`, `qt` or `browser`. `DocsEditorServices` is the typed native/file
service contract. It has no model transport or Agent configuration.

`examples/browser.ts` shows mounting and a direct tool call. Supply the actual
host implementations for file access, dialogs, assets, fonts, clipboard,
printing/export and application settings used by your integration. The service
contract does not grant permission to files by itself. The Node file service
enforces canonical read/write roots, exact dialog-approved files and private
state exclusion.

Await both the mount promise and `editor.ready` before using `editor.runtime` or
`editor.commands`. Call `editor.dispose()` when removing the view. One mounted
host/editor is supported per renderer window.

Successful `editor.documents.open()` and `editor.documents.new()` completion
publishes the replacement body, document metadata and runtime identity together.
The next awaited call can read or edit that document immediately, including its
revision settings; no render delay or UI interaction is required. Existing
document bindings are invalidated by replacement.

A completed save of the active document publishes its new DOCX baseline,
file/host identity metadata and authored stores before its promise resolves. The
next immediate context/media read uses that baseline without a render delay.
Save As with `adopt: false` exports a copy instead and preserves the active
baseline, identity and dirty state. A save that reports pending work is not this
completion guarantee; edits made during a save remain dirty until persisted.

Mounted editors use the native ribbon's normal 10px side insets on macOS,
Windows and Linux, with File immediately before Save. They do not reserve space
for window buttons or turn the ribbon into a window drag region; the embedding
host owns those decorations. This is automatic for every `mountDocsEditor`
host kind and does not require URL parameters or CSS overrides. Standalone
Electron windows retain their platform-specific window-button spacing.

The optional `harness.submit(action)` callback forwards a user action to the
embedding application's external conversation. It is not needed for ordinary
tool execution. The application owns any conversation, model request or task
orchestration.

### Built-in AI operations and instructions

Built-in AI actions include a stable, UI-language-independent `operationId` and
structured `parameters`. The action's `id` remains a unique invocation ID, and
`bindingId` remains the existing document/selection authority. Neither identifier
should be used to infer which built-in operation was clicked.

| `operationId`                               | Parameters                   |
| ------------------------------------------- | ---------------------------- |
| `proofread_document`, `proofread_selection` | `{}`                         |
| `translate_document`, `translate_selection` | `{ targetLanguage: string }` |
| `suggest_synonyms`                          | `{}`                         |
| `resolve_comments`, `summarize_revisions`   | `{}`                         |
| `name_document`                             | `{}`                         |
| `summarize_document`                        | `{}`                         |
| `polish_document`, `polish_selection`       | `{}`                         |
| `format_document`, `create_mind_map`        | `{}`                         |

Translation uses the original language code, for example `fr`, `zh` or `zh-TW`,
not the translated language label. Equivalent Review/context-menu operations use
the same identifier. The Home shortcuts are identified too. Tools/F7 proofreading
retains its whole-document operation. These fields describe existing editor
actions; they do not select a model, provider, settings format or conversation API.

Hosts can optionally implement `harness.resolveInstruction(request, signal)`.
`DocsAiInstructionRequest` supplies the operation descriptor, `defaultInstruction`,
the invocation `id`, `documentId`, `bindingId` and projected `context`. The editor
captures and binds this context before calling the resolver. Public SDK exports
also include `DocsAiOperationId` and the discriminated `DocsAiOperation` type.

```ts
const harness: DocsHarnessAdapter = {
  resolveInstruction(request, signal) {
    signal.throwIfAborted()
    if (request.operationId === 'translate_selection') {
      return `Translate only the selected text into ${request.parameters.targetLanguage}. Preserve its meaning.`
    }
    return null
  },
  async submit(action) {
    // Forward this resolved instruction and its existing binding to the
    // application's conversation or task runner.
    await submitToConversation(action)
  },
}
```

The callback may be synchronous or asynchronous. Missing callbacks and
`null`/`undefined`/blank results preserve the editor default. A nonblank custom
string is preserved verbatim. Errors, including cancellation, refuse submission;
they do not silently fall back. External AI naming retains its previous empty
default instruction and `kind: 'name_document'`; the resolver can supply its task
text. Other existing kinds retain their meanings.

User-entered instructions and generic conversation focus do not carry an
`operationId` or `parameters` and never enter this resolver. Do not infer operations
by matching localized instruction text, even when a user types a default prompt.
Editable suggestion text in the selection popover is also a free instruction.

The request and its parameters are snapshots. A successful submission contains
the resolved instruction snapshot; later configuration changes do not rewrite it.
Cursor movement during resolution preserves the original selection. Document
content edits while resolving cancel the stale action. Document replacement,
closure, scope revocation and disposal cancel pending resolution; authored-state
and Harness identity are rechecked before submission. Hosts can cancel a pending
request with `editor.commands.releaseScope(request.bindingId)` and should observe
the standard `AbortSignal` when awaiting their own configuration or UI work. Even
an uncooperative resolver's late result cannot cause submission after cancellation.
`DocsRuntimeScope.signal` exposes the lifetime of captured document authority.

Template storage and settings UI belong to the embedding application. There is no
editor settings service or host-specific template schema associated with this hook.

The selection's Ask AI entry always opens the editor's instruction popover,
including when an external Harness is installed. Confirming with Send now or
Enter calls the existing `harness.submit(action)` with `kind: 'edit'`, the user's
`instruction`, `documentId`, `bindingId` and projected `context`. The binding
captures the document generation and selection at submission; later cursor
movement does not retarget it. The editor owns the input, selection highlight
and cancel/focus behavior; the host owns execution. Closing, Escape and outside
clicks cancel without submitting or queuing an external task. Replacing the
document closes an unfinished instruction. Native Agent mode retains its local
edit queue. No host-specific callback or configuration is required.

## Invoke the live document

Direct consumers use `editor.runtime.connect({ id })`, call `context()`, then
`execute({ id, name, input })` or `save({ path, overwrite })`. Close the caller
when its operation/session ends. Use a separate caller identity per independent
conversation. For a captured selection, use `runtime.capture()` and connect
through that scope. A scope stays bound to the captured document generation and
maps its selection across edits; it does not follow whichever document is later
opened in the same window.

Discover tools with the standard MCP `tools/list` request, then invoke them
through `tools/call`. The list reflects current document and resource
authority. Re-list after receiving `notifications/tools/list_changed`, or when
connecting under a new grant. Calls recheck authority even when a client
already knows a tool name.

The `apply_ops` definition includes per-operation fields, target selectors
and usage. Set `dryRun: true` to validate a batch against the current document
without changing its contents, revision or undo history. Use `query_document`
for fresh revision-bound targets and their editing restrictions.

`get_document_context` returns readable document context in `output` and includes
`editable` and, when available and authorized, `resourceContext` alongside
it. The latter includes indexes for granted attachments and knowledge files.
The `editable` value reflects the caller's grant as well as the document
state. A reference or review grant cannot use draft controls. A caller that
started a draft under a write grant may still stop or discard its own draft
if the editor becomes read-only.

Both `get_document_context` and `read_document` return `selection` in the MCP
result. It contains `kind` (`caret`, `range`, or `cells`), `from` and `to` in ProseMirror
document positions, zero-based `startBlockIndex` and `endBlockIndex`, and the
projected `text`. A caret has equal endpoints and empty text. When text exceeds
the response limit the result includes `textTruncated: true`.

For `kind: 'cells'`, `cells` lists the selected physical cells in row-major
order. Each entry has zero-based `row` and `col` coordinates for the cell's
top-left corner, its `rowSpan` and `colSpan`, and projected `text`. A merged
cell appears once. The selection's `text` joins the cells' text with newlines,
and `from` and `to` bound the selected cells in document order. Use `cells` to
identify the selected grid region. A cell's text can include `textTruncated`.

For an Ask AI action, `actionSelection` contains its captured editing target,
and the text context describes that target. `selection` still reports the
current editor selection. For a live document connection, either full-context
read also sets the caller's target for subsequent selection-relative edits.

When upgrading from an SDK that exposed `get_editor_capabilities`, switch
discovery to `tools/list` and remove calls to the former tool.

Operation results contain `documentId`, `revision`, `output`, `committed` and
optional `errorCode`/`pending`. `committed: null` means the host could not establish
an independent file operation's outcome. Cancellation does not imply that a file
write was rolled back. An outstanding draft must be finalized, retained or
discarded before saving. A stale target is refused; obtain fresh context and
reassess the intended operation before submitting a new call.

An unknown or released action binding returns `errorCode: 'stale_target'` and
`committed: false`, with `documentId: ''` and `revision: 0` because no authorized
document metadata remains. These values identify neither the old nor the active
document; the host must grant a new binding before that conversation can continue.

Freshness checks distinguish the body, revision decisions and document-side
state (comments, notes, headers/footers, sections, styles and other authored
stores). `revision` can advance for either body or document-side changes. A
successful `read_blocks` refreshes only the body baseline. If the error says
document-side state is stale, call `read_document` or `get_document_context` on
the same caller/binding before reassessing and retrying; repeating a partial
read is insufficient. Revision decisions can refresh with `read_revisions` or
either full-context read. Full reads retain the existing authorization and
captured selection; they do not retarget the operation.

### Restricted HTML editing and structure preservation

An explicit `<p></p>` creates an empty paragraph and survives a read/write
round trip. `<p><br></p>` contains a real line break instead; it is not an
equivalent representation of an empty paragraph. Empty wrapper `<div>` elements
are ignored. The HTML input schemas of the editing and draft tools include the
applicable rules.

`read_blocks` returns a projection for editing, not a complete DOCX serialization.
Elements carrying the reserved `data-doc-readonly` attribute describe objects
that cannot be reconstructed from that HTML, such as protected block images,
independent section-break blocks, unsupported formulas and Word field results:

```html
<p data-doc-readonly="protected">
  [Protected content: Image, read-only representation; exclude from HTML replacement]
</p>
<span data-doc-readonly="field">2020-01-01</span>
```

They are read-only metadata, not preservation references. Content insertion,
range/selection replacement and HTML-based document creation reject such input
before editing or invoking the host. Old diagnostic descriptions are also
refused when echoed over a protected target. Ordinary authored text discussing
that old wording remains valid; literal HTML examples must escape their markup.
Markdown document creation remains plain Markdown, not an HTML write.

For ordinary inline images, public runtime reads return
`<img src="media:D:R:B.I">`, bound to document `D` and revision `R`. Copy the
exact current tag to preserve that image, including in table cells. Every
explicit `<img>` is validated before insertion, block replacement or selection
replacement. Missing, malformed, unsupported, wrong-document and expired
references reject the whole write; `imageReferenceErrors` identifies the
reference and reason in the operation result and standard MCP structured data.
Refreshing context does not make an old reference current. Bare `doc:B.I`
coordinates lack identity and are refused by public runtime writes; callers
must migrate to the bound tags returned by `read_blocks`. They remain an
internal coordinate projection, not an external preservation contract.
HTTP/data sources are not accepted by these HTML writers; insert new pictures
through `insert_picture`. Table and row formatting templates do not
implicitly retain images or copy them into newly inserted rows. An explicit
image in a formerly merged-away cell dissolves that merge to keep the content.
Omitting the reference removes the image, as reported by the tool. Protected
block images, OLE/formula objects and their previews are readable media but
have no generic HTML preservation reference; a write cannot convert their
preview into a claimed preserved object. Word fields likewise have no such reference. Keep
them outside replacement ranges. Use `apply_ops/findReplace` on a known text
range, or `replace_selection` for text within a single paragraph/cell, when
surrounding objects and boundaries must remain intact.

`replace_blocks` deliberately replaces the addressed blocks. It inherits
compatible paragraph/text formatting by block role and can preserve an ordinary
paragraph's section properties through its original anchor; it does not promise
that a larger rewrite preserves every section boundary, field instruction,
bookmark or object. Successful replacements describe protected blocks and fields
in the affected range and distinguish tracked deletion from immediate replacement.
Explicit structure deletion remains available. To preserve a complex template,
edit its text in place or split the operation into ranges that exclude read-only
structures rather than echoing the complete projected HTML.

## Hosted documents, inspection and view annotations

The optional `host.documents: DocsDocumentHost` owns managed document identity
and storage. An identity is an opaque `id` and display `name`; `data` contains
complete DOCX bytes and can be omitted for a new blank document. A local path
is not required. Configure `initialDocument`, `newDocument`, `openDocument`,
`recentDocuments`, `saveDocument` and, when supported, `createDocument`.
Unsupported or disabled operations never fall back to local storage.

`saveDocument` receives the current identity, serialized bytes, `kind`
(`save`/`saveAs`) and `auto`. Return the normal `ok`, `committed`, `pending`
outcome. A successful save requires `committed: true` and `pending: false`.
Return a replacement `document` identity when adopting a new object. For Save As,
Save As requires an explicit boolean `adopt`; `true` also requires the adopted
`document` identity. `adopt: false` exports a copy while preserving the active object and dirty state.
The editor retains its existing save queue and handling of edits during saves.
`capabilities` can disable new/open/save/saveAs/export/create at their execution
boundary. Managed automatic saving initially defaults to off. `autoSave.enabled`
sets the initial editor-session switch; users can turn it on or off in the native
toolbar. Set `autoSave.allowToggle: false` to explicitly lock the switch to the
host's `enabled` value. Existing hosts that used `enabled: false` as an enforced
ban should also set `allowToggle: false`. `intervalMs` and `onBlur` retain their
existing timing behavior (30 seconds and on blur by default).

The displayed switch, timer/blur saves and close checks use the same effective
state. Automatic saving is off and the switch is disabled if the hosted document
is read-only, saving is forbidden by `capabilities.save`, or no `saveDocument`
handler exists. Turning the switch off stops future automatic saves; it does not
cancel a save already sent to the host. Manual saves retain their own policy.
Managed user choices last for the mounted editor, survive document changes, and
reset to the host's initial configuration on remount. They neither mutate host
configuration nor overwrite standalone/browser-local AutoSave preferences.

Hosted `readOnly`
restricts editing and saving while permitting inspection and view annotations.
The host owns managed recovery; the local recovery timer does not persist a
managed object behind its back. Independent file CLI tools retain their file
authorization and are not an alternate path for saving the current hosted object.

`editor.documents` exposes `new()`, `open(id?)`, `save(saveAs?)` and `state()`.
A managed mount with no initial document can become ready without creating an
object; the host or user can then choose New/Open. The editing runtime requires
an active document before document tool calls.

`editor.inspection.find(query, options?)` uses the UI's literal, wildcard and
regular-expression engine and returns ordered matches with document/revision
references. `locate(match, { focus?: boolean })` selects and scrolls to one
occurrence, including in read-only documents, without forcing keyboard focus.
`replace(result, replacement, index?)` uses the native replacement expression
rules and returns the replacement count; omitted index replaces the original
match set in one transaction. Edits or document replacement invalidate old
results. Host business values must be escaped according to the native
replacement syntax; the SDK does not introduce field-filling semantics.
Search scope and supported patterns are identical to the existing UI.

`editor.annotations` supplies document-local `setRules(source, rules)`,
`setRanges(source, ranges)`, `registerChecker(source, checker)`, `remove(source)`,
`refresh()`, `diagnostics()`, `errors()` and `onChange(listener)`.
`snapshot()` adds a versioned read of source coverage/status and findings. A
source is `pending`, `complete`, `stale`, or `failed`; completion of an async
checker advances the diagnostic snapshot version without editing the document.
Annotations and checker results may carry an optional host-defined `code`;
match-rule findings use the rule ID. Manually supplied findings retain their
original checked revision when decorations map through edits. Mapping or
refreshing decorations does not certify the old finding against new content.
Explicit ranges carry the inspection snapshot's document/revision reference.
Ranges map through edits; rule-based results recompute. Rules accept a regular
expression, optional message/severity, and background/color/underline styles.
An optional capture and allowed-values catalog can identify unknown values.
An editor-local checker receives a snapshot with text, character-to-document
positions and blocks plus an AbortSignal, and returns range annotations.
It can parse malformed, nested or cross-paragraph constructs; no business grammar
is built in. Stale asynchronous results are discarded and checker errors remain
observable through `errors()`/`onChange`. Diagnostics are advisory and cannot
prevent ordinary save/export. Decorations remain independent of diagnostics.

Configure reusable host-provided checkers in `host.checkers`; they are installed
anew for each document. Ad-hoc registrations are cleared when the document is
replaced. View annotations work in read-only documents and do not enter document
JSON, DOCX, ordinary copying, print or export; they do not dirty the document or
add history entries. Register/change/remove annotations through the SDK rather
than inserting marks, placeholder nodes or DOM content into the document.

`insert_image` and `insert_picture` accept either the existing `url` or
`source: { path }` / `source: { asset }`. Hosts implement the optional
`services.readImageSource` for asset references. The default Node service handles
local paths under canonical read roots or explicit file grants, using manual
insertion's image validation and embedding behavior. Node consumers can reuse
`readAuthorizedImage(access, path)`. The model does not carry the image bytes.

Qt hosts call `setServiceHandler(name, handler)` to override a service and
`setServiceEnabled(name, enabled)` to enforce availability. An empty handler
restores the default. Complete on the GUI thread with a `result` or `error`
JSON-RPC member; cancellation is an ordinary result and never requests fallback.
For managed storage, set `DocsQtOptions.documentHost` to a configuration with
`enabled: true`, optional `capabilities` and `autoSave`, then register the lifecycle
service handlers above. Binary `data` is transported as `{ base64 }`.
Set `documentCheckers` to source names and provide a `checkDocument` service
handler taking `[source, snapshot]` and returning range annotations. The host
can implement a complete parser without passing JavaScript functions across Qt.

`callSdk(operation, arguments, completion)` calls the same public browser methods.
Operations are `snapshot`, `find`, `locate`, `replace`, `documents.new/open/save/state`
and `annotations.setRules/setRanges/remove/diagnostics/errors/refresh`.
Native calls use JSON-RPC result/error replies and have a 30-second reply timeout.
Trusted Qt hosts can `grantFile(path, read, write, completion)` and `revokeFile`;
those permission-changing calls are not renderer/Agent services.

## Native ribbon contributions

`editor.ui.ribbon` exposes the editor's own ribbon to every embedding host.
It accepts declarative data and emits action IDs; it does not contain host
business operations, execute scripts, or require an Agent/model service.

- `tabs` appends new tabs, each containing labeled groups and controls.
- `groups` appends groups to a native tab identified by `tabId`.
- `quickAccess` appends controls after the native quick-access buttons.
- `assistantButton` customizes the native assistant entry in Home using optional
  `label`, `icon` and `visible` fields. Omitted fields retain the native defaults;
  `visible: false` hides only this entry, leaving the other AI tools available.
  The label also names its ribbon group. The icon uses the same raster data URL
  validation as contributed controls and the native assistant's 26px canvas.
  Clicking retains the existing assistant/Harness callback; it does not emit a
  contributed ribbon action or change the Agent implementation.

```ts
editor.ui.ribbon.set({
  documentToken: editor.documents.state()?.documentToken ?? null,
  assistantButton: { label: 'Workspace assistant', icon: assistantIconDataUrl, visible: true },
  // Include the rest of the current tabs/groups/quickAccess snapshot, if any.
})
```

This follows the same document-session lifecycle as other ribbon configuration:
`set` replaces the complete snapshot, `reset` restores defaults, and opening or
replacing a document clears the configuration. Reapply it with the new document
token. Qt hosts pass the same JSON through `callSdk("ui.ribbon.set", ...)`.

All three locations support `type: 'button'` with an `actionId`, and
`type: 'menu'` with menu `items`. Menu nodes use `action`, `group` or `submenu`;
actions have an `actionId`, while groups/submenus contain `items`. Every node
has a unique `id`, a plain-text `label`, and optional `visible`/`enabled`
booleans. Controls also accept `tooltip` and an optional PNG/JPEG/GIF/WebP
base64 data URL `icon` (up to 131072 characters). Remote URLs, SVG/HTML, custom
CSS, executable callbacks in configuration, and unknown properties are rejected.
Icons follow the target tab's native size: 22px in Home (matching Convert/Styles),
28px in other built-in and custom tabs, and 16px in the quick-access area.
Captions, spacing, density and dropdown chevrons use
the same native styles and glyphs. Omitting an icon uses a native generic glyph;
quick-access controls retain their accessible label and tooltip. Host labels are supplied in the
desired language; they are not added to the editor's translation dictionaries.

Ordinary extension buttons can also supply `pressed?: boolean`. Omit it for a
normal action button; `false` and `true` render a toggle button in its released
and pressed states, with native selected styling and `aria-pressed`. This works
in custom tabs, appended native-tab groups and quick access, including compact
and light/dark modes. The host owns the state: after opening a panel, submit the
complete configuration with `pressed: true`; after closing it from any entry
point, submit `pressed: false` with the same control ID and current document
token. Clicking only emits the existing action; it does not change `pressed`
automatically. A failed/pending host action therefore does not falsely select
the button. Keep its label stable between states. Menu buttons retain their
existing `aria-expanded` behavior and do not accept `pressed`.

```ts
{ type: 'button', id: 'tools-panel', label: 'Tools panel',
  actionId: 'extension.toggle-panel', pressed: panelOpen }
```

```ts
const stopActions = editor.ui.ribbon.onAction((event) => {
  // Dispatch against event.document/event.documentToken, not a later active file.
  application.handleAction(event)
})
const stopState = editor.documents.subscribe((state) => {
  editor.ui.ribbon.set({
    documentToken: state?.documentToken ?? null,
    tabs: [
      {
        id: 'extension.tools',
        label: 'Tools',
        groups: [
          {
            id: 'tools',
            label: 'Tools',
            items: [
              { type: 'button', id: 'inspect', label: 'Inspect', actionId: 'extension.inspect' },
            ],
          },
        ],
      },
    ],
    groups: [
      {
        tabId: 'view',
        id: 'view-tools',
        label: 'Tools',
        items: [
          {
            type: 'menu',
            id: 'actions',
            label: 'Actions',
            items: [
              { type: 'action', id: 'refresh', label: 'Refresh', actionId: 'extension.refresh' },
            ],
          },
        ],
      },
    ],
    quickAccess: [
      { type: 'button', id: 'quick-inspect', label: 'Inspect', actionId: 'extension.inspect' },
    ],
  })
})
// On teardown: stopState(); stopActions(); editor.dispose().
```

The exported `DOCS_RIBBON_BUILTIN_TABS` lists stable, language-independent native
tab IDs: `home`, `insert`, `draw`, `design`, `layout`, `references`, `mailings`,
`review`, `view`, `tableDesign`, `tableLayout`, `pictureFormat`, `shapeFormat`
and `headerFooter`. Contextual tabs retain their native visibility conditions.
`file` is a menu, not a contribution target; use `ui.fileMenu` for it. Custom
tabs cannot use reserved native IDs. Native controls and their ordering remain
intact. Invisible or empty custom tabs/groups/menus are omitted. Removing,
hiding or disabling the selected custom tab returns to Home. Controls inherit
disabled ancestors. Buttons use native theme, density, tooltip and focus styles;
menus share native keyboard navigation, nested-menu behavior and dismissal.

`set(configuration)` atomically replaces only the extension snapshot;
`reset()` removes all ribbon contributions. Both preserve document content,
history, dirty state, save behavior and native shortcuts. Each snapshot has at
most 512 nodes and eight levels of nesting; IDs/action IDs are 1–128 characters
and labels 1–256. Updates use the same document-session token rules as the file
menu: switching/reopening documents clears contributions and rejects stale
updates/actions. Use `null` with no active document. Action subscriptions survive
document replacement and return an unsubscribe function; disposal releases them.

Actions supply `{ itemId, actionId, location, tabId, groupId, documentToken,
document }`, where `location` is `tab` or `quickAccess`; quick-access actions have
null tab/group IDs. They report document identity/state, not a captured text
selection. Browser actions that need the current selection can synchronously
capture `editor.runtime.capture()` and use that scope for subsequent operations.
Host operations and SDK document commands keep their existing authorization and
read-only policies; showing a button does not grant editing permission.

Qt uses `callSdk("ui.ribbon.set", configuration, completion)` and
`callSdk("ui.ribbon.reset", {}, completion)` with the same JSON shape. Subscribe
to `ribbonActionTriggered(actionId, context)` for actions and
`documentStateChanged(state)` to refresh contributions. This uses the existing
QWebChannel JSON-RPC path; no injected JavaScript or native menu bar is needed.

This SDK currently embeds Docs. Other ForaOffice editors do not yet expose this
contract; their engine-specific objects are not part of the public interface.

## Host file menu

`editor.ui.fileMenu.set({ documentToken, items })` atomically replaces the internal
File menu. Its button stays immediately before the toolbar Save button, including
embedded macOS editors. `reset()` restores the default menu. An empty `items`
array intentionally leaves the menu empty. No editor remount or DOM/CSS injection
is involved. Menu changes do not modify content, history, dirty state, automatic
saving or keyboard shortcuts.

The File button and menu items share themed keyboard focus indicators. Pointer
activation keeps normal mouse styling, including after a native dialog returns.
Keyboard navigation and focus return follow the
[WAI-ARIA menu-button pattern](https://www.w3.org/WAI/ARIA/apg/patterns/menu-button/).
These interactions are owned by the SDK and require no host CSS overrides.

Obtain the token from `editor.documents.state()?.documentToken ?? null`.
`editor.documents.subscribe(listener)` immediately reports current state and
subsequently reports changes to identity, name, path, dirty or read-only state.
It returns an unsubscribe function. A token identifies an editor document session,
not a storage ID or content revision: reopening the same object or adopting a
different object invalidates the old token and clears its menu. Ordinary edits,
renaming within an identity and Save As with `adopt: false` retain the token.
Use `null` when there is no document. Stale menu updates are rejected; re-evaluate
the menu for the current session rather than blindly retrying old updates.

```ts
const stopActions = editor.ui.fileMenu.onAction((event) => {
  // Host business code dispatches event.actionId against the captured
  // event.document and event.documentToken, not whichever document is now open.
  host.handleAction(event)
})
const stopState = editor.documents.subscribe((state) => {
  editor.ui.fileMenu.set({
    documentToken: state?.documentToken ?? null,
    items: [
      {
        type: 'group',
        id: 'storage',
        items: [
          { type: 'command', id: 'new', command: 'new' },
          { type: 'command', id: 'open', command: 'open' },
          { type: 'command', id: 'save', command: 'save' },
          { type: 'command', id: 'save-as', command: 'saveAs' },
        ],
      },
      {
        type: 'action',
        id: 'publish',
        actionId: 'host.publish',
        label: 'Publish…',
        enabled: !!state && !state.readOnly,
      },
    ],
  })
})
// On host integration teardown: stopState(); stopActions(); editor.dispose().
```

Each node has a unique `id` (across the whole tree), optional `visible` and
`enabled` booleans (both default true), and the following type-specific fields:

| type      | Fields                      | Behavior                                                                    |
| --------- | --------------------------- | --------------------------------------------------------------------------- |
| `command` | `command`, optional `label` | Executes an existing editor command; omitted label uses editor translations |
| `action`  | `actionId`, `label`         | Emits a host action; never executes an editor command as a fallback         |
| `group`   | `items`, optional `label`   | Groups entries; empty/hidden groups are omitted                             |
| `submenu` | `items`, `label`            | Opens a nested menu; empty/hidden submenus are omitted                      |

Commands are `new`, `open`, `save`, `saveAs`, `previewPdf`, `exportPdf`,
`exportHtml`, `exportMarkdown` and `exportImages`. New/open retain the existing replacement
confirmation and document-host callbacks. Save/Save As use the existing queue,
serialization and hosted `saveDocument`; exports use the existing output services.
Command policies are rechecked on activation, so `enabled: true` cannot grant
permission. Hiding/disabling a menu item is presentation, not a replacement for
document capability or service policy. Built-ins do not emit host actions.

Use custom actions for rename, publish, version history and application-owned
close. The menu contract does not add those business operations to the editor.
Changing a menu item's label does not rename the document. In Qt, call the
widget's existing `close()` to retain its unsaved-change check. Async host work
must keep its captured target; clearing a menu cannot undo a business operation
already started by the host.

Updates use complete snapshots with stable IDs; change `label`, `visible` or
`enabled` and submit again with the current token. Hidden/disabled ancestors also
prevent activation of descendants. Labels are plain text; executable content,
unknown commands and ambiguous nodes are rejected. Trees support at most 256
nodes and eight levels; IDs/action IDs are 1–128 characters and labels 1–256.
`onAction` returns an unsubscribe function and supplies
`{ itemId, actionId, documentToken, document }`. This instance-level dispatcher
survives document changes, while document-specific trees and tokens do not.
Editor disposal clears state and all action/state subscriptions; retained handles
reject further calls.

Qt uses the same operations through `callSdk("ui.fileMenu.set", config, done)`
and `callSdk("ui.fileMenu.reset", {}, done)`. Connect `menuActionTriggered` for
custom actions and `documentStateChanged` for state updates (JSON null with no
document); the first state notification follows `ready`. Slots and completions
run on the GUI thread. The existing QWebChannel JSON-RPC transport is reused.

`hosts/qt/examples/file-menu.cpp` is a complete, compilable integration example
covering new/open/save/save-as/rename/publish/history/export/close. Its business
actions log their captured target for the embedding application to implement.
Build with `-DFORAOFFICE_DOCS_QT_BUILD_EXAMPLES=ON`, then run
`docs-qt-file-menu-example --package <sdk> --workspace <documents> --state <private-state>`.
No native menu bar is required. Browser controller/view/bridge tests and the
real native `docs-qt-public-sdk` test cover the contract and service reuse.

The menu button and submenus follow the
[WAI-ARIA menu-button](https://www.w3.org/WAI/ARIA/apg/patterns/menu-button/) and
[menu keyboard](https://www.w3.org/WAI/ARIA/apg/patterns/menubar/) patterns.

## Host document output

Set `host.output` on the `DocsHostAdapter` passed to `mountDocsEditor` to own
conversion and export from the SDK File menu and ribbon. The TypeScript
`DocsOutputHost` and its request, progress and result types are exported by the
editor package.

- `select({ format, name })` prompts for a file or, for `images`, a directory.
  Return an opaque destination token or `null` when the user cancels.
- `run(request, report, signal)` receives a complete DOCX snapshot of the
  captured revision, its review display mode, and the destination token. Run
  rendering and file operations outside the editor renderer. Treat the token
  as a job-scoped authorization from your picker or storage service.
- Report `prepare`, `render` and `write` progress. Supply `completed` and
  `total` when work is countable. Respect the abort signal and resolve
  `{ ok: true, path }` only after the output is available. Image export can
  also return `pages`. Return `{ ok: false, error }` if the job fails.
- PDF preview skips `select`. The request has `format: 'pdf'` and no
  `target`. Return `{ ok: true, preview }` with PDF bytes to display the PDF
  within the document editor as a continuously scrollable preview. Its toolbar
  exports through the host's normal PDF destination picker and output job.
  A host that presents the preview in its own UI can return
  `{ ok: true, previewPresented: true }`.

ForaOffice desktop and `DocsQtEditor` provide default implementations. Qt
embedders can override `selectDocumentOutput` and `runDocumentOutput` with
`setServiceHandler`, returning the same JSON shapes, with byte arrays encoded
as `{ base64 }`. Publish progress with
`reportDocumentOutputProgress(jobId, progress)` and handle
`cancelDocumentOutput` for your own jobs. Existing host integrations can keep
their low-level export services while adopting the output interface per format
through `supports`.

## Standard MCP

The Node entry `@foraoffice/docs-sdk/mcp` uses standard MCP over stdio. The owning
host first authorizes and binds a document/action, then supplies these variables
to the child process:

```text
FORAOFFICE_DOCS_ENDPOINT=<host bridge URL>
FORAOFFICE_DOCS_TOKEN=<host-owned document grant>
```

The host creates that grant using `createDocsHostBridge` from
`@foraoffice/docs-sdk/services`, with a binding registered through
`editor.commands.bindScope(bindingId, scope)` and a command endpoint transported
over its own native IPC. Close the grant when its authority ends; do not place
its token in document text or tool results. Public Agent traffic uses standard
MCP; the bridge is local host IPC, not an alternative Agent protocol.

`examples/mcp-client.mjs` lists tools and reads the bound live document without a
model. `createDocsMcpServer({ endpoint, bindingId?, version, readOnly? })` is also
available for hosts that own a standard MCP transport directly. `readOnly: true`
registers only `read_document` and the shared nonmutating tools: attachment and
knowledge reads/search, document media/context/blocks, revisions/comments/notes,
styles, capabilities, mind-map validation and draft inspection. Editing, saving,
history changes, draft changes and `run_cli` are not registered and cannot be
called through that server. This restriction is enforced by registration, not
the advisory MCP `readOnlyHint` annotation. It does not change the underlying
document's editing policy for other authorized callers.

### Host-controlled HTTP MCP in Qt

After `DocsQtEditor::ready`, call `startMcp(completion)` to authorize the current
document and start a loopback HTTP MCP endpoint. No action handler, AI-button
interaction, model or conversation is required. A ready managed mount without
an active document reports an error; create/open a document first.

```cpp
editor.startMcp([](const QJsonObject& reply) {
    if (reply.contains("error")) return; // Handle the normal JSON-RPC error.
    const auto result = reply.value("result").toObject();
    const auto connection = result.value("connection").toObject();
    const auto readOnlyConnection = result.value("readOnlyConnection").toObject();
    // Give each connection only to the intended client through trusted host IPC.
});
```

The JSON-RPC result contains
`{ status: "running", connection, readOnlyConnection }`. Both connections contain
`url`, `transport: "streamable-http"`, `headers` (including a Bearer credential),
the same opaque runtime `documentId`, and `protocolVersions`. They are separate
loopback services with independent credentials and MCP sessions; a reviewer
receives only `readOnlyConnection`, never the editing connection's credentials.
Configure a standard client with the selected URL and headers. Never publish
either credential in document text, prompts, tool results or logs.
`mcpState(completion)` returns both running connections or
`{ status: "stopped" | "failed" }`.
`mcpStateChanged(state)` reports status and optional document identity without
credentials. All native methods/completions use the GUI thread.

The two services share one captured document binding, but each MCP session has
its own caller and read baseline. Reads by a reviewer do not refresh the editing
caller's baseline. The read-only service enforces the tool restriction described
above even when the live document is editable. Authorized resource helpers use
the host's current resource selections and read permissions.

`stopMcp(completion)` closes both services and revokes their shared binding
without closing the editor, and is safe to repeat. Repeated start for the same
active document reuses both grants. Document
replacement, close checks, view disposal and backend/renderer failure revoke
access; a replacement document requires an explicit new start. A canceled close
check may already have revoked access. A connection binds when enabled, even
if its first client connects later; it never follows a newly opened document.
Unsaved edits remain live, and existing read-only, draft, save, hosted storage
and file-permission rules apply. Stopping does not roll back committed work.

The service binds `127.0.0.1` on an allocated port and uses the installed MCP SDK
1.32.1 transport for revisions `2025-03-26`, `2025-06-18` and `2025-11-25`.
Protocol sessions use the SDK's standard initialization and session headers;
each session has independent document caller state. Terminating one session
does not revoke the host grant. This is not a claim of support for the changed
`2026-07-28` transport, legacy SSE endpoints, or remote network publication.

`examples/mcp-http-client.mjs` accepts either connection object on stdin, discovers
its permitted tools and reads the live document using the standard client. It prints no
credentials and needs no model. The host supplies any external client's own
configuration format and conversation lifecycle.

Node hosts can reuse `createDocsHttpMcpServer({ version, endpoint, bindingId,
documentId, releaseScope, readOnly? })` from `@foraoffice/docs-sdk/services`. Use
`runtime.capture({ selection: 'live' })` for a document connection and bind that
scope before creating the service. Release/close the service on document
replacement and host disposal. `service.connection` has the same connection
shape; `service.close()` is idempotent. The existing `/docs` command bridge is
private host IPC and is never the HTTP MCP URL.

Each HTTP service normally releases its binding through `releaseScope` when
closed. When multiple services share a binding, the trusted host coordinates its
single release and closes all services together; closing a session or a secondary
read-only service must not accidentally release another service's authority.

## Resource helpers

`createDocsResourceTools({ attachments?, knowledge?, runCli? })` composes the
shared attachment/knowledge/Office CLI executors over host-owned services. Pass
a stable provider through `createExternalDocsHost`'s fourth argument. Replacing
or withdrawing that provider revokes pending reads. Its current source lists
may change without replacing it; removed sources cannot publish late data.

These four tool contracts remain discoverable when absent, and invocation then
reports unavailable. Their implementation is optional for a particular host:
the SDK does not create a corpus, attach files or install a CLI implicitly. A
provided `runCli` must run the bundled, bounded Office CLI with file grants and
open-file protection. It is not a shell executor. Provider/model CLI commands
are refused by the editor boundary.

`createDocsResourceServices` provides the portable file-backed implementation.
Configure read/write roots and private storage, then set the approved attachment
and knowledge selections. Selection does not grant access to arbitrary files.
The CLI accepts bounded argument arrays, enforces the same file policy and
refuses in-place changes to the host's open document. Cancellation waits for the
child process to close and preserves uncertain file effects.

Qt hosts replace the current source selections with
`configureResources(attachments, knowledge, completion)`, using the existing
trusted `resources.configure` backend operation. Each list accepts up to 200
paths and the successful result lists `attachments`, `knowledge` and
`cliAvailable`; resource-change notifications update the renderer. Every path
must already be readable under the configured roots or an exact host read grant.
For an approved file outside the roots, complete
`grantFile(path, true, false, completion)` before selecting it. Selection never
grants write access or exposes this configuration operation to MCP callers.

Pass empty lists to clear the selections. Removing a source prevents its pending
read from publishing late data; use `revokeFile` as well when an exact temporary
file grant ends. Source selections and file permissions are host-owned state:
stopping MCP removes access through its connections but does not itself clear the
host's resource configuration. Clear/revoke resources when their application
scope ends, including document changes where the old sources no longer apply.

### Harness workflows

- Run web or image search in the Harness. Pass verified text to the editing
  tools, or pass a direct image URL to `insert_image`.
- Generate images in the Harness. Supply a host-authorized image input to
  `insert_picture` for a floating image, or use `insert_image` with a direct URL.
- Use `read_document_media` for an authorized image in the document. Pass the
  returned MCP image content to the Harness for analysis. The Harness handles
  image, audio and video inputs supplied directly by the user.
- Plan and generate long-form content in the Harness. Read the current
  document before calling `start_document_draft`. Send cumulative restricted
  HTML with increasing sequence numbers to `update_document_draft` and query
  progress with `inspect_document_draft`. To interrupt generation, call
  `stop_document_draft`, then use `finish_document_draft` to retain the last
  validated content or discard it. For a completed draft, finalize explicitly.

## Node file processing

`createDocsFileSession`, `createDocsFileServices` and `createDocsAssetServer` are
independent of Electron. `examples/files.mjs` demonstrates byte-preserving Word
open/save in an authorized directory. A file-level operation does not see a
view's unsaved changes; use the live runtime to edit an open document.

`createDocsExportServices` shares PDF merging/internal links, HTML and Markdown
media export, image export and owned temporary files across hosts. Inject only
native dialogs and live-view PDF bytes. `createDocsMailMergeServices` shares
CSV/XLSX recipient parsing and merged-file persistence; the editor builds the
merged Word content. Both enforce exact dialog approvals and private-state
exclusion. Their typed options are exported from `services`.

## Qt integration

`hosts/qt` contains the reusable `ForaOfficeDocsQt` CMake target, widget header and
sample executable. It requires Qt 6.8 or later with Widgets, WebEngineWidgets,
WebChannel, Network and PrintSupport. On Windows use the matching MSVC toolchain:

```text
hosts\qt\build-windows.cmd BUILD_DIRECTORY QT_MSVC_PREFIX
```

Run the resulting `docs-qt-host` with `--package` pointing to this SDK directory,
`--node` to a Node executable, `--workspace` to the authorized documents folder
and `--state` to private host storage. Repeat `--attachment FILE` and
`--knowledge FILE` to select resources under the authorized workspace. The sample
supports opening/manual editing, shared runtime tool calls, Word persistence,
native file dialogs, clipboard, image assets, file-backed resources, the bounded
CLI, new-file creation and owned-backend lifecycle. It requires the normal Qt runtime
deployment produced by `windeployqt` or supplied by the embedding application.

`DocsQtEditor` is a reusable QWidget. Its native host owns the Node child process,
resource scheme and dialogs. `setCreateWordHandler` supplies a new-view factory;
the sample wires it and acknowledges the actual first Word save. The optional
`setOpenFileHandler` opens other generated formats in the embedding application's
viewer. Without it those files are created successfully with `opened: false`.
`setActionHandler` forwards editor-originated actions and scoped grants to an
external conversation; `--harness-stdio` demonstrates that handoff without a model.

Set `DocsQtOptions.language` for the initial UI language and call
`DocsQtEditor::setLanguage(language)` on the GUI thread to update a running
widget. Use an SDK language ID such as `zh`, `en`, or `zh-TW`. An unsupported ID
returns `false` without changing the current language. The change updates editor
chrome and the widget's own native texts without reloading or saving the
document. It applies to dialogs opened afterwards and to the visible host status
label. Host-defined menus, ribbon labels and OS-provided dialog controls retain
their own localization.

Qt hosts use `setInstructionResolver(InstructionResolver)` for the same optional
built-in instruction hook. Its request is the JSON representation of
`DocsAiInstructionRequest`; it includes stable operation IDs and translation
language codes, independent of the Qt/editor UI language. Complete on the GUI
thread with the existing `Completion` result/error envelope:

```cpp
editor.setInstructionResolver([](const QJsonObject& request,
                                foraoffice::DocsQtEditor::Completion done) {
    if (request.value("operationId") == "translate_selection") {
        const auto language = request.value("parameters").toObject()
                                  .value("targetLanguage").toString();
        done({{"result", QStringLiteral("Translate only the selected text into ") + language}});
    } else {
        done({{"result", QJsonValue::Null}}); // editor default
    }
});
```

An empty resolver restores defaults. For asynchronous configuration or a host
dialog, retain the invocation `request.id` to cancel with
`cancelInstructionResolution(actionId)`. Observe
`instructionResolutionCanceled(actionId)` to stop host work; late and duplicate
completions are ignored. Replacing the native resolver cancels its outstanding
requests. A failure/cancellation uses `{ "error": { "message": "...",
"data": { "errorCode": "canceled" } } }`, rather than returning null.
Resolution itself creates no extra grant. Successful actions still flow through
`setActionHandler` with the original binding and the resolved instruction snapshot.

The Qt adapter runs process startup, initialization, stdio parsing and request
tracking on an internal worker thread. These steps progress while the GUI event
loop is busy. Backend initialization has a 30-second timeout. WebEngine,
dialogs, printing and live document execution stay on
the GUI thread; backend initialization alone does not mean the editor is ready.
Start the widget before synchronous workbench construction to overlap backend
initialization with that work. Ordinary view disposal requests asynchronous
backend shutdown. The worker closes stdin, then escalates to terminate after
five seconds and kill after another two seconds if needed. Application exit
joins the worker after process cleanup; this is not a hard exit-time guarantee
if the operating system itself blocks process creation or termination.

Native regressions are opt-in: configure `hosts/qt` with
`-DFORAOFFICE_DOCS_QT_BUILD_TESTS=ON`, build, then run
`ctest --test-dir BUILD_DIRECTORY --output-on-failure`. Tests additionally need
Qt Test and Node on PATH. `DOCS_TEST_PACKAGE_ROOT` can select the built SDK;
checkout and packaged layouts are detected by default. The tests cover real
backend initialization with GUI event processing paused, nonblocking widget
disposal, and worker cancellation/crash/late-reply behavior. This controlled
pause checks thread independence; measure normal startup separately.

Qt printing uses the current paginated editor view, native printer enumeration,
the system print dialog and PDF bytes. The driver supports scale 1, advertised by
`supportsPrintScale: false`; the renderer therefore avoids an inverse print zoom.
PDF/HTML/Markdown/image export and mail merge use the shared Node services.
Native printer cancellation after driver submission has an unknown outcome.

Host-specific conversion remains explicit: the Qt sample opens `.docx` files.
Legacy `.doc`, `.odt`, `.hwp` import and HTML/MHT `altChunk` display conversion
remain integrations supplied by the host; the Electron application retains its
existing converters. Unconverted chunk parts remain preserved in the DOCX
package. The SDK package does not install or modify a DIGspace application.

## Document targeting and inspection

These contracts are shared by the editor runtime and its standard MCP tools;
they do not depend on a particular host, agent or report template.

- `set_header_footer` accepts a zero-based `section` (default **0 for both
  header and footer**) and `view: "default" | "first" | "even"`. Context lists
  every section/variant, its text, owning section, inheritance and shared targets.
  `scope: "section"` is the default: save creates an independent part and, when
  necessary, materializes the former reference at the next inherited boundary,
  preserving other sections and variants. `scope: "shared"` explicitly edits the
  owning part and affects all `sharedTargets`, including other variants sharing
  that part. Editing `first` enables that section's `titlePg`; editing `even`
  enables the document-wide even/odd display setting. These visibility settings
  are distinct from changing other sections' stored content. `{PAGE}` and
  `{NUMPAGES}` remain live fields after save/reopen. Per-line styling and picture
  relationships are preserved when cloning an existing part.
  Each strip reports `textEditable` for whole-part replacement and lists
  `textboxes: { index, text, editable, lifetime }[]` for individual targets.
  An optional `textboxIndex` on `set_header_footer` edits only that container;
  omit it to replace the part's advertised text scope. Indexes are zero-based
  coordinates in the current part (`lifetime: "current-part"`), not persistent
  IDs: refresh context after edits, reloads or part changes. Supported plain-text
  DrawingML and VML textboxes are rewritten in their original containers,
  preserving their anchors and compatible Choice/Fallback twins; replacement
  and clear remove the old text and page fields without adding flow paragraphs.
  `{PAGE}`, `{NUMPAGES}` and `{SECTIONPAGES}` remain live fields. Unsupported
  structured textboxes (including tables, content controls, nested objects,
  unmodelled fields or ambiguous compatibility groups) expose `editable: false`;
  writes that include them fail before changing document state or first/even
  visibility. A supported textbox can still be targeted independently of other
  protected containers. Whole-part replacement refuses mixed drawing paragraphs
  whose ordinary text cannot be rewritten faithfully. If original textbox
  correspondence cannot be recovered, the whole part remains read-only.
- Context and `read_blocks` list revision-bound `mediaRef` values; writable
  inline-image HTML uses the same `media:D:R:B.I` identity. Pass `mediaRef` to `read_document_media`; results
  use standard MCP image content without exposing resource URLs or credentials.
  Standalone images, inline images and images in table cells use the same path.
  The read-only compatibility form is `blockIndex` plus `imageIndex`; an ordinal is
  required when a block has several images. Redacted/deleted/decorative pictures
  are excluded. Refresh context after changes: an old `mediaRef` remains stale
  even after another read. `stale_target` means an expired reference/baseline;
  `invalid_input` means an unsupported target or invalid/ambiguous coordinates;
  `unavailable` means missing image bytes or an HTTP 404/410 resource;
  `permission_denied` covers revoked/denied resource access. Other IO failures
  remain `host_failure`.
- `read_blocks` represents merged tables with HTML `colspan`/`rowspan` and
  zero-based `data-row`/`data-col` grid coordinates. Covered positions are not
  synthetic blank cells. Preserve the spans in replacement HTML; coordinates
  describe the read location and do not override the written layout.
- `apply_ops/findReplace` matches literal text across formatting runs within a
  paragraph, preserving non-target text and inheriting the first matched
  character's formatting. It does not cross paragraph/cell, image, formula,
  field, checkbox control, symbol payload, protected content or deleted content
  boundaries. External writes default to `match: "one"`: zero or multiple matches
  refuse the entire batch. Read and
  narrow the target, or explicitly use `match: "all"` with a target such as
  `{ scope: "document" }` for intentional bulk edits. Native UI bulk behavior
  is unchanged. Receipts expose occurrence `matchCount`/`changeCount` when all
  operations provide exact counts; legacy `matched`/`changed` summaries count
  blocks. An identical replacement has zero changes, and refusals/no-ops leave
  content, revision and undo grouping unchanged. Search caret codes and
  replacement expressions are literal text at this operation boundary.
- `apply_ops` batches remain atomic. `setList` accepts paragraphs/list items;
  headings keep their role, protected objects retain the documented skip
  behavior, and unsupported structures such as native tables are rejected with
  a domain error. `dryRun: true` builds and validates the entire transaction
  against the current document, including target types, ranges and schema
  validity, then discards it. It changes neither content, undo history nor the
  runtime revision. It is a preview, not a reservation: subsequent edits can
  invalidate the plan. Any failed batch leaves the whole document unchanged.

### Addressed table-cell text

`apply_ops` supports `setTableCellText` for filling or clearing ordinary text in
an existing native table, without rebuilding its rows or cells:

```ts
await caller.execute({
  id: crypto.randomUUID(),
  name: 'apply_ops',
  input: {
    ops: [
      {
        op: 'setTableCellText',
        target: { blockIndexes: [3] },
        range: { row: 0, col: 2 },
        text: 'Approved', // empty string clears
      },
    ],
  },
})
```

The target must resolve to exactly one native table block. Existing engine
targets such as `blockIndexes`, `nodeType: 'table'`, `containsText` and captured
selection scope remain available. Read current context/`read_blocks` first;
indexes and coordinates describe the current document, and must be refreshed
after edits, reloads or structural changes. The runtime's existing document and
caller freshness checks apply; coordinates are not persistent cell IDs.

`range` uses zero-based logical grid coordinates, with optional inclusive
`rowEnd`/`colEnd`. A covered merged coordinate addresses its physical owner.
The default `match: 'one'` requires one physical cell, even when several covered
coordinates name it. Explicit `match: 'all'` applies to the bounded rectangle,
deduplicating merged owners. When the rectangle includes multiple physical
cells, it must include each merged owner in full. Invalid bounds, ambiguous
targets and omitted grid slots are refused.

`matchCount` and `changeCount` count physical cells, including deduplication of
covered coordinates; the existing block summary counts the table once. An
unchanged cell contributes zero changes, and a wholly unchanged batch reports
`committed: false` without advancing the runtime revision.

This operation replaces plain text only. It preserves spans, widths, table/cell
properties, neighboring cells and every existing paragraph's type and
properties. Replacement text goes into the first paragraph, using its first
run's formatting; remaining paragraphs are retained empty. Newlines become
ordinary line breaks. Literal authored `{{tokens}}` remain ordinary text.
Cells containing redaction/protection, revision text, fields, checkbox controls,
symbol payloads, images, formulas, notes, nested tables or unsupported structures
are refused as a whole. Use a
narrower supported text operation when appropriate; removing structure requires
its separate explicit operation. This is an additive operation: existing table
row/column/format operations keep their contracts.

### Revision-bound queries and execution receipts

Refresh full context with `read_document` (MCP) or `client.context()` before a
new editing sequence. `query_document` reads bounded, current content and returns
`{ documentId, revision, page: { complete, nextCursor? }, items }`. Each item
contains a mutation-ready `target`, `type`, display `blockIndex`, restricted
`html`, per-item `complete`, and `supportedOperations`.

```ts
const query = await client.execute({
  id: 'locate',
  name: 'query_document',
  input: { domain: 'body', containsText: 'Original', limit: 1 },
})
const item = JSON.parse(query.output).items[0]
await client.execute({
  id: 'replace',
  name: 'apply_ops',
  input: {
    ops: [
      { op: 'findReplace', target: { engine: item.target }, find: 'Original', replace: 'Updated' },
    ],
  },
})
```

Domains are `body` (default), `cells`, `images`, `sections`, `headers`, and
`footers`. Filters include inclusive `startBlockIndex`/`endBlockIndex`, `type`,
and case-sensitive `containsText`. Filtering uses the same redacted, current
content projection as output; deleted and withheld words are not searchable.
Cell targets address one physical merged owner and support `setTableCellText`
without an additional `range`. Image items expose `mediaRef` for
`read_document_media` and `imageLayout` for text-only layout queries. An image
target does not authorize a whole-block write.
For cells, `supportedOperations` reflects the current target's ordinary-text
eligibility. A mixed/protected cell instead includes `limitations` with the
operation, code and reason. Execution repeats the same checks and still validates
parameters and freshness; capability discovery does not reserve permission or
a revision. Cell `projection: { lossless: false, contentKinds }` identifies
content kinds that restricted HTML cannot round-trip. An image reference may be
visible while a formula or field is not. `complete` describes HTML truncation,
not object coverage. Cell structure inventories use the same bounded
`structures`/`structuresPage` contract as body inventories; continuation stays
bound to the physical owner. Image results additionally expose `carrierTarget`
for explicit carrier-level operations. Reading an image or knowing its carrier
does not grant deletion authority.
Section and header/footer/textbox items use `engineTarget: item.target` on
`set_page_setup` or `set_header_footer`; explicit address parameters must agree.

For existing pictures, `query_document` with `domain: "images"` returns
`imageLayout` without fetching media. Sizes are document extents in CSS px
before zoom, rotation or viewport fitting. A missing size is `null`, not zero
or the image file's natural size. `mode` distinguishes inline and floating
pictures, and `wrap` and `align` distinguish wrap mode from standalone
paragraph alignment. A floating picture reports each axis's current
`relativeTo`, numeric `offsetPx` or named `alignment`. A `null` offset means
no explicit number was stored. `positionBases` lists the shared basis presets
available for supported standalone pictures.

The image item's `imageId` identifies its occurrence in the current live
document. Distinct occurrences can share the same media bytes. The ID survives
the supported image property operations. An edit that replaces the node may
return a new ID. Query a fresh `target` before a write.
`imageLayout.pageRect` reports the laid-out rectangle in CSS pixels from the
physical page's top-left corner, with a one-based `pageNumber`. It is `null`
when the current image has no measurable, settled page geometry. The bounded
editor measures rendered pages only. `imageLayout.position` continues to report
the authored anchor and offsets even when the image is not mounted.

Use the queried image item as `target: { engine: item.target }` in
`apply_ops`. Check the item's `supportedOperations` first. Image layout
writes apply to supported standalone pictures, not run pictures, cell
pictures, or other protected drawings. The write operations are:

- `setImageProperties` for size and individual paragraph alignment. Supply
  both `widthPx` and `heightPx` for exact extents, or one to scale
  proportionally when the previous size is known.
- `setImageWrap` with `wrap: "square-left" | "square-right" | "topBottom" |
"behind" | "front" | null`. `null` returns the picture to inline flow.
  Only change wrap when the requested edit permits it.
- `setImagePosition` on a floating picture with `xPx` and `yPx`. The offsets
  are absolute within their respective bases, not relative moves. Omit
  `relativeTo` to keep the current bases. Specify `"page"` or `"margin"` for a
  shared origin on the anchor's page, or `"paragraph"` for the column
  horizontally and the picture's own anchor paragraph vertically. Different
  paragraphs do not share a vertical origin.

For example, a caller may batch resize, wrap and then position each picture
queried at the same revision. To center a row within the body of a simple
single-column section, use its page width and margins from the sections query
(twips, 15 per CSS px). Subtract all final picture widths and gaps from the
body width, then use half the remainder as the first margin-relative X.
Use the same margin-relative Y for pictures anchored on the same page.
Omit the resize ops to keep the original dimensions. Try the entire batch
with `dryRun: true` before committing, and re-query if its revision expires.

Targets expire on any body or authored-state revision or document replacement.
Acknowledged saving can rebuild the original-file baseline and its private
source anchors, advancing the live revision even when the authored text is
unchanged. Query fresh targets after saving; an independent persistence receipt
does not promise that pre-save targets remain valid.
An equivalent saved-baseline publication carries an existing caller's observed
side-state epoch to the newly published stores. This applies to manual saves,
autosave and runtime saves, including other callers that observed the same source
state. It does not create a read acknowledgement or refresh a caller already stale
before saving. The editor only performs this carry after its concurrency checks,
for its exact generated snapshot and a successful body rebase without a content
rewrite. Different host-returned bytes or authored changes still require fresh
full context. A custom runtime save binding does not gain this guarantee merely
by returning `ok: true`; it must not acknowledge unseen authored changes.
Compatibility rendering does not rewrite authored character spacing: text-only
edits preserve native `w:spacing`, including documents using
`balanceSingleByteDoubleByteWidth`. Explicit spacing edits save the requested
native value; the display adjustment is applied separately.
Equivalent native character-format source refreshes also retain the caller's
baseline and formatting undo/redo. Authored run properties, including preserved
OOXML properties outside the modeled subset, must remain equivalent; a partial
query still does not acknowledge unread document-side changes.
They validate type/extent and optionally exact `expectedHtml`. Original targets
are mapped through preceding operations in the same atomic batch; a removed
target refuses the batch. Positions are scoped addresses, not permanent IDs.
Cell and image targets cannot be widened implicitly into table/block deletion.
An explicit cell range must resolve exclusively to the queried physical owner;
covered coordinates in that same merged owner remain valid. Earlier row/column
insertion maps the owner's document position and derives its new grid address,
rather than reusing stale row/column numbers. Deleted rows/cells are excluded
from cell queries; their presence does not shift emitted live-cell addresses.
A removed owner or a replacement whose identity cannot be proven refuses the
whole atomic batch; an adjacent cell never inherits that target.
An engine-target operation following `moveBlocks` is currently refused before
the batch commits: that operation rebuilds the whole body and has no retained
position mapping. Perform the move, query fresh targets, then edit.

Body items also expose `structures` with revision-bound IDs and
`structuresComplete`. A complete inventory is required before declaring whole
range deletion. Inventories are bounded to 32 entries per item; when incomplete,
follow `item.structuresPage.nextCursor` using the same `query_document` cursor
argument and collect entries until `structuresPage.complete`. These cursors
retain the same document/revision and owner block. A response can enumerate all
body items while one item's HTML or structure inventory remains partial.
`replace_blocks`, `replace_selection`, and native `apply_ops` accept
`deleteStructures: string[]`: the exact discovered IDs intentionally removed.
Missing, duplicated, unrelated, expired or partial-object intent refuses before
mutation. Referenced pictures and compatible table geometry retained by HTML
replacement are excluded from deletion intent. Removing a field, formula,
textbox, protected object, section boundary, or table requires checked intent;
a boolean permission flag is insufficient. Native row/column edits retain
their explicit topology semantics but still require intent for protected
objects they actually remove. Moves preserve objects. Ordinary text and cell
operations never acquire permission to consume structured payloads.
Native table source associations are private to the loaded document and are
not emitted into HTML or DOCX. They preserve the actual source cell's properties
and hidden continuation content when supported edits relocate cells. Splitting
a merged region with nonempty hidden continuation payload, or deleting its
restart row while retaining that payload, is refused before mutation when safe
migration is not supported. The same check applies to runtime tools and native
editor commands. Ordinary empty merged cells remain editable; this is a content
representation limit, separate from access permission or business authorization.

`limit` is 1–50 (default 20); `maxItemChars` is 1–4000 (default 2000). An overall
response budget can yield fewer items. Pass only `cursor: nextCursor` to
continue the same query; changed filters/budgets and expired continuations are
refused. Cursors are generation-local, bounded to the 128 most recent pending
continuations; restart a query if one expires. `page.complete` describes item
enumeration, while each item's `complete` describes its HTML projection. Neither
claims that an external transport or Harness preserved every byte: consumers
must validate the JSON/envelope and transport completion before treating it as
a complete read. Query reads refresh body freshness only; they do not acknowledge
unread authored stores. A stale side-state refusal requires `read_document` or
`get_document_context`, rather than a blind retry or another partial query.

Operations return an additive `receipt` with `revisionBefore`, `revisionAfter`,
`outcome`, and `persistence`; applicable batches include `resolvedTargets` and
per-operation counts. Outcomes distinguish `read`, `preview`, `rejected`,
`no-op`, `applied`, `failure-after-commit`, and `independent-effect`. Exact text
occurrences/cells use `matchCount`/`changeCount`; legacy matched/changed block
summaries retain their meaning. An accepted no-op has `committed: false` and
does not advance the revision. A post-commit error exposes the committed effect
and must not be replayed blindly.
Per-operation `structuralEffects` identify removed objects separately from
objects marked for tracked deletion. Preview counts/effects describe the
provisional transaction and are not committed effects.

HTML replacements (`replace_blocks`, `replace_selection`) also accept
`dryRun: true`, validate their current replacement scope and structure intent,
and return a `preview` receipt without document, revision or history changes.
Their preview and application include per-operation structural effects. A
replacement result and a rejected structure-intent check expose `structurePlan`:
`required`, `missing`, `extra`, `wouldRemove`, and `wouldPreserve`. References
are bound to the source document/revision, including native operations after
earlier provisional edits in the same atomic batch. Plans describe net structure
effects, not business authorization. Arrays are capped at 64 entries each;
`counts` reports their full sizes and `complete: false` requires querying the
current bounded structure inventory. Validation always compares the full sets;
truncated diagnostics never relax deletion intent. A matching plan is not a
save/reopen fidelity check, and a failed atomic batch commits none of its
provisional effects.
Per-operation effect lists have the same 64-entry bound, with
`structuralEffectCount` and `structuralEffectsComplete` distinguishing a partial
list from a complete effect report.

`replace_blocks` accepts optional `preconditions`:

```ts
await client.execute({
  id: 'guarded-replacement',
  name: 'replace_blocks',
  input: {
    startBlockIndex: body.blockIndex,
    endBlockIndex: body.blockIndex,
    html: '<p>Updated body</p>',
    preconditions: {
      targets: [body.target],
      allowedTypes: ['docParagraph'],
      preserve: [nextHeading.target],
    },
  },
})
```

`targets` is the exact ordered sequence of observed block targets covering the
entire replacement range; optional target `expectedHtml` checks current projected
content. `allowedTypes` applies to every selected block. `preserve` lists observed
blocks that must stay outside the range. All supplied references must have the
current document/revision, type and extent. These conditions are checked before
history or content changes; cell/image/side-state targets cannot widen into block
replacement. Conditions are optional, with no default heading prohibition:
explicitly targeting a heading remains supported. A guarded runtime call refuses
on mismatch; refresh/query and correct the request instead of dropping the guard.
These additions require the live runtime/MCP entry point. The lower native tool
entry point refuses them rather than silently ignoring a guard or preview flag.

### Read host diagnostics through the runtime

`read_document_diagnostics` is an optional read-only runtime/MCP tool backed by
the current document's annotation provider. Detached runtimes opt in by supplying
`RuntimeDocument.annotations`; the mounted SDK wires its existing annotations
provider automatically. With no provider, discovery and execution report
`unavailable`. Read-only MCP connections expose the same authorized diagnostic
snapshot while continuing to deny edits and saves.

Inputs are `source?`, `limit?` (1–50, default 20), or a returned `cursor` alone.
The bounded result includes `documentId`, `revision`, `diagnosticVersion`,
`checksComplete`, `withheldDiagnostics`, `page`, and `items`. Items are source
summaries (status, checked reference, coverage, optional checker error) or
findings (source, optional code, severity, bounded message, range, stale flag and
checked reference). Current findings include runtime block `targets`; stale
findings do not provide executable targets. `targetsComplete` identifies a
finding spanning more than 32 blocks, and `messageComplete` identifies message
truncation. Coverage describes the registered document-text check or explicit
ranges, not a guarantee that every OOXML object was inspected. No registered
sources means no checker coverage; an empty finding list is not acceptance.

`checkedReference` uses the inspection API's own document/revision namespace;
use returned runtime `targets`, not that reference, for edits. Continuations
expire on document changes or new diagnostic results, even without a document
edit. Reading does not start/refresh a checker, acknowledge a fresh editing
baseline, author annotations into DOCX, or prevent ordinary draft saves. The host
retains its own business grammar, checker registrations and publish decisions.
Register/check using the existing annotations API and pass only the appropriate
MCP credential to each caller.

Live mutation has persistence `pending`; successful acknowledged saving has
`completed` only when the host reports `ok`, `committed: true`, and
`pending: false`. Unknown independent IO remains `unknown`. `apply_ops` provides
one provisional body transaction and one body undo group; a preview reserves
no version. Header/footer, page, style, file/CLI, and independent host effects
do not acquire rollback or shared undo guarantees from that body transaction.

Hosts should supply an authoritative `RuntimeDocument.stateVersion` that changes
only when authored stores change. Detached runtimes can compare complete
header/footer, page, comment, and note snapshots when it is omitted. Style and
watermark getters do not expose complete authored data; those writes require
the host epoch and otherwise refuse before mutation. This intentionally removes
the former inference that any accepted write-named request changed the document.
Existing positional targets and legacy range reads remain available; automation
should migrate to revision-bound targets and inspect completeness and receipts.

### Draft reference and deletion safety

Read source context and references before `start_document_draft`. Its output and
`inspect_document_draft` expose a runtime-owned `referenceSnapshot` containing
the source `documentId` and `revision`. A draft is an unaccepted preview; its
position flag `replaceDocument` grants no structural deletion permission.

Every cumulative `update_document_draft` validates complete image tags and
exact `deleteStructures` against that captured source before publishing preview
content. Bare `doc:B.I`, missing, wrong-document, unsupported, expired and mixed
invalid references reject the update without accepting its sequence. Whole
replacement must declare exactly the removed field/object/table/section IDs;
preserved referenced images and compatible inherited table geometry are excluded.
Insertion drafts cannot declare deletion. Replays must preserve both HTML and
deletion intent. New images continue to use `insert_picture`.

Preview rendering changes live positions/revisions. Draft source references are
an explicit scoped lifetime: the captured bound references remain usable only
inside that runtime-owned draft while its authored source is unchanged. This
does not revive them for other writes, refresh a caller baseline, or reserve a
version. Any authored body change invalidates reference/deletion drafts; any
authored-side change invalidates the captured store baseline. Finalization then
refuses before committing; discard, read fresh context, and start a new draft.
Reference-free insertion/initially blank drafts retain their existing mapped
insertion behavior and preserve unrelated user typing.

An unfinished image token buffers without publishing it; complete preceding
image tags still undergo the same checks and an identifiable source prefix must
belong to an authorized source image. `DocsDraftInspection` distinguishes the
received `sequence`/`characters` from `validatedSequence`/`validatedCharacters`
and reports `buffering`. A later complete cumulative update can validate normally.
`finalize` refuses an incomplete tail. Explicit `retain_partial` may commit the
last validated snapshot and reports `omittedTail`, `validatedSequence`, and
`validatedCharacters`, rather than treating the unfinished image as an omitted
object in a successful full write. A rejected complete invalid update never
becomes an accepted prefix. Native tool-less writing retains its safe
last-validated mid-formula fallback and reports the actual retained character count.

Draft start/update/discard controls do not split body typing history. Preview
transactions do not count as authored effects in operation receipts. Only a
validated final landing opens the body undo group; saving remains unavailable
until the draft is settled. These tightened rules apply equally to runtime,
SDK and standard MCP draft operations.

### File-backed document hosts

A desktop document host can return `path` (an actual absolute DOCX filename) and
`fileHash` with its document identity and complete DOCX bytes. The host must create
the file before returning a new document, read that file on open, and atomically
write the same file on save. These fields are not virtual URIs. Hosts that only
store opaque bytes can continue omitting them.

File-backed saves receive `expectedHash` for the loaded/saved version and must
reject an external modification rather than overwrite it. Return the actual path
and new hash in `document` after committing. Explicit save requests carry
`requestedPath`: fulfill that target or return a refusal. Never acknowledge an
unwritten filename. Confirm the committed target in `document.path` or the
save outcome's `path`. An absent or different target leaves the active saved
baseline unchanged and reports failure, preserving `committed: true` when a
write was confirmed. File-menu state and runtime reads expose the actual path;
runtime context distinguishes the live editing buffer from the saved file version.
Cloud synchronization is a separate host concern and must not change the local
save result.
