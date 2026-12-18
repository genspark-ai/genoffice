# Docs SDK versioning and delivery

The Docs SDK is a private development package, currently version `0.1.8`, built
from the Docs workspace version. It can be copied, packed and installed locally;
this project does not promise a published registry package or signed desktop
installers merely because the corresponding build commands exist.

## 0.1.8

Dragging a column border in a multipage table updates the page breaks when
text wraps at the new width. The running header and footer stay on their pages.

## 0.1.7

Centered header text boxes can grow to fit a single line. Paragraph borders
are preserved independently inside the text box and on its anchor paragraph.
Headers and footers use document typography at page breaks, including
half-em spaces when the document requests East Asian balanced spacing.

## 0.1.6

In large documents, dragging across a page break selects table cells for merging.
Arrow keys move or extend the text selection across pages. Go To Line can place
the caret on a line outside the current editing window.

## 0.1.5

Resizing a row that continues on the next page excludes the paper margins
from the saved row height. Editable row and column borders, including the
left edge of a table, show where the next drag will apply. Updating a table of
contents keeps page breaks in place while its page numbers refresh.

## 0.1.4

Page edges remain visible in documents with mixed paper widths. Headers and
footers stay aligned with the paper while resizing a table column across a page break.

## 0.1.3

In the paged editor, clicking in text immediately after a drag selection
places the caret at the click before the next edit.

## 0.1.2

Dragging an internal column border preserves the displayed table width and its
position on the page, including in documents with different section margins.
In the native editing surface, a page break inside a multi-cell table row
shows the page margins and gutter across the table.

## 0.1.1

Large editable single-column DOCX files that qualify for lightweight editing
open with a paged viewport in all SDK hosts. The editor publishes pages as
layout advances and keeps the full document model available to MCP. Hosts
upgrade the SDK package using the existing mount, document and MCP interfaces.
Protected files and layouts requiring the native editing surface continue to
use that surface.

## Compatibility policy

Unreleased additive image query fields identify individual live picture
occurrences and report their settled page rectangles. Edit targets remain
revision-scoped. Live `insert_picture` reports its outcome from the same
tracked editor transaction as other document writes. Saving drawing wrap
changes preserves namespace declarations scoped to the rebuilt drawing wrapper.

Unreleased additive Qt UI language switching: `DocsQtOptions.language` still
sets the starting locale. `DocsQtEditor::setLanguage` updates the current
widget and renderer on the GUI thread without reopening the document, and
rejects unsupported IDs without changing the locale.

Unreleased additive file-backed host support: hosted identities may include an
actual absolute `path` and `fileHash`. New/open preserve these fields, document
state exposes them, and runtime context separates live buffer content and dirty
state from the saved file hash. `saveDocument` receives `expectedHash` when a
loaded hash exists; the host must reject external changes and return its updated
identity after committing. Explicit saves require the host to confirm the
requested path through `document.path` or the save outcome's `path`; an absent or
different target refuses baseline publication while retaining any confirmed
write effect. Opaque pathless hosts retain ordinary save behavior. See the SDK
guide's file-backed document host contract; no local file authority is implied.

Unreleased editing-contract fixes preserve unedited table XML properties when
mixed-run cell text or paragraph/run formatting changes. Display pixel widths
no longer replace authored grid/cell widths on that save path; genuine layout
operations still regenerate layout. Scalar font styling also reaches text in
native table cells. This is preservation of unedited declarations, not a promise
of identical automatic layout after text changes or arbitrary OOXML round trips.
Private source anchors are refreshed with the acknowledged saved baseline;
consumers should query fresh runtime targets after saving instead of retaining
pre-save targets across baseline publication.
Source associations are scoped to the loaded table, retained on genuine moves,
and cleared on new clones. Unsupported migration of nonempty hidden merge
continuations now refuses precisely at the shared editing boundary instead of
dropping retained content; normal empty-merge and row/column operations remain
available. Inherited table styling stays inherited unless explicitly changed.
Saving and then undoing or redoing table edits retains each table's own authored
properties and the hidden continuation content belonging to retained cells.
Selection requests commit the current editor-owned DOM text range before taking
input focus. Layout controls and native tools share live section updates, so
unsaved section breaks receive page settings before the first save.

Cell queries now restrict `supportedOperations` to current target eligibility,
return projection/limitation and structure metadata, and correlate image resource
references with explicit carrier targets. A caller previously treating projected
cell HTML as lossless must inspect these fields and preserve protected objects.
Unsupported formulas in table HTML now refuse the complete insert/replacement
instead of flattening equations into text. Existing native equations remain
preserved by supported neighboring text edits.

The additive runtime contracts include bounded structure-intent diagnostics,
HTML replacement previews/structural receipts, optional `replace_blocks`
preconditions, and `read_document_diagnostics` on editing and read-only MCP
connections. Existing annotations add versioned status snapshots and optional
host codes. Mapped manual findings become stale until the host supplies a new
checked result. No host business grammar or publication workflow is built in;
ordinary draft save behavior is unchanged. See the SDK guide for exact bounds,
freshness rules and migration examples.

Unreleased logical-text change: external `apply_ops/findReplace` now requires
exactly one literal match by default, including text split across formatting
runs. Existing bulk callers must pass `match: "all"` and an explicit target
scope. Zero/multiple precise matches refuse atomically; identical replacements
do not advance revision or split undo history. Native UI defaults are unchanged.
The replacement inherits match-start formatting and stays inside one paragraph
without crossing cells, protected/deleted spans, fields, images or formulas.
Occurrence counts are separate from the existing block-count summaries.

Unreleased safety change: public live-document HTML writes now require the
document/revision-bound image tags returned by `read_blocks`. Bare `doc:B.I`,
invalid/stale references and unsupported HTTP/data `<img>` sources refuse the
whole write rather than silently omitting requested content. Coordinate-based
media reads remain available; new pictures use `insert_picture`. This is an
intentional tightening of unsafe behavior, not a claim of compatible legacy
write semantics. See the authoritative SDK guide for reference diagnostics and
supported image versus protected-object boundaries.

Unreleased persistence fix: equivalent saved-baseline publication now carries
already observed authored-store epochs for existing callers across manual,
automatic and runtime saves. Saving still advances source-reference revisions:
query fresh structure/media targets before further edits. The carry excludes
already stale callers, concurrent changes, content rewrites and differing
host-returned bytes; partial queries still do not acknowledge unread side stores.
No host-specific recovery or automatic retry is introduced.

Unreleased layout fix: resolved inline table widths and horizontal alignment use
the same owning section/column or nested cell area. Wider sections elsewhere in
the document no longer introduce a second centering offset on the editor canvas.
Floating tables retain their separate anchor rules; authored OOXML is unchanged.

Unreleased character-spacing fix: `Run.charSpacingTwips` remains the authored
OOXML value when `balanceSingleByteDoubleByteWidth` is enabled. Compatibility
painting is derived separately, including after text, font and spacing edits;
renderers using engine runs can use `displayCharSpacingTwips` for that adjustment.
Text-only edits no longer write the display compensation back into `w:spacing`
or compound it across saves. Equivalent-save caller continuity applies without
relaxing concurrency, unread side-state or expired-reference checks.

Unreleased persistence fix: saves after native character formatting can rebase
source-only run-property and font-projection changes without invalidating a
current caller's observed stores. Save signatures use the existing OOXML writer
to compare native formatting while retaining unmodeled properties. Live format
marks stay intact so formatting undo/redo survives saves. Different authored
formatting, annotations, host-returned bytes and concurrent changes retain their
existing protection; query fresh targets after saving.

The public contract is the [SDK guide](../apps/docs/sdk/README.md), its exported
types and observed public behavior. During `0.x`, a minor version may contain a
breaking public contract change. Patch versions are intended for compatible
fixes; document any unavoidable behavior change explicitly. Do not infer stable
API guarantees from the current development version.

The development `0.1.0` header/footer tools now support optional `textboxIndex`
coordinates and report each textbox's current-part lifetime and editability.
Supported replacements retain their original OOXML containers and compatibility
twins. Previously accepted writes to unsupported structured textboxes now fail
before mutation; consumers must refresh context and select an editable container
or leave the part unchanged. Existing section/view/scope defaults are unchanged.

Before a versioned delivery, update the Docs workspace version and any native
package identity that represents that delivery, then record consumer-facing
release notes in GitHub Releases or the delivery issue. Notes must identify:

- Added, changed or removed editor, host-service, runtime, tool and UI contracts.
- Compatibility and migration requirements, including new host services or peers.
- Document format, persistence, permission or cancellation behavior changes.
- Current integration targets, actual verification results and known limitations.

Do not rename retained `@genoffice/*` workspace identifiers, the `genoffice` CLI,
compatibility environment variables or private resource schemes solely to change
branding. These names do not imply affiliation with upstream or an SDK dependency
on its agent.

The imported downstream integration adds Qt `configureResources`, optional
`readOnly` MCP server creation and `readOnlyConnection` in trusted-host start/state
results. Existing `connection` consumers keep their editing access; review clients
must receive only the separate read-only configuration. Both connections end with
their shared document binding. Resource selection still needs read grants and does
not grant writes. Include these additive contracts and their lifetime rules in
the next delivery's compatibility notes. Successful saving of the active document
also publishes its saved baseline before the next call; no caller-side delay is
required. Save As with `adopt: false` exports a copy and retains the active
baseline, identity and dirty state.

## Build and consume

From the repository root with Node 24+ and npm 10+:

```sh
npm ci
npm run build:sdk
npm run check:sdk-package
```

The SDK guide documents local installation and examples. Package acceptance must
install the actual built package into a consumer outside the monorepo, resolve
public entry points/types and exercise authorized file processing. Workspace
symlinks are not evidence that the independent consumer works.

The package contains editor assets, Node bundles and their required dependency
closure, public declarations, examples, Qt host sources, PDFium WASM and applicable
license/attribution files. Electron, Qt and Chromium runtimes are supplied by the
host. `build-info.json` records the source revision, upstream baseline, dirty
status and build Node version. A dirty build can aid development, but cannot be
presented as an exact reproduction of its recorded commit.

## Delivery acceptance

For each delivery, record evidence in its GitHub issue or release, not in a
repository-local process ledger:

1. Identify source commit, SDK version, upstream baseline and build provenance.
2. Verify independent installation, runtime/type imports, assets, services,
   examples, host sources, notices and the documented quickstart.
3. Run applicable existing file-fidelity, file-grant, document-lifetime,
   hosted-save, selection and instruction-hook coverage.
4. Exercise the actual supported browser and Electron SDK modes, and the Qt
   native targets on an appropriate platform. Record OS and engine versions,
   commands and results; mark skipped or unavailable targets explicitly.
5. For claimed MCP integrations, record the real target client/version and
   verify discovery and live-document use. A reference client alone does not
   establish interoperability with other clients.
6. Check applicable licenses, upstream notices and changed-file modification
   notices, and review public documentation against the delivered artifact.
7. Review and commit source, tests and documentation; account for all task-owned
   files and report the final working-tree status.

Use the root SDK commands and the existing native Qt test instructions in the
SDK guide. CI builds SDK prerequisites before host integration tests; inspect
the job results rather than inferring acceptance from desktop compilation.
Successful packaging alone does not complete the broader Docs milestone.

## Desktop and downstream packaging

Desktop builds and SDK builds are separate deliverables. Desktop packaging uses
its own native dependencies, installer identities and signing configuration.
Source-built artifacts may be unsigned. Do not link upstream downloads as
ForaOffice builds or claim platforms for which no fork artifact was delivered.
The inherited Linux wrapper recipes identify when they fetch upstream GenOffice
binaries and therefore omit this fork's changes.

Build-injected desktop settings remain explicit:

| Setting                                                       | When absent                                                                        |
| ------------------------------------------------------------- | ---------------------------------------------------------------------------------- |
| `GENOFFICE_UPDATE_URL`                                        | No update feed is baked into the package; in-app automatic updates remain disabled |
| `GENOFFICE_GA4_MEASUREMENT_ID` and `GENOFFICE_GA4_API_SECRET` | No analytics credentials are injected; the tracker is inactive                     |
| `GENOFFICE_FONT_CDN_URL`                                      | Downloadable-font catalog entries/prompts are hidden; local fonts remain usable    |

These desktop options are not requirements of the embedded editor contract.
Changing a distribution's data collection or network services requires matching
[privacy disclosure](../PRIVACY.md), not just a new configuration value.
