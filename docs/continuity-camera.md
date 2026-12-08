# Import from iPhone or iPad (Continuity Camera)

The six editors can take a photo, scan a document, add a sketch or mark up a page
on a nearby iPhone or iPad and drop the result straight into the open document —
the same macOS feature Word, Pages and Notes offer.

## How macOS provides it

AppKit owns the feature. An app exposes it by

1. adding an `NSMenuItem` whose `identifier` is
   `NSMenuItemImportFromDeviceIdentifier` to a menu bar menu, and
2. returning a requestor from
   `-validRequestorForSendType:returnType:` for image types in the responder
   chain, implementing `NSServicesMenuRequestor`.
3. `-readSelectionFromPasteboard:` receives the capture as PNG (photo, sketch)
   or PDF (scanned document).

AppKit only fills the item's submenu with the device list and
`Take Photo / Scan Documents / Add Sketch / Add Markup` for a menu that already
carried the item when it was installed, so the injection has to happen inside
`-[NSApplication setMainMenu:]` rather than after the fact.

## Where it lives

- `apps/shell/native/continuity-camera/` — the Objective-C++ N-API module:
  installs the swizzles, injects the item into the File menu, owns the overlay
  `NSView` requestor, and forwards the captured PNG/PDF as base64 to the shell.
  Built by `apps/shell/scripts/build-continuity.mjs` (macOS only; the shell runs
  without it on other platforms and the entries simply do not appear).
- `apps/shell/src/main/continuity-camera.ts` — loads the module, tracks which
  editor asked, returns the localized label for renderer-drawn menus, and
  routes `continuity:imported` back to that editor's webContents.
- `packages/electron-utils/src/context-menu.ts` — `setContextMenuExtraItems()`
  prepends the entry to every native context menu, so surfaces that use the
  shared menu get it for free.
- Each app's preload exposes `requestContinuityImport()` /
  `onContinuityImport()`; the renderer inserts the payload at the caret:
  - Docs: inline picture at the caret (`insertImageFromDataUrl`).
  - Sheets: picture inside the active cell.
  - Slides: picture centred on the current slide.
  - PDF: photo onto the current page; a scanned PDF as new pages.
  - Markdown / HTML: stored in the document's `assets/` and referenced.

## Behaviour notes

- The menu bar item is system-localized: AppKit supplies its own title in the
  user's language, so the app never shows a translated one there.
  Renderer-drawn menus use the label from `continuity:label`.
- Renderer-drawn context menus (Docs' HTML menu, Slides' canvas menu) get their
  own entry that opens the system submenu — macOS cannot inject into them.
- No entitlement or TCC prompt: the iPhone captures, the Mac only receives the
  pasteboard data.
