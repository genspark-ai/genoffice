# Running the editors in Foundry

Each app builds to a static site (`apps/docs/dist`, `apps/sheets/dist`,
`apps/slides/dist`) with relative asset paths and no external requests. In
Foundry, one of these sites is uploaded as a widget and placed in a Workshop
module; the widget opens an object of an "office document" object type, and
every save records a new version of that object.

## 1. Ontology

Create an object type for documents (the names below are examples; every name
is configuration):

| Property             | Type       | Purpose                                        |
| -------------------- | ---------- | ---------------------------------------------- |
| `id` (primary key)   | string     | the document                                   |
| `name`               | string     | file name, e.g. `Q3 plan.docx`                 |
| `file`               | attachment | the current file                               |
| `version` (optional) | string     | a version label shown nowhere but kept for you |

and two actions:

- **save version** (`save-office-document-version`): parameters `document`
  (object reference), `file` (attachment), `name` (string). It sets the
  object's `file` and `name`, and is where you keep history (for example by
  also creating an object of a "document version" type linked to it).
- **create document** (`create-office-document`): parameters `file`
  (attachment), `name` (string), `app` (string: `docs`, `sheets` or `slides`).
  It creates a new object; the editor reads its primary key from the action's
  returned edits, so the action must return them.

The editors call only these Ontology REST API v2 endpoints, on the origin that
serves the widget unless `baseUrl` says otherwise:

```
GET  /api/v2/ontologies/{ontology}/objects/{objectType}/{pk}
GET  /api/v2/ontologies/{ontology}/objects/{objectType}/{pk}/attachments/{file}/content
POST /api/v2/ontologies/attachments/upload?filename=…
POST /api/v2/ontologies/{ontology}/actions/{action}/apply
GET  /api/v2/admin/users/getCurrent          (the author name for comments and tracked changes)
```

## 2. Configure the page

Without configuration a build is a plain browser tab: File ▸ Open reads a local
file and Save downloads it. To make it a Foundry widget, add the host
configuration to the built `index.html` (before the module script), either as
JSON:

```html
<script type="application/json" id="genoffice-host">
  {
    "kind": "foundry",
    "ontology": "ri.ontology.main.ontology.00000000-0000-0000-0000-000000000000",
    "objectType": "OfficeDocument",
    "properties": { "file": "file", "name": "name", "version": "version" },
    "saveVersionAction": "save-office-document-version",
    "createDocumentAction": "create-office-document",
    "auth": "session"
  }
</script>
```

or as `window.GENOFFICE_HOST = { … }` in a script that runs before the
bundle. The page's CSP forbids inline scripts that execute, so prefer the JSON
block (it is data, not script) or a same-origin `<script src>` file.

| Key                                         | Meaning                                                                                                                                                                                           |
| ------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `baseUrl`                                   | Foundry stack URL; omit or `""` for the page's own origin. A different origin must also be added to the page's CSP `connect-src`, and `check:no-network` will flag it.                            |
| `ontology`                                  | ontology API name or RID                                                                                                                                                                          |
| `objectType`, `properties`                  | the object type and its attachment / name / version properties                                                                                                                                    |
| `saveVersionAction`, `createDocumentAction` | the two actions above                                                                                                                                                                             |
| `auth`                                      | `"session"` (default): no `Authorization` header, the Foundry session cookie of the serving origin authenticates. `"parent"`: the bearer token is requested from the embedding window, see below. |
| `parentOrigin`                              | with `"parent"` auth: the exact origin of the embedding page; messages from any other origin are ignored                                                                                          |

### Token from the embedding page (`auth: "parent"`)

The editor posts `{ type: 'genoffice:token-request', id }` to
`window.parent` (target origin `parentOrigin`) and waits up to 10 s for
`{ type: 'genoffice:token', id, token, expiresAt? }` from that origin. The
token is reused until 30 s before `expiresAt` (milliseconds since the epoch);
without `expiresAt` it is reused for the session.

The embedding page answers with a token, so it must check who is asking.
Reply only when `event.origin` is the exact origin the widget is served from
and `event.source` is the widget's own frame, and post the reply to that
origin (never `'*'`):

```js
window.addEventListener('message', (event) => {
  if (event.origin !== WIDGET_ORIGIN || event.source !== widgetFrame.contentWindow) return
  if (event.data?.type !== 'genoffice:token-request') return
  event.source.postMessage(
    { type: 'genoffice:token', id: event.data.id, token, expiresAt },
    WIDGET_ORIGIN,
  )
})
```

Give the token the narrowest scope that can read the document object type and
run the two actions.

## 3. Choose the document

The widget opens the object whose primary key is in the page URL
(`?document=<pk>`, or `?objectId=<pk>`). Bind it to a Workshop variable so the
widget follows the selected object. With no object the editor starts on a new
document, and the first Save runs the create action.

Open in the editor imports a local file as a new, unsaved document; its first
Save creates an object. Exports (PDF, pictures, CSV) are browser downloads,
not versions.

## 4. Build and upload

```bash
npm ci
```

```bash
npm run build
```

```bash
npm run check:no-network
```

Upload `apps/<app>/dist` as the widget's files (the entry is `index.html`; all
paths are relative). Each app is its own widget; Excel's includes the
`xlsx-engine.wasm` worker engine.

## Deployment security

Set these on the server or proxy that serves the widget's files; a page
cannot set them for itself:

- `Content-Security-Policy: frame-ancestors <your Workshop origin>`, so only
  your Workshop pages can embed the editor (the pages carry the rest of their
  CSP in a meta tag, where `frame-ancestors` is ignored). Use it instead of
  `X-Frame-Options`, which cannot name a cross-origin parent.
- `X-Content-Type-Options: nosniff` and `Referrer-Policy: no-referrer`.
- Serve `.wasm` as `application/wasm`.

Drafts (IndexedDB) and preferences (localStorage) belong to the origin that
serves the widget. If several widgets or apps share that origin, they can
read each other's drafts: give the editors an origin of their own.

The editors never navigate their own frame: document links open only
http(s)/mailto addresses, in a new tab without an opener, and print/PDF
output is rendered in a sandboxed frame with scripts off.

Files in other formats (PDF, Word 97-2003, Hancom and OpenDocument in Word;
PowerPoint 97-2003 and OpenDocument in PowerPoint) are converted in a web
worker started for that one file and stopped afterwards, with a time limit:
a damaged or hostile file cannot freeze or crash the editor's page. Excel's
`.xls`/`.ods` conversion runs in its engine's worker.

## What stays in the browser

- **Preferences** (theme, ribbon state, autosave choice): `localStorage` of
  the widget's origin.
- **Recovery drafts** for unsaved work: IndexedDB in the widget's origin; a
  draft is deleted once the document is saved.
- Nothing is sent anywhere else: no telemetry, update checks, font downloads or
  AI calls. Spelling underlines in Word come from the browser's own spell
  checker (the `spellcheck` attribute); the desktop dictionary (add word,
  suggestions, languages) and grammar checking, which needed an AI service,
  are not available.

## What the desktop build had and the page does not

A Foundry document is an object, not a file in a folder, and a page cannot
reach other apps on the computer. So these are left out:

- **File > Move… and Rename…**, **Open Recent**, and a templates folder on
  disk that Save as Template fills and New from Template lists.
- **Thesaurus and Translate** in Word, and **Translate** in PowerPoint: they
  needed the system dictionary or a network service.
- **Objects drawn by another app**: an embedded Word, Excel or PowerPoint
  object in a slide shows as an icon, not as its content, and an embedded file
  cannot be opened in its own app or edited there.
- **Links to files on disk** (action settings, hyperlinks to another deck or a
  local file) are kept in the document but cannot be followed from the page.
- **Pasting from other apps** needs the browser's clipboard permission: the
  browser asks the first time a paste reads the clipboard. Without it, a paste
  sees only what the editor itself copied, but Ctrl+V into text works either
  way.

## Using another host

`@genoffice/host` exports `setHost(host)`. A custom entry can install any
`OfficeHost` (see `packages/host/src/types.ts`) before the app's modules load,
for example one backed by a different storage service.
