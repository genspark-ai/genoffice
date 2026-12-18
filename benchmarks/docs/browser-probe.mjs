/* global document, MutationObserver, requestAnimationFrame, window */
// This module runs inside the production Browser SDK page driven by browser.mjs.
import { mountDocsEditor, createExternalDocsHost } from './sdk/editor.js'
import { installWorkloads } from './workloads-in-page.mjs'

const { manifest, inputs, quietMs } = await (await fetch('./config.json')).json()
const data = await (await fetch('./fixture-v1.docx')).arrayBuffer()
const defaults = {
  getLanguage: 'en',
  getSystemLocale: 'en-US',
  getTheme: 'light',
  getDocumentTheme: 'follow',
  getAuthorName: 'Fictional Benchmark',
  getAutoSaveDefault: { on: false, updatedAt: 0 },
  getAiPanelPrefs: {
    side: 'left',
    fontSize: 'default',
    spellcheck: false,
    openInNewDocs: false,
    showAiSidebar: false,
  },
  spellLanguages: { active: [], available: [] },
  docPasswordIntentRevision: 0,
  confirmDocumentReplace: true,
}
const services = new Proxy(
  {},
  {
    get(_, key) {
      if (key === 'then') return undefined
      if (key === 'printPdfBuffer')
        return (w, h, scale) => window.docsPerfHost('print', { w, h, scale })
      if (key === 'saveMergedPdf') return (_name, parts) => window.docsPerfHost('merge', parts)
      if (key === 'exportPdf')
        return async (_name, w, h, _path, scale) => {
          const done = await window.docsPerfHost('print', { w, h, scale })
          return done.ok ? window.docsPerfHost('merge', [done.base64]) : done
        }
      if (key.startsWith('on')) return () => () => {}
      return async () => defaults[key]
    },
  },
)
const host = createExternalDocsHost('browser', services)
const probe = (window.docsPerf = { ready: false })
let handle,
  run,
  interaction,
  blank = 0

const editor = () => window.__aidocs?.editor
const doc = () => editor()?.state.doc
const pane = () => document.querySelector('.editor-scroll')
const modelViewport = () => document.querySelector('[data-model-viewport]')
const viewType = () => (modelViewport() ? 'model-viewport' : 'native')
const pending = () => modelViewport()?.getAttribute('aria-busy') === 'true'
const pages = () => {
  const match = /^Page (\d+) of (\d+|…)$/.exec(
    document.querySelector('.status-page')?.textContent?.trim() ?? '',
  )
  return match
    ? { current: Number(match[1]), total: match[2] === '…' ? null : Number(match[2]) }
    : {}
}
const documentState = () => handle?.documents.state()

// Layout may start and finish before the input driver returns to the probe.
// Remember the source that the active viewport reported as busy.
let busyModelRevision
new MutationObserver((changes) => {
  const viewport = modelViewport()
  if (
    viewport?.getAttribute('aria-busy') === 'true' &&
    changes.some(({ target }) => target === viewport)
  )
    busyModelRevision = { viewport, document: doc() }
}).observe(document.getElementById('root'), {
  attributes: true,
  subtree: true,
  attributeFilter: ['aria-busy'],
})

let nativeDebug
let nativePublishedDoc
let nativePass = 0
let fastPass
// The existing native debug publication names the document measured by that synchronous pass.
// Keep its original value available to the editor and never request or force a layout.
Object.defineProperty(window, '__pageDebug', {
  configurable: true,
  get: () => nativeDebug,
  set(value) {
    nativeDebug = value
    nativePublishedDoc = doc()
    nativePass++
    fastPass = value?.fastPasses
  },
})
function nativePassObserved() {
  if (nativeDebug?.fastPasses === fastPass) return
  fastPass = nativeDebug?.fastPasses
  nativePublishedDoc = doc()
  nativePass++
}

function anchorElement(marker, firstOnly = false) {
  const source = pane()
  if (!source) return null
  const sel = '.page-wrap .ProseMirror :is(p,h1,h2,h3,h4,h5,h6)'
  if (firstOnly) {
    const first = source.querySelector(sel)
    return first?.textContent.includes(marker) ? first : null
  }
  const matches = [...source.querySelectorAll(sel)].filter((el) => el.textContent.includes(marker))
  if (matches.length <= 1) return matches[0] ?? null
  // A split table can project its text into multiple clipped editing surfaces.
  // Use real hits, preferring the rendered fragment that owns the current caret.
  const visible = matches.filter(hitText)
  const focus = window.getSelection()?.focusNode
  return (focus && visible.find((el) => el.contains(focus))) || visible[0] || matches[0]
}

function hitText(el) {
  if (!el) return false
  const range = document.createRange()
  range.selectNodeContents(el)
  for (const rect of range.getClientRects()) {
    if (rect.width < 1 || rect.height < 1) continue
    if (
      el.contains(
        document.elementFromPoint((rect.left + rect.right) / 2, (rect.top + rect.bottom) / 2),
      )
    )
      return true
  }
  return false
}

async function bodyHash(value) {
  return Array.from(
    new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value))),
    (byte) => byte.toString(16).padStart(2, '0'),
  ).join('')
}

function layoutObservation(subject, current, now) {
  nativePassObserved()
  const type = viewType()
  const busy = pending()
  if (busy && subject.busyDoc !== current) subject.busyDoc = current
  const pagination = pages()
  const viewport = pane()
  const native = nativePublishedDoc === current && nativeDebug?.slices?.length >= pagination.total
  const model =
    !busy &&
    (subject.busyDoc === current ||
      (busyModelRevision?.viewport === modelViewport() && busyModelRevision.document === current))
  const published = type === 'native' ? native : model
  if (published && pagination.total > 1 && document.fonts.status === 'loaded' && viewport) {
    const key = [
      type,
      pagination.total,
      viewport.scrollHeight,
      viewport.clientHeight,
      type === 'native' ? nativePass : 'model',
    ].join('/')
    if (subject.layoutKey !== key) {
      subject.layoutKey = key
      subject.quietSince = now
    }
    if (now - subject.quietSince >= quietMs)
      return {
        proof:
          type === 'native'
            ? 'native publication for current source'
            : 'model viewport exited busy for current source',
        route: type,
        pages: pagination.total,
        height: viewport.scrollHeight,
        quietSince: subject.quietSince,
      }
  } else subject.layoutKey = null
}

function fail(error) {
  probe.error = String(error)
}

function tickOpen(subject) {
  if (run !== subject || probe.error) return
  try {
    const now = performance.now()
    const state = documentState()
    const current = doc()
    if (state?.id === subject.id && state.documentToken !== subject.previousToken && current) {
      if (subject.early) {
        if (workloads.earlyProbe()) {
          probe.earlyWindow = true
          return
        }
        const settled = layoutObservation(subject, current, now)
        if (settled && current.lastChild?.textContent === inputs.farJump.tailIdentityAnchor) {
          probe.noEarlyWindow = true
          probe.earlyWindow = true
          return
        }
        requestAnimationFrame(() => tickOpen(subject))
        return
      }
      subject.token = state.documentToken
      if (!subject.first && hitText(anchorElement('FVP1-FIRST', true))) {
        subject.firstFrames = (subject.firstFrames ?? 0) + 1
        if (subject.firstFrames >= 2) subject.first = now
      } else if (!subject.first) subject.firstFrames = 0
      // The last anchor is the final body text. Capture timing when its full document first exists,
      // then hash that immutable ProseMirror revision and reject differences rather than timing the hash.
      if (!subject.body && current.lastChild?.textContent === inputs.farJump.tailIdentityAnchor) {
        subject.body = now
        subject.source = current
        const text = current.textContent
        bodyHash(text)
          .then((hash) => {
            if (hash !== subject.expectedBody)
              throw new Error(`Fixture body SHA-256 mismatch: ${hash}`)
            subject.hash = hash
            subject.verified = performance.now()
          })
          .catch(fail)
      }
      const layout = layoutObservation(subject, current, now)
      if (subject.source && current !== subject.source)
        throw new Error('Unexpected document change after loading complete body')
      if (subject.source && layout && !subject.layout) {
        subject.layout = now
        subject.layoutProof = layout
      }
      if (
        subject.api &&
        subject.hash &&
        (subject.verifiedOnly || (subject.first && subject.layout))
      ) {
        subject.final = current
        probe.opened = true
        return
      }
    }
    requestAnimationFrame(() => tickOpen(subject))
  } catch (error) {
    fail(error)
  }
}

probe.open = (
  id,
  { early = false, verifiedOnly = false, expectedBody = manifest.bodyTextSha256 } = {},
) => {
  probe.error = null
  probe.opened = probe.jumped = false
  interaction = undefined
  probe.earlyWindow = probe.noEarlyWindow = false
  const subject = (run = {
    id,
    early,
    expectedBody,
    verifiedOnly,
    previousToken: documentState()?.documentToken,
    start: performance.now(),
  })
  handle.documents
    .open(id)
    .then((ok) => {
      if (!ok)
        throw new Error(
          'Production open did not succeed: ' + (window.__aidocs?.getStatus() ?? 'no status'),
        )
      subject.api = performance.now()
    })
    .catch(fail)
  requestAnimationFrame(() => tickOpen(subject))
}

probe.reset = async () => {
  const previous = documentState()?.documentToken
  if (!(await handle.documents.new()))
    throw new Error('Could not close fixture into a new blank document')
  for (let i = 0; i < 120; i++) {
    const active = documentState()
    if (active?.id?.startsWith('blank-') && active.documentToken !== previous) return
    await new Promise(requestAnimationFrame)
  }
  throw new Error('Blank document was not activated before warm reopen')
}

function intersectsViewport(el, viewport) {
  if (!el?.checkVisibility({ visibilityProperty: true, opacityProperty: true })) return false
  const box = el?.getBoundingClientRect()
  const paneBox = viewport.getBoundingClientRect()
  if (!box || box.width <= 0 || box.height <= 0) return false
  const x1 = Math.max(box.left, paneBox.left)
  const x2 = Math.min(box.right, paneBox.right)
  const y1 = Math.max(box.top, paneBox.top)
  const y2 = Math.min(box.bottom, paneBox.bottom)
  // Native page sheets deliberately use pointer-events:none. Use visible paper
  // geometry here, not an input hit test on the decorative background.
  return x2 - x1 >= 1 && y2 - y1 >= 1
}

function endPage(subject) {
  const viewport = pane()
  const reject = (reason) => {
    subject.destinationPending = reason
    return null
  }
  if (!viewport || Math.abs(viewport.scrollHeight - viewport.clientHeight - viewport.scrollTop) > 2)
    return reject('viewport is not at its current scroll extent')
  const actual = pages()
  if (actual.current !== (actual.total ?? run.layoutProof.pages))
    return reject('page status does not point to the tail')
  const type = viewType()
  const tail =
    type === 'native'
      ? editor()?.view.nodeDOM(subject.source.content.size - subject.source.lastChild.nodeSize)
      : anchorElement(inputs.farJump.tailIdentityAnchor)
  if (!tail || tail.textContent !== inputs.farJump.tailIdentityAnchor)
    return reject('tail paragraph not rendered')
  let paper
  if (type === 'model-viewport') {
    paper = tail.closest('.ProseMirror')?.parentElement?.parentElement
  } else {
    const sheets = tail.closest('.page-wrap')?.querySelector('.page-sheets')
    paper = sheets?.lastElementChild
    if (!paper) return reject('native final paper geometry missing')
    const rect = paper.getBoundingClientRect()
    const y = tail.getBoundingClientRect().top
    if (y < rect.top - 2 || y > rect.bottom + 2)
      return reject(
        `tail paragraph y=${y} is outside the final native paper [${rect.top}, ${rect.bottom}]`,
      )
  }
  if (!paper || !intersectsViewport(paper, viewport) || doc() !== subject.source) {
    const rect = paper?.getBoundingClientRect()
    const viewportRect = viewport.getBoundingClientRect()
    return reject(
      `tail paper is not visible: [${rect?.top}, ${rect?.bottom}] in viewport [${viewportRect.top}, ${viewportRect.bottom}]`,
    )
  }
  subject.destinationPending = undefined
  return {
    ...actual,
    route: type,
    top: viewport.scrollTop,
    height: viewport.scrollHeight,
    tail: tail.textContent,
  }
}

function tickJump(subject) {
  if (subject !== interaction || probe.error) return
  try {
    const now = performance.now()
    if (documentState()?.documentToken !== run.token || doc() !== subject.source)
      throw new Error('Document changed unexpectedly during navigation')
    const destination = endPage(subject)
    if (destination) {
      subject.frames = (subject.frames ?? 0) + 1
      if (subject.frames >= 2 && !subject.arrived) {
        subject.arrived = now
        subject.destination = destination
      }
    } else subject.frames = 0
    const layout = subject.edited
      ? layoutObservation(subject, subject.source, now)
      : run.layoutProof
    if (layout && destination && subject.arrived && (!subject.edited || subject.hash)) {
      subject.settled = now
      subject.layoutProof = layout
      subject.finalDestination = destination
      probe.jumped = true
      return
    }
    requestAnimationFrame(() => tickJump(subject))
  } catch (error) {
    fail(error)
  }
}

probe.jump = (edited) => {
  if (!probe.opened || !pane() || Math.abs(pane().scrollTop) > 2)
    throw new Error('Jump setup did not leave the document at the top')
  if (!edited) interaction = { source: doc(), edited: false }
  const subject = interaction
  subject.start = performance.now()
  subject.pendingAtDispatch =
    viewType() === 'model-viewport' ? pending() : nativePublishedDoc !== subject.source
  subject.extentAtDispatch = pane().scrollHeight - pane().clientHeight
  pane().scrollTop = pane().scrollHeight
  requestAnimationFrame(() => tickJump(subject))
}

probe.armEditAndJump = () => {
  const marker = 'FVP1-EDIT-START'
  const el = anchorElement(marker)
  if (!hitText(el)) throw new Error('Start edit target is not hit-testable')
  const before = el.textContent
  const match = handle.inspection.find(before).matches
  if (match.length !== 1) throw new Error('Start edit paragraph is not unique')
  handle.inspection.locate({ ...match[0], from: match[0].to }, { focus: true })
  const selection = editor().state.selection
  if (
    !selection.empty ||
    selection.$head.parent.textContent !== before ||
    selection.$head.parentOffset !== before.length
  )
    throw new Error('Could not position the edit caret at the agreed offset')
  const pristine = doc()
  const after = before + inputs.probeText
  const expected = pristine.textContent.replace(before, after)
  const subject = (interaction = { edited: true })
  document.addEventListener(
    'keydown',
    function record(event) {
      if (!event.isTrusted || event.key !== inputs.probeText) return
      document.removeEventListener('keydown', record, true)
      subject.keydown = performance.now()
    },
    true,
  )
  const tick = () => {
    try {
      const now = performance.now()
      const current = doc()
      const selected = editor()?.state.selection?.$head
      const target = el.isConnected ? el : anchorElement(marker)
      if (
        subject.keydown &&
        current !== pristine &&
        selected?.parent.textContent === after &&
        selected.parentOffset === after.length &&
        target?.textContent === after &&
        hitText(target)
      ) {
        subject.editVisible = now
        subject.source = current
        // Dispatch the jump in the very frame that verified the visible edit, before hashing.
        probe.jump(true)
        if (current.textContent !== expected)
          throw new Error('Edit changed content outside the fixed insertion')
        bodyHash(expected)
          .then((hash) => {
            subject.hash = hash
            subject.verified = performance.now()
          })
          .catch(fail)
      } else requestAnimationFrame(tick)
    } catch (error) {
      fail(error)
    }
  }
  requestAnimationFrame(tick)
}

const delta = (end, start) => (end !== undefined && start !== undefined ? end - start : undefined)
probe.read = () => ({
  error: probe.error,
  noEarlyWindow: probe.noEarlyWindow,
  workloads: workloads.read(),
  metrics: run
    ? {
        openApi: delta(run.api, run.start),
        firstVisible: delta(run.first, run.start),
        semanticBody: delta(run.body, run.start),
        layoutSettled: delta(run.layout, run.start),
        ...(run.verifiedOnly ? { verifiedSavedRevision: delta(run.verified, run.start) } : {}),
      }
    : undefined,
  documentToken: run?.token,
  bodySha256: run?.hash,
  layout: run?.layoutProof,
  current: {
    ...pages(),
    route: viewType(),
    busy: pending(),
    fonts: document.fonts.status,
    height: pane()?.scrollHeight,
    top: pane()?.scrollTop,
    sourceTail: doc()?.lastChild?.textContent,
  },
  jumpMetrics: interaction
    ? {
        lastPageVisible: delta(interaction.arrived, interaction.start),
        ...(interaction.edited
          ? { settledEditedDestination: delta(interaction.settled, interaction.start) }
          : {}),
      }
    : undefined,
  interaction: interaction
    ? {
        pendingAtDispatch: interaction.pendingAtDispatch,
        dispatchExtent: interaction.extentAtDispatch,
        keyToVisibleMs: delta(interaction.editVisible, interaction.keydown),
        visibleToJumpMs: delta(interaction.start, interaction.editVisible),
        destination: interaction.destination,
        destinationPending: interaction.destinationPending,
        finalDestination: interaction.finalDestination,
        editedBodySha256: interaction.hash,
        layout: interaction.layoutProof,
      }
    : undefined,
})

const workloads = installWorkloads({
  probe,
  editor,
  doc,
  pane,
  viewType,
  pending,
  pages,
  documentState,
  anchorElement,
  hitText,
  bodyHash,
  layoutObservation,
  inputs,
  manifest,
  handle: () => handle,
  currentOpen: () => run,
  publishedCurrent: () => {
    nativePassObserved()
    return nativePublishedDoc === doc()
  },
})

let savedBytes
probe.loadSaved = async (id) => {
  const response = await fetch('./saved/' + id)
  if (!response.ok) throw new Error('Serialized output unavailable to the clean session')
  savedBytes = await response.arrayBuffer()
}
host.documents = {
  openDocument: async (id) => ({
    id,
    name: 'fixture-v1.docx',
    data: savedBytes && id.startsWith('saved-') ? savedBytes.slice(0) : data.slice(0),
  }),
  saveDocument: (request) => workloads.onSave(request),
  newDocument: async () => ({ id: 'blank-' + ++blank, name: 'Benchmark blank.docx' }),
}
try {
  handle = await mountDocsEditor(document.getElementById('root'), { host, language: 'en' })
  await handle.ready
  probe.ready = true
} catch (error) {
  fail(error)
}
