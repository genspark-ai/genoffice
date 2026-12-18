/* global document, requestAnimationFrame, window */

// A bounded editor is nested in a surface and a clip inside the actual paper.
export function modelPaperFor(element) {
  const viewport = element.closest('[data-model-viewport]')
  if (!viewport) return null
  for (
    let paper = element.closest('.ProseMirror');
    paper && paper !== viewport;
    paper = paper.parentElement
  ) {
    if (paper.parentElement?.parentElement === viewport) return paper
  }
  return null
}

const tableWidths = new Set([
  'gridWidthsPx',
  'colWidthsPct',
  'widthPct',
  'widthPx',
  'widthTwips',
  'tblAutoFit',
  'tblAutoFitEdited',
])
const cellWidths = new Set(['colwidth', 'widthPct', 'widthTwips'])

/** Column drag may fix an AutoFit grid. Everything else is authored content. */
export function tableShape(node, resize = false) {
  const type = node.type.name
  const widths =
    type === 'docTable'
      ? tableWidths
      : type === 'docTableCell' || type === 'docTableHeader'
        ? cellWidths
        : null
  const attrs = Object.fromEntries(
    Object.entries(node.attrs).filter(([key]) => !resize || !widths?.has(key)),
  )
  const children = []
  node.forEach((child) => children.push(tableShape(child, resize)))
  return {
    type,
    attrs,
    children,
    ...(!node.isText || resize ? { marks: node.marks.map((mark) => mark.toJSON()) } : {}),
    ...(resize && node.isText ? { text: node.text } : {}),
  }
}

// Timing and correctness live in the renderer. The host driver sends trusted inputs.
export function installWorkloads(env) {
  const {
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
    publishedCurrent,
  } = env
  const edit = inputs.probeText
  const pendingKind = () => {
    if (viewType() === 'model-viewport') return pending() ? 'model-viewport' : null
    if (doc()?.lastChild?.textContent !== inputs.farJump.tailIdentityAnchor) return 'phased-body'
    return publishedCurrent() ? null : 'native-pagination'
  }
  const now = () => performance.now()
  const frame = () => new Promise(requestAnimationFrame)
  let target
  let clock
  let early
  let wheel
  let table
  let save
  const measurements = {}
  const evidence = {}

  function insist(test, message) {
    if (!test) throw new Error(message)
  }

  function anchor(marker) {
    const live = editor()
    // Resolve an already known native target through ProseMirror, avoiding a full DOM scan per frame.
    if (
      target?.marker === marker &&
      target.node?.isConnected &&
      target.node.textContent.includes(marker) &&
      (viewType() === 'native' || hitText(target.node))
    )
      return target.node
    if (
      live &&
      viewType() === 'native' &&
      target?.marker === marker &&
      target.position !== undefined
    ) {
      const node = live.view.nodeDOM(target.position)
      if (node?.textContent.includes(marker)) return node
    }
    return anchorElement(marker)
  }

  async function until(test, message, timeout = 8000) {
    const deadline = now() + timeout
    for (;;) {
      const found = test()
      if (found) return found
      insist(now() < deadline, message)
      await frame()
    }
  }

  function unique(marker) {
    const matches = env.handle().inspection.find(marker, { matchCase: true }).matches
    insist(matches.length === 1, `Expected one model match for ${marker}, got ${matches.length}`)
    return matches[0]
  }

  function selected() {
    return editor().state.selection
  }

  function insideCaret(el) {
    const focus = window.getSelection()?.focusNode
    return Boolean(el && focus && el.contains(focus) && hitText(el))
  }

  function caretAt(text, offset) {
    const sel = selected()
    return sel.empty && sel.$head.parent.textContent === text && sel.$head.parentOffset === offset
  }

  function ensureSameDocument(token) {
    insist(documentState()?.documentToken === token, 'Active document changed during input')
  }

  function textPoint(el, end = false) {
    if (!el) return null
    const range = document.createRange()
    range.selectNodeContents(el)
    const rects = [...range.getClientRects()]
    if (end) rects.reverse()
    for (const box of rects) {
      if (box.width < 2 || box.height < 2) continue
      const y = (box.top + box.bottom) / 2
      const x = end ? box.right - 0.25 : (box.left + box.right) / 2
      if (el.contains(document.elementFromPoint(x, y))) return { x, y }
    }
    return null
  }

  async function prepare(marker, offset = 'end') {
    const match = unique(marker)
    const point = doc().resolve(match.from)
    const text = point.parent.textContent
    const from = offset === 'end' ? point.end() : point.start()
    target = { marker, text, from, position: point.before(), token: documentState().documentToken }
    env.handle().inspection.locate({ ...match, from, to: from }, { focus: true })
    // SDK locate is setup. Require both model position and the mapped visible caret.
    const el = await until(() => {
      const node = anchor(marker)
      return caretAt(text, offset === 'end' ? text.length : 0) && insideCaret(node) && node
    }, `Could not place a visible caret at ${marker}`)
    target.node = el
    return textPoint(el)
  }

  function arm(key, eventName = 'keydown') {
    insist(!clock?.listener, 'Previous trusted input has not arrived')
    const sample = { key, eventName, token: documentState()?.documentToken }
    sample.listener = (event) => {
      if (!event.isTrusted || (key !== null && event.key.toLowerCase() !== key.toLowerCase()))
        return
      sample.started = now()
      if (early) sample.pendingAtInput = pendingKind()
      document.removeEventListener(eventName, sample.listener, true)
      sample.listener = null
      if (
        manifest.targetRows !== undefined &&
        table?.beforeWidth !== undefined &&
        eventName === 'mouseup'
      ) {
        sample.resize = frame().then(() => observeTableResize(sample))
        void sample.resize.catch(() => {})
      }
    }
    document.addEventListener(eventName, sample.listener, true)
    clock = sample
  }

  async function keyResult(kind) {
    const item = clock
    insist(item?.started !== undefined, `Did not see trusted input for ${kind}`)
    const elapsed = await until(() => {
      ensureSameDocument(item.token)
      const sel = selected()
      const active = target && anchor(target.marker)
      const nextText = target.text + edit
      if (kind === 'type' || kind === 'join') {
        if (
          caretAt(nextText, nextText.length) &&
          active?.textContent === nextText &&
          insideCaret(active) &&
          (kind !== 'join' || doc().eq(target.typed))
        )
          return { ms: now() - item.started }
      } else if (kind === 'split') {
        const depth = sel.$head.depth
        const parent = sel.$head.node(depth - 1)
        const i = sel.$head.index(depth - 1)
        const focus = window.getSelection()?.focusNode
        const visible =
          focus?.parentElement?.closest('p,h1,h2,h3,h4,h5,h6') ??
          (focus?.matches?.('p,h1,h2,h3,h4,h5,h6') ? focus : null)
        if (
          caretAt('', 0) &&
          i > 0 &&
          parent.child(i - 1).textContent === nextText &&
          doc().childCount === target.pristine.childCount + 1 &&
          active?.textContent === nextText &&
          visible?.textContent === '' &&
          visible.closest('.editor-scroll') &&
          visible.getBoundingClientRect().height > 0
        )
          return { ms: now() - item.started }
      } else if (kind === 'breakCaret' || kind === 'breakSelection') {
        const head = sel.$head
        const node = anchorElement('FVP1-BREAK-AFTER')
        const expected = target.breakAfter
        if (
          doc() === target.pristine &&
          node?.textContent === expected &&
          insideCaret(node) &&
          head.parent.textContent === expected &&
          (kind === 'breakCaret'
            ? sel.empty && head.parentOffset === 0
            : !sel.empty &&
              head.parentOffset === 1 &&
              doc().textBetween(sel.from, sel.to) === expected[0])
        )
          return { ms: now() - item.started }
      }
      return null
    }, `Wrong document content, caret, selection or visible frame after ${kind}: ${target.marker}`)
    measurements[kind] = elapsed.ms
    if (kind === 'type') {
      target.typed = doc()
      if (target.pristine) {
        const original = target.pristine.textContent
        insist(
          doc().textContent === original.replace(target.text, (next) => next + edit),
          'Typing changed more than the intended text',
        )
        insist(doc().childCount === target.pristine.childCount, 'Typing changed body structure')
      }
    }
    return elapsed
  }

  async function restored() {
    await frame()
    const active = anchor(target.marker)
    const same =
      target.pristine?.eq(doc()) ??
      (active?.textContent === target.text &&
        doc()?.lastChild?.textContent === inputs.farJump.tailIdentityAnchor &&
        (await bodyHash(doc().textContent)) === manifest.bodyTextSha256)
    if (
      !same ||
      active?.textContent !== target.text ||
      !insideCaret(active) ||
      !caretAt(target.text, target.text.length)
    )
      return false
    ensureSameDocument(target.token)
    measurements.undo = now() - clock.started
    evidence.restored = true
    return true
  }

  function earlyProbe() {
    const active = documentState()
    const open = env.currentOpen()
    if (active?.id !== open?.id || !doc()) return null
    const pending = pendingKind()
    const el = anchorElement('FVP1-EDIT-START')
    const point = pending && editor().isEditable && textPoint(el, true)
    if (!point) return null
    target = {
      marker: 'FVP1-EDIT-START',
      text: el.textContent,
      node: el,
      token: active.documentToken,
    }
    early = { observed: pending }
    return point
  }

  async function settleEarly() {
    if (!clock.pendingAtInput) {
      probe.noEarlyWindow = true
      throw new Error('No pending layout at actual trusted input dispatch')
    }
    const item = clock
    const result = await until(
      () => {
        ensureSameDocument(item.token)
        const current = doc()
        const layout = layoutObservation(early, current, now())
        if (layout && current.lastChild?.textContent === inputs.farJump.tailIdentityAnchor)
          return { layout, source: current, ms: now() - item.started }
        return null
      },
      'Edited document did not reach a verified settled layout',
      85000,
    )
    const text = result.source.textContent
    const modified = target.text + edit
    insist(
      text.includes(modified) && text.split(modified).length === 2,
      'Pending edit was lost or repeated',
    )
    insist(
      (await bodyHash(text.replace(modified, target.text))) === manifest.bodyTextSha256,
      'A pending edit changed or truncated the remaining body',
    )
    measurements.editedLayoutSettled = result.ms
    evidence.layout = result.layout
    evidence.pendingAtInput = item.pendingAtInput
  }

  function startWheel() {
    const viewport = pane()
    insist(viewport && hitText(anchor(target.marker)), 'Wheel start anchor is not visible')
    const subject = (wheel = {
      startTop: viewport.scrollTop,
      token: target.token,
      source: doc(),
      inputs: [],
      frames: [],
      longTasks: [],
    })
    const active = (event) => {
      if (event.isTrusted && viewport.contains(event.target)) {
        subject.inputs.push({ time: now(), dy: event.deltaY, mode: event.deltaMode })
      }
    }
    const longObserver = new PerformanceObserver((list) => {
      subject.longTasks.push(...list.getEntries().map((e) => [e.startTime, e.duration]))
    })
    longObserver.observe({ type: 'longtask' })
    document.addEventListener('wheel', active, { capture: true, passive: true })
    subject.stop = () => {
      document.removeEventListener('wheel', active, true)
      subject.longTasks.push(...longObserver.takeRecords().map((e) => [e.startTime, e.duration]))
      longObserver.disconnect()
    }
    const tick = (timestamp) => {
      if (subject.done) return
      if (subject.inputs.length) {
        subject.frames.push(timestamp)
        if (viewport.scrollTop > subject.startTop + 1) {
          subject.firstScroll ??= now()
        }
      }
      requestAnimationFrame(tick)
    }
    requestAnimationFrame(tick)
  }

  async function finishWheel(scheduled) {
    await frame()
    await frame()
    await frame()
    const subject = wheel
    subject.done = true
    subject.stop()
    const end = now()
    const spec = inputs.wheel
    const viewport = pane()
    ensureSameDocument(subject.token)
    insist(
      scheduled.length === spec.eventCount && scheduled.every(Number.isFinite),
      'The input driver did not send the full wheel sequence',
    )
    insist(
      subject.inputs.length > 0 &&
        subject.inputs.every(({ dy, mode }) => dy > 0 && mode === 0) &&
        subject.inputs.reduce((sum, input) => sum + input.dy, 0) === spec.deltaY * spec.eventCount,
      `The page did not receive the intended trusted wheel motion (${subject.inputs.length} events)`,
    )
    insist(
      doc() === subject.source && subject.firstScroll && viewport.scrollTop > subject.startTop,
      'Wheel did not reach a new viewport in the same document revision',
    )
    const area = viewport.getBoundingClientRect()
    const center = document.elementFromPoint(area.left + area.width / 2, area.top + area.height / 2)
    insist(
      center?.closest('.page-wrap') && pages().current > 0,
      'No rendered document at wheel destination',
    )
    const start = subject.inputs[0].time
    const gaps = subject.frames.slice(1).map((at, i) => at - subject.frames[i])
    insist(gaps.length, 'Did not observe frames during wheel gesture')
    // Long Tasks reports tasks >= 50 ms. Zero means no task was reported, not zero main-thread work.
    measurements.wheelFirstScroll = subject.firstScroll - start
    measurements.wheelMaxFrameGap = Math.max(...gaps)
    measurements.wheelLongestTask = Math.max(
      0,
      ...subject.longTasks
        .filter(([at, duration]) => at < end && at + duration >= start)
        .map(([, duration]) => duration),
    )
    evidence.wheel = {
      driverDispatchMs: scheduled,
      events: subject.inputs.map(({ time, dy }) => [time - start, dy]),
      frameGaps: gaps,
      longTasks: subject.longTasks.length,
      from: subject.startTop,
      to: viewport.scrollTop,
      currentPage: pages().current,
      observerWindowMs: end - start,
    }
  }

  const pin = {
    top: 'FVP1-TABLE-TOP',
    first: 'FVP1-CELL-A',
    last: 'FVP1-CELL-B',
    resize: 'FVP1-RESIZE-CELL',
  }

  function paperAt(marker) {
    const el = anchor(marker)
    if (!el) return null
    const y = el.getBoundingClientRect().top + 1
    if (viewType() === 'model-viewport') {
      const page = modelPaperFor(el)
      return page?.style.top || null
    }
    const papers = el.closest('.page-wrap')?.querySelectorAll('.page-sheet')
    if (!papers?.length) return null
    return [...papers].findIndex((p) => {
      const r = p.getBoundingClientRect()
      return r.top <= y && y < r.bottom
    })
  }

  function cellAt(marker) {
    return anchor(marker)?.closest('td,th')
  }

  function modelTable(marker) {
    const match = unique(marker)
    const at = doc().resolve(match.from)
    for (let depth = at.depth; depth > 0; depth--) {
      if (at.node(depth).type.name === 'docTable') {
        return { node: at.node(depth), pos: at.before(depth), index: at.index(0) }
      }
    }
    throw new Error(`Marker is not in a real table: ${marker}`)
  }

  function expectedSelected(node) {
    const texts = []
    for (let i = 1; i < node.childCount; i++)
      node.child(i).forEach((cell) => texts.push(cell.textContent))
    return texts.sort()
  }

  async function crossPageSetup() {
    await prepare(pin.last)
    const lastPaper = paperAt(pin.last)
    const lastTop = pane().scrollTop
    await prepare(pin.first)
    const firstPaper = paperAt(pin.first)
    insist(
      firstPaper !== null &&
        lastPaper !== null &&
        firstPaper !== -1 &&
        lastPaper !== -1 &&
        firstPaper !== lastPaper,
      'The two target cells do not render on distinct pages',
    )
    const model = modelTable(pin.first)
    insist(
      modelTable(pin.last).pos === model.pos && modelTable(pin.resize).pos === model.pos,
      'Table anchors do not identify one table',
    )
    const firstCell = cellAt(pin.first)
    const firstPoint = textPoint(anchor(pin.first))
    insist(firstCell && firstPoint, 'First target cell is not visible')
    target.pristine = doc()
    table = {
      firstPaper,
      lastPaper,
      lastTop,
      firstPoint,
      model,
      original: doc(),
      token: target.token,
    }
    evidence.table = { firstPaper, lastPaper, rowCount: model.node.childCount }
    return firstPoint
  }

  function unchangedOutside() {
    const current = doc()
    const original = table.original
    insist(
      current.childCount === original.childCount,
      'Table operation changed top-level block structure',
    )
    for (let i = 0; i < original.childCount; i++)
      if (i !== table.model.index)
        insist(current.child(i).eq(original.child(i)), `Unrelated block changed: ${i}`)
    return current.child(table.model.index)
  }

  async function tableEdit() {
    const out = await keyResult('type')
    const current = unchangedOutside()
    insist(
      JSON.stringify(tableShape(current)) === JSON.stringify(tableShape(table.model.node)),
      'Table edit changed table geometry or merged cells',
    )
    insist(
      current.textContent ===
        table.model.node.textContent.replace(target.text, (next) => next + edit),
      'Table edit affected an unintended cell',
    )
    insist(cellAt(pin.first) && insideCaret(anchor(pin.first)), 'Table cell edit is not visible')
    measurements.tableEdit = out.ms
    delete measurements.type
  }

  function cellPoint(cell) {
    if (!cell) return null
    const bounds = cell.getBoundingClientRect()
    const text = cell.textContent
    const coordinates = [textPoint(cell.querySelector('p,h1,h2,h3,h4,h5,h6'))]
    for (const offsetX of [0.4, 0.25, 0.7])
      for (const offsetY of [0.3, 0.5, 0.7]) {
        coordinates.push({
          x: bounds.left + bounds.width * offsetX,
          y: bounds.top + bounds.height * offsetY,
        })
      }
    return (
      coordinates.find((point) => {
        if (!point || !cell.contains(document.elementFromPoint(point.x, point.y))) return false
        if (viewType() !== 'native') return true
        const location = editor().view.posAtCoords({ left: point.x, top: point.y })
        if (!location) return false
        for (const pos of [location.inside, location.pos]) {
          if (pos < 0) continue
          const at = doc().resolve(pos)
          for (let depth = at.depth; depth > 0; depth--) {
            const node = at.node(depth)
            if (node.type.spec.tableRole === 'cell' || node.type.spec.tableRole === 'header_cell') {
              if (node.textContent === text) return true
              break
            }
          }
        }
        return false
      }) ?? null
    )
  }

  function nextCellPoint() {
    const next = cellAt(pin.first)?.nextElementSibling
    const point = cellPoint(next)
    insist(point, 'No adjacent visible cell with the expected mapped position')
    return point
  }

  async function verifyDragStarted() {
    await until(() => {
      const sel = selected()
      return sel.$anchorCell?.nodeAfter?.textContent.includes(pin.first) && !!sel.$headCell
    }, 'Pointer did not establish a cell selection before scrolling')
  }

  async function revealLastWhileDragging() {
    // Move the real viewport under a held pointer, without changing model selection.
    pane().scrollTop = table.lastTop
    return until(
      () => cellPoint(anchorElement(pin.last)?.closest('td,th')),
      'Could not reveal the last cell while dragging',
    )
  }

  async function tableSelection() {
    const sample = clock
    const expected = expectedSelected(table.model.node)
    const result = await until(() => {
      ensureSameDocument(table.token)
      const selection = selected()
      if (
        !sample?.started ||
        !selection.$anchorCell ||
        !selection.$headCell ||
        !selection.$anchorCell.nodeAfter?.textContent.includes(pin.first) ||
        !selection.$headCell.nodeAfter?.textContent.includes(pin.last)
      )
        return null
      const last = cellAt(pin.last)
      if (!last?.classList.contains('selectedCell')) return null
      const actual = []
      selection.forEachCell((node) => actual.push(node.textContent))
      return { at: now(), actual: actual.sort() }
    }, 'Dragging did not create the expected visible table cell selection')
    insist(doc() === table.original, 'Selection changed table content')
    insist(
      JSON.stringify(result.actual) === JSON.stringify(expected),
      'Selected cells differ from the exact expected rectangle',
    )
    evidence.table.selectedCells = result.actual.length
    measurements.tableSelection = result.at - sample.started
  }

  async function resizeSetup() {
    await prepare(pin.resize)
    const cell = cellAt(pin.resize)
    insist(cell, 'Resize cell is not rendered')
    const rect = cell.getBoundingClientRect()
    const paneArea = pane().getBoundingClientRect()
    const point = { x: rect.right - 1, y: Math.max(rect.top + 3, paneArea.top + 5) }
    insist(
      cell.contains(document.elementFromPoint(point.x, point.y)),
      'Resize boundary is not hit-testable',
    )
    const at = doc().resolve(unique(pin.resize).from)
    let depth = at.depth
    while (depth > 0 && !('colwidth' in at.node(depth).attrs)) depth--
    insist(
      depth > 0 && at.node(depth).attrs.colspan === 1,
      'Resize target must be one logical grid column',
    )
    // Resolve the authored column even when earlier rows span into this row.
    const columns = []
    let resizeColumn
    at.node(depth - 2).forEach((row, _, rowIndex) => {
      let column = 0
      row.forEach((modelCell, __, cellIndex) => {
        while (columns[column] > rowIndex) column++
        if (rowIndex === at.index(depth - 2) && cellIndex === at.index(depth - 1))
          resizeColumn = column
        const span = modelCell.attrs.colspan ?? 1
        for (let i = column; i < column + span; i++)
          columns[i] = rowIndex + (modelCell.attrs.rowspan ?? 1)
        column += span
      })
    })
    insist(resizeColumn !== undefined, 'Resize target has no authored column')
    if (manifest.targetRows !== undefined)
      insist(
        table.model.node.childCount === manifest.targetRows,
        'Scale fixture has the wrong target table size',
      )
    Object.assign(table, {
      beforeWidth: rect.width,
      beforeModelWidth:
        at.node(depth - 2).attrs.gridWidthsPx?.[resizeColumn] ??
        at.node(depth).attrs.colwidth?.[0] ??
        0,
      resizeCellPos: at.before(depth),
      resizeDepth: depth,
      resizeColumn,
    })
    return point
  }

  async function observeTableResize(sample) {
    let visible
    const result = await until(
      () => {
        ensureSameDocument(table.token)
        const current = doc()
        const state = layoutObservation(table, current, now())
        const bounds = cellAt(pin.resize)?.getBoundingClientRect()
        const width = bounds?.width
        const modelWidth =
          current.child(table.model.index).attrs.gridWidthsPx?.[table.resizeColumn] ??
          current.nodeAt(table.resizeCellPos)?.attrs.colwidth?.[0]
        const changed =
          sample?.started &&
          current !== table.original &&
          width > table.beforeWidth + 1 &&
          modelWidth > table.beforeModelWidth
        const at = now()
        if (manifest.targetRows !== undefined) {
          if (!changed) visible = undefined
          else if (
            !visible ||
            Math.abs(visible.left - bounds.left) >= 0.5 ||
            Math.abs(visible.width - width) >= 0.5
          ) {
            visible = { left: bounds.left, width, since: at }
          }
        }
        if (changed && state) return { at, width, modelWidth, state }
        return null
      },
      'Column drag did not produce a wider rendered cell in a settled edited revision',
      85000,
    )
    const next = unchangedOutside()
    insist(
      next.textContent === table.model.node.textContent &&
        JSON.stringify(tableShape(next, true)) ===
          JSON.stringify(tableShape(table.model.node, true)),
      'Resizing changed cell text, marks or merged spans',
    )
    measurements.tableResize = result.at - sample.started
    if (visible) measurements.tableWidthVisible = visible.since - sample.started
    if (manifest.targetRows !== undefined) {
      const work = performance.getEntriesByName('docs:layout:grid-publication').at(-1)
      if (work?.startTime >= sample.started) evidence.table.paginationWork = work.detail
    }
    Object.assign(evidence.table, {
      widthBefore: table.beforeWidth,
      widthAfter: result.width,
      modelWidthBefore: table.beforeModelWidth,
      modelWidthAfter: result.modelWidth,
      layout: result.state,
    })
  }

  async function tableResize() {
    await (clock.resize ?? observeTableResize(clock))
  }

  async function saveRequest() {
    const state = documentState()
    insist(state.dirty, 'Save setup did not create an unsaved edit')
    save = { start: now(), token: state.documentToken }
    const ok = await env.handle().documents.save()
    insist(
      ok && save.delivered !== undefined && save.committed !== undefined,
      'Production save did not receive a durable host acknowledgement',
    )
    ensureSameDocument(save.token)
    measurements.saveSerial = save.delivered - save.start
    measurements.saveCommit = save.committed - save.start
    evidence.save = {
      apiReturnMs: now() - save.start,
      before: target.text,
      edited: target.text + edit,
      token: save.token,
    }
  }

  async function onSave(request) {
    insist(save, 'Production save was not requested')
    save.delivered = now()
    const bytes = new Uint8Array(request.data)
    const parts = []
    for (let i = 0; i < bytes.length; i += 0x8000)
      parts.push(String.fromCharCode(...bytes.subarray(i, i + 0x8000)))
    const result = await window.docsPerfHost('save', btoa(parts.join('')))
    if (result.ok) save.committed = now()
    return result.ok
      ? { ok: true, committed: true, pending: false, document: request.document }
      : result
  }

  async function pdfExport() {
    const active = documentState()
    insist(active.dirty, 'PDF export requires an unsaved edit')
    const start = now()
    const ok = await window.__aidocs.exportPdfTo('benchmark-output.pdf')
    insist(ok, `Production PDF export failed: ${window.__aidocs.getStatus()}`)
    ensureSameDocument(active.documentToken)
    insist(documentState().dirty, 'PDF export unexpectedly saved the source document')
    evidence.exportBytesMs = now() - start
    const output = await window.docsPerfHost('validatePdf')
    insist(output.ok, output.error ?? 'PDF validation failed')
    measurements.pdfValidated = now() - start
    evidence.pdf = output
    evidence.unsavedEdit = target.text + edit
  }

  const api = {
    prepare,
    arm,
    keyResult,
    restored,
    earlyProbe,
    prepareEarlyClick: async () => {
      const node = anchor(target.marker)
      const point = textPoint(node, true)
      insist(point, 'Edit landmark is not hit-testable while pagination is pending')
      document.addEventListener(
        'pointerdown',
        function record(event) {
          if (!event.isTrusted) return
          early.clicked = !!event.target
            .closest('p,h1,h2,h3,h4,h5,h6')
            ?.textContent.includes(target.marker)
          document.removeEventListener('pointerdown', record, true)
        },
        true,
      )
      return point
    },
    earlyCaret: async () => {
      ensureSameDocument(target.token)
      insist(early.clicked, 'Trusted click missed the target paragraph')
      evidence.earlyClick = {
        initialPending: early.observed,
        offset: selected().$head.parentOffset,
        inTarget: selected().$head.parent.textContent === target.text,
      }
      // Clicking the paragraph is part of the journey, not a measured caret-position command.
      // Use the same explicit endpoint placement on both builds, then require the trusted key
      // to land while the layout is actually pending.
      await prepare('FVP1-EDIT-START')
    },
    settleEarly,
    markPristine: () => {
      target.pristine = doc()
    },
    setExpectedBreak: () => {
      const match = unique('FVP1-BREAK-AFTER')
      const after = doc().resolve(match.from)
      insist(
        after.parent.attrs.pageBreakBefore,
        'After anchor does not carry an authored page break',
      )
      target.breakAfter = after.parent.textContent
      target.pristine = doc()
    },
    startWheel,
    finishWheel,
    saveRequest,
    onSave,
    pdfExport,
    crossPageSetup,
    tableEdit,
    nextCellPoint,
    verifyDragStarted,
    revealLastWhileDragging,
    tableSelection,
    resizeSetup,
    tableResize,
    read: () => ({
      measurements,
      evidence,
      activeMarker: target?.marker,
      selection: target
        ? {
            kind: selected().constructor.name,
            headCell: selected().$headCell?.nodeAfter?.textContent.slice(0, 80),
            anchorCell: selected().$anchorCell?.nodeAfter?.textContent.slice(0, 80),
            offset: selected().$head.parentOffset,
            anchorOffset: selected().$anchor.parentOffset,
            text: selected().$head.parent.textContent?.slice(0, 100),
          }
        : null,
    }),
  }
  probe.workloads = api
  return api
}
