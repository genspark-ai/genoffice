// Worker side of a film: shuts what a script has no use for, then answers the host's requests
// for frames and sound. The film script is appended after this text (see runner.ts).
/* eslint-disable */
const __post = self.postMessage.bind(self)
const __listen = self.addEventListener.bind(self)
;(() => {
  const shut = [
    'fetch',
    'XMLHttpRequest',
    'WebSocket',
    'WebSocketStream',
    'EventSource',
    'WebTransport',
    'importScripts',
    'indexedDB',
    'caches',
    'Worker',
    'SharedWorker',
    'BroadcastChannel',
    'RTCPeerConnection',
    'RTCDataChannel',
    'Notification',
    'postMessage',
    'addEventListener',
    'onmessage',
    'close',
    'navigator',
    'location',
    'FileReader',
    'FileReaderSync',
    'CacheStorage',
    'IDBFactory',
    'MessageChannel',
    'MessagePort',
    'createImageBitmap',
    'ImageDecoder',
    'VideoDecoder',
    'AudioDecoder',
    'VideoEncoder',
    'AudioEncoder',
    'setInterval',
    'setTimeout',
    'queueMicrotask',
    'requestAnimationFrame',
    'reportError',
    'URL',
    'Blob',
  ]
  for (const name of shut) {
    for (let o = self; o && o !== Object.prototype; o = Object.getPrototypeOf(o)) {
      if (!Object.prototype.hasOwnProperty.call(o, name)) continue
      try {
        delete o[name]
      } catch {}
      if (name in o) {
        try {
          Object.defineProperty(o, name, { value: undefined, writable: false, configurable: false })
        } catch {}
      }
    }
  }
})()

const __FADE = 0.2

function __serve(film) {
  let canvas, ctx, kit, W, H, scale, plan, views, under
  const fail = (id, e) =>
    __post({
      id,
      error: String((e && e.message) || e),
      stack: String((e && e.stack) || '').slice(0, 600),
    })
  const sceneAt = (t) => {
    let i = 0
    plan.scenes.forEach((s, n) => {
      if (t >= s.start) i = n
    })
    return i
  }
  const paint = (i, t) => {
    ctx.save()
    try {
      film.scenes[i](t - plan.scenes[i].start, kit, views[i])
    } catch (e) {
      throw new Error(`scene ${i + 1}: ${(e && e.message) || e}`)
    } finally {
      ctx.restore()
    }
  }
  const clear = () => {
    ctx.setTransform(scale, 0, 0, scale, 0, 0)
    ctx.globalAlpha = 1
    ctx.globalCompositeOperation = 'source-over'
    ctx.filter = 'none'
    ctx.fillStyle = '#000000'
    ctx.fillRect(0, 0, W, H)
  }
  const captions = (t) => {
    for (const s of plan.scenes)
      for (const l of s.lines)
        if (t >= l.start - 0.05 && t < l.end + 0.12)
          kit._caption(
            l.say,
            l.mark,
            plan.accent,
            Math.min((t - l.start + 0.05) / 0.1, (l.end + 0.12 - t) / 0.1),
          )
  }
  __listen('message', (ev) => {
    const m = ev.data
    try {
      if (m.type === 'open') {
        W = m.width
        H = m.height
        scale = m.scale
        plan = m.plan
        canvas = new OffscreenCanvas(Math.round(W * scale), Math.round(H * scale))
        ctx = canvas.getContext('2d', { alpha: false })
        under = new OffscreenCanvas(canvas.width, canvas.height)
        kit = makeKit(ctx, W, H, m.pictures || {})
        if (!Array.isArray(film.scenes) || film.scenes.some((f) => typeof f !== 'function'))
          throw new Error('film needs scenes: one function (t, k, s) for each scene')
        if (film.scenes.length !== plan.scenes.length)
          throw new Error(
            `film.scenes has ${film.scenes.length} functions for ${plan.scenes.length} scenes`,
          )
        views = plan.scenes.map((s, index) => ({
          index,
          length: s.end - s.start,
          pictures: s.pictures.slice(),
          lines: s.lines.map((l) => ({ at: l.start - s.start, end: l.end - s.start, say: l.say })),
        }))
        __post({ id: m.id, seconds: plan.seconds, sound: typeof film.sound === 'function' })
      } else if (m.type === 'frame') {
        const audit = kit._audit(!!m.audit)
        const i = sceneAt(m.t)
        const mixed = i > 0 ? (m.t - plan.scenes[i].start) / __FADE : 1
        clear()
        paint(i, m.t)
        const found = m.audit ? audit.map((box) => ({ ...box, scene: i + 1 })) : undefined
        if (mixed < 1) {
          // the scene arriving is drawn first so its text is the text checked, then laid over
          // the one leaving
          const over = under.getContext('2d')
          over.globalCompositeOperation = 'copy'
          over.drawImage(canvas, 0, 0)
          kit._audit(false)
          clear()
          paint(i - 1, m.t)
          ctx.setTransform(1, 0, 0, 1, 0, 0)
          ctx.globalAlpha = Math.max(0, mixed)
          ctx.drawImage(under, 0, 0)
          ctx.globalAlpha = 1
        }
        if (m.captions !== false) captions(m.t)
        const bitmap = canvas.transferToImageBitmap()
        __post({ id: m.id, bitmap, audit: found }, [bitmap])
      } else if (m.type === 'sound') {
        const mix = makeMix(plan.seconds)
        if (typeof film.sound === 'function')
          film.sound(
            mix,
            plan.scenes.map((s) => ({
              start: s.start,
              end: s.end,
              lines: s.lines.map((l) => ({ at: l.start, end: l.end, say: l.say })),
            })),
          )
        __post({ id: m.id, L: mix.L, R: mix.R }, [mix.L.buffer, mix.R.buffer])
      }
    } catch (e) {
      fail(m.id, e)
    }
  })
  __post({ ready: true })
}
