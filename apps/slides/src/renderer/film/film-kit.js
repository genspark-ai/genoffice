// The drawing and sound kit a film script is written against. Joined as text with the script
// into one worker source (see runner.ts), so nothing here is imported or exported.
/* eslint-disable */
const FILM_FONT =
  '"Noto Sans SC", "PingFang SC", "Microsoft YaHei", "Segoe UI", system-ui, sans-serif'
const FILM_RATE = 48000

/** Where the caption of the spoken line sits, and its size: under the picture's own text. */
function filmCaptionBand(W, H) {
  return H > W
    ? { y: Math.round(H * 0.7), h: Math.round(H * 0.085), size: Math.round(W * 0.044) }
    : { y: Math.round(H * 0.84), h: Math.round(H * 0.1), size: Math.round(H * 0.044) }
}

function makeKit(ctx, W, H, pictures) {
  const clamp = (x) => Math.min(1, Math.max(0, x))
  const mix = (a, b, p) => a + (b - a) * p
  const phase = (t, a, b) => (b <= a ? (t >= b ? 1 : 0) : clamp((t - a) / (b - a)))
  const ease = (t, a, b, power = 2.15) => {
    const x = phase(t, a, b)
    return x ** power / (x ** power + (1 - x) ** power)
  }
  const settle = (t, a, b) => 1 - (1 - phase(t, a, b)) ** 4
  const spring = (t, a, b, bounce = 0.35) => {
    const x = phase(t, a, b)
    if (x <= 0 || x >= 1) return x <= 0 ? 0 : 1
    return 1 - Math.exp(-mix(9, 3.5, clamp(bounce)) * x) * Math.cos(2.5 * Math.PI * x)
  }
  const pulse = (t, at, length = 0.4) => {
    const x = (t - at) / length
    return x < 0 || x > 1 ? 0 : (1 - x) ** 2
  }
  // blur and shadow sizes are device pixels whatever the transform
  const DPR = ctx.canvas ? ctx.canvas.width / W : 1
  const rgb = (hex) => {
    const h = hex.replace('#', '')
    const s = h.length === 3 ? h.replace(/./g, '$&$&') : h
    return [0, 2, 4].map((i) => parseInt(s.slice(i, i + 2), 16))
  }
  const color = (a, b, p) => {
    const [x, y] = [rgb(a), rgb(b)]
    return (
      '#' +
      x
        .map((v, i) =>
          Math.round(mix(v, y[i], clamp(p)))
            .toString(16)
            .padStart(2, '0'),
        )
        .join('')
    )
  }
  const ALIGN = { left: 0, center: 0.5, right: 1 }
  const noise = (n, seed = 1) => {
    const x = Math.sin(n * 127.1 + seed * 311.7) * 43758.5453
    return x - Math.floor(x)
  }
  const band = filmCaptionBand(W, H)
  // where text goes: clear of the caption band below and of a phone's own controls
  const safe =
    H > W
      ? { x: 64, y: Math.round(H * 0.07), w: W - 128, h: band.y - Math.round(H * 0.07) }
      : { x: 120, y: 80, w: W - 240, h: band.y - 80 }
  const audit = []
  let auditing = false
  // what a mask draws lies over the rest: its text is checked against its own only
  let layer = 0
  // inside at() and camera(): what leaves the frame there is cropped, not misplaced
  let moved = 0
  let layers = 0

  const font = (size, weight) => {
    ctx.font = `${weight} ${size}px ${FILM_FONT}`
    ctx.textBaseline = 'alphabetic'
    ctx.textAlign = 'left'
    ctx.fontKerning = 'normal'
  }
  const width = (str, size = 48, weight = 500) => {
    font(size, weight)
    return ctx.measureText(String(str)).width
  }
  const leftOf = (str, x, o) => x - (ALIGN[o.align] ?? 0.5) * width(str, o.size, o.weight)
  const norm = (o) => ({ size: 48, weight: 500, color: '#ffffff', align: 'center', alpha: 1, ...o })
  /** Where a box drawn under the current transform lands on the frame. */
  const seen = (box) => {
    const m = ctx.getTransform()
    const xs = []
    const ys = []
    for (const [px, py] of [
      [box.x, box.y],
      [box.x + box.w, box.y],
      [box.x, box.y + box.h],
      [box.x + box.w, box.y + box.h],
    ]) {
      xs.push((m.a * px + m.c * py + m.e) / DPR)
      ys.push((m.b * px + m.d * py + m.f) / DPR)
    }
    const x = Math.min(...xs)
    const y = Math.min(...ys)
    return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y }
  }
  const note = (str, box, alpha) => {
    let at = seen(box)
    if (moved) {
      const x = Math.max(0, at.x)
      const y = Math.max(0, at.y)
      at = { x, y, w: Math.min(W, at.x + at.w) - x, h: Math.min(H, at.y + at.h) - y }
    }
    if (alpha * ctx.globalAlpha > 0.5 && at.w > 2 && at.h > 2)
      audit.push({ text: str, layer, ...at })
  }
  const fillOf = (tone, left, w) => {
    if (!Array.isArray(tone)) return tone
    const g = ctx.createLinearGradient(left, 0, left + Math.max(1, w), 0)
    tone.forEach((c, i) => g.addColorStop(tone.length > 1 ? i / (tone.length - 1) : 0, c))
    return g
  }
  const shade = (o) => {
    if (o.glow) {
      ctx.shadowColor = o.glow
      ctx.shadowBlur = (o.glowSize ?? 24) * DPR
    } else if (o.shadow) {
      ctx.shadowColor = o.shadowColor ?? 'rgba(0,0,0,0.35)'
      ctx.shadowBlur = o.shadow * DPR
      ctx.shadowOffsetY = (o.shadow / 3) * DPR
    }
  }

  /** One line with its baseline at y. parts: [[substring, color], …] recolours exact substrings. */
  function text(str, x, y, opts) {
    const o = norm(opts)
    str = String(str)
    const left = leftOf(str, x, o)
    const w = width(str, o.size, o.weight)
    const box = { x: left, y: y - o.size * 0.86, w, h: o.size * 1.1 }
    if (o.alpha <= 0.004 || !str) return box
    if (auditing && !o.quiet) note(str, box, o.alpha)
    const pieces = []
    let at = 0
    const marks = (o.parts ?? [])
      .map(([word, tone]) => ({ i: str.indexOf(word), word, tone }))
      .filter((m) => m.i >= 0)
      .sort((a, b) => a.i - b.i)
    for (const m of marks) {
      if (m.i < at) continue
      if (m.i > at) pieces.push([str.slice(at, m.i), o.color, at])
      pieces.push([m.word, m.tone, m.i])
      at = m.i + m.word.length
    }
    if (at < str.length) pieces.push([str.slice(at), o.color, at])
    ctx.save()
    ctx.globalAlpha *= clamp(o.alpha)
    shade(o)
    for (const [piece, tone, i] of pieces) {
      font(o.size, o.weight)
      ctx.fillStyle = fillOf(tone, ...(o.across ?? [left, w]))
      ctx.fillText(piece, left + (i ? width(str.slice(0, i), o.size, o.weight) : 0), y)
    }
    ctx.restore()
    return box
  }

  const presence = (t, o) => {
    const rise = o.rise ?? 0.3
    const p = settle(t, o.start ?? 0, (o.start ?? 0) + rise)
    let alpha = p
    let dy = (1 - p) * (o.lift ?? 22)
    if (o.end != null) {
      const q = phase(t, o.end - (o.fall ?? 0.17), o.end)
      alpha *= 1 - q
      dy -= q * 10
    }
    return { alpha, dy }
  }

  /** A line that fades up at opts.start and leaves by opts.end (seconds). */
  function say(t, str, x, y, opts = {}) {
    const { alpha, dy } = presence(t, opts)
    if (alpha <= 0) return null
    return text(str, x, y + dy, { ...opts, alpha: alpha * (opts.alpha ?? 1) })
  }

  /**
   * A line whose words (or characters) arrive one after another and settle with a little
   * overshoot. opts.by 'word' | 'char'; opts.each seconds between units; opts.from 'below' |
   * 'above' | 'left' | 'right' | 'scale' | 'fade'; opts.start, opts.end as for say.
   */
  function type(t, str, x, y, opts = {}) {
    const o = norm(opts)
    str = String(str)
    const start = opts.start ?? 0
    if (t < start || !str) return null
    const by = opts.by ?? (/\s/.test(str.trim()) ? 'word' : 'char')
    const units = by === 'word' ? (str.match(/\S+\s*/g) ?? []) : Array.from(str)
    const each = opts.each ?? (by === 'word' ? 0.09 : 0.035)
    const rise = opts.rise ?? 0.5
    const from = opts.from ?? 'below'
    let leave = 1
    if (opts.end != null) leave = 1 - phase(t, opts.end - (opts.fall ?? 0.17), opts.end)
    if (leave <= 0) return null
    const left = leftOf(str, x, o)
    const w = width(str, o.size, o.weight)
    const box = { x: left, y: y - o.size * 0.86, w, h: o.size * 1.1 }
    const landed = start + (units.length - 1) * each + rise * 0.5
    if (auditing && t >= landed) note(str, box, leave * o.alpha)
    const toneAt = (i) => {
      for (const [word, tone] of o.parts ?? []) {
        const at = str.indexOf(word)
        if (at >= 0 && i >= at && i < at + word.length) return tone
      }
      return o.color
    }
    let i = 0
    units.forEach((unit, n) => {
      const s = start + n * each
      const at = i
      i += unit.length
      if (t < s || !unit.trim()) return
      const p = from === 'fade' ? 1 : spring(t, s, s + rise, opts.bounce)
      const alpha = phase(t, s, s + Math.min(0.18, rise)) * leave * o.alpha
      const ux = left + (at ? width(str.slice(0, at), o.size, o.weight) : 0)
      const uw = width(unit.trimEnd(), o.size, o.weight)
      const d = (1 - p) * o.size * (opts.travel ?? 0.7)
      ctx.save()
      if (from === 'scale') {
        ctx.translate(ux + uw / 2, y - o.size * 0.35)
        ctx.scale(mix(0.5, 1, p), mix(0.5, 1, p))
        ctx.translate(-(ux + uw / 2), -(y - o.size * 0.35))
      } else
        ctx.translate(
          from === 'left' ? -d : from === 'right' ? d : 0,
          from === 'below' ? d : from === 'above' ? -d : 0,
        )
      text(unit, ux, y, {
        ...o,
        parts: undefined,
        color: toneAt(at),
        across: [left, w],
        align: 'left',
        alpha,
        quiet: 1,
      })
      ctx.restore()
    })
    return box
  }

  /** One slot, successive reads: steps [[start, string], …]; each rolls up over the one before. */
  function rolling(t, steps, x, y, opts = {}) {
    const o = norm(opts)
    const { alpha, dy } = presence(t, { ...opts, start: steps[0][0] })
    if (alpha <= 0) return
    let cur = 0
    steps.forEach(([start], i) => {
      if (t >= start) cur = i
    })
    const [start, now] = steps[cur]
    const span = opts.span ?? 0.33
    if (cur === 0 || t >= start + span) return void text(now, x, y + dy, { ...o, alpha })
    const old = steps[cur - 1][1]
    const p = ease(t, start, start + span)
    const boxes = [old, now].map((s) => ({
      l: leftOf(String(s), x, o),
      w: width(s, o.size, o.weight),
    }))
    const l = Math.min(boxes[0].l, boxes[1].l) - 4
    const r = Math.max(boxes[0].l + boxes[0].w, boxes[1].l + boxes[1].w) + 4
    const top = y - o.size * 1.0
    const h = o.size * 1.35
    ctx.save()
    ctx.translate(0, dy)
    if (auditing)
      note(
        String(now),
        { x: boxes[1].l, y: y - o.size * 0.86, w: boxes[1].w, h: o.size * 1.1 },
        alpha,
      )
    ctx.beginPath()
    ctx.rect(l, top, r - l, h)
    ctx.clip()
    ctx.translate(0, -h * p)
    text(old, x, y, { ...o, alpha, quiet: 1 })
    ctx.translate(0, h)
    text(now, x, y, { ...o, alpha, quiet: 1 })
    ctx.restore()
  }

  /** Greedy line breaking for CJK and Latin; returns the lines. */
  function wrap(str, size, maxWidth, weight = 500) {
    const tokens =
      String(str).match(/[\u3000-\u9fff\uff00-\uffef]|[^\s\u3000-\u9fff\uff00-\uffef]+\s*|\s+/g) ??
      []
    const lines = []
    let line = ''
    for (const tok of tokens) {
      if (line && width((line + tok).trimEnd(), size, weight) > maxWidth) {
        lines.push(line.trimEnd())
        line = tok.trimStart()
      } else line += tok
    }
    if (line.trim()) lines.push(line.trimEnd())
    return lines
  }

  /** Wrapped lines from a first baseline at y; opts.maxWidth, opts.leading (default 1.4), opts.start for a staggered rise. */
  function paragraph(t, str, x, y, opts = {}) {
    const o = norm(opts)
    const lines = wrap(str, o.size, opts.maxWidth ?? W * 0.7, o.weight)
    lines.forEach((line, i) => {
      const at = y + i * o.size * (opts.leading ?? 1.4)
      if (opts.start == null) text(line, x, at, o)
      else say(t, line, x, at, { ...opts, start: opts.start + i * 0.08 })
    })
    return lines.length
  }

  function path(x, y, w, h, radius) {
    ctx.beginPath()
    if (radius) ctx.roundRect(x, y, w, h, Math.min(radius, Math.abs(w) / 2, Math.abs(h) / 2))
    else ctx.rect(x, y, w, h)
  }

  function rect(x, y, w, h, opts = {}) {
    const alpha = opts.alpha ?? 1
    if (alpha <= 0 || w === 0 || h === 0) return
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    path(x, y, w, h, opts.radius)
    shade(opts)
    if (opts.stroke) {
      ctx.strokeStyle = opts.stroke
      ctx.lineWidth = opts.lineWidth ?? 2
      ctx.stroke()
    }
    if (opts.color !== null && !(opts.stroke && !opts.color)) {
      ctx.fillStyle = fillOf(opts.color ?? '#ffffff', x, w)
      ctx.fill()
    }
    ctx.restore()
  }

  function line(x1, y1, x2, y2, opts = {}) {
    if ((opts.alpha ?? 1) <= 0) return
    ctx.save()
    ctx.globalAlpha *= clamp(opts.alpha ?? 1)
    ctx.strokeStyle = opts.color ?? '#ffffff'
    ctx.lineWidth = opts.width ?? 2
    ctx.lineCap = opts.cap ?? 'butt'
    ctx.beginPath()
    ctx.moveTo(x1, y1)
    ctx.lineTo(x2, y2)
    ctx.stroke()
    ctx.restore()
  }

  function circle(x, y, r, opts = {}) {
    if ((opts.alpha ?? 1) <= 0 || r <= 0) return
    ctx.save()
    ctx.globalAlpha *= clamp(opts.alpha ?? 1)
    ctx.beginPath()
    ctx.arc(x, y, r, 0, Math.PI * 2 * clamp(opts.sweep ?? 1))
    if (opts.stroke) {
      ctx.strokeStyle = opts.stroke
      ctx.lineWidth = opts.lineWidth ?? 2
      ctx.stroke()
    } else {
      ctx.fillStyle = opts.color ?? '#ffffff'
      ctx.fill()
    }
    ctx.restore()
  }

  /** A deck picture by id into a box. fit 'cover' (default) or 'contain'; zoom ≥ 1 about focus [fx, fy]. */
  function picture(id, x, y, w, h, opts = {}) {
    const img = pictures[id]
    const alpha = opts.alpha ?? 1
    if (!img || alpha <= 0 || w <= 0 || h <= 0) return !!img
    const [fx, fy] = opts.focus ?? [0.5, 0.5]
    const zoom = Math.max(1, opts.zoom ?? 1)
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    if (opts.shadow) {
      ctx.save()
      path(x, y, w, h, opts.radius)
      ctx.rect(x - W, y - H, w + 2 * W, h + 2 * H)
      ctx.clip('evenodd')
      path(x, y, w, h, opts.radius)
      shade(opts)
      ctx.fillStyle = '#000000'
      ctx.fill()
      ctx.restore()
    }
    path(x, y, w, h, opts.radius)
    ctx.clip()
    if (opts.fit === 'contain') {
      const s = Math.min(w / img.width, h / img.height)
      ctx.drawImage(
        img,
        x + (w - img.width * s) / 2,
        y + (h - img.height * s) / 2,
        img.width * s,
        img.height * s,
      )
    } else {
      const s = Math.max(w / img.width, h / img.height) * zoom
      const sw = w / s
      const sh = h / s
      ctx.drawImage(img, (img.width - sw) * fx, (img.height - sh) * fy, sw, sh, x, y, w, h)
    }
    ctx.restore()
    return true
  }

  /** A gradient veil so text reads on a photo: from one edge ('bottom' default) fading out. */
  function scrim(x, y, w, h, opts = {}) {
    const side = opts.side ?? 'bottom'
    const g =
      side === 'bottom'
        ? ctx.createLinearGradient(0, y + h, 0, y)
        : side === 'top'
          ? ctx.createLinearGradient(0, y, 0, y + h)
          : side === 'left'
            ? ctx.createLinearGradient(x, 0, x + w, 0)
            : ctx.createLinearGradient(x + w, 0, x, 0)
    const [r, gr, b] = rgb(opts.color ?? '#000000')
    g.addColorStop(0, `rgba(${r},${gr},${b},${opts.strength ?? 0.8})`)
    g.addColorStop(1, `rgba(${r},${gr},${b},0)`)
    ctx.save()
    ctx.globalAlpha *= clamp(opts.alpha ?? 1)
    ctx.fillStyle = g
    ctx.fillRect(x, y, w, h)
    ctx.restore()
  }

  /** The whole frame in one colour, or top to bottom from c to c2. */
  function background(c, c2) {
    ctx.save()
    ctx.setTransform(DPR, 0, 0, DPR, 0, 0)
    ctx.globalAlpha = 1
    ctx.filter = 'none'
    if (c2) {
      const g = ctx.createLinearGradient(0, 0, 0, H)
      g.addColorStop(0, c)
      g.addColorStop(1, c2)
      ctx.fillStyle = g
    } else ctx.fillStyle = c
    ctx.fillRect(0, 0, W, H)
    ctx.restore()
  }

  /** A box filled from one colour to the next. opts.colors; opts.angle in degrees (0 left to right, 90 top to bottom). */
  function gradient(x, y, w, h, opts = {}) {
    const alpha = opts.alpha ?? 1
    if (alpha <= 0 || w <= 0 || h <= 0) return
    const a = ((opts.angle ?? 90) * Math.PI) / 180
    const cx = x + w / 2
    const cy = y + h / 2
    const r = (Math.abs(Math.cos(a)) * w + Math.abs(Math.sin(a)) * h) / 2
    const g = ctx.createLinearGradient(
      cx - Math.cos(a) * r,
      cy - Math.sin(a) * r,
      cx + Math.cos(a) * r,
      cy + Math.sin(a) * r,
    )
    const colors = opts.colors ?? ['#ffffff', '#000000']
    colors.forEach((c, i) => g.addColorStop(colors.length > 1 ? i / (colors.length - 1) : 0, c))
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    path(x, y, w, h, opts.radius)
    ctx.fillStyle = g
    ctx.fill()
    ctx.restore()
  }

  /** A soft light: full colour at the centre fading to nothing at radius r. */
  function glow(x, y, r, opts = {}) {
    const alpha = opts.alpha ?? 1
    if (alpha <= 0 || r <= 0) return
    const [cr, cg, cb] = rgb(opts.color ?? '#ffffff')
    const g = ctx.createRadialGradient(x, y, 0, x, y, r)
    g.addColorStop(0, `rgba(${cr},${cg},${cb},${opts.strength ?? 0.6})`)
    g.addColorStop(1, `rgba(${cr},${cg},${cb},0)`)
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    ctx.fillStyle = g
    ctx.fillRect(x - r, y - r, r * 2, r * 2)
    ctx.restore()
  }

  /** Small drifting points behind the action, the same for the same t. opts.count, color, size, drift [dx, dy] px/s, seed. */
  function particles(t, opts = {}) {
    const alpha = opts.alpha ?? 0.5
    if (alpha <= 0) return
    const [ax, ay, aw, ah] = opts.area ?? [0, 0, W, H]
    const [dx, dy] = opts.drift ?? [0, -14]
    const size = opts.size ?? 3
    const wrapIn = (v, span) => ((v % span) + span) % span
    const hash = (n) => noise(n, opts.seed ?? 1)
    ctx.save()
    ctx.fillStyle = opts.color ?? '#ffffff'
    const whole = ctx.globalAlpha
    for (let i = 0; i < (opts.count ?? 60); i++) {
      const depth = 0.35 + 0.65 * hash(i + 0.3)
      const px = ax + wrapIn(hash(i) * aw + dx * depth * t, aw)
      const py = ay + wrapIn(hash(i + 0.7) * ah + dy * depth * t, ah)
      ctx.globalAlpha =
        whole * clamp(alpha * depth * (0.6 + 0.4 * Math.sin(t * (0.6 + hash(i + 0.9)) + i)))
      ctx.beginPath()
      ctx.arc(px, py, size * depth, 0, Math.PI * 2)
      ctx.fill()
    }
    ctx.restore()
  }

  /**
   * A line through points [[x, y], …], drawn on as opts.draw goes 0→1. Returns the point its
   * tip has reached. opts.smooth rounds the corners; opts.fill closes it down to opts.base.
   */
  function path2(points, opts = {}) {
    const alpha = opts.alpha ?? 1
    const draw = clamp(opts.draw ?? 1)
    if (points.length < 2) return points[0] ?? [0, 0]
    const lengths = points
      .slice(1)
      .map(([x, y], i) => Math.hypot(x - points[i][0], y - points[i][1]))
    const total = lengths.reduce((a, b) => a + b, 0)
    let left = total * draw
    let tip = points[0]
    const shown = [points[0]]
    for (let i = 0; i < lengths.length && left > 0; i++) {
      const p = Math.min(1, left / (lengths[i] || 1))
      tip = [mix(points[i][0], points[i + 1][0], p), mix(points[i][1], points[i + 1][1], p)]
      shown.push(tip)
      left -= lengths[i]
    }
    if (alpha <= 0 || draw <= 0) return tip
    const trace = () => {
      ctx.beginPath()
      ctx.moveTo(shown[0][0], shown[0][1])
      if (opts.smooth && shown.length > 2) {
        for (let i = 1; i < shown.length - 1; i++) {
          const mx = (shown[i][0] + shown[i + 1][0]) / 2
          const my = (shown[i][1] + shown[i + 1][1]) / 2
          ctx.quadraticCurveTo(shown[i][0], shown[i][1], mx, my)
        }
        ctx.lineTo(tip[0], tip[1])
      } else for (const [px, py] of shown.slice(1)) ctx.lineTo(px, py)
    }
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    if (opts.fill) {
      trace()
      ctx.lineTo(tip[0], opts.base ?? H)
      ctx.lineTo(shown[0][0], opts.base ?? H)
      ctx.closePath()
      ctx.fillStyle = opts.fill
      ctx.fill()
    }
    trace()
    shade(opts)
    ctx.strokeStyle = opts.color ?? '#ffffff'
    ctx.lineWidth = opts.width ?? 4
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    ctx.stroke()
    ctx.restore()
    return tip
  }

  /** Draws fn() moved, turned, resized or blurred as one thing about opts.origin [x, y] (default the frame's centre). */
  function at(opts, fn) {
    const alpha = opts.alpha ?? 1
    if (alpha <= 0) return
    const [ox, oy] = opts.origin ?? [W / 2, H / 2]
    const sc = opts.scale ?? 1
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    ctx.translate(ox + (opts.x ?? 0), oy + (opts.y ?? 0))
    if (opts.rotate) ctx.rotate((opts.rotate * Math.PI) / 180)
    ctx.scale(sc, sc)
    ctx.translate(-ox, -oy)
    if (opts.blur > 0.2) ctx.filter = `blur(${opts.blur * DPR}px)`
    moved++
    try {
      fn()
    } finally {
      moved--
      ctx.restore()
    }
  }

  /** Draws fn() as a camera sees it: opts.focus [x, y] is brought to the centre of the frame at opts.zoom. */
  function camera(opts, fn) {
    const [fx, fy] = opts.focus ?? [W / 2, H / 2]
    at(
      {
        origin: [fx, fy],
        x: W / 2 - fx,
        y: H / 2 - fy,
        scale: opts.zoom ?? 1,
        rotate: opts.rotate,
        blur: opts.blur,
        alpha: opts.alpha,
      },
      fn,
    )
  }

  /** Draws fn() only inside a shape: { x, y, w, h, radius } or { circle: [x, y, r] }. */
  function mask(shape, fn) {
    ctx.save()
    if (shape.circle) {
      ctx.beginPath()
      ctx.arc(shape.circle[0], shape.circle[1], Math.max(0, shape.circle[2]), 0, Math.PI * 2)
    } else path(shape.x, shape.y, Math.max(0, shape.w), Math.max(0, shape.h), shape.radius)
    ctx.clip()
    const outer = layer
    layer = ++layers
    try {
      fn()
    } finally {
      layer = outer
      ctx.restore()
    }
  }

  /**
   * A panel that crosses the frame between start and end and covers it whole halfway: change
   * the scene at (start + end) / 2. opts.from 'left' | 'right' | 'top' | 'bottom'.
   */
  function wipe(t, start, end, opts = {}) {
    if (t <= start || t >= end) return
    const mid = (start + end) / 2
    const a = ease(t, start, mid)
    const b = ease(t, mid, end)
    const from = opts.from ?? 'left'
    const along = from === 'left' || from === 'right'
    const span = along ? W : H
    const lo = (from === 'left' || from === 'top' ? b : 1 - a) * span
    const hi = (from === 'left' || from === 'top' ? a : 1 - b) * span
    ctx.save()
    ctx.setTransform(DPR, 0, 0, DPR, 0, 0)
    ctx.globalAlpha = 1
    ctx.filter = 'none'
    ctx.fillStyle = opts.color ?? '#000000'
    if (along) ctx.fillRect(lo, 0, hi - lo, H)
    else ctx.fillRect(0, lo, W, hi - lo)
    ctx.restore()
  }

  /** A number counting from a to b over [start, end], as a string. */
  function count(t, a, b, start, end, digits = 0) {
    return mix(a, b, ease(t, start, end, 1.7)).toLocaleString('en-US', {
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
    })
  }

  /** A line crossed out from opts.start: the stroke runs left to right over a third of a second. */
  function strike(t, str, x, y, opts = {}) {
    const o = norm(opts)
    const box = say(t, str, x, y, { ...opts, start: opts.shown ?? 0 })
    if (!box || opts.start == null) return box
    const p = ease(t, opts.start, opts.start + 0.33)
    if (p > 0)
      line(box.x - 8, y - o.size * 0.3, box.x - 8 + (box.w + 16) * p, y - o.size * 0.3, {
        color: opts.color ?? o.color,
        width: Math.max(3, o.size * 0.08),
        cap: 'round',
      })
    return box
  }

  /** Soft vapour rising through a box from its bottom centre, the same for the same t. */
  function steam(t, x, y, w, h, opts = {}) {
    const alpha = opts.alpha ?? 0.3
    if (alpha <= 0 || w <= 0 || h <= 0) return
    const [r, g, b] = rgb(opts.color ?? '#ffffff')
    const seed = opts.seed ?? 1
    ctx.save()
    ctx.globalCompositeOperation = 'screen'
    for (let i = 0; i < (opts.count ?? 16); i++) {
      const life =
        (noise(i, seed) + t * (opts.speed ?? 0.11) * (0.7 + 0.6 * noise(i + 0.2, seed))) % 1
      const sway = Math.sin(t * 0.8 + i * 1.7 + life * 5) * w * 0.1 * life
      const px = x + w * (0.5 + (noise(i + 0.4, seed) - 0.5) * 0.45 * (0.35 + life)) + sway
      const py = y + h * (1 - life)
      const pr = w * (0.09 + 0.24 * life)
      const a = alpha * Math.sin(Math.PI * life) ** 1.5 * (0.45 + 0.55 * noise(i + 0.6, seed))
      const fill = ctx.createRadialGradient(px, py, 0, px, py, pr)
      fill.addColorStop(0, `rgba(${r},${g},${b},${a})`)
      fill.addColorStop(1, `rgba(${r},${g},${b},0)`)
      ctx.fillStyle = fill
      ctx.fillRect(px - pr, py - pr, pr * 2, pr * 2)
    }
    ctx.restore()
  }

  /** A thin fall of liquid from y1 down to y2, running from opts.start. */
  function stream(t, x, y1, y2, opts = {}) {
    const alpha = opts.alpha ?? 1
    const reach = settle(t, opts.start ?? 0, (opts.start ?? 0) + 0.35)
    if (alpha <= 0 || reach <= 0 || y2 <= y1) return
    const width = opts.width ?? 8
    const end = mix(y1, y2, reach)
    const tone = opts.color ?? '#8a4b1c'
    ctx.save()
    ctx.globalAlpha *= clamp(alpha)
    ctx.lineCap = 'round'
    const trace = (dx) => {
      ctx.beginPath()
      ctx.moveTo(x + dx, y1)
      for (let i = 1; i <= 12; i++) {
        const p = i / 12
        const wobble = Math.sin(t * 9 + p * 7) * width * 0.12 * p
        ctx.lineTo(x + dx + wobble, mix(y1, end, p))
      }
    }
    const fall = ctx.createLinearGradient(0, y1, 0, end)
    fall.addColorStop(0, tone)
    fall.addColorStop(1, color(tone, '#000000', 0.25))
    trace(0)
    ctx.strokeStyle = fall
    ctx.lineWidth = width
    ctx.stroke()
    trace(-width * 0.22)
    ctx.strokeStyle = 'rgba(255,255,255,0.35)'
    ctx.lineWidth = Math.max(1, width * 0.18)
    ctx.stroke()
    ctx.restore()
  }

  /** A band of light that crosses a box once, left to right, from opts.start over opts.length. */
  function shine(t, x, y, w, h, opts = {}) {
    const p = phase(t, opts.start ?? 0, (opts.start ?? 0) + (opts.length ?? 0.9))
    const alpha = opts.alpha ?? 0.35
    if (p <= 0 || p >= 1 || alpha <= 0) return
    const span = w * 0.35
    const cx = x - span + (w + 2 * span) * p
    ctx.save()
    ctx.beginPath()
    ctx.rect(x, y, w, h)
    ctx.clip()
    ctx.globalCompositeOperation = 'screen'
    ctx.transform(1, 0, -0.35, 1, 0, 0)
    const lit = ctx.createLinearGradient(cx - span, 0, cx + span, 0)
    lit.addColorStop(0, 'rgba(255,255,255,0)')
    lit.addColorStop(0.5, `rgba(255,255,255,${alpha})`)
    lit.addColorStop(1, 'rgba(255,255,255,0)')
    ctx.fillStyle = lit
    ctx.fillRect(x - w, y, w * 3 + h, h)
    ctx.restore()
  }

  /**
   * The caption of a spoken line, centred in the caption band: white with a dark edge, the
   * marked word in the accent colour. Not text the film's own layout is checked against.
   */
  function caption(str, mark, accent, alpha = 1) {
    if (!str || alpha <= 0) return
    const size = band.size
    // the marked word sits inside the same dark edge as the white ones: a deep accent is lifted
    const [r, g, b] = rgb(accent)
    const light = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
    const tone = light < 0.55 ? color(accent, '#ffffff', (0.55 - light) / (1 - light)) : accent
    const lines = wrap(str, size, W * 0.84, 700).slice(0, 2)
    ctx.save()
    ctx.setTransform(DPR, 0, 0, DPR, 0, 0)
    ctx.filter = 'none'
    ctx.globalAlpha = clamp(alpha)
    ctx.lineJoin = 'round'
    lines.forEach((row, i) => {
      const y = band.y + band.h / 2 + size * 0.36 + (i - (lines.length - 1) / 2) * size * 1.3
      const left = W / 2 - width(row, size, 700) / 2
      font(size, 700)
      ctx.strokeStyle = 'rgba(0,0,0,0.8)'
      ctx.lineWidth = size * 0.13
      ctx.strokeText(row, left, y)
      text(row, left, y, {
        size,
        weight: 700,
        align: 'left',
        color: '#ffffff',
        parts: mark ? [[mark, tone]] : undefined,
        quiet: 1,
      })
    })
    ctx.restore()
  }

  return {
    W,
    safe,
    strike,
    steam,
    stream,
    shine,
    _caption: caption,
    H,
    ctx,
    clamp,
    mix,
    phase,
    ease,
    settle,
    spring,
    pulse,
    color,
    width,
    text,
    say,
    type,
    rolling,
    wrap,
    paragraph,
    rect,
    line,
    circle,
    picture,
    scrim,
    background,
    gradient,
    glow,
    particles,
    path: path2,
    at,
    camera,
    mask,
    wipe,
    count,
    hasPicture: (id) => !!pictures[id],
    _audit: (on) => {
      auditing = on
      layer = layers = moved = 0
      audit.length = 0
      return audit
    },
  }
}

const FILM_NOTES = {
  C: -9,
  'C#': -8,
  D: -7,
  'D#': -6,
  E: -5,
  F: -4,
  'F#': -3,
  G: -2,
  'G#': -1,
  A: 0,
  'A#': 1,
  B: 2,
}
function filmHz(note) {
  if (typeof note === 'number') return note
  const m = /^([A-G]#?)(\d)$/.exec(String(note))
  if (!m) return 220
  return 440 * 2 ** ((FILM_NOTES[m[1]] + (Number(m[2]) - 4) * 12) / 12)
}

/** Stereo mix a film's sound(m) writes into; times in seconds. */
function makeMix(seconds) {
  const n = Math.round(FILM_RATE * seconds)
  const L = new Float32Array(n)
  const R = new Float32Array(n)
  let seed = 7
  const rand = () => {
    seed = (seed + 0x6d2b79f5) >>> 0
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
  const place = (clip, at, gain, pan) => {
    const from = Math.round(at * FILM_RATE)
    const l = Math.cos(((pan + 1) * Math.PI) / 4) * gain
    const r = Math.sin(((pan + 1) * Math.PI) / 4) * gain
    for (let i = Math.max(0, -from); i < clip.length && from + i < n; i++) {
      L[from + i] += clip[i] * l
      R[from + i] += clip[i] * r
    }
  }
  return {
    L,
    R,
    /** A soft sustained chord under a stretch of the film. */
    pad(notes, start, end, opts = {}) {
      const a = Math.max(0, Math.floor(start * FILM_RATE))
      const b = Math.min(n, Math.floor(end * FILM_RATE))
      const last = (b - a - 1) / FILM_RATE
      const gain = (opts.gain ?? 1) * 0.05
      notes.map(filmHz).forEach((f, k) => {
        const side = 0.4 * (-1) ** k
        for (let i = a; i < b; i++) {
          const t = (i - a) / FILM_RATE
          const edge = Math.min(1, t / 0.9, (last - t) / 0.9)
          const wobble = 1 + 0.25 * Math.sin(2 * Math.PI * (0.11 + 0.03 * k) * t + k)
          const v =
            (Math.sin(2 * Math.PI * f * t) + 0.5 * Math.sin(2 * Math.PI * f * 1.004 * t)) *
            wobble *
            edge *
            gain
          L[i] += v * (1 - side)
          R[i] += v * (1 + side)
        }
      })
    },
    /** A struck note when something lands. */
    tone(note, at, opts = {}) {
      const len = Math.floor((opts.length ?? 0.6) * FILM_RATE)
      const decay = opts.decay ?? 0.16
      const f = filmHz(note)
      const clip = new Float32Array(len)
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        clip[i] =
          (Math.sin(2 * Math.PI * f * t) * Math.exp(-t / decay) +
            0.25 * Math.sin(2 * Math.PI * f * 4 * t) * Math.exp(-t / 0.02)) *
          Math.min(1, t / 0.002)
      }
      place(clip, at, (opts.gain ?? 1) * 0.45, opts.pan ?? 0)
    },
    /** A short dry click for counters and units. */
    tick(at, opts = {}) {
      const len = Math.floor(0.03 * FILM_RATE)
      const noise = Float32Array.from({ length: len }, () => rand() * 2 - 1)
      const clip = new Float32Array(len)
      for (let i = 0; i < len; i++) {
        let avg = 0
        for (let k = -12; k < 12; k++) avg += noise[i + k] ?? 0
        clip[i] = (noise[i] - avg / 24) * Math.exp(-(i / FILM_RATE) / 0.006)
      }
      place(clip, at, (opts.gain ?? 1) * 0.5, opts.pan ?? 0)
    },
    /** A low drum: the pulse of the film. */
    kick(at, opts = {}) {
      const len = Math.floor(0.32 * FILM_RATE)
      const clip = new Float32Array(len)
      let ph = 0
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        ph += (2 * Math.PI * (46 + 110 * Math.exp(-t / 0.028))) / FILM_RATE
        clip[i] = Math.sin(ph) * Math.exp(-t / 0.11) * Math.min(1, t / 0.001)
      }
      place(clip, at, (opts.gain ?? 1) * 0.8, 0)
    },
    /** A clap on the off beat. */
    clap(at, opts = {}) {
      const len = Math.floor(0.18 * FILM_RATE)
      const clip = new Float32Array(len)
      let low = 0
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        const n = rand() * 2 - 1
        low += (n - low) * 0.18
        const burst = Math.exp(-(t % 0.011) / 0.004) * (t < 0.033 ? 1 : 0) + Math.exp(-t / 0.05)
        clip[i] = (n - low) * burst * 0.5
      }
      place(clip, at, (opts.gain ?? 1) * 0.35, opts.pan ?? 0)
    },
    /** A closed hi-hat for the subdivisions. */
    hat(at, opts = {}) {
      const len = Math.floor(0.05 * FILM_RATE)
      const clip = new Float32Array(len)
      let prev = 0
      for (let i = 0; i < len; i++) {
        const n = rand() * 2 - 1
        clip[i] = (n - prev) * Math.exp(-(i / FILM_RATE) / 0.012)
        prev = n
      }
      place(clip, at, (opts.gain ?? 1) * 0.12, opts.pan ?? 0.2)
    },
    /** A bass note held for opts.length seconds. */
    bass(note, at, opts = {}) {
      const length = opts.length ?? 0.4
      const len = Math.floor(length * FILM_RATE)
      const f = filmHz(note)
      const clip = new Float32Array(len)
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        const edge = Math.min(1, t / 0.006, (length - t) / 0.04)
        clip[i] =
          (Math.sin(2 * Math.PI * f * t) + 0.35 * Math.sin(4 * Math.PI * f * t)) *
          Math.exp(-t / (length * 1.4)) *
          edge
      }
      place(clip, at, (opts.gain ?? 1) * 0.4, 0)
    },
    /**
     * A drum pattern from start to end at bpm, four beats to the bar: opts.kick and opts.clap
     * list the beats of a bar they fall on (default [0, 2] and [1, 3]); opts.hat is how many
     * hats a beat gets (default 2, 0 for none).
     */
    beat(bpm, start, end, opts = {}) {
      const step = 60 / bpm
      const hats = opts.hat ?? 2
      for (let n = 0; start + n * step < end - 0.01; n++) {
        const at = start + n * step
        if ((opts.kick ?? [0, 2]).includes(n % 4)) this.kick(at, { gain: opts.gain })
        if ((opts.clap ?? [1, 3]).includes(n % 4)) this.clap(at, { gain: opts.gain })
        for (let h = 0; h < hats; h++)
          if (at + (h * step) / hats < end)
            this.hat(at + (h * step) / hats, { gain: (opts.gain ?? 1) * (h ? 0.6 : 1) })
      }
    },
    /** Air rushing past: under a wipe, a camera move, a thing flying in. */
    whoosh(at, length = 0.5, opts = {}) {
      const len = Math.floor(length * FILM_RATE)
      const l = new Float32Array(len)
      const r = new Float32Array(len)
      let lo = 0
      let lo2 = 0
      for (let i = 0; i < len; i++) {
        const x = i / len
        const cut = 0.02 + 0.25 * Math.sin(Math.PI * x) ** 2
        const n = rand() * 2 - 1
        lo += (n - lo) * cut
        lo2 += (lo - lo2) * cut * 0.5
        const v = (lo - lo2) * Math.sin(Math.PI * x) ** 2 * 2.2
        const pan = (opts.from ?? -0.7) + ((opts.to ?? 0.7) - (opts.from ?? -0.7)) * x
        l[i] = v * Math.cos(((pan + 1) * Math.PI) / 4)
        r[i] = v * Math.sin(((pan + 1) * Math.PI) / 4)
      }
      const from = Math.round(at * FILM_RATE)
      const gain = (opts.gain ?? 1) * 0.5
      for (let i = Math.max(0, -from); i < len && from + i < n; i++) {
        L[from + i] += l[i] * gain
        R[from + i] += r[i] * gain
      }
    },
    /** A heavy landing: for the headline figure, the cut into the conclusion. */
    hit(at, opts = {}) {
      const len = Math.floor(0.9 * FILM_RATE)
      const clip = new Float32Array(len)
      let ph = 0
      let lo = 0
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        ph += (2 * Math.PI * (38 + 70 * Math.exp(-t / 0.05))) / FILM_RATE
        lo += (rand() * 2 - 1 - lo) * 0.06
        clip[i] =
          (Math.sin(ph) * Math.exp(-t / 0.28) + lo * 1.6 * Math.exp(-t / 0.12)) *
          Math.min(1, t / 0.001)
      }
      place(clip, at, (opts.gain ?? 1) * 0.8, 0)
    },
    /** A swell that rises in pitch into a change. */
    rise(at, length, opts = {}) {
      const len = Math.floor(length * FILM_RATE)
      const f0 = filmHz(opts.from ?? 160)
      const f1 = filmHz(opts.to ?? 320)
      const clip = new Float32Array(len)
      let ph = 0
      for (let i = 0; i < len; i++) {
        const t = i / FILM_RATE
        ph += (2 * Math.PI * f0 * (f1 / f0) ** (t / length)) / FILM_RATE
        clip[i] = Math.sin(ph) * Math.sin((Math.PI * t) / length) ** 1.5
      }
      place(clip, at, (opts.gain ?? 1) * 0.25, opts.pan ?? 0)
    },
  }
}
