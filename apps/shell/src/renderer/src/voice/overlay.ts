import { applyDocumentLang, voiceUiStrings, windowLang } from './i18n/strings-voice-ui'

const lang = windowLang()
applyDocumentLang(lang)
const strings = voiceUiStrings(lang)
const badge = document.querySelector('.badge')
if (badge) badge.textContent = strings.takeoverBadge

const step = document.querySelector<HTMLElement>('.step')
const pointer = document.querySelector<SVGElement>('.pointer')
const GLIDE_MS = 220
const REST_MS = 2500
let rest = 0

function ripple(x: number, y: number): void {
  const ring = document.createElement('div')
  ring.className = 'ripple'
  ring.style.left = `${x}px`
  ring.style.top = `${y}px`
  ring.addEventListener('animationend', () => ring.remove())
  document.body.append(ring)
}

interface Mark {
  x: number
  y: number
  width: number
  height: number
  label: string
}
const MARK_PAD = 4
const LABEL_ROOM = 26

Object.assign(window, {
  voiceOverlay: {
    operating(on: boolean): void {
      document.body.classList.toggle('resting', !on)
    },
    marks(marks: Mark[]): void {
      for (const old of document.querySelectorAll('.mark')) old.remove()
      for (const mark of marks) {
        const box = document.createElement('div')
        box.className = 'mark'
        box.style.left = `${mark.x - MARK_PAD}px`
        box.style.top = `${mark.y - MARK_PAD}px`
        box.style.width = `${mark.width + MARK_PAD * 2}px`
        box.style.height = `${mark.height + MARK_PAD * 2}px`
        if (mark.label) {
          const label = document.createElement('span')
          label.className = 'mark-label'
          // under the frame where there is no room above it
          if (mark.y < LABEL_ROOM + MARK_PAD) label.classList.add('below')
          label.textContent = mark.label
          box.append(label)
        }
        document.body.append(box)
      }
    },
    paused(on: boolean): void {
      if (badge) badge.textContent = on ? strings.takeoverPaused : strings.takeoverBadge
    },
    step(text: string): void {
      if (!step) return
      step.textContent = text
      step.toggleAttribute('hidden', !text)
    },
    point(x: number | null, y = 0): void {
      if (!pointer) return
      window.clearTimeout(rest)
      if (x === null) return void pointer.setAttribute('hidden', '')
      const fresh = pointer.hasAttribute('hidden')
      // a pointer that was not on this display appears at the target instead of flying in from a corner
      pointer.style.transition = fresh ? 'none' : ''
      pointer.removeAttribute('hidden')
      pointer.style.transform = `translate(${x}px, ${y}px)`
      window.setTimeout(() => ripple(x, y), fresh ? 0 : GLIDE_MS)
      rest = window.setTimeout(() => pointer.setAttribute('hidden', ''), REST_MS)
    },
  },
})
