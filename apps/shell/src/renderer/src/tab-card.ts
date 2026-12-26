import '@genoffice/ui/tokens.css'
import './tab-card.css'
import {
  HOVER_CARD_NAME_LINES,
  fitCardName,
  type HoverCardContent,
  type HoverCardSize,
} from '../../shared/tab-hover-card'

// The page of a tab's hover card. The main process fills it and asks how big
// it came out (src/main/tab-hover-card.ts); the page itself listens to nothing.

const page = document.body
const card = document.querySelector<HTMLElement>('.tab-card')!
const title = document.querySelector<HTMLElement>('.tab-card-title')!
const folder = document.querySelector<HTMLElement>('.tab-card-folder')!
const folderName = document.querySelector<HTMLElement>('.tab-card-folder-name')!

function show(content: HoverCardContent): HoverCardSize {
  if (content.lang) document.documentElement.lang = content.lang
  // the whole name on up to three lines; a longer one is cut in the middle,
  // keeping its end and extension — laid out here to see what fits
  const most = parseFloat(getComputedStyle(title).lineHeight) * HOVER_CARD_NAME_LINES + 0.5
  title.textContent = fitCardName(content.title, (text) => {
    title.textContent = text
    return title.scrollHeight <= most
  })
  folderName.textContent = content.folder ?? ''
  folder.hidden = !content.folder
  const outer = page.getBoundingClientRect()
  const inner = card.getBoundingClientRect()
  return {
    width: outer.width,
    height: outer.height,
    insetLeft: inner.left - outer.left,
    insetTop: inner.top - outer.top,
    insetRight: outer.right - inner.right,
  }
}

Object.assign(window, { tabCard: { show } })
