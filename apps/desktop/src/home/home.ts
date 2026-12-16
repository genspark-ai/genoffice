import { strings } from '../i18n/en'

interface RecentEntry {
  path: string
  name: string
  app: 'docs' | 'sheets' | 'slides' | null
}
interface HomeBridge {
  recent(): Promise<RecentEntry[]>
  newDocument(app: string): Promise<void>
  open(): Promise<void>
  openRecent(path: string): Promise<void>
}

const bridge = (window as unknown as { genofficeHome: HomeBridge }).genofficeHome
const byId = (id: string) => document.getElementById(id)!

document.title = strings.homeTitle
byId('title').textContent = strings.homeTitle
byId('new-heading').textContent = strings.homeNew
byId('recent-heading').textContent = strings.homeRecent

const labels: Record<string, string> = {
  docs: strings.homeWord,
  sheets: strings.homeExcel,
  slides: strings.homePowerPoint,
}
for (const tile of document.querySelectorAll<HTMLButtonElement>('.tile[data-app]')) {
  const app = tile.dataset.app!
  tile.querySelector('.label')!.textContent = labels[app] ?? app
  tile.addEventListener('click', () => void bridge.newDocument(app))
}
const open = byId('open') as HTMLButtonElement
open.querySelector('.label')!.textContent = strings.homeOpen
open.addEventListener('click', () => void bridge.open())

async function showRecent(): Promise<void> {
  const list = byId('recent')
  const entries = await bridge.recent()
  list.replaceChildren()
  if (entries.length === 0) {
    const empty = document.createElement('li')
    empty.className = 'empty'
    empty.textContent = strings.homeNoRecent
    list.append(empty)
    return
  }
  for (const entry of entries) {
    const item = document.createElement('li')
    const button = document.createElement('button')
    const name = document.createElement('span')
    name.textContent = entry.name
    const path = document.createElement('span')
    path.className = 'path'
    path.textContent = entry.path
    button.append(name, path)
    button.addEventListener('click', () => void bridge.openRecent(entry.path))
    item.append(button)
    list.append(item)
  }
}

void showRecent()
// the list changes when a document is opened or saved elsewhere
window.addEventListener('focus', () => void showRecent())
