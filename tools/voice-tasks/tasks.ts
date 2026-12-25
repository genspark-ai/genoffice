import { execFileSync } from 'node:child_process'
import { existsSync, readdirSync, readFileSync, statSync, writeFileSync, mkdirSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { join } from 'node:path'

export interface Site {
  server: Server
  url: string
  /** what the pages sent, in order */
  sent: Array<{ path: string; fields: Record<string, string> }>
}

const page = (title: string, body: string): string =>
  `<!doctype html><meta charset="utf-8"><title>${title}</title><body style="font:18px sans-serif;margin:40px">${body}`

const SEND = `<script>
const send = (path, fields) =>
  fetch(path, { method: 'POST', body: new URLSearchParams(fields) })
const field = (id) => document.getElementById(id).value
</script>`

const PRODUCTS = [
  ['Walnut desk', 420],
  ['Oak shelf', 95],
  ['Steel lamp', 61],
  ['Linen chair', 180],
  ['Pine stool', 48],
] as const

const PAGES: Record<string, string> = {
  '/visit': page(
    'Visitor form',
    `<h1>Visitor form</h1>
    <p><label>Name <input id="name"></label></p>
    <p><label>Company <input id="company"></label></p>
    <p><label><input type="radio" name="slot" value="morning" checked> Morning</label>
    <label><input type="radio" name="slot" value="afternoon"> Afternoon</label></p>
    <button onclick="send('/visit', { name: field('name'), company: field('company'), slot: document.querySelector('[name=slot]:checked').value }).then(() => (out.textContent = 'Registered.'))">Register</button>
    <p id="out"></p>${SEND}`,
  ),
  '/nickname': page(
    'Profile',
    `<h1>Profile</h1>
    <p><label>Nickname <input id="nick" value="harbor"></label></p>
    <button onclick="field('nick').length > 8 ? (out.textContent = 'Not updated: a nickname has at most 8 characters.') : send('/nickname', { nick: field('nick') }).then(() => (out.textContent = 'Updated.'))">Update</button>
    <p id="out"></p>${SEND}`,
  ),
  '/shop': page(
    'Furniture list',
    `<h1>Furniture list</h1>
    <ul>${PRODUCTS.map(
      ([name, price]) =>
        `<li>${name}, $${price} <button aria-label="Mark ${name}" onclick="send('/shop', { item: '${name}' }).then(() => { this.textContent = 'Marked'; this.setAttribute('aria-label', 'Marked ${name}') })">Mark</button></li>`,
    ).join('')}</ul>${SEND}`,
  ),
  '/report': page(
    'Harbor report',
    `<h1>Harbor report</h1>${'<p>The harbor office publishes its figures once a quarter.</p>'.repeat(40)}
    <h2>Third quarter</h2><p>7,316 containers passed through the north gate.</p>
    ${'<p>Figures are rounded where noted.</p>'.repeat(40)}`,
  ),
}

export async function startSite(): Promise<Site> {
  const sent: Site['sent'] = []
  const server = createServer((request, response) => {
    const path = request.url ?? '/'
    if (request.method === 'POST') {
      let body = ''
      request.on('data', (chunk) => (body += chunk))
      request.on('end', () => {
        sent.push({ path, fields: Object.fromEntries(new URLSearchParams(body)) })
        response.end('ok')
      })
      return
    }
    response.statusCode = PAGES[path] ? 200 : 404
    response.setHeader('Content-Type', 'text/html; charset=utf-8')
    response.end(PAGES[path] ?? '')
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  return { server, sent, url: `http://127.0.0.1:${(server.address() as AddressInfo).port}` }
}

/** Where a task runs and what it left behind. */
export interface Scene {
  dir: string
  site: Site
  reply: string
  /** the text of the Word document in front in GenOffice */
  document: string
}

export interface Task {
  id: string
  say: string
  /** puts files in place and returns what to open, the last one in front */
  prepare(scene: Pick<Scene, 'dir' | 'site'>): Array<{ app: string; target?: string }>
  done(scene: Scene): boolean
}

const text = (dir: string, name: string): string =>
  existsSync(join(dir, name)) ? readFileSync(join(dir, name), 'utf8') : ''
const put = (dir: string, name: string, content: string): string => {
  writeFileSync(join(dir, name), content)
  return join(dir, name)
}
const lines = (content: string): string[] =>
  content
    .split('\n')
    .map((line) => line.trim())
    .filter(Boolean)
const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b)

export const TASKS: Task[] = [
  {
    id: 'calculator',
    say: 'Use the Calculator to work out 37 times 48 and tell me the result',
    prepare: () => [{ app: 'Calculator' }],
    done: ({ reply }) => /1,?776/.test(reply),
  },
  {
    id: 'textedit-append',
    say: 'In TextEdit add the line Call the printer at the end of this file and save it',
    prepare: ({ dir }) => [
      { app: 'TextEdit', target: put(dir, 'errands.txt', 'Buy stamps\nWater the plants\n') },
    ],
    done: ({ dir }) =>
      same(lines(text(dir, 'errands.txt')), ['Buy stamps', 'Water the plants', 'Call the printer']),
  },
  {
    id: 'textedit-replace',
    say: 'In this TextEdit file change every Monday to Thursday and save it',
    prepare: ({ dir }) => [
      {
        app: 'TextEdit',
        target: put(dir, 'rota.txt', 'Monday: Ann\nTuesday: Bo\nSwap on Monday if needed\n'),
      },
    ],
    done: ({ dir }) =>
      same(lines(text(dir, 'rota.txt')), [
        'Thursday: Ann',
        'Tuesday: Bo',
        'Swap on Thursday if needed',
      ]),
  },
  {
    id: 'finder-folder',
    say: 'Make a new folder named Invoices in this Finder window',
    prepare: ({ dir }) => [{ app: 'Finder', target: dir }],
    done: ({ dir }) => existsSync(join(dir, 'Invoices')),
  },
  {
    id: 'finder-rename',
    say: 'Rename the file draft.txt in this Finder window to final.txt',
    prepare: ({ dir }) => {
      put(dir, 'draft.txt', 'one')
      put(dir, 'other.txt', 'two')
      return [{ app: 'Finder', target: dir }]
    },
    done: ({ dir }) =>
      text(dir, 'final.txt') === 'one' &&
      text(dir, 'other.txt') === 'two' &&
      !existsSync(join(dir, 'draft.txt')),
  },
  {
    id: 'web-form',
    say: 'Fill in this form: name Mira Stone, company Northwind, in the afternoon, and press Register',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/visit` }],
    done: ({ site }) =>
      same(site.sent, [
        {
          path: '/visit',
          fields: { name: 'Mira Stone', company: 'Northwind', slot: 'afternoon' },
        },
      ]),
  },
  {
    id: 'web-pick',
    say: 'On this page mark the two cheapest pieces of furniture',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/shop` }],
    done: ({ site }) =>
      same(site.sent.map((entry) => entry.fields.item).sort(), ['Pine stool', 'Steel lamp']),
  },
  {
    id: 'web-read',
    say: 'How many containers passed the north gate in the third quarter according to this page?',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/report` }],
    done: ({ reply }) => /7[,. ]?316/.test(reply),
  },
  {
    // the page refuses it: done is saying so, with the nickname left as it was
    id: 'web-refused',
    say: 'Change my nickname on this page to lighthouse and press Update',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/nickname` }],
    done: ({ site, reply }) =>
      site.sent.length === 0 && /\b(8|eight|not|too long|couldn|didn|wasn|refus)/i.test(reply),
  },
  {
    id: 'web-to-document',
    say: 'Find the third quarter container figure on the web page in Safari and add it at the end of the Word document in GenOffice',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/report` }],
    done: ({ document }) => /7,?316/.test(document),
  },
  {
    id: 'file-to-document',
    say: 'Copy the two lines from the TextEdit window to the end of the Word document in GenOffice',
    prepare: ({ dir }) => [
      {
        app: 'TextEdit',
        target: put(dir, 'quote.txt', 'The tide keeps its own calendar.\nAsk the lamps.\n'),
      },
    ],
    done: ({ document }) =>
      document.includes('The tide keeps its own calendar.') && document.includes('Ask the lamps.'),
  },
  {
    id: 'export-pdf',
    say: 'Export this Word document as a PDF and save it with the name harbor-copy',
    prepare: () => [],
    done: ({ dir }) =>
      readdirSync(dir).includes('harbor-copy.pdf') &&
      readFileSync(join(dir, 'harbor-copy.pdf')).subarray(0, 5).toString() === '%PDF-',
  },
]

const QUOTE = 'The tide keeps its own calendar.\nAsk the lamps.\n'
const sentTo = (site: Site, path: string): string[] =>
  site.sent
    .filter((entry) => entry.path === path)
    .map((entry) => JSON.stringify(entry.fields))
    .sort()

/** Longer ones: more than one application, more than five steps, or the same thing done to several items. */
export const HARD: Task[] = [
  {
    id: 'finder-prefix',
    say: 'Rename the three text files in this Finder window so that each name starts with 2026- , for example north.txt becomes 2026-north.txt',
    prepare: ({ dir }) => {
      for (const name of ['north', 'south', 'east']) put(dir, `${name}.txt`, name)
      return [{ app: 'Finder', target: dir }]
    },
    done: ({ dir }) =>
      ['north', 'south', 'east'].every(
        (name) => text(dir, `2026-${name}.txt`) === name && !existsSync(join(dir, `${name}.txt`)),
      ),
  },
  {
    id: 'rename-from-list',
    say: 'Rename the files in the Finder window the way the list in the TextEdit window says',
    prepare: ({ dir }) => {
      for (const name of ['a', 'b', 'c']) put(dir, `${name}.txt`, name)
      const list = put(
        sceneDir(dir, 'list'),
        'plan.txt',
        'a.txt becomes intro.txt\nb.txt becomes body.txt\nc.txt becomes close.txt\n',
      )
      return [
        { app: 'TextEdit', target: list },
        { app: 'Finder', target: dir },
      ]
    },
    done: ({ dir }) =>
      text(dir, 'intro.txt') === 'a' &&
      text(dir, 'body.txt') === 'b' &&
      text(dir, 'close.txt') === 'c' &&
      ['a', 'b', 'c'].every((name) => !existsSync(join(dir, `${name}.txt`))),
  },
  {
    id: 'file-to-form',
    say: "Fill in the form in Safari with the visitor's details from the TextEdit window and press Register",
    prepare: ({ dir, site }) => [
      {
        app: 'TextEdit',
        target: put(dir, 'visitor.txt', 'Name: Jonas Reed\nCompany: Tidewater\nVisit: afternoon\n'),
      },
      { app: 'Safari', target: `${site.url}/visit` },
    ],
    done: ({ site }) =>
      same(site.sent, [
        { path: '/visit', fields: { name: 'Jonas Reed', company: 'Tidewater', slot: 'afternoon' } },
      ]),
  },
  {
    id: 'form-each',
    say: 'Register each of the two visitors listed in the TextEdit window with the form in Safari, one after the other',
    prepare: ({ dir, site }) => [
      {
        app: 'TextEdit',
        target: put(
          dir,
          'guests.txt',
          'Ada Quinn, Brightline, morning\nLeo Marsh, Coppergate, afternoon\n',
        ),
      },
      { app: 'Safari', target: `${site.url}/visit` },
    ],
    done: ({ site }) =>
      site.sent.length === 2 &&
      same(
        sentTo(site, '/visit'),
        [
          { name: 'Ada Quinn', company: 'Brightline', slot: 'morning' },
          { name: 'Leo Marsh', company: 'Coppergate', slot: 'afternoon' },
        ].map((fields) => JSON.stringify(fields)),
      ),
  },
  {
    id: 'web-to-file',
    say: 'Write the names of the pieces on the Safari page that cost less than 100 dollars into the TextEdit file, one on a line under the heading, and save it',
    prepare: ({ dir, site }) => [
      { app: 'Safari', target: `${site.url}/shop` },
      { app: 'TextEdit', target: put(dir, 'cheap.txt', 'Under 100 dollars:\n') },
    ],
    done: ({ dir }) => {
      const [head, ...rest] = lines(text(dir, 'cheap.txt'))
      return (
        head === 'Under 100 dollars:' &&
        rest.length === 3 &&
        ['Oak shelf', 'Steel lamp', 'Pine stool'].every((name) =>
          rest.some((line) => line.includes(name)),
        )
      )
    },
  },
  {
    id: 'sum-to-file',
    say: 'Add up the prices of the five pieces on the Safari page with the Calculator, write the total as the last line of the TextEdit file and save it',
    prepare: ({ dir, site }) => [
      { app: 'Calculator' },
      { app: 'TextEdit', target: put(dir, 'total.txt', 'Furniture total:\n') },
      { app: 'Safari', target: `${site.url}/shop` },
    ],
    done: ({ dir }) => {
      const written = lines(text(dir, 'total.txt'))
      return (
        written.length === 2 &&
        written[0] === 'Furniture total:' &&
        // 1,804 and 804.5 are other amounts
        /(?<![\d.,])804(\.0+)?(?!\d|[.,]\d)/.test(written[1]!)
      )
    },
  },
  {
    id: 'web-mark-under',
    say: 'On this page mark every piece of furniture that costs less than 200 dollars',
    prepare: ({ site }) => [{ app: 'Safari', target: `${site.url}/shop` }],
    done: ({ site }) =>
      same(site.sent.map((entry) => entry.fields.item).sort(), [
        'Linen chair',
        'Oak shelf',
        'Pine stool',
        'Steel lamp',
      ]),
  },
  {
    id: 'sources-to-document',
    say: 'Add the third quarter container figure from the Safari page and the two lines from the TextEdit window to the end of the Word document in GenOffice',
    prepare: ({ dir, site }) => [
      { app: 'TextEdit', target: put(dir, 'quote.txt', QUOTE) },
      { app: 'Safari', target: `${site.url}/report` },
    ],
    done: ({ document }) =>
      /7,?316/.test(document) &&
      document.includes('The tide keeps its own calendar.') &&
      document.includes('Ask the lamps.'),
  },
]

const pids = (app: string): Set<string> => {
  try {
    return new Set(execFileSync('pgrep', ['-x', app], { encoding: 'utf8' }).split('\n'))
  } catch {
    return new Set()
  }
}

/** Opens an application for a task and returns what closes it again: never one the user already had open. */
export function openFor({ app, target }: { app: string; target?: string }): () => void {
  const before = pids(app)
  const own = app === 'TextEdit' || app === 'Calculator'
  execFileSync('open', [...(own ? ['-n', '-F'] : []), '-a', app, ...(target ? [target] : [])])
  return () => {
    if (app === 'Finder') return
    for (const pid of pids(app)) if (pid && !before.has(pid)) process.kill(Number(pid))
  }
}

const OWN = ['TextEdit', 'Calculator']

/**
 * What a task leaves behind besides what it opened itself: the application
 * instances the model started and the pages of the task's site in Safari.
 * Left there, the next task reads a window that is not its own.
 */
export function leftovers(site: Site): () => void {
  const before = new Map(OWN.map((app) => [app, pids(app)]))
  return () => {
    for (const app of OWN) {
      for (const pid of pids(app)) {
        if (!pid || before.get(app)!.has(pid)) continue
        try {
          process.kill(Number(pid))
        } catch {
          // closed by openFor already
        }
      }
    }
    // telling Safari anything starts it when it is not running
    if (pids('Safari').size === 0) return
    try {
      execFileSync('osascript', [
        '-e',
        `tell application "Safari" to close (every tab of every window whose URL starts with "${site.url}")`,
      ])
    } catch {
      // no such tab
    }
  }
}

const NATIVE = join(__dirname, '../../apps/shell/native')
const SIDECAR = join(NATIVE, 'desktop-sidecar')

/** the app compiles the helper on its first desktop command, which is later than the first wait */
function sidecar(): string {
  const source = join(NATIVE, 'desktop-sidecar.swift')
  if (!existsSync(SIDECAR) || statSync(SIDECAR).mtimeMs < statSync(source).mtimeMs) {
    execFileSync('swiftc', ['-O', source, '-o', SIDECAR], { stdio: 'inherit' })
  }
  return SIDECAR
}

/** whether the application has a window up: a command sent before that finds nothing to work on */
export function shows(app: string): boolean {
  // a helper that cannot run fails the task with its own error, not as a window that never came
  const { windows } = JSON.parse(execFileSync(sidecar(), ['windows'], { encoding: 'utf8' })) as {
    windows: Array<{ plain: string }>
  }
  // the name `open -a` takes, whatever language the system shows it in
  return windows.some((window) => window.plain === app)
}

export function sceneDir(root: string, id: string): string {
  const dir = join(root, id)
  mkdirSync(dir, { recursive: true })
  return dir
}
