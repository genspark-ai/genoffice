import { test, expect } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, freeMcpPort } from './helpers'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import http from 'node:http'

interface RpcResponse {
  status: number
  headers: http.IncomingHttpHeaders
  body: unknown
}

function parseBody(text: string): unknown {
  const trimmed = text.trim()
  if (!trimmed) return null
  if (trimmed.startsWith('{') || trimmed.startsWith('[')) {
    try {
      return JSON.parse(trimmed)
    } catch {
      return trimmed
    }
  }
  const out: unknown[] = []
  for (const line of trimmed.split('\n')) {
    if (!line.startsWith('data: ')) continue
    try {
      out.push(JSON.parse(line.slice(6)))
    } catch {
      /* endpoint/heartbeat line */
    }
  }
  return out.length === 1 ? out[0] : out
}

function postMcp(port: number, sessionId: string | null, payload: unknown): Promise<RpcResponse> {
  return new Promise((resolve, reject) => {
    const data = JSON.stringify(payload)
    const headers: Record<string, string | number> = {
      'Content-Type': 'application/json',
      'Content-Length': Buffer.byteLength(data),
      Accept: 'application/json, text/event-stream',
    }
    if (sessionId) headers['Mcp-Session-Id'] = sessionId
    const req = http.request(
      { hostname: '127.0.0.1', port, path: '/mcp', method: 'POST', headers },
      (res) => {
        let text = ''
        res.on('data', (c) => (text += c))
        res.on('end', () =>
          resolve({ status: res.statusCode ?? 0, headers: res.headers, body: parseBody(text) }),
        )
      },
    )
    req.on('error', reject)
    req.write(data)
    req.end()
  })
}

async function waitForHealth(port: number, timeoutMs = 20_000): Promise<void> {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    try {
      const ok = await new Promise<boolean>((resolve) => {
        const req = http.get({ hostname: '127.0.0.1', port, path: '/health' }, (res) => {
          res.resume()
          resolve(res.statusCode === 200)
        })
        req.on('error', () => resolve(false))
      })
      if (ok) return
    } catch {
      /* retry */
    }
    if (Date.now() > deadline) throw new Error('MCP server never became healthy')
    await new Promise((r) => setTimeout(r, 250))
  }
}

const note = (id: string, text: string) => ({
  id,
  type: 'note',
  x: 100,
  y: 100,
  width: 180,
  height: 150,
  color: '#fef08a',
  text,
})

test('MCP reads and changes a whiteboard page by page, and adds a page', async () => {
  test.setTimeout(120_000)
  const port = await freeMcpPort()
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-whiteboard-pages-'))
  const source = join(dir, 'plan.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'plan',
      pages: [
        { id: 'p1', name: 'Flow', shapes: [note('a', 'First')] },
        { id: 'p2', shapes: [note('b', 'Second'), note('c', 'Third')] },
      ],
    }),
  )
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-whiteboard-userdata-'))
  await writeFile(
    join(userDataDir, 'app-settings.json'),
    JSON.stringify({ onboardingSeen: true, mcpEnabled: true, mcpPort: port }),
  )
  const launched = await launchShell({
    videoDir: 'mcp-whiteboard-pages',
    userDataDir,
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    await expect(tabs).toHaveCount(2)
    await waitForHealth(port)

    const init = await postMcp(port, null, {
      jsonrpc: '2.0',
      id: 1,
      method: 'initialize',
      params: {
        protocolVersion: '2024-11-05',
        capabilities: {},
        clientInfo: { name: 'e2e', version: '1.0' },
      },
    })
    const sessionId = String(init.headers['mcp-session-id'] ?? '')
    expect(sessionId).not.toBe('')
    await postMcp(port, sessionId, { jsonrpc: '2.0', method: 'notifications/initialized' })
    let next = 2
    const call = async (name: string, args: Record<string, unknown>) => {
      const res = await postMcp(port, sessionId, {
        jsonrpc: '2.0',
        id: next++,
        method: 'tools/call',
        params: { name, arguments: args },
      })
      const body = res.body as {
        result?: { isError?: boolean; content?: Array<{ text?: string }> }
      }
      const text = body?.result?.content?.map((c) => c.text ?? '').join('') ?? ''
      return { isError: body?.result?.isError === true, text }
    }

    // the page on screen, with the list of pages
    const shown = await call('read_whiteboard', {})
    expect(shown.isError, shown.text).toBeFalsy()
    expect(JSON.parse(shown.text)).toMatchObject({
      page: 1,
      pages: 2,
      pageName: 'Flow',
      pageList: [
        { page: 1, name: 'Flow', objects: 1 },
        { page: 2, objects: 2 },
      ],
      count: 1,
    })

    // another page is read without the board turning to it
    const other = JSON.parse((await call('read_whiteboard', { page: 2 })).text)
    expect(other.objects.map((o: { text: string }) => o.text)).toEqual(['Second', 'Third'])
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    expect((await call('read_whiteboard', { page: 9 })).isError).toBe(true)

    // a change to another page lands there, and the board turns to it
    const changed = await call('apply_whiteboard_ops', {
      page: 2,
      ops: [{ op: 'delete', id: 'c' }],
    })
    expect(changed.isError, changed.text).toBeFalsy()
    expect(JSON.parse(changed.text)).toMatchObject({ page: 2, pages: 2 })
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(1)

    // a new page and what is drawn on it, in one list and one undo step
    const added = await call('apply_whiteboard_ops', {
      ops: [
        { op: 'add_page', name: 'Risks' },
        { op: 'add', shape: 'note', x: 0, y: 0, text: 'One', id: 'one' },
        { op: 'add', shape: 'note', x: 400, y: 0, text: 'Two', id: 'two' },
        { op: 'connect', from: 'one', to: 'two' },
      ],
    })
    expect(added.isError, added.text).toBeFalsy()
    expect(JSON.parse(added.text)).toMatchObject({ page: 3, pages: 3 })
    await expect(tabs).toHaveText(['Flow', 'Page 2', 'Risks'])
    await expect(tabs.nth(2)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(3)
    expect(JSON.parse((await call('read_whiteboard', {})).text)).toMatchObject({
      page: 3,
      pageName: 'Risks',
      count: 3,
    })

    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs).toHaveCount(2)
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')

    // a list that turns to a page itself: undo stays on the page it changed
    const turned = await call('apply_whiteboard_ops', {
      ops: [
        { op: 'use_page', page: 1 },
        { op: 'add', shape: 'note', x: 500, y: 100, text: 'Added' },
      ],
    })
    expect(turned.isError, turned.text).toBeFalsy()
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(2)
    await tabs.nth(1).click()
    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(1)

    // a list that is refused leaves the board on the page it shows
    const refused = await call('apply_whiteboard_ops', {
      page: 2,
      ops: [{ op: 'delete', id: 'no-such-object' }],
    })
    expect(refused.isError).toBe(true)
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
  } finally {
    await closeAndSaveVideo(launched, 'mcp-whiteboard-pages')
  }
})
