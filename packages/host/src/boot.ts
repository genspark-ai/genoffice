import { createDesktopHost, desktopBridge } from './desktop'
import { createFoundryHost, type FoundryConfig } from './foundry'
import { setHost } from './index'

/**
 * Chooses the host before an editor mounts.
 *
 * A page deployed as a Foundry widget carries its configuration in the page
 * itself, so the same build runs anywhere and nothing is fetched to find out
 * where it is:
 *
 *   <script type="application/json" id="genoffice-host">
 *     { "kind": "foundry", "ontology": "…", "objectType": "OfficeDocument", … }
 *   </script>
 *
 * or `window.GENOFFICE_HOST = { … }` set by a script that runs before the
 * bundle. In the desktop app the preload script's bridge
 * (`window.genofficeDesktop`) makes it the desktop host. Without any of these,
 * the editor is a plain browser tab (local files, downloads,
 * localStorage/IndexedDB).
 *
 * Authentication (`auth`):
 * - "session" (default): no Authorization header; the Foundry session cookie
 *   of the origin that serves the widget authenticates the same-origin calls.
 * - "parent": the bearer token is asked of the embedding window with
 *   postMessage ({ type: 'genoffice:token-request', id }) and read from its
 *   reply ({ type: 'genoffice:token', id, token }); only `parentOrigin` is
 *   trusted, and the token is cached until `expiresAt` (ms epoch) if given.
 */
export interface PageHostConfig {
  kind: 'foundry'
  baseUrl?: string
  ontology: string
  objectType: string
  properties: FoundryConfig['properties']
  saveVersionAction: string
  createDocumentAction: string
  auth?: 'session' | 'parent'
  /** required with auth "parent": the exact origin of the embedding page */
  parentOrigin?: string
}

declare global {
  interface Window {
    GENOFFICE_HOST?: PageHostConfig
  }
}

function readPageConfig(): PageHostConfig | null {
  if (typeof document === 'undefined') return null
  const el = document.getElementById('genoffice-host')
  if (el?.textContent?.trim()) {
    try {
      return JSON.parse(el.textContent) as PageHostConfig
    } catch (error) {
      console.error('[host] #genoffice-host is not valid JSON', error)
      return null
    }
  }
  return typeof window !== 'undefined' ? (window.GENOFFICE_HOST ?? null) : null
}

function parentTokenSource(parentOrigin: string): () => Promise<string | null> {
  let cached: { token: string; expiresAt: number } | null = null
  let seq = 0
  return () => {
    if (cached && Date.now() < cached.expiresAt - 30_000) return Promise.resolve(cached.token)
    if (window.parent === window) return Promise.resolve(null)
    const id = `t${++seq}`
    return new Promise((resolve) => {
      const timer = window.setTimeout(() => finish(null), 10_000)
      function finish(token: string | null) {
        window.clearTimeout(timer)
        window.removeEventListener('message', onMessage)
        resolve(token)
      }
      function onMessage(event: MessageEvent) {
        if (event.origin !== parentOrigin || event.source !== window.parent) return
        const data = event.data as {
          type?: string
          id?: string
          token?: unknown
          expiresAt?: unknown
        }
        if (data?.type !== 'genoffice:token' || data.id !== id) return
        const token = typeof data.token === 'string' ? data.token : null
        if (token)
          cached = {
            token,
            expiresAt:
              typeof data.expiresAt === 'number' ? data.expiresAt : Number.POSITIVE_INFINITY,
          }
        finish(token)
      }
      window.addEventListener('message', onMessage)
      window.parent.postMessage({ type: 'genoffice:token-request', id }, parentOrigin)
    })
  }
}

/** install the host the page asks for; returns which kind is in use */
export function installPageHost(): 'local' | 'foundry' | 'desktop' {
  const bridge = desktopBridge()
  if (bridge) {
    setHost(createDesktopHost(bridge))
    return 'desktop'
  }
  const config = readPageConfig()
  if (!config || config.kind !== 'foundry') return 'local'
  if (config.auth === 'parent' && !config.parentOrigin) {
    console.error('[host] auth "parent" needs parentOrigin; staying local')
    return 'local'
  }
  setHost(
    createFoundryHost({
      baseUrl: config.baseUrl ?? '',
      ontology: config.ontology,
      objectType: config.objectType,
      properties: config.properties,
      saveVersionAction: config.saveVersionAction,
      createDocumentAction: config.createDocumentAction,
      getToken:
        config.auth === 'parent'
          ? parentTokenSource(config.parentOrigin!)
          : () => Promise.resolve(null),
    }),
  )
  return 'foundry'
}
