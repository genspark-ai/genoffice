import { describe, expect, it } from 'vitest'
import { COMMANDS, acceleratorFor, type CommandDef, type CommandId } from '../src/shared/commands'
import { MENU_LAYOUT, type MenuNode, type MenuTop } from '../src/shared/menu-layout'
import { tMain } from '../src/main/i18n-main'
import { zh } from '../src/main/i18n/menu/zh'

const TOPS: readonly MenuTop[] = MENU_LAYOUT
const MENU_COMMANDS = (Object.entries(COMMANDS) as [CommandId, CommandDef][]).filter(
  ([, def]) => def.menuKey,
)
const HOST_LABELS = ['menuWindow', 'menuSelectAll', 'menuNameWithAi']

function walk(nodes: readonly MenuNode[], visit: (node: MenuNode) => void): void {
  for (const node of nodes) {
    visit(node)
    if (typeof node !== 'string' && 'submenu' in node) walk(node.items, visit)
  }
}

function layoutCommands(): CommandId[] {
  const ids: CommandId[] = []
  for (const top of TOPS)
    walk(top.items, (node) => {
      if (node === '---') return
      if (typeof node === 'string') ids.push(node)
      else if ('cmd' in node) ids.push(node.cmd)
    })
  return ids
}

function hasLabel(key: string): boolean {
  if (HOST_LABELS.includes(key) || Object.hasOwn(zh, key)) return true
  return tMain('en', key as Parameters<typeof tMain>[1]) !== key
}

function normalized(chord: string, mac: boolean): string {
  const parts = chord
    .split('+')
    .map((part) => (part === 'CmdOrCtrl' ? (mac ? 'Cmd' : 'Ctrl') : part))
  const key = parts.pop()!
  return [...parts.sort(), key].join('+')
}

describe('slides menu layout', () => {
  it('lists the top-level menus in PowerPoint for Mac order', () => {
    expect(TOPS.map((top) => top.label)).toEqual([
      'menuFile',
      'menuEdit',
      'menuView',
      'menuInsert',
      'menuFormat',
      'menuArrange',
      'menuTools',
      'menuSlideShow',
      'menuWindow',
    ])
  })

  it('places only defined commands, and every command that has a menu label', () => {
    const placed = layoutCommands()
    for (const id of placed) expect(Object.hasOwn(COMMANDS, id), id).toBe(true)
    expect(new Set(placed)).toEqual(new Set(MENU_COMMANDS.map(([id]) => id)))
  })

  it('has a label for every command, submenu and relabelled item', () => {
    const keys: string[] = MENU_COMMANDS.map(([, def]) => def.menuKey!)
    for (const top of TOPS) {
      keys.push(top.label)
      walk(top.items, (node) => {
        if (typeof node === 'string') return
        if ('submenu' in node) keys.push(node.submenu)
        else if ('label' in node) keys.push(node.label)
      })
    }
    expect(keys.filter((key) => !hasLabel(key))).toEqual([])
  })

  it('gives each chord to one command per platform', () => {
    for (const mac of [true, false]) {
      const owners = new Map<string, string>()
      for (const id of Object.keys(COMMANDS) as CommandId[]) {
        const chord = acceleratorFor(id, mac)
        if (!chord) continue
        const key = normalized(chord, mac)
        expect(owners.get(key), `${key} on ${id}`).toBeUndefined()
        owners.set(key, id)
      }
      // chords the host-built items own: close, quit, minimize, hide, settings
      for (const taken of ['Cmd+W', 'Cmd+Q', 'Cmd+M', 'Cmd+H', 'Cmd+,', 'Ctrl+Q'])
        expect(owners.has(taken), taken).toBe(false)
    }
  })

  it('keeps every non-mac chord the menu had before the layout table', () => {
    const chords = (Object.keys(COMMANDS) as CommandId[])
      .map((id) => [id, acceleratorFor(id, false)] as const)
      .filter(([, chord]) => chord)
    expect(Object.fromEntries(chords)).toEqual({
      open: 'CmdOrCtrl+O',
      save: 'CmdOrCtrl+S',
      'save-as': 'CmdOrCtrl+Shift+S',
      print: 'CmdOrCtrl+P',
      undo: 'CmdOrCtrl+Z',
      redo: 'Shift+CmdOrCtrl+Z',
      cut: 'CmdOrCtrl+X',
      copy: 'CmdOrCtrl+C',
      paste: 'CmdOrCtrl+V',
      // PowerPoint for Windows' Replace
      replace: 'Ctrl+H',
      'zoom-in': 'CmdOrCtrl+=',
      'zoom-out': 'CmdOrCtrl+-',
      'zoom-reset': 'CmdOrCtrl+0',
    })
  })

  it('has no empty submenu and no stray separator', () => {
    const check = (items: readonly MenuNode[], where: string): void => {
      expect(items.length, where).toBeGreaterThan(0)
      expect(items[0], where).not.toBe('---')
      expect(items.at(-1), where).not.toBe('---')
      items.forEach((node, i) => {
        if (node === '---') expect(items[i + 1], where).not.toBe('---')
        else if (typeof node !== 'string' && 'submenu' in node) check(node.items, node.submenu)
      })
    }
    for (const top of TOPS) check(top.items, top.label)
  })

  it('puts Zoom…, Symbol… and Replace Fonts… where PowerPoint has them', () => {
    const itemsOf = (top: string, submenu?: string): readonly MenuNode[] => {
      const items = TOPS.find((t) => t.label === top)!.items
      if (!submenu) return items
      const sub = items.find(
        (n) => typeof n !== 'string' && 'submenu' in n && n.submenu === submenu,
      )
      return (sub as { items: readonly MenuNode[] }).items
    }
    expect(itemsOf('menuView', 'menuZoom').slice(-2)).toEqual(['---', 'zoom-dialog'])
    const insert = itemsOf('menuInsert')
    expect(insert[insert.indexOf('insert-equation') + 1]).toBe('insert-symbol')
    expect(itemsOf('menuEdit', 'menuFindMenu').at(-1)).toBe('replace-fonts')
    const format = itemsOf('menuFormat')
    expect(format.slice(format.indexOf('replace-fonts') - 1).slice(0, 3)).toEqual([
      '---',
      'replace-fonts',
      '---',
    ])
  })

  it('lists the File and Tools commands in PowerPoint order', () => {
    const itemsOf = (top: string) => TOPS.find((t) => t.label === top)!.items
    const file = itemsOf('menuFile').filter((n) => typeof n === 'string') as string[]
    const from = file.indexOf('save-as-template')
    expect(file.slice(from).filter((n) => n !== 'name-with-ai')).toEqual([
      'save-as-template',
      'file-move',
      'file-rename',
      '---',
      'always-read-only',
      '---',
      'page-setup',
      'print',
      '---',
      'properties',
    ])
    expect(itemsOf('menuTools')).toEqual([
      'spelling',
      'thesaurus',
      'translate',
      'proofing-language',
      'autocorrect-options',
    ])
  })

  it('carries a pick only on relabelled items of one command', () => {
    const picks = new Map<string, Set<string>>()
    for (const top of TOPS)
      walk(top.items, (node) => {
        if (typeof node === 'string' || !('cmd' in node) || node.payload === undefined) return
        const seen = picks.get(node.cmd) ?? new Set<string>()
        expect(seen.has(node.payload), `${node.cmd} ${node.payload}`).toBe(false)
        seen.add(node.payload)
        picks.set(node.cmd, seen)
      })
    expect([...picks.keys()].sort()).toEqual([
      'align-objects',
      'format-object',
      'insert-action-button',
      'insert-chart',
      'insert-shape',
      'insert-smartart',
      'insert-zoom',
    ])
  })
})
