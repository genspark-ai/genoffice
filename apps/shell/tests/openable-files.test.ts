import { describe, expect, it } from 'vitest'
import {
  KNOWN_UNSUPPORTED_EXTENSIONS,
  OPENABLE_EXTENSIONS,
  OPENABLE_FAMILIES,
} from '@genoffice/electron-utils/openable-files'
import { MIND_MAP_EXTENSIONS } from '../../whiteboard/src/shared/mind-map'
import { LEGACY_VISIO_RE, VISIO_EXTENSIONS } from '../../whiteboard/src/shared/visio'
import { appForPath } from '../src/main/app-routing'
import { TREE_FILE_EXTENSIONS } from '../src/main/folder-tree'
import { collectLaunchPaths } from '../src/main/launch-paths'
import { matchesExtFamily } from '../src/main/recent-files'

describe('the one table of openable extensions', () => {
  it('holds every Visio extension the whiteboard imports, and the legacy one as unsupported', () => {
    expect(OPENABLE_FAMILIES.whiteboard).toEqual(expect.arrayContaining([...VISIO_EXTENSIONS]))
    expect(OPENABLE_FAMILIES.whiteboard).toEqual(expect.arrayContaining([...MIND_MAP_EXTENSIONS]))
    const legacy = KNOWN_UNSUPPORTED_EXTENSIONS.filter((ext) => LEGACY_VISIO_RE.test(`a.${ext}`))
    expect(legacy).toEqual(['vsd'])
  })

  it('lists no extension twice or as both openable and unsupported', () => {
    expect(new Set(OPENABLE_EXTENSIONS).size).toBe(OPENABLE_EXTENSIONS.length)
    for (const ext of KNOWN_UNSUPPORTED_EXTENSIONS) expect(OPENABLE_EXTENSIONS).not.toContain(ext)
  })

  it('is what the route, the launch arguments, the folder tree and the sidebar filters accept', () => {
    for (const ext of OPENABLE_EXTENSIONS) {
      const path = `/x/file.${ext}`
      expect(appForPath(path), ext).toBeDefined()
      expect(
        collectLaunchPaths(['GenOffice', path], undefined, () => true),
        ext,
      ).toEqual([path])
      expect(TREE_FILE_EXTENSIONS.has(ext), ext).toBe(true)
    }
    for (const ext of [...VISIO_EXTENSIONS, ...MIND_MAP_EXTENSIONS]) {
      expect(appForPath(`/x/file.${ext}`)).toBe('whiteboard')
      expect(matchesExtFamily(ext, 'whiteboard')).toBe(true)
    }
    for (const ext of KNOWN_UNSUPPORTED_EXTENSIONS)
      expect(appForPath(`/x/file.${ext}`)).toBeUndefined()
  })
})
