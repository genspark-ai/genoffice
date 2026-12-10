import { describe, expect, it } from 'vitest'
import { extractGskAppId, resolveGskAppId } from '../src/main/gsk-app-id'

describe('gsk app id', () => {
  it('reads the id the build wrote into the packaged metadata', () => {
    expect(extractGskAppId({ genofficeGskApp: { id: ' gapp_abc123 ' } })).toBe('gapp_abc123')
  })

  it('treats missing, empty or malformed metadata as no id', () => {
    expect(extractGskAppId(null)).toBeNull()
    expect(extractGskAppId({})).toBeNull()
    expect(extractGskAppId({ genofficeGskApp: 'gapp_abc' })).toBeNull()
    expect(extractGskAppId({ genofficeGskApp: { id: '' } })).toBeNull()
    expect(extractGskAppId({ genofficeGskApp: { id: 'gapp\r\nX-Other: 1' } })).toBeNull()
  })

  it('a packaged app ignores the environment and survives unreadable metadata', () => {
    const env = { GENOFFICE_GSK_APP_ID: 'gapp_env' }
    expect(resolveGskAppId(true, () => ({ genofficeGskApp: { id: 'gapp_pkg' } }), env)).toBe(
      'gapp_pkg',
    )
    expect(resolveGskAppId(true, () => ({}), env)).toBeNull()
    expect(
      resolveGskAppId(
        true,
        () => {
          throw new Error('unreadable')
        },
        env,
      ),
    ).toBeNull()
  })

  it('a source run takes the id from the environment only', () => {
    const readPackage = () => ({ genofficeGskApp: { id: 'gapp_pkg' } })
    expect(resolveGskAppId(false, readPackage, { GENOFFICE_GSK_APP_ID: 'gapp_env' })).toBe(
      'gapp_env',
    )
    expect(resolveGskAppId(false, readPackage, {})).toBeNull()
  })
})
