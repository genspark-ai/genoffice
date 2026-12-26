import { describe, it, expect, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))

import { linkableShows, sideOp, sideState } from '../src/renderer/components/ActionSettingsDialog'
import { clipPixels } from '../src/renderer/components/ScreenshotDialog'
import { dblClickActionFor } from '../src/renderer/dblclick-action'
import { fileLinkName } from '../src/renderer/show-object-actions'
import { ACTION_BUTTONS, actionButtonOf } from '../src/shared/action-buttons'

describe('Action Settings: what one tab writes', () => {
  const none = sideState(undefined, 1)

  it('shows an object without an action as None, with the next slide ready to pick', () => {
    expect(none).toMatchObject({ mode: 'none', choice: 'nextslide', slideIndex: 1, sound: null })
  })

  it('leaves a side the user did not change alone', () => {
    expect(sideOp(none, none)).toBeUndefined()
    const jump = sideState({ link: { kind: 'action', action: 'endshow' } }, 1)
    expect(sideOp({ ...jump }, jump)).toBeUndefined()
  })

  it('writes the picked jump, slide or address', () => {
    expect(sideOp({ ...none, mode: 'link', choice: 'lastslideviewed' }, none)).toEqual({
      link: { kind: 'action', action: 'lastslideviewed' },
    })
    expect(sideOp({ ...none, mode: 'link', choice: 'slide', slideIndex: 4 }, none)).toEqual({
      link: { kind: 'slide', slideIndex: 4 },
    })
    expect(
      sideOp({ ...none, mode: 'link', choice: 'url', url: ' https://example.com ' }, none),
    ).toEqual({
      link: { kind: 'url', url: 'https://example.com' },
    })
  })

  it('keeps the sound the action has, embeds a new one, and removes an emptied action', () => {
    const had = sideState(
      { link: null, sound: { name: 'ding.wav', rId: 'rId2' }, highlight: true },
      1,
    )
    expect(sideOp({ ...had, highlight: false }, had)).toEqual({ link: null, sound: 'keep' })
    expect(sideOp({ ...had, sound: { name: 'new.wav', wavBase64: 'UklGRg==' } }, had)).toEqual({
      link: null,
      sound: { name: 'new.wav', wavBase64: 'UklGRg==' },
      highlight: true,
    })
    expect(sideOp({ ...had, sound: null, highlight: false }, had)).toBeNull()
  })

  it('does not write over an action it cannot express while that stays picked', () => {
    const other = sideState({ link: null, other: 'ppaction://macro?name=Go' }, 1)
    expect(other.mode).toBe('other')
    expect(sideOp({ ...other, highlight: true }, other)).toBeUndefined()
    expect(sideOp({ ...other, mode: 'none', highlight: true }, other)).toEqual({
      link: null,
      highlight: true,
    })
  })
})

describe('Action Settings: Hyperlink to Custom Show', () => {
  const none = sideState(undefined, 1)

  it('shows the show a file links to and its Show and return, and leaves it alone unchanged', () => {
    const linked = sideState({ link: { kind: 'customshow', id: 3, return: true } }, 1)
    expect(linked).toMatchObject({
      mode: 'link',
      choice: 'customshow',
      showId: 3,
      showReturn: true,
    })
    expect(sideOp({ ...linked }, linked)).toBeUndefined()
    const plain = sideState({ link: { kind: 'customshow', id: 3 } }, 1)
    expect(plain).toMatchObject({ choice: 'customshow', showId: 3, showReturn: false })
  })

  it('writes the picked show by its id, with return only when ticked', () => {
    const picked = { ...none, mode: 'link' as const, choice: 'customshow' as const, showId: 2 }
    expect(sideOp(picked, none)).toEqual({ link: { kind: 'customshow', id: 2 } })
    expect(sideOp({ ...picked, showReturn: true }, none)).toEqual({
      link: { kind: 'customshow', id: 2, return: true },
    })
  })

  it('keeps the id of a show that is gone when something else on the side changes', () => {
    const gone = sideState({ link: { kind: 'customshow', id: 9, return: true } }, 1)
    expect(sideOp({ ...gone, highlight: true }, gone)).toEqual({
      link: { kind: 'customshow', id: 9, return: true },
      highlight: true,
    })
  })

  it('offers the shows the file lists, not one still being made in the Custom Shows dialog', () => {
    expect(
      linkableShows([
        { id: '4', name: 'Short', slideIndices: [0] },
        { id: 'cs-abc', name: 'Draft', slideIndices: [1] },
      ]),
    ).toEqual([{ id: 4, name: 'Short' }])
  })
})

describe('action buttons', () => {
  it("are PowerPoint's twelve, in its menu order, each a preset of its own", () => {
    expect(ACTION_BUTTONS.map((b) => b.name)).toEqual([
      'BackPrevious',
      'ForwardNext',
      'Beginning',
      'End',
      'Home',
      'Information',
      'Return',
      'Movie',
      'Document',
      'Sound',
      'Help',
      'Custom',
    ])
    expect(new Set(ACTION_BUTTONS.map((b) => b.prst)).size).toBe(12)
    expect(actionButtonOf('actionButtonReturn')?.jump).toBe('lastslideviewed')
    expect(actionButtonOf('rect')).toBeUndefined()
  })
})

describe('Screen Clipping', () => {
  it('maps the rectangle drawn on the shown picture to the pixels of the capture', () => {
    const shot = { width: 2000, height: 1000 }
    expect(
      clipPixels({ x: 100, y: 50, w: 200, h: 100 }, { width: 500, height: 250 }, shot),
    ).toEqual({
      x: 400,
      y: 200,
      w: 800,
      h: 400,
    })
    expect(
      clipPixels({ x: 450, y: 240, w: 100, h: 100 }, { width: 500, height: 250 }, shot),
    ).toEqual({
      x: 1800,
      y: 960,
      w: 200,
      h: 40,
    })
  })
})

describe('Action Settings: a link to a file outside the deck', () => {
  const none = sideState(undefined, 1)
  const pres = {
    kind: 'presentation' as const,
    target: 'file:///Users/me/My%20deck.pptx',
    slide: 2,
    title: 'Plan',
  }

  it('reads Other File and Other PowerPoint Presentation back into the list', () => {
    const file = sideState({ link: { kind: 'file', target: 'notes/a.docx' } }, 1)
    expect(file).toMatchObject({ mode: 'link', choice: 'file', file: 'notes/a.docx', pres: null })
    expect(sideState({ link: pres }, 1)).toMatchObject({
      mode: 'link',
      choice: 'presentation',
      file: null,
      pres: { target: pres.target, slide: 2, title: 'Plan' },
    })
    expect(sideOp({ ...file }, file)).toBeUndefined()
  })

  it('writes the picked file, and the picked presentation with its slide', () => {
    expect(
      sideOp({ ...none, mode: 'link', choice: 'file', file: 'file:///tmp/a.pdf' }, none),
    ).toEqual({ link: { kind: 'file', target: 'file:///tmp/a.pdf' } })
    const { kind: _kind, ...picked } = pres
    expect(
      sideOp(
        { ...none, mode: 'link', choice: 'presentation', pres: picked, highlight: true },
        none,
      ),
    ).toEqual({ link: pres, highlight: true })
    expect(
      sideOp({ ...none, mode: 'link', choice: 'presentation', pres: { target: 'b.ppt' } }, none),
    ).toEqual({ link: { kind: 'presentation', target: 'b.ppt' } })
  })

  it('shows the file by its name', () => {
    expect(fileLinkName('file:///Users/me/My%20deck.pptx')).toBe('My deck.pptx')
    expect(fileLinkName('..\\notes\\a.docx')).toBe('a.docx')
    expect(fileLinkName('100%.xlsx')).toBe('100%.xlsx')
  })
})

describe('double-click on an embedded object', () => {
  const ctx = { editable: false, insideGroup: false, canEnterGroup: true, canPlayMedia: true }
  const ole = { type: 'picture', sourceId: 'o1', ole: true } as never

  it('opens it, and only where the canvas can', () => {
    expect(dblClickActionFor(ole, { ...ctx, canOpenObject: true })).toEqual({ kind: 'openObject' })
    expect(dblClickActionFor(ole, ctx)?.kind).not.toBe('openObject')
    // a member of a group opens as an object on the slide does
    expect(dblClickActionFor(ole, { ...ctx, insideGroup: true, canOpenObject: true })).toEqual({
      kind: 'openObject',
    })
  })
})
