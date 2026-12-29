import { useEffect, useRef, useState, type KeyboardEvent } from 'react'
import { getMarkRange } from '@tiptap/core'
import type { Editor } from '@tiptap/core'
import { useI18n, type StringKey } from '../i18n/locale'
import { isSubmitEnter, useModalKeys } from './modal-keys'
import {
  TOP_ANCHOR,
  buildMailto,
  collectLinkTargets,
  ensureHeadingAnchor,
  linkKindOf,
  parseMailto,
  type LinkKind,
} from '../editor/link-targets'
import { linkSubject, pictureLinkTr, setPictureLink } from '../editor/picture-link'

const TABS: Array<{ key: LinkKind; nameKey: StringKey }> = [
  { key: 'web', nameKey: 'ribbonLinkTabWeb' },
  { key: 'doc', nameKey: 'ribbonLinkTabDoc' },
  { key: 'email', nameKey: 'ribbonLinkTabEmail' },
]

/** a place in this document: its top, a heading (by position) or an anchor name */
type Place =
  { kind: 'top' } | { kind: 'heading'; pos: number } | { kind: 'anchor'; name: string } | null

const RECENT_EMAILS_KEY = 'docs.link.recentEmails'
const RECENT_EMAILS_MAX = 8

function recentEmails(): string[] {
  try {
    const parsed: unknown = JSON.parse(localStorage.getItem(RECENT_EMAILS_KEY) ?? '[]')
    return Array.isArray(parsed) ? parsed.filter((v): v is string => typeof v === 'string') : []
  } catch {
    return []
  }
}

function rememberEmail(address: string): void {
  try {
    const next = [address, ...recentEmails().filter((a) => a !== address)]
    localStorage.setItem(RECENT_EMAILS_KEY, JSON.stringify(next.slice(0, RECENT_EMAILS_MAX)))
  } catch {
    /* storage unavailable: the list is a convenience */
  }
}

/** the name of the file a file: address points at, as the text of a link to it */
export function fileNameOfUrl(href: string): string | null {
  if (!/^file:/i.test(href)) return null
  try {
    const name = decodeURIComponent(new URL(href).pathname.split('/').pop() ?? '')
    return name || null
  } catch {
    return null
  }
}

/** Word's ScreenTip…: the text a link shows under the pointer, asked for in a small dialog of its own */
function ScreenTipDialog({
  value,
  onSubmit,
  onClose,
}: {
  value: string
  onSubmit: (value: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [text, setText] = useState(value)
  const submit = () => {
    onSubmit(text)
    onClose()
  }
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        // Escape and Tab stay with this dialog, not the one under it
        e.stopPropagation()
        keys.onKeyDown(e)
      }}
    >
      <div
        className="modal dlg ins screentip-dialog"
        role="dialog"
        aria-label={t('ribbonLinkScreenTip')}
      >
        <h2>{t('ribbonLinkScreenTip')}</h2>
        <div className="dlg-body">
          <input
            autoFocus
            className="dlg-input"
            name="linkScreenTip"
            aria-label={t('ribbonLinkScreenTip')}
            value={text}
            onChange={(e) => setText(e.target.value)}
            onKeyDown={(e) => {
              if (!isSubmitEnter(e)) return
              // the button that opened this dialog takes the focus back: the same key must not press it
              e.preventDefault()
              submit()
            }}
          />
        </div>
        <div className="modal-actions">
          <button type="button" className="btn-ghost" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button type="button" className="btn-primary" name="screenTipOk" onClick={submit}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** Insert Hyperlink dialog, shared by the ribbon and the native application menu */
export function LinkInsertModal({ editor, onClose }: { editor: Editor; onClose: () => void }) {
  const { t } = useI18n()
  const [tipping, setTipping] = useState(false)
  const tipButton = useRef<HTMLButtonElement>(null)
  // Escape in the ScreenTip dialog closes that one only
  const modalKeys = useModalKeys(tipping ? () => {} : onClose)
  // Word parity: a selected picture takes the link itself and stays where it
  // is. It has no text to display; the dialog shows where it leads now.
  const [subject] = useState(() => linkSubject(editor))
  const picture = subject.kind === 'picture' ? subject.target : null
  // an object that can hold no link: its text would replace the object
  const noSubject = subject.kind === 'none'
  useEffect(() => {
    if (noSubject) onClose()
  }, [noSubject, onClose])
  // Word parity: with the caret on an existing hyperlink the dialog EDITS it
  // — text and address pre-filled, plus Remove Link. Imported links carry the
  // same mark as in-app ones, but there was no way to view, change, or
  // remove any link after creation.
  const [linkAtOpen] = useState(() => {
    if (subject.kind !== 'text') return null
    const { $from, empty } = editor.state.selection
    const markType = editor.state.schema.marks.link
    if (!markType) return null
    const range = getMarkRange($from, markType)
    if (!range) return null
    // A non-empty selection reaching outside the link is a fresh insert over
    // that selection, not an edit of the link under its endpoint.
    const { from, to } = editor.state.selection
    if (!empty && (from < range.from || to > range.to)) return null
    // Read attrs from the run itself, not the selection: at the link's
    // trailing edge $head.marks() drops inclusive:false marks, so
    // getAttributes('link') comes back empty for a real link.
    const attrs = editor.state.doc
      .nodeAt(range.from)
      ?.marks.find((mark) => mark.type === markType)?.attrs
    if (!attrs) return null
    return {
      from: range.from,
      to: range.to,
      text: editor.state.doc.textBetween(range.from, range.to, ' '),
      href: typeof attrs.href === 'string' ? attrs.href : '',
      tooltip: typeof attrs.tooltip === 'string' ? attrs.tooltip : null,
    }
  })
  // Word parity: selected text pre-populates the display-text field, so a
  // select-then-link flow only needs the address.
  const [selectionAtOpen] = useState(() => {
    const { from, to } = editor.state.selection
    const text = subject.kind === 'text' && from !== to
    return { from, to, text: text ? editor.state.doc.textBetween(from, to, ' ') : '' }
  })
  const [targets] = useState(() => collectLinkTargets(editor.state.doc))
  const hrefAtOpen = (picture ? picture.link?.href : linkAtOpen?.href) ?? ''
  /** the dialog changes a link that is there, as against making one */
  const editing = picture ? !!picture.link : !!linkAtOpen
  const kindAtOpen = linkKindOf(hrefAtOpen)
  const [tab, setTab] = useState<LinkKind>(kindAtOpen)
  const [linkText, setLinkText] = useState(linkAtOpen ? linkAtOpen.text : selectionAtOpen.text)
  const [linkUrl, setLinkUrl] = useState(kindAtOpen === 'web' ? hrefAtOpen : '')
  const [place, setPlace] = useState<Place>(() => {
    if (kindAtOpen !== 'doc') return null
    const name = hrefAtOpen.slice(1)
    if (name === TOP_ANCHOR) return { kind: 'top' }
    const heading = targets.headings.find((h) => h.anchors.includes(name))
    return heading ? { kind: 'heading', pos: heading.pos } : { kind: 'anchor', name }
  })
  const [mail, setMail] = useState(
    () => (kindAtOpen === 'email' && parseMailto(hrefAtOpen)) || { address: '', subject: '' },
  )
  const [screenTip, setScreenTip] = useState(
    (picture ? picture.link?.tooltip : linkAtOpen?.tooltip) ?? '',
  )
  const [recent] = useState(recentEmails)

  /** an anchor the lists do not show (a bookmark inside an object, a target that is gone) */
  const strayAnchor =
    place?.kind === 'anchor' && !targets.bookmarks.some((b) => b.name === place.name)
      ? place.name
      : null

  /** what the active tab links to, with the text shown when the display text is left blank */
  const target = (): { href: string; label: string; headingPos?: number } | null => {
    if (tab === 'web') {
      const href = linkUrl.trim()
      return href ? { href, label: fileNameOfUrl(href) ?? href } : null
    }
    if (tab === 'email') {
      const href = buildMailto(mail)
      return href ? { href, label: mail.address.trim() } : null
    }
    if (!place) return null
    if (place.kind === 'top') return { href: `#${TOP_ANCHOR}`, label: t('ribbonLinkTopOfDoc') }
    if (place.kind === 'anchor') return { href: `#${place.name}`, label: place.name }
    const heading = targets.headings.find((h) => h.pos === place.pos)
    return heading ? { href: '', label: heading.text, headingPos: heading.pos } : null
  }
  const ready = target() !== null

  const insertLink = () => {
    const picked = target()
    if (!picked || !editor.isEditable) return
    const text = linkText.trim() || picked.label
    const tooltip = screenTip.trim() || null
    let href = picked.href
    if (picture) {
      const link = () => ({ href, ...(tooltip ? { tooltip } : {}) })
      const pos = picked.headingPos
      const current = kindAtOpen === 'doc' ? hrefAtOpen.slice(1) : undefined
      // the heading's bookmark is the document's; with a picture of the document it is one undo step
      const anchored = () =>
        editor.chain().command(({ tr }) => {
          if (pos === undefined) return true
          href = `#${ensureHeadingAnchor(tr, pos, current) ?? ''}`
          return href.length > 1
        })
      if (picture.editor === editor && !picture.strip) {
        anchored()
          .command(({ tr }) => pictureLinkTr(tr, picture, link()))
          .run()
      } else if (pos === undefined || anchored().run())
        // a picture of a header or footer: the bookmark made for it is the same step
        setPictureLink(picture, link(), pos !== undefined && !!picture.strip)
      if (!picture.editor.isDestroyed) picture.editor.view.focus()
      if (tab === 'email') rememberEmail(mail.address.trim())
      onClose()
      return
    }
    const chain = editor.chain().focus()
    if (picked.headingPos !== undefined) {
      const pos = picked.headingPos
      // the heading's bookmark and the link are one undo step; a node attribute
      // change moves no position, so the ranges captured at open still hold
      chain.command(({ tr }) => {
        const current = kindAtOpen === 'doc' ? hrefAtOpen.slice(1) : undefined
        href = `#${ensureHeadingAnchor(tr, pos, current) ?? ''}`
        return href.length > 1
      })
    }
    const attrs = () => ({
      href,
      rId: null,
      anchor: null,
      history: null,
      targetFrame: null,
      docLocation: null,
      tooltip,
    })
    if (linkAtOpen) {
      if (text === linkAtOpen.text.trim()) {
        // target-only change: re-mark the existing run so character
        // formatting, comments and inline objects survive
        chain
          .setTextSelection({ from: linkAtOpen.from, to: linkAtOpen.to })
          .command(({ commands }) => commands.setMark('link', attrs()))
      } else {
        chain.deleteRange({ from: linkAtOpen.from, to: linkAtOpen.to }).command(({ commands }) =>
          commands.insertContentAt(linkAtOpen.from, {
            type: 'text',
            text,
            marks: [{ type: 'link', attrs: attrs() }],
          }),
        )
      }
    } else if (selectionAtOpen.text && text === selectionAtOpen.text.trim()) {
      // untouched display text: mark the ORIGINAL selection instead of
      // re-inserting plain text — character formatting, comments and inline
      // objects in the selection survive
      chain
        .setTextSelection({ from: selectionAtOpen.from, to: selectionAtOpen.to })
        .command(({ commands }) => commands.setMark('link', attrs()))
    } else {
      chain.command(({ commands }) =>
        commands.insertContent({ type: 'text', text, marks: [{ type: 'link', attrs: attrs() }] }),
      )
    }
    if (!chain.run()) return
    if (tab === 'email') rememberEmail(mail.address.trim())
    onClose()
  }

  const removeLink = () => {
    if (picture) {
      // Word's Remove Hyperlink on a picture: the picture stays, only the link goes
      setPictureLink(picture, null)
      if (!picture.editor.isDestroyed) picture.editor.view.focus()
      onClose()
      return
    }
    if (!linkAtOpen || !editor.isEditable) return
    // Word's Remove Hyperlink: the text stays, only the link goes.
    editor
      .chain()
      .focus()
      .setTextSelection({ from: linkAtOpen.from, to: linkAtOpen.to })
      .unsetMark('link')
      .run()
    onClose()
  }

  const title = t(editing ? 'ribbonLinkEditTitle' : 'ribbonLinkInsertTitle')
  const onEnter = (e: KeyboardEvent) => isSubmitEnter(e) && insertLink()

  const placeRow = (key: string, label: string, value: Place, level = 0, detail = '') => {
    const selected = JSON.stringify(place) === JSON.stringify(value)
    return (
      <button
        key={key}
        type="button"
        role="option"
        aria-selected={selected}
        className={selected ? 'link-place active' : 'link-place'}
        style={{ paddingInlineStart: 10 + level * 14 }}
        onClick={() => setPlace(value)}
        onDoubleClick={insertLink}
      >
        <span className="link-place-name">{label}</span>
        {detail && <span className="link-place-detail">{detail}</span>}
      </button>
    )
  }

  if (noSubject) return null
  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg ins ins-one link-dialog" role="dialog" aria-label={title}>
        <h2>{title}</h2>
        <div className="link-row">
          <label className="dlg-field link-text">
            <span className="dlg-label">{t('ribbonLinkText')}</span>
            <input
              name="linkText"
              value={picture ? '' : linkText}
              onChange={(e) => setLinkText(e.target.value)}
              placeholder={picture ? undefined : t('ribbonLinkTextPh')}
              disabled={!!picture}
            />
          </label>
          <button
            type="button"
            name="screenTip"
            ref={tipButton}
            className="dlg-options"
            onClick={() => setTipping(true)}
          >
            {t('ribbonLinkScreenTip')}…
          </button>
        </div>
        <div className="dlg-tabs" role="tablist">
          {TABS.map(({ key, nameKey }) => (
            <button
              key={key}
              type="button"
              role="tab"
              aria-selected={tab === key}
              className={tab === key ? 'active' : ''}
              onClick={() => setTab(key)}
            >
              {t(nameKey)}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          <div className="dlg-panel">
            {tab === 'web' && (
              <div className="link-row link-address-row">
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonLinkAddress')}</span>
                  <input
                    name="linkAddress"
                    autoFocus
                    value={linkUrl}
                    onChange={(e) => setLinkUrl(e.target.value)}
                    placeholder="https://…"
                    onKeyDown={onEnter}
                  />
                </label>
                <button
                  type="button"
                  name="linkSelectFile"
                  className="dlg-options"
                  onClick={() => {
                    void window.desktop.pickLinkFile().then((file) => {
                      if (file) setLinkUrl(file.url)
                    })
                  }}
                >
                  {t('ribbonLinkSelect')}
                </button>
              </div>
            )}
            {tab === 'doc' && (
              <span className="dlg-label ins-above">{t('ribbonLinkSelectPlace')}</span>
            )}
            {tab === 'doc' && (
              <div
                className="dlg-list link-places"
                role="listbox"
                aria-label={t('ribbonLinkTabDoc')}
              >
                {placeRow('top', t('ribbonLinkTopOfDoc'), { kind: 'top' })}
                {targets.headings.length > 0 && (
                  <div className="link-place-group">{t('appNavTabHeadings')}</div>
                )}
                {targets.headings.map((h) =>
                  placeRow(`h${h.pos}`, h.text, { kind: 'heading', pos: h.pos }, h.level),
                )}
                {(targets.bookmarks.length > 0 || strayAnchor) && (
                  <div className="link-place-group">{t('ribbonBookmark')}</div>
                )}
                {targets.bookmarks.map((b) =>
                  placeRow(
                    `b${b.pos}-${b.name}`,
                    b.name,
                    { kind: 'anchor', name: b.name },
                    1,
                    b.preview,
                  ),
                )}
                {strayAnchor &&
                  placeRow('stray', strayAnchor, { kind: 'anchor', name: strayAnchor }, 1)}
              </div>
            )}
            {tab === 'email' && (
              <div className="link-email">
                <label className="dlg-field">
                  <span className="dlg-label ins-above">{t('ribbonLinkTabEmail')}</span>
                  <input
                    name="linkEmail"
                    autoFocus
                    type="email"
                    list="link-recent-emails"
                    value={mail.address}
                    onChange={(e) => setMail((m) => ({ ...m, address: e.target.value }))}
                    placeholder="name@example.com"
                    onKeyDown={onEnter}
                  />
                </label>
                <datalist id="link-recent-emails">
                  {recent.map((address) => (
                    <option key={address} value={address} />
                  ))}
                </datalist>
                <label className="dlg-field">
                  <span className="dlg-label ins-above">{t('ribbonPropSubject')}</span>
                  <input
                    name="linkSubject"
                    value={mail.subject}
                    onChange={(e) => setMail((m) => ({ ...m, subject: e.target.value }))}
                    onKeyDown={onEnter}
                  />
                </label>
              </div>
            )}
          </div>
        </div>
        <div className="modal-actions">
          {editing && (
            <button className="btn-ghost" onClick={removeLink}>
              {t('ribbonLinkRemove')}
            </button>
          )}
          <span className="dlg-actions-gap" />
          <button className="btn-ghost" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button className="btn-primary" disabled={!ready} onClick={insertLink}>
            {t(editing ? 'ribbonApply' : 'ribbonInsert')}
          </button>
        </div>
      </div>
      {tipping && (
        <ScreenTipDialog
          value={screenTip}
          onSubmit={setScreenTip}
          onClose={() => {
            setTipping(false)
            tipButton.current?.focus()
          }}
        />
      )}
    </div>
  )
}
