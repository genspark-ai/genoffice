/**
 * Tools > Thesaurus…: the pane beside the slide, laid out as PowerPoint's. Each
 * sense is a row named by its first word that folds the words under it; a word
 * is looked up when clicked, and its right-click menu copies it or inserts it
 * in place of the text selection of the edit in progress, which stays open.
 */
import { useEffect, useState } from 'react'
import { useI18n } from '../i18n/locale'
import { languageName } from '../proofing-languages'
import { saveEditSelection } from '../TextEditOverlay'
import { lookupSynonyms, type PartOfSpeech, type ThesaurusSense } from '../thesaurus'
import { ContextMenu } from './ContextMenu'
import { IconFind, IconSidebarCollapse } from './icons'

const POS_LABEL: Record<PartOfSpeech, string> = { n: 'n.', v: 'v.', a: 'adj.', r: 'adv.' }

export function ThesaurusPane({
  word,
  canInsert,
  onInsert,
  onCollapse,
}: {
  word: string
  canInsert: boolean
  onInsert: (synonym: string) => void
  onCollapse: () => void
}) {
  const { t, lang } = useI18n()
  const [text, setText] = useState(word)
  const [trail, setTrail] = useState<string[]>([word])
  const [senses, setSenses] = useState<ThesaurusSense[] | null>(null)
  const [folded, setFolded] = useState<ReadonlySet<number>>(new Set())
  const [menu, setMenu] = useState<{ x: number; y: number; word: string } | null>(null)
  const looked = trail[trail.length - 1]!
  useEffect(() => {
    let live = true
    setFolded(new Set())
    if (!looked.trim()) {
      setSenses([])
      return
    }
    void lookupSynonyms(looked)
      .catch((): ThesaurusSense[] => [])
      .then((found) => live && setSenses(found))
    return () => {
      live = false
    }
  }, [looked])
  // the selection Insert replaces is the editor's latest, however focus came to the pane
  useEffect(() => {
    document.addEventListener('selectionchange', saveEditSelection)
    return () => document.removeEventListener('selectionchange', saveEditSelection)
  }, [])
  const lookUp = (next: string) => {
    setText(next)
    const word = next.trim()
    // an empty start is nothing to go back to
    if (word && word !== looked.trim())
      setTrail((words) => (looked.trim() ? [...words, word] : [word]))
  }
  const back = () => {
    const words = trail.slice(0, -1)
    setTrail(words)
    setText(words[words.length - 1]!)
  }
  const fold = (i: number) =>
    setFolded((set) => {
      const next = new Set(set)
      if (!next.delete(i)) next.add(i)
      return next
    })
  const wordRow = (synonym: string, label = synonym) => (
    <button
      type="button"
      className="thesaurus-word"
      data-word={synonym}
      data-tip={label}
      onClick={() => lookUp(synonym)}
      onContextMenu={(e) => {
        e.preventDefault()
        setMenu({ x: e.clientX, y: e.clientY, word: synonym })
      }}
    >
      {label}
    </button>
  )
  return (
    <aside className="comments-pane thesaurus-pane" data-keep-edit="">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('appThesaurusTitle')}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('appThesaurusClose')}
            aria-label={t('appThesaurusClose')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>
      <div className="thesaurus-search">
        <input
          type="search"
          name="thesaurus-word"
          aria-label={t('ribbonIconSearch')}
          value={text}
          onChange={(e) => setText(e.target.value)}
          onKeyDown={(e) => e.key === 'Enter' && lookUp(text)}
        />
        <button
          type="button"
          name="thesaurus-search"
          data-tip={t('ribbonIconSearch')}
          aria-label={t('ribbonIconSearch')}
          onClick={() => lookUp(text)}
        >
          <IconFind size={14} />
        </button>
      </div>
      <div className="thesaurus-results">
        {senses?.length === 0 && (
          <p className="thesaurus-empty">
            {looked.trim() ? `${t('appThesaurusNoResults')} ` : ''}
            {t('appThesaurusEnglishOnly')}
          </p>
        )}
        {senses?.map((sense, i) => (
          <div key={i} className="thesaurus-sense">
            <div className="thesaurus-head">
              <button
                type="button"
                className={`selection-pane-twisty${folded.has(i) ? '' : ' open'}`}
                aria-expanded={!folded.has(i)}
                aria-label={`${sense.words[0]} (${POS_LABEL[sense.pos]})`}
                onClick={() => fold(i)}
              >
                ▸
              </button>
              {wordRow(sense.words[0]!, `${sense.words[0]} (${POS_LABEL[sense.pos]})`)}
            </div>
            {!folded.has(i) && sense.words.slice(1).map((w) => <div key={w}>{wordRow(w)}</div>)}
          </div>
        ))}
      </div>
      <div className="thesaurus-footer">
        <span>{languageName('en-US', lang)}</span>
        <button type="button" name="thesaurus-back" disabled={trail.length < 2} onClick={back}>
          {t('ribbonScreenshotBack')}
        </button>
      </div>
      {menu && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          keepEdit
          onClose={() => setMenu(null)}
          items={[
            {
              label: t('appThesaurusCopyWord', { word: menu.word }),
              onClick: () => void navigator.clipboard.writeText(menu.word),
            },
            {
              label: t('appThesaurusInsertWord', { word: menu.word }),
              disabled: !canInsert,
              onClick: () => onInsert(menu.word),
            },
          ]}
        />
      )}
    </aside>
  )
}
