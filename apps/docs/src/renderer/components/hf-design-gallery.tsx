import type { CSSProperties } from 'react'
import { PAGE_MARK, type HfParagraph } from '@genoffice/docx-engine'
import { HF_DESIGNS, type HfDesignKind } from '../editor/hf-designs'
import { useI18n } from '../i18n/locale'

/** the column the previews are drawn on (twips): only the order of the tab stops shows */
const PREVIEW_WIDTH = 9360

/** one paragraph of a design, small: the document's own colours, from the design's data */
function PreviewLine({ para }: { para: HfParagraph }) {
  const style: CSSProperties = { textAlign: para.align as CSSProperties['textAlign'] }
  if (para.shadingFill) style.backgroundColor = `#${para.shadingFill}`
  const side = (ch: 't' | 'b') => {
    const look = para.borderLines?.[ch]
    return look ? `${Math.max(1, look.szPt ?? 0.5)}px solid #${look.color}` : undefined
  }
  if (para.borders?.includes('t')) style.borderTop = side('t')
  if (para.borders?.includes('b')) style.borderBottom = side('b')
  // the runs between two tabs stand together at their stop
  const cells: HfParagraph['runs'][] = [[]]
  for (const run of para.runs)
    run.text.split('\t').forEach((text, i) => {
      if (i > 0) cells.push([])
      if (text) cells[cells.length - 1].push({ ...run, text })
    })
  return (
    <span className={`hf-design-line${cells.length > 1 ? ' tabbed' : ''}`} style={style}>
      {cells.map((runs, i) => (
        <span key={i}>
          {runs.map((run, k) => (
            <span
              key={k}
              style={{
                ...(run.color ? { color: `#${run.color}` } : {}),
                ...(run.shading ? { backgroundColor: `#${run.shading}` } : {}),
                ...(run.bold ? { fontWeight: 700 } : {}),
                ...(run.caps === 'all' ? { textTransform: 'uppercase' } : {}),
              }}
            >
              {run.text.replaceAll(PAGE_MARK, '1')}
            </span>
          ))}
        </span>
      ))}
    </span>
  )
}

/** The Built-In section at the top of the Header and Footer menus */
export function HfDesignGallery({
  kind,
  onPick,
}: {
  kind: HfDesignKind
  onPick: (id: string) => void
}) {
  const { t } = useI18n()
  return (
    <>
      <div className="layout-menu-head">{t('ribbonStyleSetBuiltIn')}</div>
      <div className="hf-design-list">
        {HF_DESIGNS.map((design) => (
          <button key={design.id} data-design={design.id} onClick={() => onPick(design.id)}>
            <span className="hf-design-name">{t(design.nameKey)}</span>
            <span className={`hf-design-page ${kind}`} aria-hidden="true">
              {design.paras(kind, PREVIEW_WIDTH).map((para, i) => (
                <PreviewLine key={i} para={para} />
              ))}
            </span>
          </button>
        ))}
      </div>
      <div className="rb-menu-sep" />
    </>
  )
}
