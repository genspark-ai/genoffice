import { useMemo, useState } from 'react'
import type { Editor } from '@tiptap/core'
import {
  latexToOmml,
  mathTokensOf,
  ommlFragmentsOf,
  ommlToLatex,
  ommlToMathML,
  patchMathTokens,
} from '@genoffice/docx-engine'
import { t, useI18n, type StringKey } from '../i18n/locale'
import { autoCaptionInserted } from '../editor/auto-caption'
import {
  equationBlockFromOmml,
  equationBlockJson,
  inlineEquationNodeFromOmml,
  inlineEquationNodeJson,
  keepMathParagraph,
} from '../editor/equation'
import { mathLimits } from '../editor/math-defaults'
import { equationAutoCorrect } from './equation-autocorrect'
import { isSubmitEnter, useModalKeys } from './modal-keys'

/** Built-in equation library (the common preset set for the "Insert Equation" dropdown) */
export const BUILTIN_EQUATIONS: Array<{ name: string; nameKey: StringKey; latex: string }> = [
  { name: 'Area of Circle', nameKey: 'appEqCircleArea', latex: 'A = \\pi r^2' },
  {
    name: 'Binomial Theorem',
    nameKey: 'appEqBinomial',
    latex: '(x+a)^n = \\sum_{k=0}^{n} \\binom{n}{k} x^k a^{n-k}',
  },
  {
    name: 'Expansion of a Sum',
    nameKey: 'appEqSumExpansion',
    latex: '(1+x)^n = 1 + \\frac{nx}{1!} + \\frac{n(n-1)x^2}{2!} + \\cdots',
  },
  {
    name: 'Fourier Series',
    nameKey: 'appEqFourier',
    latex:
      'f(x) = a_0 + \\sum_{n=1}^{\\infty} \\left( a_n \\cos \\frac{n\\pi x}{L} + b_n \\sin \\frac{n\\pi x}{L} \\right)',
  },
  { name: 'Pythagorean Theorem', nameKey: 'appEqPythagorean', latex: 'a^2 + b^2 = c^2' },
  {
    name: 'Quadratic Formula',
    nameKey: 'appEqQuadratic',
    latex: 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}',
  },
  {
    name: 'Taylor Expansion',
    nameKey: 'appEqTaylor',
    latex:
      'e^x = 1 + \\frac{x}{1!} + \\frac{x^2}{2!} + \\frac{x^3}{3!} + \\cdots, -\\infty < x < \\infty',
  },
  {
    name: 'Trig Identity',
    nameKey: 'appEqTrigIdentity',
    latex:
      '\\sin \\alpha \\pm \\sin \\beta = 2 \\sin \\frac{1}{2} (\\alpha \\pm \\beta) \\cos \\frac{1}{2} (\\alpha \\mp \\beta)',
  },
]

/** Build an equation block from LaTeX and insert it (protected block, genXml goes through the save path) */
export function insertEquationFromLatex(editor: Editor, latex: string): void {
  const before = editor.state.doc
  editor.chain().focus().insertContent(equationBlockJson(latex)).run()
  autoCaptionInserted(editor, 'equation', before)
}

/** Insert an inline equation at the cursor that flows with the text */
export function insertInlineEquationFromLatex(editor: Editor, latex: string): void {
  editor.chain().focus().insertContent(inlineEquationNodeJson(latex)).run()
}

/** Equation re-edit target (inline = inline node; block = standalone protected equation block) */
export interface MathEditTarget {
  pos: number
  latex: string
  kind: 'inline' | 'block'
  /** true when the equation came from a MathType OLE embed (saving converts it to native OMML) */
  isMathType?: boolean
  /** Original math fragment(s), including structure outside the editable LaTeX subset. */
  omml?: string
}

/** MathML preview (returns null with an error message when the LaTeX is invalid) */
function previewOf(latex: string): { mathml: string; omml: string } | { error: string } | null {
  if (!latex.trim()) return null
  try {
    const omml = `<m:oMath>${latexToOmml(latex, mathLimits())}</m:oMath>`
    return previewOmmlOf(omml)
  } catch (e) {
    return { error: e instanceof Error ? e.message : String(e) }
  }
}

/** Preview the original structure, including edits to individual text leaves. */
function previewOmmlOf(omml: string): { mathml: string; omml: string } | { error: string } {
  const mathml = ommlToMathML(omml, mathLimits())
  return mathml ? { mathml, omml } : { error: t('appPreviewUnavailable') }
}

/** Insert Equation dialog: LaTeX input + live MathML preview, shared by the ribbon and the native menu */
export function EquationModal({
  editor,
  onClose,
  editTarget,
}: {
  editor: Editor
  onClose: () => void
  /** When provided, "re-edit equation" mode: update that node instead of inserting */
  editTarget?: MathEditTarget
}) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const source = editTarget?.omml
  const zones = useMemo(() => (source ? ommlFragmentsOf(source).length : 0), [source])
  const [draftOmml, setDraftOmml] = useState(source)
  const tokens = useMemo(() => {
    if (!source || !draftOmml) return []
    // LaTeX describes the math, but regenerating it drops Word's matrix properties,
    // equation-array layout, boxes and phantoms. Patch their text in place by default.
    const keepLayout = /<m:(?:mPr|eqArr|box|borderBox|phant)(?=[\s/>])/.test(source)
    return !editTarget?.latex || keepLayout ? mathTokensOf(draftOmml) : []
  }, [source, draftOmml, editTarget?.latex])
  const [rewriting, setRewriting] = useState(false)
  const editText = !rewriting && (tokens.length > 0 || zones > 1)
  const [latex, setLatex] = useState(editTarget?.latex ?? '')
  const [inline, setInline] = useState(editTarget?.kind === 'inline')
  const draftLatex = useMemo(
    () => (source === draftOmml ? editTarget?.latex : draftOmml && ommlToLatex(draftOmml)) ?? '',
    [source, draftOmml, editTarget?.latex],
  )
  const keptOmml =
    editText || (latex === draftLatex && (!rewriting || latex)) ? draftOmml : undefined
  const preview = useMemo(
    () => (keptOmml ? previewOmmlOf(keptOmml) : previewOf(latex)),
    [keptOmml, latex],
  )
  const canInsert = preview !== null && 'mathml' in preview
  const changedLatex = rewriting && latex !== draftLatex
  const switchMode = () => {
    if (changedLatex && canInsert) setDraftOmml(preview.omml)
    if (!rewriting) setLatex(draftLatex)
    setRewriting(!rewriting)
  }

  const insert = () => {
    if (!canInsert || !editor.isEditable) return
    if (editTarget) {
      const node = editor.state.doc.nodeAt(editTarget.pos)
      if (keptOmml === source && source && !editTarget.isMathType) {
        onClose()
        return
      }
      if (editTarget.kind === 'inline' && node?.type.name === 'docInlineMath') {
        const display = Boolean(node.attrs.display)
        const next = keptOmml
          ? inlineEquationNodeFromOmml(keptOmml, ommlToLatex(keptOmml), display)
          : inlineEquationNodeJson(latex, display)
        const tr = editor.state.tr.setNodeMarkup(editTarget.pos, undefined, {
          ...next.attrs,
          omml: keepMathParagraph(String(node.attrs.omml ?? ''), String(next.attrs?.omml ?? '')),
          sizeHalfPoints: node.attrs.sizeHalfPoints ?? null,
        })
        editor.view.dispatch(tr)
      } else if (editTarget.kind === 'block' && node?.type.name === 'docProtected') {
        if (source && !editTarget.isMathType) {
          // The anchor owns the paragraph properties and any text around the equation.
          const omml = preview.omml
          const original = node.attrs.formulaDisplay
          const formulaDisplay = {
            ...original,
            tokens: mathTokensOf(omml),
            omml,
            mathml: original.mathml ? preview.mathml : undefined,
            latex: ommlToLatex(omml) ?? undefined,
          }
          const xml = node.attrs.genXml as string | null
          const genXml =
            xml && (zones > 1 ? patchMathTokens(xml, tokens) : xml.replace(source, () => omml))
          editor.view.dispatch(
            editor.state.tr.setNodeMarkup(editTarget.pos, undefined, {
              ...node.attrs,
              formulaDisplay,
              genXml,
              previewText: formulaDisplay.tokens.join(''),
            }),
          )
          onClose()
          return
        }
        const nextJson = keptOmml
          ? equationBlockFromOmml(keptOmml, ommlToLatex(keptOmml))
          : equationBlockJson(latex)
        const next = editor.schema.nodeFromJSON(nextJson)
        editor.view.dispatch(
          editor.state.tr.replaceWith(editTarget.pos, editTarget.pos + node.nodeSize, next),
        )
      }
    } else if (inline) {
      insertInlineEquationFromLatex(editor, latex)
    } else {
      insertEquationFromLatex(editor, latex)
    }
    onClose()
  }

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg ins ins-one equation-modal">
        <h2>{t(editTarget ? 'editorEquation' : 'appInsertEquation')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {editTarget?.isMathType && (
              <div className="equation-mathtype-note">{t('appMathTypeConvertNote')}</div>
            )}
            {editText && tokens.length > 0 && (
              <fieldset className="equation-tokens">
                <legend>{t('ribbonGroupText')}</legend>
                {tokens.map((value, index) => (
                  <input
                    key={index}
                    className="dlg-input"
                    aria-label={`${t('ribbonGroupText')} ${index + 1}`}
                    value={value}
                    onChange={(e) =>
                      setDraftOmml(
                        patchMathTokens(
                          draftOmml!,
                          tokens.map((token, i) => (i === index ? e.target.value : token)),
                        ),
                      )
                    }
                  />
                ))}
              </fieldset>
            )}
            {tokens.length > 0 && zones === 1 && (
              <button
                type="button"
                className="btn-ghost dlg-options"
                aria-pressed={rewriting}
                disabled={changedLatex && (!canInsert || mathTokensOf(preview.omml).length === 0)}
                onClick={switchMode}
              >
                {rewriting ? t('ribbonGroupText') : t('editorEditFormulaLatex')}
              </button>
            )}
            {!editText && (
              <label className="dlg-field">
                <span className="dlg-label">LaTeX</span>
                <input
                  value={latex}
                  onChange={(e) => setLatex(equationAutoCorrect(latex, e.target.value))}
                  placeholder={t('appLatexPlaceholder')}
                  onKeyDown={(e) => isSubmitEnter(e) && insert()}
                  autoFocus
                />
              </label>
            )}
            <div className="equation-preview dlg-preview">
              {preview === null && (
                <span className="equation-preview-hint">{t('appLatexPreviewHint')}</span>
              )}
              {preview !== null && 'error' in preview && (
                <span className="equation-preview-error">{preview.error}</span>
              )}
              {preview !== null && 'mathml' in preview && (
                <span dangerouslySetInnerHTML={{ __html: preview.mathml }} />
              )}
            </div>
            {!editTarget && (
              <label className="equation-inline-toggle dlg-check">
                <input
                  type="checkbox"
                  checked={inline}
                  onChange={(e) => setInline(e.target.checked)}
                />
                {t('appInlineEquationToggle')}
              </label>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" disabled={!canInsert} onClick={insert}>
            {editTarget?.isMathType
              ? t('appMathTypeConvertAction')
              : editTarget
                ? t('appUpdate')
                : t('appInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** Built-in equation gallery (ribbon Equation ▾ dropdown), with MathML thumbnail previews */
export function EquationGallery({
  editor,
  onPick,
  onCustom,
}: {
  editor: Editor
  onPick: () => void
  onCustom: () => void
}) {
  const { t } = useI18n()
  return (
    <div data-rb-panel="" className="equation-gallery">
      {BUILTIN_EQUATIONS.map((eq) => {
        const preview = previewOf(eq.latex)
        return (
          <button
            key={eq.nameKey}
            className="equation-gallery-item"
            data-tip={t(eq.nameKey)}
            onClick={() => {
              insertEquationFromLatex(editor, eq.latex)
              onPick()
            }}
          >
            <span className="equation-gallery-name">{t(eq.nameKey)}</span>
            {preview !== null && 'mathml' in preview && (
              <span
                className="equation-gallery-preview"
                dangerouslySetInnerHTML={{ __html: preview.mathml }}
              />
            )}
          </button>
        )
      })}
      <button className="equation-gallery-custom" onClick={onCustom}>
        {t('appInsertNewEquation')}
      </button>
    </div>
  )
}
