import { useEffect, useMemo, useRef, useState } from 'react'
import { NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import { IconClose } from '@genoffice/ui/chrome-icons'
import type { ChangeEvent, ReactElement } from 'react'
import type { TFunc } from './i18n/locale'
import type { SavedSignature } from '../shared/ipc'
import { FieldError } from './field-error'
import { useModalDialog } from './modal-dialog'
import { fileToCanvas } from './SignatureDialog'
import { parsePageRanges } from './view-config'
import {
  SEAL_DEFAULT_WIDTH_MM,
  SEAL_MAX_WIDTH_MM,
  SEAL_MIN_WIDTH_MM,
  hasTransparency,
  inkBounds,
  isSeal,
  pagingGroups,
  parseSealWidthMm,
  whiteToAlpha,
} from './seal'
import type { SealImage } from './seal'

type SealPicture = Pick<SealImage, 'image' | 'width' | 'height'>

/** The picked picture as it will land: paper removed when asked, cropped to the seal itself */
function prepare(src: HTMLCanvasElement, removePaper: boolean): SealPicture | null {
  const ctx = src.getContext('2d', { willReadFrequently: true })
  if (!ctx) return null
  const img = ctx.getImageData(0, 0, src.width, src.height)
  if (removePaper) whiteToAlpha(img.data)
  const box = inkBounds(img.data, src.width, src.height)
  if (!box) return null
  const [x, y, w, h] = box
  const out = document.createElement('canvas')
  out.width = w
  out.height = h
  out.getContext('2d')?.putImageData(img, -x, -y)
  const image = out.toDataURL('image/png').split(',')[1]
  return image ? { image, width: w, height: h } : null
}

/** Seal dialog: pick a PNG/JPG (or a saved seal), set its width, then place it on a page */
export function SealDialog({
  t,
  pageCount,
  onCancel,
  onConfirm,
}: {
  t: TFunc
  pageCount: number
  onCancel: () => void
  /** `pagingPages`: 1-based page numbers a cross-page seal is split over */
  onConfirm: (seal: SealImage, pagingPages?: number[]) => void
}): ReactElement {
  const [picked, setPicked] = useState<HTMLCanvasElement | null>(null)
  const [removePaper, setRemovePaper] = useState(true)
  const [reused, setReused] = useState<SealPicture | null>(null)
  const [widthText, setWidthText] = useState(String(SEAL_DEFAULT_WIDTH_MM))
  const [saved, setSaved] = useState<SavedSignature[]>([])
  const [saveForReuse, setSaveForReuse] = useState(true)
  const [paging, setPaging] = useState(false)
  const [pagesText, setPagesText] = useState(`1-${pageCount}`)
  const fileRef = useRef<HTMLInputElement>(null)
  const pictureRef = useRef<HTMLButtonElement>(null)
  /** Bumped by every choice, so a picture still decoding cannot replace a later one */
  const choice = useRef(0)
  const dialogRef = useModalDialog(onCancel)

  useEffect(() => {
    let alive = true
    window.pdfApi
      .listSavedSignatures()
      .then((list) => {
        if (alive) setSaved(list.filter((s) => isSeal(s.data)))
      })
      .catch(() => {})
    return () => {
      alive = false
    }
  }, [])

  const picture = useMemo(
    () => (picked ? prepare(picked, removePaper) : reused),
    [picked, removePaper, reused],
  )
  const widthMm = parseSealWidthMm(widthText)
  const pagingPages = paging ? parsePageRanges(pagesText, pageCount) : null
  const pagingOk =
    !paging ||
    (pagingPages !== null &&
      pagingPages.length >= 2 &&
      (!picture || pagingGroups(pagingPages, picture.width).length > 0))

  const widthWrong = widthMm === null && widthText.trim() !== ''
  // "2-" is not wrong yet: its end is still being typed
  const pagesWrong = !pagingOk && pagesText.trim() !== '' && !/\d\s*[-–]\s*$/.test(pagesText)

  const widthErr = t('sealWidthErr', { min: SEAL_MIN_WIDTH_MM, max: SEAL_MAX_WIDTH_MM })
  const pagesErr = t('sealPagingErr', { n: pageCount })

  const pickImage = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    const mine = ++choice.current
    const canvas = await fileToCanvas(file)
    if (mine !== choice.current) return
    const data = canvas
      ?.getContext('2d', { willReadFrequently: true })
      ?.getImageData(0, 0, canvas.width, canvas.height).data
    if (!canvas || !data) return
    setReused(null)
    setPicked(canvas)
    setRemovePaper(!hasTransparency(data))
  }

  const reuse = (s: SavedSignature) => {
    if (!isSeal(s.data)) return
    choice.current++
    setPicked(null)
    setReused(s.data)
    setWidthText(String(s.data.sealWidthMm))
  }

  const removeSaved = (id: string) => {
    setSaved((prev) => prev.filter((s) => s.id !== id))
    // the pressed button goes away with its item: keep the focus in the dialog
    dialogRef.current?.focus()
    window.pdfApi.removeSavedSignature(id).catch(() => {})
  }

  const clear = () => {
    choice.current++
    setPicked(null)
    setReused(null)
    pictureRef.current?.focus()
  }

  const confirm = () => {
    if (!picture || widthMm === null || !pagingOk) return
    const seal: SealImage = { kind: 'image', ...picture, sealWidthMm: widthMm }
    if (saveForReuse) window.pdfApi.addSavedSignature(seal).catch(() => {})
    onConfirm(seal, pagingPages ?? undefined)
  }

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-seal-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('sealTitle')}
      >
        <h2>{dialogTitle(t('sealTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {saved.length > 0 && (
              <div className="dlg-group">
                <h3>{t('sealSaved')}</h3>
                <div className="sign-saved">
                  {saved.map((s) => (
                    <div key={s.id} className="sign-saved-item">
                      <button type="button" className="sign-saved-pick" onClick={() => reuse(s)}>
                        {s.data.kind === 'image' && (
                          <img src={`data:image/png;base64,${s.data.image}`} alt="" />
                        )}
                      </button>
                      <button
                        type="button"
                        className="sign-saved-del"
                        title={t('sealSavedDelete')}
                        onClick={() => removeSaved(s.id)}
                      >
                        <IconClose size={10} />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
            <div className="dlg-group">
              <input
                ref={fileRef}
                type="file"
                accept="image/png,image/jpeg"
                style={{ display: 'none' }}
                onChange={(e) => void pickImage(e)}
              />
              <button
                ref={pictureRef}
                type="button"
                className="sign-image"
                autoFocus
                title={picture ? t('signAddImage') : undefined}
                onClick={() => fileRef.current?.click()}
              >
                {picture ? (
                  <img src={`data:image/png;base64,${picture.image}`} alt="" />
                ) : (
                  t('signAddImage')
                )}
              </button>
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={picked !== null && removePaper}
                    disabled={!picked}
                    onChange={(e) => setRemovePaper(e.target.checked)}
                  />
                  {t('sealRemoveBg')}
                </label>
              </div>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('sealWidth'))}</span>
                  <NumberSpin
                    unit={
                      picture && widthMm !== null
                        ? `× ${Math.round(((widthMm * picture.height) / picture.width) * 10) / 10} mm`
                        : 'mm'
                    }
                  >
                    <input
                      type="number"
                      min={SEAL_MIN_WIDTH_MM}
                      max={SEAL_MAX_WIDTH_MM}
                      step={1}
                      value={widthText}
                      aria-invalid={widthWrong}
                      aria-describedby={widthWrong ? 'pdf-seal-width-error' : undefined}
                      onChange={(e) => setWidthText(e.target.value)}
                    />
                  </NumberSpin>
                </label>
                <FieldError
                  id="pdf-seal-width-error"
                  error={widthWrong ? widthErr : null}
                  reserve={[widthErr]}
                />
              </div>
            </div>
            <div className="dlg-group">
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={paging}
                    disabled={pageCount < 2}
                    onChange={(e) => setPaging(e.target.checked)}
                  />
                  {t('sealPaging')}
                </label>
              </div>
              {paging && (
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('sealPagingPages'))}</span>
                    <input
                      value={pagesText}
                      aria-invalid={pagesWrong}
                      aria-describedby={
                        pagesWrong && !widthWrong ? 'pdf-seal-pages-error' : undefined
                      }
                      onChange={(e) => setPagesText(e.target.value)}
                    />
                  </label>
                  <FieldError
                    id="pdf-seal-pages-error"
                    error={pagesWrong && !widthWrong ? pagesErr : null}
                    reserve={[pagesErr]}
                  />
                </div>
              )}
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={saveForReuse}
                    onChange={(e) => setSaveForReuse(e.target.checked)}
                  />
                  {t('sealSave')}
                </label>
              </div>
              <p className="pdf-dlg-note">{t(paging ? 'sealPagingHint' : 'sealHint')}</p>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          {picture && (
            <button type="button" onClick={clear}>
              {t('signClear')}
            </button>
          )}
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            disabled={!picture || widthMm === null || !pagingOk}
            onClick={confirm}
          >
            {t('signPlace')}
          </button>
        </div>
      </div>
    </div>
  )
}
