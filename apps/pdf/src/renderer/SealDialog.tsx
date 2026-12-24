import { useEffect, useMemo, useRef, useState } from 'react'
import { IconClose, IconPlus } from '@genoffice/ui/chrome-icons'
import type { ChangeEvent, ReactElement } from 'react'
import type { TFunc } from './i18n/locale'
import type { SavedSignature } from '../shared/ipc'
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
    window.pdfApi.removeSavedSignature(id).catch(() => {})
  }

  const confirm = () => {
    if (!picture || widthMm === null || !pagingOk) return
    const seal: SealImage = { kind: 'image', ...picture, sealWidthMm: widthMm }
    if (saveForReuse) window.pdfApi.addSavedSignature(seal).catch(() => {})
    onConfirm(seal, pagingPages ?? undefined)
  }

  return (
    <div className="pdf-modal-mask" onClick={onCancel}>
      <div
        ref={dialogRef}
        className="pdf-modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('sealTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="pdf-modal-title">{t('sealTitle')}</div>
        {saved.length > 0 && (
          <>
            <div className="pdf-sign-saved-label">{t('sealSaved')}</div>
            <div className="pdf-sign-saved">
              {saved.map((s) => (
                <div key={s.id} className="pdf-sign-saved-item">
                  <button className="pdf-sign-saved-pick" onClick={() => reuse(s)}>
                    {s.data.kind === 'image' && (
                      <img src={`data:image/png;base64,${s.data.image}`} alt="" />
                    )}
                  </button>
                  <button
                    className="pdf-sign-saved-del"
                    title={t('sealSavedDelete')}
                    onClick={() => removeSaved(s.id)}
                  >
                    <IconClose size={10} />
                  </button>
                </div>
              ))}
            </div>
          </>
        )}
        <input
          ref={fileRef}
          type="file"
          accept="image/png,image/jpeg"
          style={{ display: 'none' }}
          onChange={(e) => void pickImage(e)}
        />
        {picture ? (
          <button
            className="pdf-sign-imgbox"
            title={t('signAddImage')}
            onClick={() => fileRef.current?.click()}
          >
            <img className="pdf-sign-img" src={`data:image/png;base64,${picture.image}`} alt="" />
          </button>
        ) : (
          <button
            className="pdf-sign-imgbox pdf-sign-imgbox-empty"
            autoFocus
            onClick={() => fileRef.current?.click()}
          >
            <span className="pdf-sign-imgplus">
              <IconPlus size={24} />
            </span>
            {t('signAddImage')}
          </button>
        )}
        <label className={`pdf-sign-bw${picked ? '' : ' disabled'}`}>
          <input
            type="checkbox"
            checked={picked !== null && removePaper}
            disabled={!picked}
            onChange={(e) => setRemovePaper(e.target.checked)}
          />
          {t('sealRemoveBg')}
        </label>
        <label className="pdf-field">
          <span>{t('sealWidth')}</span>
          <input
            className="pdf-modal-input pdf-input-sm"
            type="number"
            min={SEAL_MIN_WIDTH_MM}
            max={SEAL_MAX_WIDTH_MM}
            step={1}
            value={widthText}
            aria-invalid={widthMm === null}
            onChange={(e) => setWidthText(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && confirm()}
          />
          <span className="pdf-print-unit">
            {picture && widthMm !== null
              ? `× ${Math.round(((widthMm * picture.height) / picture.width) * 10) / 10} mm`
              : 'mm'}
          </span>
        </label>
        <label className={`pdf-sign-bw${pageCount < 2 ? ' disabled' : ''}`}>
          <input
            type="checkbox"
            checked={paging}
            disabled={pageCount < 2}
            onChange={(e) => setPaging(e.target.checked)}
          />
          {t('sealPaging')}
        </label>
        {paging && (
          <label className="pdf-field">
            <span>{t('sealPagingPages')}</span>
            <input
              className="pdf-modal-input pdf-input-sm"
              value={pagesText}
              aria-invalid={!pagingOk}
              onChange={(e) => setPagesText(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && confirm()}
            />
          </label>
        )}
        <label className="pdf-sign-bw">
          <input
            type="checkbox"
            checked={saveForReuse}
            onChange={(e) => setSaveForReuse(e.target.checked)}
          />
          {t('sealSave')}
        </label>
        <div className="pdf-modal-actions">
          {picture && (
            <button
              className="pdf-modal-btn"
              onClick={() => {
                choice.current++
                setPicked(null)
                setReused(null)
              }}
            >
              {t('signClear')}
            </button>
          )}
          <span style={{ flex: 1 }} />
          <button className="pdf-modal-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            className="pdf-modal-btn primary"
            disabled={!picture || widthMm === null || !pagingOk}
            onClick={confirm}
          >
            {t('signPlace')}
          </button>
        </div>
        <div className="pdf-sign-hint">{t(paging ? 'sealPagingHint' : 'sealHint')}</div>
      </div>
    </div>
  )
}
