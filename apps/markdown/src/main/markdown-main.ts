import { existsSync, watch, type FSWatcher } from 'node:fs'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join, relative, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import {
  BrowserWindow,
  WebContentsView,
  app,
  dialog,
  ipcMain,
  net,
  protocol,
  safeStorage,
  shell,
} from 'electron'
import { webContents as allWebContents } from 'electron'
import type { WebContents } from 'electron'
import {
  MAX_REMOTE_IMAGE_BYTES,
  configuredDefaultSaveDir,
  fetchRemoteImage,
  readBodyCapped,
  saveImageFromUrl,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  safeExternalUrl,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@genoffice/electron-utils'
import { createI18n, getUiLang } from '@genoffice/i18n'
import { generateImageTool, documentMediaRoots } from '@genoffice/ai-search'
import { ImageExportSessions } from './image-export'
import { printMarkdownPdf } from './print-pdf'
import { atomicWriteFile } from './atomic-write'
import { versionCommit } from '@genoffice/doc-versioning'
import {
  createDocumentDiskWatcher,
  type DocumentDiskWatcher,
} from '@genoffice/electron-utils/disk-watch'
import {
  copyImageIntoOwnedAssets,
  discardPendingOwnedAssets,
  extractMarkdownImageSources,
  isInDocDir,
  pendingOwnedAssetsForDocument,
  prepareAssetsForSaveAs,
  reconcileOwnedAssets,
  renameOwnedAssetDocument,
  resolveSafeRelativeImagePath,
  resolveSafeVaultImagePath,
  resolveSourcePendingAfterSaveAs,
  rollbackPreparedSaveAsAssets,
  writeImageIntoOwnedAssets,
} from './asset-lifecycle'
import { createMarkdownConversionSession, writeMarkdownConversion } from './conversion-lifecycle'
import {
  isUserMarkdownTheme,
  normalizeMarkdownTheme,
  type MarkdownTheme,
} from '../shared/markdown-theme'
import { normalizeSourceWrap } from '../shared/source-wrap'
import { USER_THEMES_DIR_NAME, listUserThemes, readUserTheme, userThemeExists } from './user-themes'
import {
  normalizeMarkdownPageSize,
  sheetFromRequest,
  type MarkdownPageSize,
} from '../shared/markdown-page'
import { MARKDOWN_CHANNELS, MAX_PASTED_IMAGE_BYTES } from '../shared/ipc'
import { fromRemoteImageUrl } from '../shared/remote-image-url'
import type {
  ImageHostSaveResult,
  ImageHostState,
  WikiBacklink,
  WikiCreateNoteRequest,
  WikiCreateNoteResult,
  WikiGraph,
  WikiHeadEntry,
  WikiHeadsRequest,
  WikiLinkResolveRequest,
  WikiLinkResolved,
  WikiNoteEntry,
} from '../shared/ipc'
import { nodeFs, resolveWikiLinks } from './wiki-resolve'
import { listWikiNotes } from './wiki-notes'
import { createWikiNote } from './wiki-create'
import { wikiHeads } from './wiki-heads'
import { nodeVaultFs, warmWikiIndex, wikiBacklinks, wikiGraph, wikiTags } from './wiki-index'
import { rememberWikiFragment, takeWikiFragment } from './wiki-fragment'
import { uploadImageToHost } from './image-host'
import { createImageHostStore, DEV_IMAGE_HOST_FILE, type ImageHostStore } from './image-host-store'
import { createSafeStorageCipher, unavailableWhile } from './secret-cipher'
import { createSettingsFile } from './settings-file'
import {
  EXPORT_IMAGE_EXTS,
  EXPORT_IMAGE_MIME_BY_EXT,
  remoteExportImageMime,
  type ExportImageMime,
} from '../shared/export-image-mime'
import type {
  ExportDocxRequest,
  ExportFormat,
  ExportPdfRequest,
  ImageExportPreparation,
  ExportResult,
  ImageData,
  SaveMarkdownRequest,
  SaveMarkdownResult,
  SaveMode,
} from '../shared/ipc'

const tDlg = createI18n({
  zh: {
    dlgSaveTitle: '保存 Markdown 文档',
    filterMarkdown: '文本文件 (Markdown, TXT, JSON)',
    dlgPickImage: '选择图片',
    dlgSaveImage: '保存图片',
    filterImages: '图片',
    untitledFile: '未命名文档',
    closeUnsavedMsg: '此文档有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    dlgSaveTitle: 'Save Markdown Document',
    filterMarkdown: 'Text Files (Markdown, TXT, JSON)',
    dlgPickImage: 'Choose an Image',
    dlgSaveImage: 'Save Image',
    filterImages: 'Images',
    untitledFile: 'Untitled',
    closeUnsavedMsg: 'This document has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    dlgSaveTitle: 'Lưu tài liệu Markdown',
    filterMarkdown: 'Tệp văn bản (Markdown, TXT, JSON)',
    dlgPickImage: 'Chọn một hình ảnh',
    dlgSaveImage: 'Lưu hình ảnh',
    filterImages: 'Hình ảnh',
    untitledFile: 'Không có tiêu đề',
    closeUnsavedMsg: 'Tài liệu này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    dlgSaveTitle: 'Markdown belgesini kaydet',
    filterMarkdown: 'Metin dosyaları (Markdown, TXT, JSON)',
    dlgPickImage: 'Bir görsel seçin',
    dlgSaveImage: 'Görseli kaydet',
    filterImages: 'Görseller',
    untitledFile: 'Adsız',
    closeUnsavedMsg: 'Bu belge kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  hu: {
    dlgSaveTitle: 'Markdown-dokumentum mentése',
    filterMarkdown: 'Szövegfájlok (Markdown, TXT, JSON)',
    dlgPickImage: 'Kép kiválasztása',
    dlgSaveImage: 'Kép mentése',
    filterImages: 'Képek',
    untitledFile: 'Névtelen',
    closeUnsavedMsg: 'A dokumentum mentetlen módosításokat tartalmaz.',
    closeUnsavedDetail: 'Mented a módosításokat bezárás előtt?',
    btnSave: 'Mentés',
    btnDontSave: 'Ne mentsd',
    btnCancel: 'Mégse',
  },
  ja: {
    dlgSaveTitle: 'Markdown ドキュメントを保存',
    filterMarkdown: 'テキストファイル (Markdown, TXT, JSON)',
    dlgPickImage: '画像を選択',
    dlgSaveImage: '画像を保存',
    filterImages: '画像',
    untitledFile: '無題',
    closeUnsavedMsg: 'このドキュメントに未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    dlgSaveTitle: 'Markdown 문서 저장',
    filterMarkdown: '텍스트 파일 (Markdown, TXT, JSON)',
    dlgPickImage: '이미지 선택',
    dlgSaveImage: '이미지 저장',
    filterImages: '이미지',
    untitledFile: '제목 없음',
    closeUnsavedMsg: '이 문서에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    dlgSaveTitle: 'Enregistrer le document Markdown',
    filterMarkdown: 'Fichiers texte (Markdown, TXT, JSON)',
    dlgPickImage: 'Choisir une image',
    dlgSaveImage: "Enregistrer l'image",
    filterImages: 'Images',
    untitledFile: 'Sans titre',
    closeUnsavedMsg: 'Ce document contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    dlgSaveTitle: 'Markdown-Dokument speichern',
    filterMarkdown: 'Textdateien (Markdown, TXT, JSON)',
    dlgPickImage: 'Bild auswählen',
    dlgSaveImage: 'Bild speichern',
    filterImages: 'Bilder',
    untitledFile: 'Unbenannt',
    closeUnsavedMsg: 'Dieses Dokument enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    dlgSaveTitle: 'Guardar documento Markdown',
    filterMarkdown: 'Archivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Elegir imagen',
    dlgSaveImage: 'Guardar imagen',
    filterImages: 'Imágenes',
    untitledFile: 'Sin título',
    closeUnsavedMsg: 'Este documento tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    dlgSaveTitle: 'บันทึกเอกสาร Markdown',
    filterMarkdown: 'ไฟล์ข้อความ (Markdown, TXT, JSON)',
    dlgPickImage: 'เลือกรูปภาพ',
    dlgSaveImage: 'บันทึกรูปภาพ',
    filterImages: 'รูปภาพ',
    untitledFile: 'ไม่มีชื่อ',
    closeUnsavedMsg: 'เอกสารนี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'File teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih gambar',
    dlgSaveImage: 'Simpan Gambar',
    filterImages: 'Gambar',
    untitledFile: 'Tanpa judul',
    closeUnsavedMsg: 'Dokumen ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    dlgSaveTitle: 'Сохранить документ Markdown',
    filterMarkdown: 'Текстовые файлы (Markdown, TXT, JSON)',
    dlgPickImage: 'Выберите изображение',
    dlgSaveImage: 'Сохранить изображение',
    filterImages: 'Изображения',
    untitledFile: 'Без названия',
    closeUnsavedMsg: 'В этом документе есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    dlgSaveTitle: 'حفظ مستند Markdown',
    filterMarkdown: 'ملفات نصية (Markdown, TXT, JSON)',
    dlgPickImage: 'اختر صورة',
    dlgSaveImage: 'حفظ الصورة',
    filterImages: 'صور',
    untitledFile: 'بدون عنوان',
    closeUnsavedMsg: 'يحتوي هذا المستند على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    dlgSaveTitle: 'Salvar documento Markdown',
    filterMarkdown: 'Arquivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Escolher imagem',
    dlgSaveImage: 'Salvar imagem',
    filterImages: 'Imagens',
    untitledFile: 'Sem título',
    closeUnsavedMsg: 'Este documento tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    dlgSaveTitle: 'Salva documento Markdown',
    filterMarkdown: 'File di testo (Markdown, TXT, JSON)',
    dlgPickImage: 'Scegli immagine',
    dlgSaveImage: 'Salva immagine',
    filterImages: 'Immagini',
    untitledFile: 'Senza titolo',
    closeUnsavedMsg: 'Questo documento contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    dlgSaveTitle: 'Zapisz dokument Markdown',
    filterMarkdown: 'Pliki tekstowe (Markdown, TXT, JSON)',
    dlgPickImage: 'Wybierz obraz',
    dlgSaveImage: 'Zapisz obraz',
    filterImages: 'Obrazy',
    untitledFile: 'Bez tytułu',
    closeUnsavedMsg: 'Ten dokument ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    dlgSaveTitle: 'Uložit dokument Markdown',
    filterMarkdown: 'Textové soubory (Markdown, TXT, JSON)',
    dlgPickImage: 'Vyberte obrázek',
    dlgSaveImage: 'Uložit obrázek',
    filterImages: 'Obrázky',
    untitledFile: 'Bez názvu',
    closeUnsavedMsg: 'Tento dokument má neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    dlgSaveTitle: 'Markdown-document opslaan',
    filterMarkdown: 'Tekstbestanden (Markdown, TXT, JSON)',
    dlgPickImage: 'Kies een afbeelding',
    dlgSaveImage: 'Afbeelding opslaan',
    filterImages: 'Afbeeldingen',
    untitledFile: 'Naamloos',
    closeUnsavedMsg: 'Dit document bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'Fail teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih imej',
    dlgSaveImage: 'Simpan Imej',
    filterImages: 'Imej',
    untitledFile: 'Tanpa tajuk',
    closeUnsavedMsg: 'Dokumen ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    dlgSaveTitle: 'שמירת מסמך Markdown',
    filterMarkdown: 'קובצי טקסט (Markdown, TXT, JSON)',
    dlgPickImage: 'בחרו תמונה',
    dlgSaveImage: 'שמור תמונה',
    filterImages: 'תמונות',
    untitledFile: 'ללא שם',
    closeUnsavedMsg: 'במסמך הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    dlgSaveTitle: 'Markdown दस्तावेज़ सहेजें',
    filterMarkdown: 'पाठ फ़ाइलें (Markdown, TXT, JSON)',
    dlgPickImage: 'छवि चुनें',
    dlgSaveImage: 'छवि सहेजें',
    filterImages: 'छवियाँ',
    untitledFile: 'शीर्षकहीन',
    closeUnsavedMsg: 'इस दस्तावेज़ में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    dlgSaveTitle: '儲存 Markdown 文件',
    filterMarkdown: '文字檔 (Markdown, TXT, JSON)',
    dlgPickImage: '選擇圖片',
    dlgSaveImage: '儲存圖片',
    filterImages: '圖片',
    untitledFile: '未命名文件',
    closeUnsavedMsg: '此文件有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})
type DlgKey =
  | 'dlgSaveTitle'
  | 'filterMarkdown'
  | 'dlgPickImage'
  | 'dlgSaveImage'
  | 'filterImages'
  | 'untitledFile'
  | 'closeUnsavedMsg'
  | 'closeUnsavedDetail'
  | 'btnSave'
  | 'btnDontSave'
  | 'btnCancel'
const tm = (key: DlgKey) => tDlg(getUiLang(), key)

interface RuntimePaths {
  preloadPath: string
  rendererUrl?: string
  rendererFile?: string
  /** Shell router used to open exported PDFs in a new GenOffice tab. */
  openGeneratedPath?: (path: string) => boolean
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configureMarkdownRuntime(paths: RuntimePaths): void {
  runtime = paths
}

/** After a successful Markdown → PDF export: open the file in a PDF tab (shell)
 * or reveal it in the folder (standalone). Tab-opening failure must not
 * report the export itself as failed — the file is already persisted. */
function openExportedPdf(path: string): void {
  // Headless export must stay silent: no tab, no Finder window.
  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[markdown] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

/** Open path per view, queued at tab creation; the renderer consumes it after mount.
 * Kept until the view is destroyed so a reload (View > Reload) consumes it again. */
const openPathByWc = new Map<number, string>()
/** File paths granted to each view — readFile/save only allow these */
const allowedByWc = new Map<number, Set<string>>()
/** Current save target per view; absent = untitled document */
const savePathByWc = new Map<number, string>()
const diskWatcherByWc = new Map<number, DocumentDiskWatcher>()
/** Unsaved-changes flags mirrored from the renderer; drives the save prompt before closing a tab/window */
const dirtyByWc = new Set<number>()
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
/** Resolvers for menu-triggered saves, resolved when the renderer's save invoke completes */
const saveWaiters = new Map<number, (ok: boolean) => void>()
/** Resolvers for MCP reads of the live document text, resolved by the renderer's reply */
const readTextWaiters = new Map<number, (result: { text: string } | { error: string }) => void>()
/** one read per tab at a time: concurrent callers share this promise */
const readTextInFlight = new Map<number, Promise<string>>()
const vaultFs = nodeFs()

/** Fired after a save lands on a NEW path (untitled first save / Save As) — the shell syncs tab title, recents, projects */
let fileSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setMarkdownFileSavedHook(hook: (wc: WebContents, path: string) => void): void {
  fileSavedHook = hook
}

/** Fired after a "convert & open in Docs" export — the shell routes the new .docx to a docs tab */
let docxExportedHook: ((path: string) => void) | null = null
/** One marked cache session per app process. Old crash leftovers are removed after seven days. */
let conversionSessionPromise: Promise<string> | null = null

export function setMarkdownDocxExportedHook(hook: (path: string) => void): void {
  docxExportedHook = hook
}

function markdownConversionSession(): Promise<string> {
  conversionSessionPromise ??= createMarkdownConversionSession(
    join(app.getPath('userData'), 'markdown-conversions'),
  )
  return conversionSessionPromise
}

/** Shell menu export entry: ask the renderer to serialize and run the export flow */
export function sendMarkdownExportRequest(contents: WebContents, format: ExportFormat): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.exportRequest, format)
}

/** Shell menu Name with AI: the renderer asks for a name, then opens Save As with it */
export function sendMarkdownNameWithAiRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.nameWithAiRequest)
}

/** Shell menu Print: ask the renderer to build the print HTML and open the system dialog */
export function sendMarkdownPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.printRequest)
}

export function markdownIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

export function markdownFilePath(webContentsId: number): string | undefined {
  return savePathByWc.get(webContentsId)
}

/** The file was renamed on disk — re-grant the new path and tell the renderer */
export function markdownFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  const wcId = contents.id
  if (savePathByWc.get(wcId) === oldPath) savePathByWc.set(wcId, newPath)
  if (openPathByWc.get(wcId) === oldPath) openPathByWc.set(wcId, newPath)
  const allowed = allowedByWc.get(wcId)
  if (allowed?.has(oldPath)) allowed.add(newPath)
  if (savePathByWc.get(wcId) === newPath) void diskWatcherByWc.get(wcId)?.watch(newPath)
  void renameOwnedAssetDocument(oldPath, newPath).catch((error) => {
    console.warn('[markdown] asset manifest rename sync failed:', error)
  })
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.fileRenamed, newPath)
}

/**
 * Close guard: true means proceed with closing. Clean → true; dirty →
 * Save / Don't Save / Cancel. On Save, ask the renderer to serialize + write
 * and await the result; a canceled untitled-save dialog keeps the tab open.
 */
export async function requestMarkdownClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!dirtyByWc.has(contents.id) || contents.isDestroyed()) return true
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {
    const documentPath = savePathByWc.get(contents.id)
    if (documentPath) {
      const discarded = await discardPendingOwnedAssets(documentPath)
      if (discarded.errors.length > 0) {
        console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
      }
    }
    return true
  }
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(MARKDOWN_CHANNELS.closeSaveRequest)
  })
}

/**
 * Drop assets staged next to the document but never written into it — the MCP
 * "discard unsaved changes" path, same cleanup the interactive close prompt
 * runs when the user picks "Don't Save".
 */
export async function markdownDiscardPendingAssets(contents: WebContents): Promise<void> {
  const documentPath = savePathByWc.get(contents.id)
  if (!documentPath) return
  const discarded = await discardPendingOwnedAssets(documentPath)
  if (discarded.errors.length > 0) {
    console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
  }
}

/** Menu Save / Save As: ask the renderer to serialize and save; clean views resolve true immediately on plain save */
export function requestMarkdownSave(contents: WebContents, mode: SaveMode): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  if (mode === 'save' && !dirtyByWc.has(contents.id) && savePathByWc.has(contents.id)) {
    return Promise.resolve(true)
  }
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      saveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    saveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(MARKDOWN_CHANNELS.saveRequest, mode)
  })
}

/**
 * Read the live document text for an MCP `open_documents` read. Unlike reading
 * the file from disk this includes unsaved edits, which is the whole point of
 * reading an *open* document.
 *
 * Concurrent reads of the same tab share one request: the waiter slot below
 * holds a single resolver, so a second in-flight read would overwrite the first
 * and strand it until its 30s timeout (the same trap the docs close-state query
 * guards against).
 */
export function markdownReadText(contents: WebContents): Promise<string> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  const inFlight = readTextInFlight.get(wcId)
  if (inFlight) return inFlight
  const request = new Promise<string>((resolve, reject) => {
    // The renderer registers its listener while mounting, which can land after
    // the tab appears; a request sent before that is dropped silently. Re-send
    // on an interval until the renderer answers, the way the shell's own
    // control channel polls for a not-yet-ready editor.
    let settled = false
    const settle = (finish: () => void): void => {
      if (settled) return
      settled = true
      clearInterval(retry)
      clearTimeout(timer)
      readTextWaiters.delete(wcId)
      readTextInFlight.delete(wcId)
      finish()
    }
    const retry = setInterval(() => {
      if (contents.isDestroyed()) {
        settle(() => reject(new Error('the document is no longer open')))
        return
      }
      contents.send(MARKDOWN_CHANNELS.readTextRequest)
    }, 250)
    const timer = setTimeout(
      () => settle(() => reject(new Error('timed out reading the document'))),
      30_000,
    )
    readTextWaiters.set(wcId, (result) => {
      settle(() => {
        if ('text' in result) resolve(result.text)
        else reject(new Error(result.error))
      })
    })
    contents.send(MARKDOWN_CHANNELS.readTextRequest)
  })
  readTextInFlight.set(wcId, request)
  return request
}

/**
 * Save the live document to `filePath` with no dialog — the MCP close path
 * ("save before closing") and any agent that needs a silent write. Pointing the
 * view's save target at `filePath` first keeps `resolveSaveTarget` from ever
 * opening the save dialog, so the renderer's normal save (assets, manifest and
 * rewrite handling included) runs unattended.
 */
export function markdownSaveToPath(contents: WebContents, filePath: string): Promise<void> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  const previousPath = savePathByWc.get(wcId)
  const previousOpenPath = openPathByWc.get(wcId)
  savePathByWc.set(wcId, filePath)
  const allowed = allowedByWc.get(wcId) ?? new Set<string>()
  allowed.add(filePath)
  allowedByWc.set(wcId, allowed)
  return new Promise<void>((resolve, reject) => {
    const restore = (): void => {
      if (previousPath === undefined) savePathByWc.delete(wcId)
      else savePathByWc.set(wcId, previousPath)
      if (previousOpenPath === undefined) openPathByWc.delete(wcId)
      else openPathByWc.set(wcId, previousOpenPath)
    }
    const timer = setTimeout(() => {
      saveWaiters.delete(wcId)
      restore()
      reject(new Error('timed out saving the document'))
    }, 120_000)
    saveWaiters.set(wcId, (ok) => {
      clearTimeout(timer)
      if (ok) resolve()
      else {
        restore()
        reject(new Error('could not save the document'))
      }
    })
    contents.send(MARKDOWN_CHANNELS.saveRequest, 'save')
  })
}

async function writeTextAtomic(path: string, text: string): Promise<void> {
  await atomicWriteFile(path, Buffer.from(text, 'utf8'))
}

/**
 * A file-name stem from an untrusted source (a model's answer, or a heading).
 *
 * The answer is a bare string from outside the app, so it goes through the same
 * filter whichever name it is destined for: a stem carrying a separator, a
 * control character, or a trailing dot would otherwise become a path the save
 * refuses, or worse, writes somewhere else. Empty when nothing usable is left.
 */
function fileNameStem(raw: string | undefined): string {
  return (raw ?? '')
    .replace(/[/\\:*?"<>|]/g, '_')
    .slice(0, 80)
    .trim()
}

async function resolveSaveTarget(
  e: Electron.IpcMainInvokeEvent,
  mode: SaveMode,
  suggestedName?: string,
  defaultName?: string,
): Promise<string | null | 'canceled'> {
  const current = savePathByWc.get(e.sender.id)
  if (mode === 'save' && current) return current
  // AI auto-naming: silent first save of an untitled document
  if (mode === 'save' && !current && suggestedName) {
    const base = fileNameStem(suggestedName)
    if (base) {
      const dir = configuredDefaultSaveDir(app)
      let target = join(dir, `${base}.md`)
      for (let n = 1; existsSync(target); n++) target = join(dir, `${base}-${n}.md`)
      return target
    }
  }
  const win =
    BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
  // A name proposed by the model (or the document's first heading) prefills the
  // dialog rather than replacing it: the reader still chooses the location, and
  // cancelling still cancels. Without one, the dialog opens on the file's own
  // name, or on the untitled default for a document that has never been saved.
  const proposed = fileNameStem(defaultName)
  const defaultPath = proposed
    ? // keep the open file's extension: a .md proposal must not offer to
      // rewrite an opened .markdown (or .txt) file as a different format
      join(
        current ? dirname(current) : configuredDefaultSaveDir(app),
        `${proposed}${current ? extname(current) : '.md'}`,
      )
    : current
      ? join(dirname(current), basename(current))
      : join(configuredDefaultSaveDir(app), `${tm('untitledFile')}.md`)
  const picked = await showSaveDialogWithMemory(dialog, win, {
    title: tm('dlgSaveTitle'),
    defaultPath,
    filters: [{ name: tm('filterMarkdown'), extensions: ['md', 'markdown', 'txt', 'json'] }],
  })
  if (picked.canceled || !picked.filePath) return 'canceled'
  return picked.filePath
}

const DISPLAY_IMAGE_EXTS = new Set(Object.keys(EXPORT_IMAGE_MIME_BY_EXT))

/**
 * `![x](https://…)` for the editor canvas and the DOCX export: downloaded here
 * so the renderer never requests a remote host; the SSRF guard keeps the
 * model-writable URL off private hosts.
 */
async function downloadRemoteImage(
  url: string,
): Promise<{ bytes: Uint8Array; mime: ExportImageMime } | null> {
  try {
    const resp = await fetchRemoteImage(url)
    if (!resp?.ok) return null
    const bytes = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES)
    const mime = remoteExportImageMime(bytes, resp.headers.get('content-type'), url)
    return mime ? { bytes, mime } : null
  } catch {
    return null
  }
}

async function readRemoteImage(url: string): Promise<ImageData | null> {
  const image = await downloadRemoteImage(url)
  return image && { base64: Buffer.from(image.bytes).toString('base64'), mime: image.mime }
}

/**
 * Serves authored image paths to the editor DOM. A plain file:// <img> URL is
 * blocked whenever the renderer page is served over http (dev server), so the
 * renderer resolves images to md-asset:// instead. Only image files inside an
 * open document's directory are served.
 */
function registerImageProtocol(): void {
  protocol.handle('md-asset', async (request) => {
    let target: string
    try {
      target = decodeURIComponent(new URL(request.url).pathname)
    } catch {
      return new Response(null, { status: 400 })
    }
    if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
    target = resolve(target)
    if (!DISPLAY_IMAGE_EXTS.has(extname(target).toLowerCase()) || !existsSync(target)) {
      return new Response(null, { status: 404 })
    }
    let served: string | null = null
    for (const doc of new Set([...openPathByWc.values(), ...savePathByWc.values()])) {
      const dir = resolve(dirname(doc))
      // isInDocDir handles filesystem-root docs ("/", "C:\") whose dir
      // already ends in a separator — dir + sep would 403 every sibling.
      if (!isInDocDir(target, dir)) continue
      const safe = await resolveSafeRelativeImagePath(doc, relative(dir, target))
      if (safe) {
        served = safe
        break
      }
    }
    if (!served) {
      // a cross-folder embed resolves through the vault root the wiki resolver
      // walks, so the picture next to the note (vault attachments/ from a
      // nested note, the Obsidian layout) renders too: the same root decides,
      // realpath-resolved so a symlink escape is refused
      served = await resolveSafeVaultImagePath(configuredDefaultSaveDir(app), target)
    }
    if (!served) return new Response(null, { status: 403 })
    return net.fetch(pathToFileURL(served).toString())
  })

  protocol.handle('md-remote', async (request) => {
    const url = fromRemoteImageUrl(request.url)
    if (!url) return new Response(null, { status: 400 })
    const image = await downloadRemoteImage(url)
    if (!image) return new Response(null, { status: 404 })
    return new Response(Buffer.from(image.bytes), {
      headers: { 'content-type': image.mime, 'x-content-type-options': 'nosniff' },
    })
  })
}

const imageExports = new ImageExportSessions()

let ipcRegistered = false

function registerMarkdownIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  registerImageProtocol()

  ipcMain.handle(MARKDOWN_CHANNELS.consumePending, (e) => {
    const pending = openPathByWc.get(e.sender.id) ?? null
    // the vault root is known from here on: start the index so the backlinks
    // panel and the graph usually find it already built
    if (pending) warmWikiIndex(configuredDefaultSaveDir(app))
    return pending
  })

  // ---- headless export mode (--headless-export) ----

  ipcMain.handle(MARKDOWN_CHANNELS.consumeHeadlessExport, (e): string | null => {
    const target = headlessExportTargets.get(e.sender.id) ?? null
    headlessExportTargets.delete(e.sender.id)
    return target
  })

  ipcMain.on(MARKDOWN_CHANNELS.headlessExportDone, (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  ipcMain.on(MARKDOWN_CHANNELS.ackFileChangedOnDisk, (e) => {
    void diskWatcherByWc.get(e.sender.id)?.acknowledge()
  })

  ipcMain.handle(MARKDOWN_CHANNELS.readFile, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('markdown: path not granted to this view')
    }
    return await readFile(path, 'utf8')
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.resolveWikiLinks,
    async (_e, request: WikiLinkResolveRequest): Promise<Record<string, WikiLinkResolved>> => {
      const fromPath = typeof request?.fromPath === 'string' ? request.fromPath : ''
      const targets = Array.isArray(request?.targets)
        ? request.targets.filter((t): t is string => typeof t === 'string')
        : []
      const resolved = await resolveWikiLinks(
        targets,
        { fromPath, root: configuredDefaultSaveDir(app) },
        vaultFs,
      )
      // a Map is structured-cloneable but arrives as an empty object; ship the
      // shape the renderer asked for
      return Object.fromEntries(resolved)
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.rememberWikiFragment, (_e, path: unknown, fragment: unknown) => {
    if (typeof path !== 'string' || typeof fragment !== 'string') return
    rememberWikiFragment(path, fragment)
  })

  ipcMain.handle(MARKDOWN_CHANNELS.takeWikiFragment, (_e, path: unknown): string =>
    typeof path === 'string' ? takeWikiFragment(path) : '',
  )

  ipcMain.handle(MARKDOWN_CHANNELS.listWikiNotes, async (): Promise<WikiNoteEntry[]> =>
    listWikiNotes(configuredDefaultSaveDir(app), nodeFs()),
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.wikiHeads,
    async (_e, request: WikiHeadsRequest): Promise<WikiHeadEntry[]> => {
      const target = typeof request?.target === 'string' ? request.target : ''
      const fromPath = typeof request?.fromPath === 'string' ? request.fromPath : ''
      return wikiHeads(target, fromPath, configuredDefaultSaveDir(app))
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.createWikiNote,
    async (e, request: WikiCreateNoteRequest): Promise<WikiCreateNoteResult> => {
      const target = typeof request?.target === 'string' ? request.target : ''
      if (!target) return { ok: false }
      // where a bare name lands follows the document this view holds: the
      // saved path wins (Save As moved it), the opened path is the fallback
      const fromPath = savePathByWc.get(e.sender.id) ?? openPathByWc.get(e.sender.id) ?? ''
      const made = await createWikiNote(target, {
        root: configuredDefaultSaveDir(app),
        fromDir: fromPath ? dirname(fromPath) : '',
      }).catch(() => null)
      return made ? { ok: true, ...made } : { ok: false }
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiBacklinks, (_e, path: unknown): Promise<WikiBacklink[]> =>
    typeof path === 'string'
      ? wikiBacklinks(configuredDefaultSaveDir(app), path, nodeVaultFs())
      : Promise.resolve([]),
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiGraph, (): Promise<WikiGraph> =>
    wikiGraph(configuredDefaultSaveDir(app), nodeVaultFs()),
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiTags, (): Promise<{ tag: string; files: string[] }[]> =>
    wikiTags(configuredDefaultSaveDir(app), nodeVaultFs()),
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.save,
    async (e, request: SaveMarkdownRequest): Promise<SaveMarkdownResult> => {
      const waiter = saveWaiters.get(e.sender.id)
      saveWaiters.delete(e.sender.id)
      const done = (result: SaveMarkdownResult): SaveMarkdownResult => {
        waiter?.(result.ok && !('canceled' in result))
        return result
      }
      if (typeof request?.text !== 'string') {
        return done({ ok: false, error: 'markdown: bad save request' })
      }
      if (
        request.imageSources !== undefined &&
        (!Array.isArray(request.imageSources) ||
          request.imageSources.some((source) => typeof source !== 'string'))
      ) {
        return done({ ok: false, error: 'markdown: bad image references' })
      }
      const mode: SaveMode = request.mode === 'saveAs' ? 'saveAs' : 'save'
      const pathAtRequest = savePathByWc.get(e.sender.id)
      const pendingAtRequest = pathAtRequest
        ? await pendingOwnedAssetsForDocument(pathAtRequest)
        : []
      try {
        const suggestedName =
          typeof request.suggestedName === 'string' ? request.suggestedName : undefined
        const defaultName =
          typeof request.defaultName === 'string' ? request.defaultName : undefined
        const target = await resolveSaveTarget(e, mode, suggestedName, defaultName)
        if (target === 'canceled') return done({ ok: true, canceled: true })
        if (!target) return done({ ok: false, error: 'markdown: no save target' })
        const currentPath = pathAtRequest
        const isNewPath = currentPath !== target
        const imageSources = [...(request.imageSources ?? [])]
        const knownImageSources = new Set(imageSources)
        for (const source of extractMarkdownImageSources(request.text)) {
          if (knownImageSources.has(source)) continue
          knownImageSources.add(source)
          imageSources.push(source)
        }
        const prepared =
          currentPath && resolve(dirname(currentPath)) !== resolve(dirname(target))
            ? await prepareAssetsForSaveAs(currentPath, target, request.text, imageSources)
            : null
        const textToWrite = prepared?.text ?? request.text
        const savedImageSources = prepared?.imageSources ?? imageSources
        const watcher = diskWatcherByWc.get(e.sender.id)
        if (watcher && !isNewPath && request.overwrite !== true && !(await watcher.isCurrent())) {
          if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
          return done({ ok: false, error: 'markdown: file changed on disk', conflict: true })
        }
        watcher?.beginOwnWrite()
        try {
          await writeTextAtomic(target, textToWrite)
        } catch (error) {
          if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
          throw error
        } finally {
          await watcher?.endOwnWrite(target)
        }
        // git-backed version history: commit the text that just landed
        versionCommit(
          app.getPath('userData'),
          target,
          new TextEncoder().encode(textToWrite),
          'manual',
        )
        savePathByWc.set(e.sender.id, target)
        // keep the reload path in sync — a stale openPathByWc would make a
        // reloaded renderer load the OLD file and then save it over the new one
        openPathByWc.set(e.sender.id, target)
        const allowed = allowedByWc.get(e.sender.id) ?? new Set<string>()
        allowed.add(target)
        allowedByWc.set(e.sender.id, allowed)
        dirtyByWc.delete(e.sender.id)
        const pendingNames = prepared
          ? prepared.created.map((record) => record.name)
          : currentPath && resolve(currentPath) === resolve(target)
            ? pendingAtRequest
            : []
        const reconciled = await reconcileOwnedAssets(target, savedImageSources, { pendingNames })
        if (reconciled.errors.length > 0) {
          console.warn('[markdown] asset reconciliation incomplete:', reconciled.errors)
        }
        if (mode === 'saveAs' && currentPath && resolve(currentPath) !== resolve(target)) {
          const sourceResolved = await resolveSourcePendingAfterSaveAs(
            currentPath,
            pendingAtRequest,
          )
          if (sourceResolved.errors.length > 0) {
            console.warn(
              '[markdown] source asset reconciliation incomplete:',
              sourceResolved.errors,
            )
          }
        }
        if (isNewPath) fileSavedHook?.(e.sender, target)
        return done({
          ok: true,
          path: target,
          ...(prepared?.rewrites.length
            ? { imageRewrites: prepared.rewrites, writtenText: textToWrite }
            : {}),
        })
      } catch (err) {
        return done({ ok: false, error: err instanceof Error ? err.message : String(err) })
      }
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.pickImage, async (e): Promise<string | null> => {
    const docPath = savePathByWc.get(e.sender.id)
    if (!docPath) return null
    const win =
      BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
    const picked = await showOpenDialogWithMemory(dialog, win, {
      title: tm('dlgPickImage'),
      filters: [{ name: tm('filterImages'), extensions: EXPORT_IMAGE_EXTS }],
      properties: ['openFile'],
    })
    const source = picked.filePaths[0]
    if (picked.canceled || !source) return null
    return copyImageIntoOwnedAssets(docPath, source)
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.saveImage,
    async (e, data: { base64?: unknown; ext?: unknown }): Promise<string | null> => {
      const docPath = savePathByWc.get(e.sender.id)
      const ext = String(data?.ext ?? '').toLowerCase()
      if (!docPath || typeof data?.base64 !== 'string' || !data.base64) return null
      if (!EXPORT_IMAGE_EXTS.includes(ext)) return null
      if (data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4) return null
      return writeImageIntoOwnedAssets(docPath, `image.${ext}`, Buffer.from(data.base64, 'base64'))
    },
  )

  // markdown-owned (like docs:ai-generate-image): the shared ai:* handlers are
  // shell-registered, but image generation is gated per app
  ipcMain.handle(
    MARKDOWN_CHANNELS.aiGenerateImage,
    (e, op: { prompt?: unknown; aspectRatio?: unknown }) =>
      generateImageTool(
        join(app.getPath('userData'), 'ai-settings.json'),
        {
          prompt: String(op?.prompt ?? ''),
          aspectRatio: op?.aspectRatio ? String(op.aspectRatio) : undefined,
        },
        // markdown keeps pasted/picked images as doc-relative assets, so the
        // open document's own directory is the media root
        { mediaRoots: documentMediaRoots(markdownFilePath(e.sender.id), undefined) },
      ),
  )

  // ---- image host (genoffice#388): bring-your-own storage for pasted images,
  // with the local assets/ copy kept as the renderer's fallback ----
  const imageHostConfigPath = (): string => join(app.getPath('userData'), 'markdown-settings.json')
  const userThemesDir = (): string => join(app.getPath('userData'), USER_THEMES_DIR_NAME)
  // A saved theme file shows at once: every Markdown view re-reads the list and
  // the picked theme's CSS. One watcher for the app; armed once the folder exists.
  let userThemesWatcher: FSWatcher | null = null
  let userThemesTimer: ReturnType<typeof setTimeout> | null = null
  const watchUserThemes = (): void => {
    if (userThemesWatcher || !existsSync(userThemesDir())) return
    try {
      userThemesWatcher = watch(userThemesDir(), () => {
        // editors save in bursts (temp file, rename): announce once it settles
        if (userThemesTimer) clearTimeout(userThemesTimer)
        userThemesTimer = setTimeout(() => {
          userThemesTimer = null
          for (const wc of allWebContents.getAllWebContents()) {
            // only Markdown views read themes
            if (!wc.isDestroyed() && wc.getURL().includes('://markdown/')) {
              wc.send(MARKDOWN_CHANNELS.userThemesChanged)
            }
          }
        }, 150)
      })
      userThemesWatcher.on('error', () => {
        userThemesWatcher?.close()
        userThemesWatcher = null
      })
      app.once('before-quit', () => userThemesWatcher?.close())
    } catch {
      userThemesWatcher = null
    }
  }

  // The settings file is shared with the paper theme and the page size below:
  // whatever changes it goes through this one object, so the writers take turns.
  const settingsFile = createSettingsFile(imageHostConfigPath)
  // The host's key is only ever on disk encrypted. `safeStorage` is reached
  // through a getter, when a key is there to encrypt or decrypt: its first use
  // opens the system keychain, which a user without an image host never needs.
  const keyCipher = unavailableWhile(
    createSafeStorageCipher(() => safeStorage),
    // Unpackaged runs only (development, tests, screenshots): behave like a
    // computer whose system cannot encrypt, to see what the dialog says there.
    () => !app.isPackaged && process.env.GENOFFICE_NO_SAFE_STORAGE === '1',
  )
  // The installed app keeps the host in the settings file. An unpackaged run
  // keeps its own in a file beside it and leaves that entry alone, so that its
  // keychain, which is another one, never gets to move or replace the installed
  // app's key (see DEV_IMAGE_HOST_FILE).
  const installedImageHost = createImageHostStore({ settings: settingsFile, cipher: keyCipher })
  const unpackagedImageHost = createImageHostStore({
    settings: createSettingsFile(() => join(app.getPath('userData'), DEV_IMAGE_HOST_FILE)),
    cipher: keyCipher,
  })
  const imageHostStore = (): ImageHostStore =>
    app.isPackaged ? installedImageHost : unpackagedImageHost

  ipcMain.handle(MARKDOWN_CHANNELS.getImageHost, (): Promise<ImageHostState> =>
    imageHostStore().load(),
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.setImageHost,
    (_e, config: unknown): Promise<ImageHostSaveResult> => imageHostStore().save(config),
  )

  // ---- source view: fold long lines instead of scrolling sideways (#3098) ----
  ipcMain.handle(MARKDOWN_CHANNELS.getSourceWrap, async (): Promise<boolean> => {
    try {
      const raw = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      return normalizeSourceWrap(raw?.sourceWrap)
    } catch {
      return false
    }
  })

  ipcMain.handle(MARKDOWN_CHANNELS.setSourceWrap, async (_e, wrap: unknown): Promise<boolean> => {
    const normalized = normalizeSourceWrap(wrap)
    let file: Record<string, unknown>
    try {
      file = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
    } catch {
      file = {}
    }
    file.sourceWrap = normalized
    await atomicWriteFile(imageHostConfigPath(), Buffer.from(JSON.stringify(file, null, 2)))
    return normalized
  })

  // ---- document paper theme (rendered via data-markdown-theme) ----
  ipcMain.handle(MARKDOWN_CHANNELS.getMarkdownTheme, async (): Promise<MarkdownTheme> => {
    try {
      const raw = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      const theme = normalizeMarkdownTheme(raw?.markdownTheme)
      // a picked user theme whose file was removed falls back to the default paper
      if (isUserMarkdownTheme(theme) && !(await userThemeExists(userThemesDir(), theme)))
        return 'default'
      return theme
    } catch {
      return 'default'
    }
  })

  // ---- user themes: CSS files in <userData>/markdown-themes (genoffice#3170) ----
  ipcMain.handle(MARKDOWN_CHANNELS.listUserThemes, () => listUserThemes(userThemesDir()))
  ipcMain.handle(MARKDOWN_CHANNELS.readUserTheme, (_e, id: unknown) =>
    readUserTheme(userThemesDir(), id),
  )
  ipcMain.handle(MARKDOWN_CHANNELS.openUserThemesFolder, async () => {
    const dir = userThemesDir()
    await mkdir(dir, { recursive: true })
    watchUserThemes()
    return (await shell.openPath(dir)) === ''
  })
  watchUserThemes()

  ipcMain.handle(
    MARKDOWN_CHANNELS.setMarkdownTheme,
    async (_e, theme: unknown): Promise<MarkdownTheme> => {
      const normalized = normalizeMarkdownTheme(theme)
      await settingsFile.set('markdownTheme', normalized)
      return normalized
    },
  )

  // ---- page geometry (view width + PDF export sheet, genoffice#2950) ----
  ipcMain.handle(MARKDOWN_CHANNELS.getMarkdownPageSize, async (): Promise<MarkdownPageSize> => {
    try {
      const raw = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      return normalizeMarkdownPageSize(raw?.markdownPageSize)
    } catch {
      return 'auto'
    }
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.setMarkdownPageSize,
    async (_e, size: unknown): Promise<MarkdownPageSize> => {
      const normalized = normalizeMarkdownPageSize(size)
      await settingsFile.set('markdownPageSize', normalized)
      return normalized
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.uploadImage,
    async (
      _e,
      data: { base64?: unknown; ext?: unknown; name?: unknown },
    ): Promise<{ ok: boolean; url?: string; error?: string }> => {
      const ext = String(data?.ext ?? '').toLowerCase()
      if (!EXPORT_IMAGE_EXTS.includes(ext)) return { ok: false, error: 'unsupported image type' }
      if (typeof data?.base64 !== 'string' || !data.base64)
        return { ok: false, error: 'missing image data' }
      if (data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4)
        return { ok: false, error: 'image too large' }
      // a host whose key cannot be read counts as not configured
      const { config, usable } = await imageHostStore().load()
      if (!usable) return { ok: false, error: 'no usable image host configured' }
      return uploadImageToHost(config, {
        bytes: Buffer.from(data.base64, 'base64'),
        ext,
      })
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.saveImageAs, async (e, src: unknown) => {
    if (typeof src !== 'string') return { ok: false }
    const win = BrowserWindow.fromWebContents(e.sender)
    return saveImageFromUrl(win, src, {
      title: tm('dlgSaveImage'),
      fallbackDir: configuredDefaultSaveDir(app),
    })
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.readImage,
    async (e, src: unknown): Promise<ImageData | null> => {
      if (typeof src !== 'string') return null
      if (/^https?:/i.test(src)) return readRemoteImage(src)
      const docPath = savePathByWc.get(e.sender.id)
      if (!docPath || /^[a-z][a-z0-9+.-]*:/i.test(src)) return null
      const target = await resolveSafeRelativeImagePath(docPath, src)
      if (!target) return null
      const mime = EXPORT_IMAGE_MIME_BY_EXT[extname(target).toLowerCase()]
      if (!mime || !existsSync(target)) return null
      try {
        return { base64: (await readFile(target)).toString('base64'), mime }
      } catch {
        return null
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.exportDocx,
    async (e, request: ExportDocxRequest): Promise<ExportResult> => {
      if (typeof request?.base64 !== 'string' || !request.base64) {
        return { ok: false, error: 'markdown: bad export request' }
      }
      const safeName =
        String(request.suggestedName || tm('untitledFile'))
          .replace(/[/\\:*?"<>|]/g, '_')
          .slice(0, 80)
          .trim() || tm('untitledFile')
      try {
        const bytes = Buffer.from(request.base64, 'base64')
        if (request.mode === 'openInDocs') {
          // Each conversion gets an app-owned cache file. A marked session is
          // retained for the life of open Docs tabs; crash leftovers expire
          // after the explicit TTL enforced when the next session starts.
          const target = await writeMarkdownConversion(
            await markdownConversionSession(),
            safeName,
            bytes,
          )
          docxExportedHook?.(target)
          return { ok: true, path: target }
        }
        const win =
          BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
        const picked = await showSaveDialogWithMemory(
          dialog,
          win,
          {
            defaultPath: `${safeName}.docx`,
            filters: [{ name: 'Word', extensions: ['docx'] }],
          },
          configuredDefaultSaveDir(app),
        )
        if (picked.canceled || !picked.filePath) return { ok: true, canceled: true }
        await writeFile(picked.filePath, bytes)
        return { ok: true, path: picked.filePath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.exportPdf,
    async (e, request: ExportPdfRequest): Promise<ExportResult> => {
      if (typeof request?.html !== 'string' || !request.html) {
        return { ok: false, error: 'markdown: bad export request' }
      }
      const safeName =
        String(request.suggestedName || tm('untitledFile'))
          .replace(/[/\\:*?"<>|]/g, '_')
          .slice(0, 80)
          .trim() || tm('untitledFile')
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      // Headless export has no dialog to authorize a path; the CLI already chose one.
      const picked =
        isHeadlessMode() && typeof request.outPath === 'string' && request.outPath
          ? { canceled: false, filePath: request.outPath }
          : await showSaveDialogWithMemory(
              dialog,
              win,
              {
                defaultPath: `${safeName}.pdf`,
                filters: [{ name: 'PDF', extensions: ['pdf'] }],
              },
              configuredDefaultSaveDir(app),
            )
      if (picked.canceled || !picked.filePath) return { ok: true, canceled: true }
      try {
        const pdf = await printMarkdownPdf(request.html, sheetFromRequest(request.pageSize))
        await writeFile(picked.filePath, pdf)
        openExportedPdf(picked.filePath)
        return { ok: true, path: picked.filePath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.prepareImageExport,
    async (e, request: ExportPdfRequest): Promise<ImageExportPreparation> => {
      if (typeof request?.html !== 'string' || !request.html)
        return { ok: false, error: 'Empty document' }
      let id: string | undefined
      try {
        const win = BrowserWindow.fromWebContents(e.sender) ?? undefined
        const picked = await showOpenDialogWithMemory(
          dialog,
          win,
          {
            properties: ['openDirectory', 'createDirectory'],
          },
          configuredDefaultSaveDir(app),
        )
        if (picked.canceled || !picked.filePaths[0]) return { ok: true, canceled: true }
        id = await imageExports.start(
          e.sender.id,
          picked.filePaths[0],
          String(request.suggestedName || tm('untitledFile')),
        )
        const pdf = await printMarkdownPdf(request.html)
        if (e.sender.isDestroyed()) throw new Error('Document closed during export')
        return { ok: true, id, pdfBase64: pdf.toString('base64') }
      } catch (err) {
        if (id) await imageExports.finish(e.sender.id, id, false).catch(() => {})
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )
  ipcMain.handle(
    MARKDOWN_CHANNELS.writeExportImage,
    async (e, id: string, page: number, base64: string) => {
      try {
        await imageExports.write(e.sender.id, id, page, base64)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )
  ipcMain.handle(
    MARKDOWN_CHANNELS.finishImageExport,
    async (e, id: string, success: boolean): Promise<ExportResult> => {
      try {
        const dir = await imageExports.finish(e.sender.id, id, success === true)
        if (!dir) return { ok: true, canceled: true }
        shell.showItemInFolder(join(dir, 'page-01.png'))
        return { ok: true, path: dir }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.on(MARKDOWN_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(MARKDOWN_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    const waiter = closeSaveWaiters.get(e.sender.id)
    closeSaveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  ipcMain.on(MARKDOWN_CHANNELS.readTextResult, (e, result: unknown) => {
    const waiter = readTextWaiters.get(e.sender.id)
    readTextWaiters.delete(e.sender.id)
    if (!waiter) return
    if (result && typeof result === 'object' && 'text' in result) {
      waiter({ text: String((result as { text: unknown }).text) })
    } else {
      waiter({ error: 'the document could not be read' })
    }
  })

  // safety net for menu saves the renderer declined without invoking save()
  // (busy / still loading) — the save handler itself resolves the normal path
  ipcMain.on(MARKDOWN_CHANNELS.saveRequestAck, (e, ok: unknown) => {
    const waiter = saveWaiters.get(e.sender.id)
    saveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  // Language channel shared with other modules; removeHandler tolerates duplicate registration
  ipcMain.removeHandler(MARKDOWN_CHANNELS.getLanguage)
  ipcMain.handle(MARKDOWN_CHANNELS.getLanguage, () => getUiLang())
}

function grantAndTrack(wc: WebContents, openPath?: string | null): void {
  const wcId = wc.id
  const watcher = createDocumentDiskWatcher((path) => {
    if (!wc.isDestroyed()) wc.send(MARKDOWN_CHANNELS.fileChangedOnDisk, path)
  })
  diskWatcherByWc.set(wcId, watcher)
  if (openPath && existsSync(openPath)) {
    openPathByWc.set(wcId, openPath)
    savePathByWc.set(wcId, openPath)
    allowedByWc.set(wcId, new Set([openPath]))
    void watcher.watch(openPath)
  }
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    void imageExports
      .dispose(wcId)
      .catch((err) => console.warn('[markdown] image export cleanup:', err))
    diskWatcherByWc.get(wcId)?.dispose()
    diskWatcherByWc.delete(wcId)
    openPathByWc.delete(wcId)
    allowedByWc.delete(wcId)
    savePathByWc.delete(wcId)
    dirtyByWc.delete(wcId)
    closeSaveWaiters.get(wcId)?.(false)
    closeSaveWaiters.delete(wcId)
    saveWaiters.get(wcId)?.(false)
    saveWaiters.delete(wcId)
  })
}

/** hidden export windows: webContents id -> the PDF path the renderer must write */
const headlessExportTargets = new Map<number, string>()
/** settled by the renderer's headless-export-done message (or by it dying) */
const headlessExportWaiters = new Map<number, (result: HeadlessMarkdownReport) => void>()

interface HeadlessMarkdownReport {
  ok: boolean
  error?: string
}

/**
 * Render `input` to `outPath` with no visible window: a hidden markdown
 * renderer opens the file through the normal pending-open queue and runs the
 * File menu's own PDF export, which already prints in a second hidden window.
 */
export async function exportMarkdownPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 180_000,
): Promise<void> {
  registerMarkdownIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1200,
    height: 850,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  grantAndTrack(win.webContents, input)
  headlessExportTargets.set(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessMarkdownReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `markdown renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `markdown export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
    })
    if (!report.ok) throw new Error(report.error ?? 'markdown export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createMarkdownView(openPath?: string | null): WebContentsView {
  registerMarkdownIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  return view
}

/** Standalone window mode: `npm run dev -w @genoffice/markdown`, md path passed via argv */
export function startMarkdownStandalone(): void {
  // A development entry: like the shell's unpackaged runs it keeps to Chromium's
  // mock keychain on macOS, so that the image host key (safeStorage) never
  // creates or reads an item in the developer's real keychain.
  if (process.platform === 'darwin' && !app.isPackaged)
    app.commandLine.appendSwitch('use-mock-keychain')
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configureMarkdownRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ markdown: join(__dirname, '../renderer') })
    registerMarkdownIpc()
    const win = new BrowserWindow({
      width: 1200,
      height: 850,
      webPreferences: {
        preload: runtime.preloadPath,
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
      },
    })
    const argPath = process.argv.slice(1).find((a) => /\.(md|markdown)$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    void win.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  })
  app.on('window-all-closed', () => app.quit())
}
