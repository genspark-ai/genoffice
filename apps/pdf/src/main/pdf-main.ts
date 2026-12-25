import {
  constants as fsConstants,
  existsSync,
  linkSync,
  readFileSync,
  realpathSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { randomUUID } from 'node:crypto'
import { tmpdir } from 'node:os'
import { copyFile, mkdtemp, open, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { BrowserWindow, WebContentsView, app, dialog, ipcMain, shell } from 'electron'
import type { WebContents } from 'electron'
import {
  buildPrintableHtml,
  configuredAuthorName,
  readPdfDefaultZoom,
  configuredDefaultSaveDir,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  printHtmlToPdf,
  safeExternalUrl,
  showOpenDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@genoffice/electron-utils'
import { createI18n, getUiLang } from '@genoffice/i18n'
import { generateImageTool, documentMediaRoots } from '@genoffice/ai-search'
import { PDF_CHANNELS, PDF_READ_CHUNK_BYTES } from '../shared/ipc'
import { printJobOptions, printOutcome } from '@genoffice/electron-utils/print-job'
import {
  printFileViaCups,
  printPdfViaCups,
  printToPdfOptionsFor,
} from '@genoffice/electron-utils/print-cups'
import {
  DRIVER_OPTION_NAMES,
  queryPrinterOptions,
  queueHasDuplex,
} from '@genoffice/electron-utils/printer-options'
import { copyFileExclusiveSync } from '@genoffice/electron-utils/copy-file'

/** 1-based file page positions for the lp `-P` page-list: integers within a
 * real document's reach, undefined = the whole document. Anything else is
 * dropped wholesale — a half-valid list would silently print the wrong
 * subset. */
function validPrintPages(pages: unknown): number[] | undefined {
  if (pages === undefined) return undefined
  if (!Array.isArray(pages) || pages.length === 0 || pages.length > 100_000) return undefined
  const clean = pages.filter((n) => typeof n === 'number' && Number.isInteger(n) && n >= 1)
  return clean.length === pages.length ? clean : undefined
}
import { CertificateEncryptionError, WrongPasswordError, decryptDocument } from './pdf-crypt'
import { hasXfaMarker } from '../shared/xfa-marker'
import { scanFile } from './file-scan'
import { imposePrintFile } from './print-imposition'
import {
  defaultPrinterName,
  queryPaperSizes,
  standardPapers,
} from '@genoffice/electron-utils/paper-sizes'
import { sanitizePrintLayout } from '../shared/print-layout'
import { buildExportImagePaths, hasValidExportPageNumbers } from './export-images'
import type {
  ExportImagesRequest,
  ExportImagesResult,
  PdfAutoRenameResult,
  ExtractPagesRequest,
  ExtractPagesResult,
  InsertBlankPageRequest,
  InsertBlankPageResult,
  InsertPdfRequest,
  InsertPdfResult,
  MergePagesRequest,
  MergePagesResult,
  MergePdfRequest,
  MergePdfResult,
  PagePreviewRequest,
  SavedStampPicture,
  SavedStampPictureRequest,
  ReplacePagesRequest,
  ReplacePagesResult,
  RestoreFileRequest,
  RestoreFileResult,
  SnapshotFileResult,
  SetPageSizeRequest,
  SetPageSizeResult,
  SplitPagesRequest,
  SplitPagesResult,
  SplitPdfRequest,
  SplitPdfResult,
  SavePdfRequest,
  SavePdfResult,
  BuildForDiffResult,
  CropPagesRequest,
  CropPagesResult,
  CreateDocumentRequest,
  CreateDocumentResult,
  TextEditValidation,
  ValidateTextEditsRequest,
} from '../shared/ipc'
import type {
  CertificateErrorCode,
  CertificateInfo,
  InspectCertificateResult,
  ListSystemCertificatesResult,
  PdfSignatureInfo,
  SavedSignature,
  SignWithCertificateRequest,
  SignWithCertificateResult,
  SignaturePosition,
} from '../shared/ipc'
import { atomicCopyFile } from '@genoffice/electron-utils/atomic-write'
import { writePdfAtomically } from './atomic-write'
import {
  carriesOldVersions,
  cropPagesIn,
  editPdfFile,
  extractPagesBytes,
  insertBlankPageBytes,
  insertPdfIn,
  loadPdfFile,
  mergePagesBytes,
  mergePdfBytes,
  readStaticFormFillsAt,
  replacePagesIn,
  savePdfToPath,
  setPageSizeIn,
  splitPagesBytes,
  splitPdfBytes,
} from './save-pdf'
import { readPdfText } from './read-text'
import { shrinkDocument } from './pdf-shrink'
import { PDFDocument } from 'pdf-lib'
import {
  addSignature,
  isSignatureData,
  loadSignatures,
  removeSignature,
  saveSignatures,
} from './signature-store'
import { uniqueGeneratedPdfPath } from './generated-output'
import { validateRedactionRegions } from './redaction'
import { SignError, openCertificate, openExternalCertificate, signPdf } from './pdf-sign'
import type { ExternalSigner, SignPdfOptions } from './pdf-sign'
import { readPdfSignaturesAt } from './pdf-signatures'
import { SystemStoreError, openSystemSigner, listSystemCertificates } from './system-certificates'
import type { SystemCertificateRef, SystemIdentity } from './system-certificates'

const tDlg = createI18n({
  zh: {
    dlgExportImages: '导出图片到文件夹',
    dlgExtract: '抽取页面为 PDF',
    dlgInsert: '选择要导入的 PDF',
    dlgSplit: '拆分 PDF 到文件夹',
    dlgMerge: '选择要合并的 PDF',
    dlgMergeSave: '合并 PDF 保存为',
    dlgMergePages: '合并页面保存为',
    dlgReplace: '选择用于替换的 PDF',
    dlgSplitPages: '拆分页面保存为',
    dlgRedactCopy: '保存涂黑副本为',
    dlgPickCertificate: '选择证书文件',
    dlgSignedCopy: '保存已签名副本为',
    filterCertificate: '证书文件 (.p12, .pfx)',
    filterPdf: 'PDF 文档',
    closeUnsavedMsg: '此 PDF 有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    dlgExportImages: 'Export Images to Folder',
    dlgExtract: 'Extract Pages as PDF',
    dlgInsert: 'Choose a PDF to Import',
    dlgSplit: 'Split PDF into Folder',
    dlgMerge: 'Choose PDFs to Merge',
    dlgMergeSave: 'Save Merged PDF As',
    dlgMergePages: 'Save Merged Pages As',
    dlgReplace: 'Choose a Replacement PDF',
    dlgSplitPages: 'Save Split Pages As',
    dlgRedactCopy: 'Save Redacted Copy As',
    dlgPickCertificate: 'Choose a Certificate File',
    dlgSignedCopy: 'Save Signed Copy As',
    filterCertificate: 'Certificate Files (.p12, .pfx)',
    filterPdf: 'PDF Documents',
    closeUnsavedMsg: 'This PDF has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    dlgExportImages: 'Xuất hình ảnh vào thư mục',
    dlgExtract: 'Trích xuất các trang dưới dạng PDF',
    dlgInsert: 'Chọn một tệp PDF để nhập',
    dlgSplit: 'Tách PDF vào thư mục',
    dlgMerge: 'Chọn các tệp PDF để ghép',
    dlgMergeSave: 'Lưu tệp PDF đã ghép dưới dạng',
    dlgMergePages: 'Lưu các trang đã ghép dưới dạng',
    dlgReplace: 'Chọn một tệp PDF thay thế',
    dlgSplitPages: 'Lưu các trang đã tách dưới dạng',
    dlgRedactCopy: 'Lưu bản sao đã che thông tin dưới dạng',
    dlgPickCertificate: 'Chọn tệp chứng chỉ',
    dlgSignedCopy: 'Lưu bản sao đã ký dưới dạng',
    filterCertificate: 'Tệp chứng chỉ (.p12, .pfx)',
    filterPdf: 'Tài liệu PDF',
    closeUnsavedMsg: 'Tệp PDF này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    dlgExportImages: 'Görselleri klasöre aktar',
    dlgExtract: 'Sayfaları PDF olarak ayıkla',
    dlgInsert: 'İçe aktarılacak bir PDF seçin',
    dlgSplit: "PDF'yi klasöre böl",
    dlgMerge: 'Birleştirilecek PDF dosyalarını seçin',
    dlgMergeSave: "Birleştirilmiş PDF'yi farklı kaydet",
    dlgMergePages: 'Birleştirilmiş sayfaları farklı kaydet',
    dlgReplace: 'Yerine konacak bir PDF seçin',
    dlgSplitPages: 'Bölünmüş sayfaları farklı kaydet',
    dlgRedactCopy: 'Karartılmış kopyayı farklı kaydet',
    dlgPickCertificate: 'Sertifika dosyası seçin',
    dlgSignedCopy: 'İmzalı kopyayı farklı kaydet',
    filterCertificate: 'Sertifika dosyaları (.p12, .pfx)',
    filterPdf: 'PDF belgeleri',
    closeUnsavedMsg: 'Bu PDF kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  hu: {
    dlgExportImages: 'Képek exportálása mappába',
    dlgExtract: 'Oldalak kinyerése PDF-ként',
    dlgInsert: 'Importálandó PDF kiválasztása',
    dlgSplit: 'PDF felosztása mappába',
    dlgMerge: 'Egyesítendő PDF-fájlok kiválasztása',
    dlgMergeSave: 'Egyesített PDF mentése másként',
    dlgMergePages: 'Egyesített oldalak mentése másként',
    dlgReplace: 'Helyettesítő PDF kiválasztása',
    dlgSplitPages: 'Felosztott oldalak mentése másként',
    dlgRedactCopy: 'Kitakart másolat mentése másként',
    dlgPickCertificate: 'Tanúsítványfájl kiválasztása',
    dlgSignedCopy: 'Aláírt másolat mentése másként',
    filterCertificate: 'Tanúsítványfájlok (.p12, .pfx)',
    filterPdf: 'PDF-dokumentumok',
    closeUnsavedMsg: 'A PDF-ben mentetlen módosítások vannak.',
    closeUnsavedDetail: 'Mented a módosításokat a bezárás előtt?',
    btnSave: 'Mentés',
    btnDontSave: 'Ne mentsd',
    btnCancel: 'Mégse',
  },
  ja: {
    dlgExportImages: '画像をフォルダに書き出す',
    dlgExtract: 'ページを PDF として抽出',
    dlgInsert: 'インポートする PDF を選択',
    dlgSplit: 'PDF をフォルダに分割',
    dlgMerge: '結合する PDF を選択',
    dlgMergeSave: '結合した PDF の保存先',
    dlgMergePages: '結合したページの保存先',
    dlgReplace: '差し替え用の PDF を選択',
    dlgSplitPages: '分割したページの保存先',
    dlgRedactCopy: '墨消し済みコピーの保存先',
    dlgPickCertificate: '証明書ファイルを選択',
    dlgSignedCopy: '署名済みコピーの保存先',
    filterCertificate: '証明書ファイル (.p12, .pfx)',
    filterPdf: 'PDF ドキュメント',
    closeUnsavedMsg: 'この PDF に未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    dlgExportImages: '이미지를 폴더로 내보내기',
    dlgExtract: '페이지를 PDF로 추출',
    dlgInsert: '가져올 PDF 선택',
    dlgSplit: 'PDF를 폴더로 분할',
    dlgMerge: '병합할 PDF 선택',
    dlgMergeSave: '병합된 PDF 저장',
    dlgMergePages: '합쳐진 페이지 저장',
    dlgReplace: '교체할 PDF 선택',
    dlgSplitPages: '분할된 페이지 저장',
    dlgRedactCopy: '마스킹된 복사본 저장',
    dlgPickCertificate: '인증서 파일 선택',
    dlgSignedCopy: '서명된 사본 저장',
    filterCertificate: '인증서 파일 (.p12, .pfx)',
    filterPdf: 'PDF 문서',
    closeUnsavedMsg: '이 PDF에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    dlgExportImages: 'Exporter les images vers un dossier',
    dlgExtract: 'Extraire les pages en PDF',
    dlgInsert: 'Choisir un PDF à importer',
    dlgSplit: 'Diviser le PDF dans un dossier',
    dlgMerge: 'Choisir les PDF à fusionner',
    dlgMergeSave: 'Enregistrer le PDF fusionné sous',
    dlgMergePages: 'Enregistrer les pages fusionnées sous',
    dlgReplace: 'Choisir un PDF de remplacement',
    dlgSplitPages: 'Enregistrer les pages divisées sous',
    dlgRedactCopy: 'Enregistrer la copie caviardée sous',
    dlgPickCertificate: 'Choisir un fichier de certificat',
    dlgSignedCopy: 'Enregistrer la copie signée sous',
    filterCertificate: 'Fichiers de certificat (.p12, .pfx)',
    filterPdf: 'Documents PDF',
    closeUnsavedMsg: 'Ce PDF contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    dlgExportImages: 'Bilder in Ordner exportieren',
    dlgExtract: 'Seiten als PDF extrahieren',
    dlgInsert: 'Zu importierendes PDF wählen',
    dlgSplit: 'PDF in Ordner aufteilen',
    dlgMerge: 'Zu vereinende PDFs wählen',
    dlgMergeSave: 'Zusammengeführtes PDF speichern unter',
    dlgMergePages: 'Zusammengefasste Seiten speichern unter',
    dlgReplace: 'Ersatz-PDF wählen',
    dlgSplitPages: 'Geteilte Seiten speichern unter',
    dlgRedactCopy: 'Geschwärzte Kopie speichern unter',
    dlgPickCertificate: 'Zertifikatdatei wählen',
    dlgSignedCopy: 'Signierte Kopie speichern unter',
    filterCertificate: 'Zertifikatdateien (.p12, .pfx)',
    filterPdf: 'PDF-Dokumente',
    closeUnsavedMsg: 'Dieses PDF enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    dlgExportImages: 'Exportar imágenes a una carpeta',
    dlgExtract: 'Extraer páginas como PDF',
    dlgInsert: 'Elegir un PDF para importar',
    dlgSplit: 'Dividir PDF en una carpeta',
    dlgMerge: 'Elegir PDF para combinar',
    dlgMergeSave: 'Guardar PDF combinado como',
    dlgMergePages: 'Guardar páginas combinadas como',
    dlgReplace: 'Elegir un PDF de reemplazo',
    dlgSplitPages: 'Guardar páginas divididas como',
    dlgRedactCopy: 'Guardar copia censurada como',
    dlgPickCertificate: 'Elegir un archivo de certificado',
    dlgSignedCopy: 'Guardar copia firmada como',
    filterCertificate: 'Archivos de certificado (.p12, .pfx)',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    dlgExportImages: 'ส่งออกรูปภาพไปยังโฟลเดอร์',
    dlgExtract: 'แยกหน้าเป็น PDF',
    dlgInsert: 'เลือก PDF ที่จะนำเข้า',
    dlgSplit: 'แยก PDF ไปยังโฟลเดอร์',
    dlgMerge: 'เลือก PDF ที่จะรวม',
    dlgMergeSave: 'บันทึก PDF ที่รวมแล้วเป็น',
    dlgMergePages: 'บันทึกหน้าที่รวมแล้วเป็น',
    dlgReplace: 'เลือก PDF สำหรับแทนที่',
    dlgSplitPages: 'บันทึกหน้าที่แยกแล้วเป็น',
    dlgRedactCopy: 'บันทึกสำเนาที่ปิดทับเป็น',
    dlgPickCertificate: 'เลือกไฟล์ใบรับรอง',
    dlgSignedCopy: 'บันทึกสำเนาที่ลงนามแล้วเป็น',
    filterCertificate: 'ไฟล์ใบรับรอง (.p12, .pfx)',
    filterPdf: 'เอกสาร PDF',
    closeUnsavedMsg: 'PDF นี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    dlgExportImages: 'Ekspor gambar ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimpor',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabung',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman terpisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    dlgPickCertificate: 'Pilih Berkas Sertifikat',
    dlgSignedCopy: 'Simpan Salinan Bertanda Tangan Sebagai',
    filterCertificate: 'Berkas Sertifikat (.p12, .pfx)',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    dlgExportImages: 'Экспорт изображений в папку',
    dlgExtract: 'Извлечь страницы в PDF',
    dlgInsert: 'Выберите PDF для импорта',
    dlgSplit: 'Разделить PDF в папку',
    dlgMerge: 'Выберите PDF для объединения',
    dlgMergeSave: 'Сохранить объединённый PDF как',
    dlgMergePages: 'Сохранить объединённые страницы как',
    dlgReplace: 'Выберите PDF для замены',
    dlgSplitPages: 'Сохранить разделённые страницы как',
    dlgRedactCopy: 'Сохранить затемнённую копию как',
    dlgPickCertificate: 'Выберите файл сертификата',
    dlgSignedCopy: 'Сохранить подписанную копию как',
    filterCertificate: 'Файлы сертификатов (.p12, .pfx)',
    filterPdf: 'Документы PDF',
    closeUnsavedMsg: 'В этом PDF есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    dlgExportImages: 'تصدير الصور إلى مجلد',
    dlgExtract: 'استخراج الصفحات كملف PDF',
    dlgInsert: 'اختر PDF للاستيراد',
    dlgSplit: 'تقسيم PDF إلى مجلد',
    dlgMerge: 'اختر ملفات PDF للدمج',
    dlgMergeSave: 'حفظ PDF المدمج باسم',
    dlgMergePages: 'حفظ الصفحات المدمجة باسم',
    dlgReplace: 'اختر PDF بديلاً',
    dlgSplitPages: 'حفظ الصفحات المقسّمة باسم',
    dlgRedactCopy: 'حفظ النسخة المنقّحة باسم',
    dlgPickCertificate: 'اختيار ملف شهادة',
    dlgSignedCopy: 'حفظ النسخة الموقّعة باسم',
    filterCertificate: 'ملفات الشهادات (.p12, .pfx)',
    filterPdf: 'مستندات PDF',
    closeUnsavedMsg: 'يحتوي هذا الـ PDF على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    dlgExportImages: 'Exportar imagens para pasta',
    dlgExtract: 'Extrair páginas como PDF',
    dlgInsert: 'Escolher um PDF para importar',
    dlgSplit: 'Dividir PDF em uma pasta',
    dlgMerge: 'Escolher PDFs para mesclar',
    dlgMergeSave: 'Salvar PDF mesclado como',
    dlgMergePages: 'Salvar páginas combinadas como',
    dlgReplace: 'Escolher um PDF de substituição',
    dlgSplitPages: 'Salvar páginas divididas como',
    dlgRedactCopy: 'Salvar cópia censurada como',
    dlgPickCertificate: 'Escolher um arquivo de certificado',
    dlgSignedCopy: 'Salvar cópia assinada como',
    filterCertificate: 'Arquivos de certificado (.p12, .pfx)',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    dlgExportImages: 'Esporta immagini in una cartella',
    dlgExtract: 'Estrai pagine come PDF',
    dlgInsert: 'Scegli un PDF da importare',
    dlgSplit: 'Dividi il PDF in una cartella',
    dlgMerge: 'Scegli i PDF da unire',
    dlgMergeSave: 'Salva il PDF unito come',
    dlgMergePages: 'Salva le pagine combinate come',
    dlgReplace: 'Scegli un PDF sostitutivo',
    dlgSplitPages: 'Salva le pagine divise come',
    dlgRedactCopy: 'Salva copia oscurata con nome',
    dlgPickCertificate: 'Scegli un file di certificato',
    dlgSignedCopy: 'Salva copia firmata con nome',
    filterCertificate: 'File di certificato (.p12, .pfx)',
    filterPdf: 'Documenti PDF',
    closeUnsavedMsg: 'Questo PDF contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    dlgExportImages: 'Eksportuj obrazy do folderu',
    dlgExtract: 'Wyodrębnij strony jako PDF',
    dlgInsert: 'Wybierz PDF do zaimportowania',
    dlgSplit: 'Podziel PDF do folderu',
    dlgMerge: 'Wybierz pliki PDF do scalenia',
    dlgMergeSave: 'Zapisz scalony PDF jako',
    dlgMergePages: 'Zapisz scalone strony jako',
    dlgReplace: 'Wybierz PDF zastępczy',
    dlgSplitPages: 'Zapisz podzielone strony jako',
    dlgRedactCopy: 'Zapisz zaczernioną kopię jako',
    dlgPickCertificate: 'Wybierz plik certyfikatu',
    dlgSignedCopy: 'Zapisz podpisaną kopię jako',
    filterCertificate: 'Pliki certyfikatów (.p12, .pfx)',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Ten PDF ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    dlgExportImages: 'Exportovat obrázky do složky',
    dlgExtract: 'Extrahovat stránky jako PDF',
    dlgInsert: 'Vyberte PDF k importu',
    dlgSplit: 'Rozdělit PDF do složky',
    dlgMerge: 'Vyberte soubory PDF ke sloučení',
    dlgMergeSave: 'Uložit sloučený PDF jako',
    dlgMergePages: 'Uložit sloučené stránky jako',
    dlgReplace: 'Vyberte náhradní PDF',
    dlgSplitPages: 'Uložit rozdělené stránky jako',
    dlgRedactCopy: 'Uložit začerněnou kopii jako',
    dlgPickCertificate: 'Vyberte soubor certifikátu',
    dlgSignedCopy: 'Uložit podepsanou kopii jako',
    filterCertificate: 'Soubory certifikátů (.p12, .pfx)',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Tento PDF obsahuje neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    dlgExportImages: 'Afbeeldingen naar map exporteren',
    dlgExtract: "Pagina's extraheren als PDF",
    dlgInsert: 'Kies een PDF om te importeren',
    dlgSplit: 'PDF splitsen naar map',
    dlgMerge: "Kies PDF's om samen te voegen",
    dlgMergeSave: 'Samengevoegde PDF opslaan als',
    dlgMergePages: "Gecombineerde pagina's opslaan als",
    dlgReplace: 'Kies een vervangende PDF',
    dlgSplitPages: "Gesplitste pagina's opslaan als",
    dlgRedactCopy: 'Zwartgemaakte kopie opslaan als',
    dlgPickCertificate: 'Certificaatbestand kiezen',
    dlgSignedCopy: 'Ondertekende kopie opslaan als',
    filterCertificate: 'Certificaatbestanden (.p12, .pfx)',
    filterPdf: 'PDF-documenten',
    closeUnsavedMsg: 'Deze PDF bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    dlgExportImages: 'Eksport imej ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimport',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabungkan',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman dipisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    dlgPickCertificate: 'Pilih Fail Sijil',
    dlgSignedCopy: 'Simpan Salinan Bertandatangan Sebagai',
    filterCertificate: 'Fail Sijil (.p12, .pfx)',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    dlgExportImages: 'ייצוא תמונות לתיקייה',
    dlgExtract: 'חילוץ עמודים כ-PDF',
    dlgInsert: 'בחרו PDF לייבוא',
    dlgSplit: 'פיצול PDF לתיקייה',
    dlgMerge: 'בחרו קובצי PDF למיזוג',
    dlgMergeSave: 'שמירת ה-PDF הממוזג בשם',
    dlgMergePages: 'שמירת העמודים המאוחדים בשם',
    dlgReplace: 'בחרו PDF חלופי',
    dlgSplitPages: 'שמירת העמודים המפוצלים בשם',
    dlgRedactCopy: 'שמירת עותק מושחר בשם',
    dlgPickCertificate: 'בחירת קובץ אישור',
    dlgSignedCopy: 'שמירת עותק חתום בשם',
    filterCertificate: 'קובצי אישורים (.p12, .pfx)',
    filterPdf: 'מסמכי PDF',
    closeUnsavedMsg: 'ב-PDF הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    dlgExportImages: 'चित्र फ़ोल्डर में निर्यात करें',
    dlgExtract: 'पृष्ठों को PDF के रूप में निकालें',
    dlgInsert: 'आयात करने के लिए PDF चुनें',
    dlgSplit: 'PDF को फ़ोल्डर में विभाजित करें',
    dlgMerge: 'मर्ज करने के लिए PDF चुनें',
    dlgMergeSave: 'मर्ज किया गया PDF इस रूप में सहेजें',
    dlgMergePages: 'संयोजित पृष्ठ इस रूप में सहेजें',
    dlgReplace: 'प्रतिस्थापन के लिए PDF चुनें',
    dlgSplitPages: 'विभाजित पृष्ठ इस रूप में सहेजें',
    dlgRedactCopy: 'काला किया गया प्रति इस रूप में सहेजें',
    dlgPickCertificate: 'प्रमाणपत्र फ़ाइल चुनें',
    dlgSignedCopy: 'हस्ताक्षरित प्रति इस रूप में सहेजें',
    filterCertificate: 'प्रमाणपत्र फ़ाइलें (.p12, .pfx)',
    filterPdf: 'PDF दस्तावेज़',
    closeUnsavedMsg: 'इस PDF में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    dlgExportImages: '匯出圖片到資料夾',
    dlgExtract: '擷取頁面為 PDF',
    dlgInsert: '選擇要匯入的 PDF',
    dlgSplit: '拆分 PDF 到資料夾',
    dlgMerge: '選擇要合併的 PDF',
    dlgMergeSave: '合併 PDF 儲存為',
    dlgMergePages: '合併頁面儲存為',
    dlgReplace: '選擇用於取代的 PDF',
    dlgSplitPages: '拆分頁面儲存為',
    dlgRedactCopy: '儲存塗黑副本為',
    dlgPickCertificate: '選擇憑證檔案',
    dlgSignedCopy: '儲存已簽署副本為',
    filterCertificate: '憑證檔案 (.p12, .pfx)',
    filterPdf: 'PDF 文件',
    closeUnsavedMsg: '此 PDF 有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})

/** A redaction copy must never be the same file through a symlink, `.`/`..`,
 * or an existing hard link. For a new destination, canonicalize its parent
 * directory so a symlinked directory cannot disguise the source path. */
function isSameRedactionCopyPath(source: string, target: string): boolean {
  const canonical = (path: string) => {
    const absolute = resolve(path)
    try {
      return realpathSync.native(absolute)
    } catch {
      return join(realpathSync.native(dirname(absolute)), basename(absolute))
    }
  }
  if (canonical(source) === canonical(target)) return true
  try {
    const a = statSync(source)
    const b = statSync(target)
    return a.dev === b.dev && a.ino === b.ino
  } catch {
    return false
  }
}
type DlgKey =
  | 'dlgExportImages'
  | 'dlgExtract'
  | 'dlgInsert'
  | 'dlgSplit'
  | 'dlgMerge'
  | 'dlgMergeSave'
  | 'dlgMergePages'
  | 'dlgReplace'
  | 'dlgSplitPages'
  | 'dlgRedactCopy'
  | 'dlgPickCertificate'
  | 'dlgSignedCopy'
  | 'filterCertificate'
  | 'filterPdf'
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
  /** Shell router used to open generated PDFs in a new GenOffice tab. */
  openGeneratedPath?: (path: string) => boolean
  /** Host-owned cross-app document creator (the shell routes DOCX into Docs). */
  createDocument?: (request: CreateDocumentRequest) => Promise<CreateDocumentResult>
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configurePdfRuntime(paths: RuntimePaths): void {
  runtime = paths
}

const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

function parseCreateDocumentRequest(request: unknown): CreateDocumentRequest | null {
  if (!request || typeof request !== 'object') return null
  const { type, title, content } = request as Record<string, unknown>
  if (type !== 'docx' && type !== 'pdf' && type !== 'md' && type !== 'html') return null
  if (
    typeof title !== 'string' ||
    title.trim() === '' ||
    title.length > MAX_CREATE_DOCUMENT_TITLE_CHARS
  )
    return null
  if (
    typeof content !== 'string' ||
    content.trim() === '' ||
    content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
  )
    return null
  return { type, title: title.trim(), content }
}

function sanitizeGeneratedDocumentTitle(title: string): string {
  const cleaned = title
    // eslint-disable-next-line no-control-regex -- generated file names must reject controls
    .replace(/[/\\:*?"<>|\u0000-\u001f]/g, '_')
    .trim()
    .slice(0, 80)
    .trim()
  return cleaned && cleaned !== '.' && cleaned !== '..' ? cleaned : 'Untitled'
}

function uniqueGeneratedTextPath(dir: string, title: string, ext: 'md' | 'html'): string {
  const stem = sanitizeGeneratedDocumentTitle(title)
  let candidate = join(dir, `${stem}.${ext}`)
  for (let i = 2; existsSync(candidate); i += 1) candidate = join(dir, `${stem}-${i}.${ext}`)
  return candidate
}

async function createStandaloneDocument(
  request: CreateDocumentRequest,
): Promise<CreateDocumentResult> {
  if (request.type === 'docx') {
    return {
      ok: false,
      error: 'Creating DOCX files requires the GenOffice shell or Docs app.',
    }
  }
  const title = sanitizeGeneratedDocumentTitle(request.title)
  try {
    if (request.type === 'pdf') {
      const bytes = await printHtmlToPdf(
        buildPrintableHtml(title, request.content),
        () =>
          new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } }),
      )
      const path = uniqueGeneratedPdfPath(configuredDefaultSaveDir(app), `${title}.pdf`)
      await writeFile(path, bytes)
      openGeneratedPdf(path)
      return { ok: true, path }
    }
    // md / html: the source is the file; standalone has no sibling editor to open it in
    const path = uniqueGeneratedTextPath(configuredDefaultSaveDir(app), title, request.type)
    await writeFile(path, request.content, 'utf8')
    shell.showItemInFolder(path)
    return { ok: true, path }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}

function openGeneratedPdf(path: string): void {
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    // The file is already safely persisted; a tab-opening failure must not
    // report the merge itself as failed.
    console.warn('[pdf] Failed to open generated PDF:', err)
  }
  // Standalone PDF mode has no shell tab router. If routing is unavailable or
  // rejects the path, reveal the persisted output so success is never silent.
  shell.showItemInFolder(path)
}

/** Open path per view, queued at tab creation; the renderer consumes it after mount
 * (avoids did-finish-load races). Kept until the view is destroyed: a reload
 * (View > Reload) remounts the renderer and consumes again — a one-shot entry
 * would strand the tab on "No file to open". */
const openPathByWc = new Map<number, string>()
/** File paths granted to each view — readFile only allows these */
const allowedByWc = new Map<number, Set<string>>()
/** Unsaved-changes flags mirrored from the renderer; drives the save prompt before closing a tab/window */
const dirtyByWc = new Set<number>()
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
const saveAsWaiters = new Map<number, (ok: boolean) => void>()
/** Save As destination granted per view (main-process dialog pick); the save handler refuses any other non-source target */
const saveAsTargetByWc = new Map<number, string>()
/** Only a copy produced by this view may receive subsequent in-place redactions. */
const redactionPathByWc = new Map<number, string>()
const redactionFlows = new Set<number>()
/** A derived copy (redacted or certificate-signed) becomes this tab's document */
let pdfRedactionSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setPdfRedactionSavedHook(hook: (wc: WebContents, path: string) => void): void {
  pdfRedactionSavedHook = hook
}

/** Certificate files the user picked in this view, by opaque id; the renderer never learns the path */
type CertEntry =
  | { kind: 'file'; path: string }
  | { kind: 'system'; ref: SystemCertificateRef; identity?: SystemIdentity }
const certEntriesByWc = new Map<number, Map<string, CertEntry>>()

const certEntryOf = (wcId: number, id: unknown): CertEntry | undefined =>
  typeof id === 'string' ? certEntriesByWc.get(wcId)?.get(id) : undefined

function rememberCert(wcId: number, entry: CertEntry): string {
  const id = randomUUID()
  const entries = certEntriesByWc.get(wcId) ?? new Map<string, CertEntry>()
  entries.set(id, entry)
  certEntriesByWc.set(wcId, entries)
  return id
}

/** A system identity is exported once per use and its key material dropped as soon as it is done */
function releaseCertEntry(entry: CertEntry | undefined): void {
  if (entry?.kind === 'system') delete entry.identity
}

/** What signs: PKCS#12 bytes with their password, or an OS store that signs in place */
type CertMaterial =
  { kind: 'p12'; p12: Uint8Array; password: string } | { kind: 'in-place'; signer: ExternalSigner }

async function certMaterial(
  entry: CertEntry,
  password: string,
  storePassword?: string,
): Promise<CertMaterial> {
  if (entry.kind === 'file')
    return { kind: 'p12', p12: await readCertificateFile(entry.path), password }
  entry.identity ??= await openSystemSigner(entry.ref, storePassword)
  return entry.identity
}

/** Decrypt a PKCS#12 once, or read the chain an OS store reports; the key itself is never read for the latter */
function openMaterial(material: CertMaterial):
  | { ok: false; error: CertificateErrorCode }
  | {
      ok: true
      info: CertificateInfo[]
      sign: Pick<SignPdfOptions, 'loaded' | 'p12' | 'password' | 'external'>
    } {
  if (material.kind === 'in-place') {
    const opened = openExternalCertificate(material.signer)
    return opened.ok
      ? {
          ok: true,
          info: opened.info,
          sign: { external: { signer: material.signer, loaded: opened.loaded } },
        }
      : opened
  }
  const opened = openCertificate(material.p12, material.password)
  return opened.ok
    ? {
        ok: true,
        info: opened.info,
        sign: { loaded: opened.loaded, p12: material.p12, password: material.password },
      }
    : opened
}

const MAX_CERTIFICATE_FILE_BYTES = 4 * 1024 * 1024
const SIGNATURE_POSITIONS = new Set([
  'bottom-right',
  'bottom-left',
  'top-right',
  'top-left',
  'center',
])

async function readCertificateFile(path: string): Promise<Uint8Array> {
  if ((await stat(path)).size > MAX_CERTIFICATE_FILE_BYTES)
    throw new Error('certificate file too large')
  return new Uint8Array(await readFile(path))
}

/** Renderer input is untrusted: clamp and type-check everything that reaches the signer */
function parseSignOptions(request: SignWithCertificateRequest): {
  reason?: string
  location?: string
  contactInfo?: string
  certifyLevel?: 1 | 2 | 3
  visible?: {
    pageIndex: number
    position: SignaturePosition
    width: number
    height: number
    png: Uint8Array
  }
} | null {
  const text = (value: unknown): string | undefined =>
    typeof value === 'string' && value.trim() ? value.trim().slice(0, 500) : undefined
  const level = request.certifyLevel
  if (level !== undefined && level !== 1 && level !== 2 && level !== 3) return null
  const out: NonNullable<ReturnType<typeof parseSignOptions>> = {
    reason: text(request.reason),
    location: text(request.location),
    contactInfo: text(request.contactInfo),
    certifyLevel: level,
  }
  const v = request.visible
  if (v !== undefined) {
    if (
      !v ||
      !Number.isInteger(v.pageIndex) ||
      v.pageIndex < 0 ||
      !SIGNATURE_POSITIONS.has(v.position) ||
      !Number.isFinite(v.width) ||
      !Number.isFinite(v.height) ||
      v.width < 40 ||
      v.height < 20 ||
      v.width > 800 ||
      v.height > 800 ||
      typeof v.png !== 'string' ||
      v.png.length > 8 * 1024 * 1024
    ) {
      return null
    }
    out.visible = {
      pageIndex: v.pageIndex,
      position: v.position,
      width: v.width,
      height: v.height,
      png: new Uint8Array(Buffer.from(v.png, 'base64')),
    }
  }
  return out
}

/** Whether a Save As of this file is written out whole even with nothing pending */
export function pdfCarriesOldVersions(path: string): boolean {
  return carriesOldVersions(path)
}

export function pdfIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

/** Drop the mirrored dirty flag (webContents.reload does not destroy the view). */
export function clearPdfDirty(webContentsId: number): void {
  dirtyByWc.delete(webContentsId)
}

// ── Content-derived auto-naming (pdf's analog of sheets' autoRenameWorkbook) ──

/** Paths of shell-created blank PDFs still carrying their untitled name; only these may auto-rename */
const untitledPdfPaths = new Set<string>()
/** Shell hook fired after an auto-rename so the tab title / recents / project mapping follow the file */
let pdfRenamedHook: ((wc: WebContents, oldPath: string, newPath: string) => void) | null = null

/** Called by the shell right after "New PDF" writes the blank file to disk */
export function markPdfUntitledPath(path: string): void {
  untitledPdfPaths.add(path)
}

/**
 * The shell renamed or moved the file this view shows (home Folders / Files
 * pane): re-key every per-view record and tell the renderer, so the next save
 * writes to the new location instead of recreating the old one.
 */
export function pdfFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  const wcId = contents.id
  if (openPathByWc.get(wcId) === oldPath) openPathByWc.set(wcId, newPath)
  if (redactionPathByWc.get(wcId) === oldPath) redactionPathByWc.set(wcId, newPath)
  const allowed = allowedByWc.get(wcId)
  if (allowed?.has(oldPath)) allowed.add(newPath)
  if (saveAsTargetByWc.get(wcId) === oldPath) saveAsTargetByWc.set(wcId, newPath)
  if (untitledPdfPaths.delete(oldPath)) untitledPdfPaths.add(newPath)
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.fileRenamed, newPath)
}

export function setPdfRenamedHook(
  hook: (wc: WebContents, oldPath: string, newPath: string) => void,
): void {
  pdfRenamedHook = hook
}

/** Sanitize a proposed base name into a safe filename: strip illegal path chars, collapse whitespace, cap length; null if nothing survives. (Mirrors docs' deriveAutoFileName.) */
function sanitizeAutoRenameBase(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  // Windows device names stay reserved with an extension (CON.pdf is still
  // CON): suffix them so the no-clobber move works there instead of failing.
  const safe = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(cleaned) ? cleaned + '_' : cleaned
  return safe.length > 40 ? safe.slice(0, 40).trim() : safe
}

export type NoClobberMoveResult = 'moved' | 'occupied' | 'failed'

export interface NoClobberFileOps {
  link(source: string, target: string): void
  copyExclusive(source: string, target: string): void
  unlink(path: string): void
  identity(path: string): string
  readSource(path: string): Buffer
  matchesSource(path: string, bytes: Buffer): boolean
  restoreSource(path: string, bytes: Buffer): void
}

const defaultNoClobberFileOps: NoClobberFileOps = {
  link: linkSync,
  copyExclusive: copyFileExclusiveSync,
  unlink: unlinkSync,
  identity: (path) => {
    const stats = statSync(path, { bigint: true })
    return `${stats.dev}:${stats.ino}`
  },
  readSource: (path) => readFileSync(path),
  matchesSource: (path, bytes) => readFileSync(path).equals(bytes),
  restoreSource: (path, bytes) => writeFileSync(path, bytes, { flag: 'wx', flush: true }),
}

function fileErrorCode(error: unknown): string | undefined {
  return error && typeof error === 'object' && 'code' in error
    ? String((error as NodeJS.ErrnoException).code)
    : undefined
}

const LINK_COPY_FALLBACK_CODES = new Set(['ENOSYS', 'ENOTSUP', 'EOPNOTSUPP', 'EPERM', 'EXDEV'])

/**
 * Same-directory no-clobber move. A hard link reserves the exact destination
 * atomically and without copying PDF bytes; filesystems without hard-link
 * support fall back to an exclusive copy. Removing the old directory entry
 * completes the move. If that final unlink fails, the reserved destination is
 * removed only while it is still the exact entry we created.
 */
export function movePdfFileNoClobber(
  source: string,
  target: string,
  overrides: Partial<NoClobberFileOps> = {},
): NoClobberMoveResult {
  const ops = { ...defaultNoClobberFileOps, ...overrides }
  let sourceBytes: Buffer
  try {
    sourceBytes = ops.readSource(source)
  } catch {
    return 'failed'
  }
  try {
    ops.link(source, target)
  } catch (linkError) {
    const code = fileErrorCode(linkError)
    if (code === 'EEXIST') return 'occupied'
    if (!code || !LINK_COPY_FALLBACK_CODES.has(code)) return 'failed'
    try {
      ops.copyExclusive(source, target)
    } catch (copyError) {
      return fileErrorCode(copyError) === 'EEXIST' ? 'occupied' : 'failed'
    }
  }

  let createdIdentity: string
  try {
    createdIdentity = ops.identity(target)
  } catch {
    // The source is still intact. Do not remove a target that no longer
    // proves to be the entry this operation created.
    return 'failed'
  }

  try {
    ops.unlink(source)
  } catch {
    try {
      if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
        ops.unlink(target)
      }
    } catch {
      // Preserve an entry that no longer proves to be ours.
    }
    return 'failed'
  }

  try {
    if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
      return 'moved'
    }
  } catch {
    // Restore below from the in-memory source snapshot.
  }

  // A concurrent actor replaced or removed target between reservation and
  // source unlink. Recreate the original source path before reporting failure.
  try {
    ops.restoreSource(source, sourceBytes)
  } catch {
    // Best effort: an actor with write access to the directory may also have
    // raced the source path. Never claim success or grant the suspect target.
  }
  return 'failed'
}

/**
 * Close guard for the pdf renderer: true means proceed with closing.
 * Clean → true; dirty → Save / Don't Save / Cancel. On Save, ask the renderer to
 * write to disk and await the result; on failure or timeout stay open (renderer
 * has already shown the error).
 */
export async function requestPdfClose(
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
  if (response === 1) return true
  return await requestRendererSave(contents, true)
}

function requestRendererSave(contents: WebContents, flushAll: boolean): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 600_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(PDF_CHANNELS.closeSaveRequest, { flushAll })
  })
}

/** Ask the renderer to write pending edits to disk; clean views resolve true immediately.
 *  flushAll (export flows): the file must then hold everything on screen, so the form field
 *  whose card is open is written too; menu Save leaves it to Done */
export function flushPdfSave(contents: WebContents, flushAll = false): Promise<boolean> {
  if (contents.isDestroyed() || !dirtyByWc.has(contents.id)) return Promise.resolve(true)
  return requestRendererSave(contents, flushAll)
}

/** Menu Print: ask the renderer to run its print flow (save, rasterize, system dialog) */
export function sendPdfPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.printRequest)
}

/**
 * Marks the whole Save As flow (dialog included) for the renderer, which pauses
 * autosave meanwhile: opening the save dialog blurs the window, and a
 * blur-triggered autosave would write the pending edits into the original file.
 */
export function setPdfSaveAsInFlight(contents: WebContents, inFlight: boolean): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.saveAsFlow, inFlight)
}

/**
 * Menu Save As: grant targetPath to the view, then ask the renderer to apply its
 * pending edits onto the source bytes and write the result to targetPath only.
 * The original file is never written (non-destructive Save As).
 */
export function requestPdfSaveAs(contents: WebContents, targetPath: string): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  const wcId = contents.id
  saveAsTargetByWc.set(wcId, targetPath)
  return new Promise<boolean>((resolve) => {
    const done = (ok: boolean) => {
      saveAsTargetByWc.delete(wcId)
      resolve(ok)
    }
    const timer = setTimeout(() => {
      saveAsWaiters.delete(wcId)
      done(false)
    }, 600_000)
    saveAsWaiters.set(wcId, (ok) => {
      clearTimeout(timer)
      done(ok)
    })
    contents.send(PDF_CHANNELS.saveAsRequest, targetPath)
  })
}

/** Saved signatures live in userData, shared by all documents and windows */
const signaturesPath = () => join(app.getPath('userData'), 'pdf-signatures.json')

/** Serialize signature file read-modify-writes: several pdf views share one file */
let signatureQueue: Promise<unknown> = Promise.resolve()
function withSignatures(
  op: (list: SavedSignature[]) => Promise<SavedSignature[]>,
): Promise<SavedSignature[]> {
  const next = signatureQueue
    .catch(() => undefined)
    .then(async () => op(await loadSignatures(signaturesPath())))
  signatureQueue = next
  return next
}

let ipcRegistered = false

/** Filesystem seam for readMergeInputs; defaults to node:fs/promises */
export interface MergeInputIo {
  stat(path: string): Promise<{ size: number }>
  readFile(path: string): Promise<Uint8Array>
}

/**
 * Total size budget across the open document plus every merge-dialog pick.
 * The merge used to hold every picked file in memory at once (Promise.all
 * over readFile) on the main process — a singleton, where an OOM takes the
 * whole app down, not one tab; 30 × 200 MB scans were enough to get there.
 * 1 GiB comfortably covers realistic merge jobs while keeping the peak
 * read footprint bounded.
 */
export const MAX_MERGE_TOTAL_BYTES = 1_073_741_824

/**
 * Stat + sum every merge input before anything is read — refusing an
 * oversized merge must not require reading it first — then read the picked
 * files one at a time (so at most one extra copy is live) and finally the
 * base document, in the same order the merge appends them. Throws a readable
 * error when the total crosses MAX_MERGE_TOTAL_BYTES.
 */
export async function readMergeInputs(
  basePath: string,
  pickedPaths: readonly string[],
  io: MergeInputIo = { stat: (p) => stat(p), readFile: (p) => readFile(p) },
): Promise<{ base: Uint8Array; others: Uint8Array[] }> {
  // Same MB rounding the electron-utils remote-image cap error uses.
  const asMb = (bytes: number): number => Math.round(bytes / (1024 * 1024))
  let totalBytes = 0
  for (const input of [basePath, ...pickedPaths]) {
    totalBytes += (await io.stat(input)).size
    if (totalBytes > MAX_MERGE_TOTAL_BYTES) {
      throw new Error(
        `pdf: merge too large — the selected files total ${asMb(totalBytes)} MB, ` +
          `over the ${asMb(MAX_MERGE_TOTAL_BYTES)} MB merge limit`,
      )
    }
  }
  const others: Uint8Array[] = []
  for (const pickedPath of pickedPaths) {
    others.push(new Uint8Array(await io.readFile(pickedPath)))
  }
  return { base: new Uint8Array(await io.readFile(basePath)), others }
}

function registerPdfIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(PDF_CHANNELS.consumePending, (e) => openPathByWc.get(e.sender.id) ?? null)

  ipcMain.handle(PDF_CHANNELS.getUsername, (): string => configuredAuthorName(app))
  ipcMain.handle(PDF_CHANNELS.getDefaultZoom, () =>
    readPdfDefaultZoom(join(app.getPath('userData'), 'app-settings.json')),
  )

  ipcMain.handle(PDF_CHANNELS.printers, async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(PDF_CHANNELS.print, async (e, job: unknown) => {
    const opts = printJobOptions(job)
    // the renderer's print stylesheet already lays one rasterized page per sheet
    if (process.platform === 'darwin' && opts.silent) {
      // Chromium's silent print on macOS can drop the job outright — no queue
      // entry, no callback error (genoffice#2347). Route through CUPS:
      // printToPDF bakes the sheets at the document's own paper size (the
      // renderer measured it), and lp spools a real, diagnosable job.
      const printed = await e.sender.printToPDF(
        printToPdfOptionsFor({
          marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
          ...(opts.pageSizeIn
            ? { widthIn: opts.pageSizeIn.width, heightIn: opts.pageSizeIn.height }
            : {}),
        }),
      )
      return printPdfViaCups(printed, opts)
    }
    return new Promise<{ ok: boolean; error?: string }>((resolve) => {
      e.sender.print({ margins: { marginType: 'none' }, ...opts }, (success, failureReason) => {
        resolve(printOutcome(success, failureReason, opts.silent))
      })
    })
  })

  ipcMain.handle(PDF_CHANNELS.printFile, async (e, request: unknown) => {
    if (typeof request !== 'object' || request === null) {
      throw new Error('pdf: malformed print-file request')
    }
    const req = request as Record<string, unknown>
    if (typeof req.path !== 'string' || !allowedByWc.get(e.sender.id)?.has(req.path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const opts = printJobOptions(req)
    // the pages travel beside the job: 1-based file positions the renderer
    // validated against the opened document, spooled as lp's -P page-list
    const pages = validPrintPages(req.pages)
    return printFileViaCups(req.path, opts, pages)
  })

  // Page layouts (the dialog's Page Sizing & Handling): the sheets are laid out
  // here from the flushed, granted file, still vector (print-imposition.ts)
  const imposedFor = async (
    sender: Electron.WebContents,
    request: unknown,
  ): Promise<Uint8Array> => {
    const req = (typeof request === 'object' && request !== null ? request : {}) as Record<
      string,
      unknown
    >
    if (typeof req.path !== 'string' || !allowedByWc.get(sender.id)?.has(req.path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const pages = validPrintPages(req.pages)
    if (req.pages !== undefined && pages === undefined) {
      throw new Error('pdf: malformed page selection')
    }
    return imposePrintFile(req.path, pages, sanitizePrintLayout(req.layout))
  }

  // Page Setup's papers: the queue's own on the Mac (its PPD, as macOS shows
  // them), the standard papers elsewhere and for "Any printer"
  // ('*' = "Any printer"; '' = the system's default printer)
  ipcMain.handle(PDF_CHANNELS.paperSizes, async (_e, queue: unknown) => {
    const standard = standardPapers(app.getLocale())
    if (process.platform !== 'darwin' || typeof queue !== 'string' || queue === '*') return standard
    const name = queue || (await defaultPrinterName())
    if (!name) return standard
    const found = await queryPaperSizes(name)
    return { ...found, defaultName: found.defaultName ?? standard.defaultName }
  })

  ipcMain.handle(PDF_CHANNELS.printerDuplex, async (_e, queue: unknown) => {
    if (process.platform !== 'darwin' || typeof queue !== 'string') return null
    const name = queue || (await defaultPrinterName())
    return name ? ((await queueHasDuplex(name)) ?? null) : null
  })

  ipcMain.handle(PDF_CHANNELS.printImposed, async (e, request: unknown) => {
    try {
      const bytes = await imposedFor(e.sender, request)
      return await printPdfViaCups(bytes, printJobOptions(request))
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })

  const printDirByWc = new Map<number, Promise<string>>()
  let sheetFiles = 0
  ipcMain.handle(PDF_CHANNELS.imposePrint, async (e, request: unknown) => {
    const id = e.sender.id
    try {
      const bytes = await imposedFor(e.sender, request)
      // removed with the view, in a directory of its own: a guessable name in the
      // shared temp could be planted
      let dir = printDirByWc.get(id)
      if (!dir) {
        const made = mkdtemp(join(app.getPath('temp'), 'genoffice-print-'))
        dir = made
        printDirByWc.set(id, made)
        made.catch(() => printDirByWc.delete(id))
        e.sender.once('destroyed', () => {
          printDirByWc.delete(id)
          void made.then((d) => rm(d, { recursive: true, force: true })).catch(() => undefined)
        })
      }
      // a file of its own each time, the view's to read until it says it is done with
      // it (releasePrintSheets): the sheets of an earlier layout may still be open
      const target = join(await dir, `sheets-${++sheetFiles}.pdf`)
      await writeFile(target, bytes)
      let granted = allowedByWc.get(id)
      if (!granted) allowedByWc.set(id, (granted = new Set()))
      granted.add(target)
      return { ok: true, path: target }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.releasePrintSheets, async (e, path: unknown): Promise<void> => {
    const dir = await printDirByWc.get(e.sender.id)?.catch(() => undefined)
    if (typeof path !== 'string' || !dir || dirname(path) !== dir) return
    allowedByWc.get(e.sender.id)?.delete(path)
    await rm(path, { force: true }).catch(() => undefined)
  })

  ipcMain.handle(PDF_CHANNELS.saveImposedPdf, async (e, request: unknown) => {
    try {
      const bytes = await imposedFor(e.sender, request)
      const name = (request as { suggestedName?: unknown }).suggestedName
      const targetPath = uniqueGeneratedPdfPath(
        configuredDefaultSaveDir(app),
        typeof name === 'string' && name ? name : 'print-layout.pdf',
      )
      await writeFile(targetPath, bytes)
      openGeneratedPdf(targetPath)
      return { ok: true, savedPath: targetPath }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.readFile, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const buf = await readFile(path)
    return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
  })

  // Chunked reads for the same grant: one 42 MB ArrayBuffer over IPC has
  // killed renderers before first paint on Windows (genoffice#2366), while
  // small slices deserialize fine. The size rides along so the renderer's
  // loop needs no separate stat.
  ipcMain.handle(
    PDF_CHANNELS.readFileChunk,
    async (e, path: unknown, start: unknown, end: unknown) => {
      // the preload hands the grant's path, start and end as positional args
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        throw new Error('pdf: path not granted to this view')
      }
      const from = typeof start === 'number' && Number.isInteger(start) && start >= 0 ? start : -1
      const to = typeof end === 'number' && Number.isInteger(end) && end >= from ? end : -1
      if (from < 0 || to < 0 || to - from > PDF_READ_CHUNK_BYTES) {
        throw new Error('pdf: invalid chunk range')
      }
      const handle = await open(path, 'r')
      try {
        const length = to - from
        const buf = Buffer.alloc(length)
        const { bytesRead } = await handle.read(buf, 0, length, from)
        const { size: fileSize, mtimeMs } = await handle.stat()
        return { data: new Uint8Array(buf.subarray(0, bytesRead)), fileSize, mtimeMs }
      } finally {
        await handle.close()
      }
    },
  )
  // The driver option groups one queue advertises, for the print dialog's
  // dropdowns. The queue name becomes an lpoptions argument, so it is
  // charset-guarded here; an unknown queue resolves to no groups and the
  // dialog simply shows nothing extra.
  ipcMain.handle(PDF_CHANNELS.printerOptions, async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })

  // pdf.js has already accepted `password` for these bytes on the render side;
  // a failure here therefore means the standard handler refused it
  const decryptOutcome = async (bytes: Uint8Array, password: string) => {
    try {
      const opened = await decryptDocument(bytes, password)
      return {
        ok: true as const,
        bytes: opened.bytes,
        permissions: opened.permissions,
        neededPassword: opened.neededPassword,
        unlockedAs: opened.unlockedAs,
      }
    } catch (err) {
      if (err instanceof WrongPasswordError) return { ok: false as const, reason: 'wrong-password' }
      if (err instanceof CertificateEncryptionError) {
        return { ok: false as const, reason: 'certificate-encryption' }
      }
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  }

  ipcMain.handle(PDF_CHANNELS.decryptPdf, async (_e, bytes: unknown, password: unknown) => {
    if (!(bytes instanceof Uint8Array) || typeof password !== 'string') {
      return { ok: false as const, reason: 'pdf: malformed decrypt request' }
    }
    return decryptOutcome(bytes, password)
  })

  ipcMain.handle(PDF_CHANNELS.checkPdfPassword, async (e, path: unknown, password: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    if (typeof password !== 'string') {
      return { ok: false as const, reason: 'pdf: malformed decrypt request' }
    }
    const outcome = await decryptOutcome(new Uint8Array(await readFile(path)), password)
    if (!outcome.ok) return outcome
    const { bytes: _plain, ...rest } = outcome
    return rest
  })

  ipcMain.handle(PDF_CHANNELS.fileHasXfaMarker, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    return scanFile(path, 4, hasXfaMarker)
  })

  ipcMain.handle(
    PDF_CHANNELS.createDocument,
    async (e, request: unknown): Promise<CreateDocumentResult> => {
      if (!allowedByWc.has(e.sender.id)) {
        return { ok: false, error: 'pdf: sender is not a registered PDF view' }
      }
      const parsed = parseCreateDocumentRequest(request)
      if (!parsed) return { ok: false, error: 'pdf: invalid create-document request' }
      const create = runtime.createDocument
      if (!create) return { ok: false, error: 'pdf: document creation is unavailable in this host' }
      try {
        return await create(parsed)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.save, async (e, request: SavePdfRequest): Promise<SavePdfResult> => {
    const path = request?.path
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false, error: 'pdf: path not granted to this view' }
    }
    // Save As targets must have been granted by requestPdfSaveAs (main-process dialog pick)
    const target = typeof request.targetPath === 'string' ? request.targetPath : path
    if (target !== path && saveAsTargetByWc.get(e.sender.id) !== target) {
      return { ok: false, error: 'pdf: target path not granted to this view' }
    }
    if (request.redactions !== undefined) {
      let regions
      try {
        regions = validateRedactionRegions(request.redactions)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
      if (
        isSameRedactionCopyPath(path, target) &&
        !(
          target === path &&
          redactionPathByWc.get(e.sender.id) === path &&
          saveAsTargetByWc.get(e.sender.id) === path
        )
      ) {
        return { ok: false, error: 'pdf: permanent redaction requires Save As copy' }
      }
      // A redaction is intentionally its own irreversible transaction. Persist normal
      // changes first; otherwise a later annotation/form write could add recoverable
      // data after native removal.
      if (
        request.markups.length ||
        request.annotDeletes?.length ||
        request.drawings.length ||
        request.noteEdits?.length ||
        request.formValues.length ||
        request.stamps.length ||
        request.textEdits?.length ||
        request.textInserts?.length ||
        request.imageEdits?.length ||
        request.rotations?.length ||
        request.deletedPages?.length ||
        request.pageOrder?.length ||
        request.metadata
      ) {
        return { ok: false, error: 'pdf: save other pending edits before applying redactions' }
      }
      request = { ...request, redactions: regions }
    }
    try {
      const { skippedTextEdits, skippedTextInserts, skippedImageEdits, skippedStampMoves } =
        await savePdfToPath(path, target, request)
      if (request.redactions !== undefined) {
        // Commit document identity only after the atomic write succeeds. Revoke the
        // source grant so stale renderer requests cannot write back to the original.
        allowedByWc.set(e.sender.id, new Set([target]))
        openPathByWc.set(e.sender.id, target)
        redactionPathByWc.set(e.sender.id, target)
        try {
          pdfRedactionSavedHook?.(e.sender, target)
        } catch (err) {
          console.warn('[pdf] redaction saved hook failed:', err)
        }
      }
      return {
        ok: true,
        ...(skippedTextEdits.length > 0 ? { skippedTextEdits } : {}),
        ...(skippedTextInserts.length > 0 ? { skippedTextInserts } : {}),
        ...(skippedImageEdits.length > 0 ? { skippedImageEdits } : {}),
        ...(skippedStampMoves.length > 0 ? { skippedStampMoves } : {}),
      }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })

  // Inline diff of the versions panel (design 2026-12-25, round 4): build the
  // bytes the open document WOULD have with the pending edits applied — the
  // save pipeline reused whole (savePdfToPath), writing to a temp file that
  // is removed before returning. The document on disk is never touched; the
  // shell extracts text from the bytes and diffs against HEAD. Redactions are
  // excluded: irreversible transactions are not preview material (the panel
  // falls back to the disk diff for them).
  ipcMain.handle(
    PDF_CHANNELS.buildForDiff,
    async (e, request: SavePdfRequest): Promise<BuildForDiffResult> => {
      const path = request?.path
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (request.redactions !== undefined) {
        return { ok: false, error: 'pdf: redactions are not previewed' }
      }
      const temp = join(tmpdir(), `genoffice-pdf-diff-${randomUUID()}.pdf`)
      try {
        await savePdfToPath(path, temp, request)
        const bytes = new Uint8Array(await readFile(temp))
        return { ok: true, bytes }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      } finally {
        await rm(temp, { force: true })
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.requestRedactionCopy, async (e, path: unknown): Promise<boolean> => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) return false
    if (redactionFlows.has(e.sender.id) || saveAsWaiters.has(e.sender.id)) return false
    redactionFlows.add(e.sender.id)
    const base = basename(path).replace(/\.pdf$/i, '')
    setPdfSaveAsInFlight(e.sender, true)
    try {
      if (redactionPathByWc.get(e.sender.id) === path) {
        return await requestPdfSaveAs(e.sender, path)
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const options = {
        title: tm('dlgRedactCopy'),
        defaultPath: join(dirname(path), `${base}-redacted.pdf`),
        filters: [{ name: 'PDF', extensions: ['pdf'] }],
      }
      const picked = parent
        ? await dialog.showSaveDialog(parent, options)
        : await dialog.showSaveDialog(options)
      if (picked.canceled || !picked.filePath || isSameRedactionCopyPath(path, picked.filePath))
        return false
      return await requestPdfSaveAs(e.sender, picked.filePath)
    } finally {
      redactionFlows.delete(e.sender.id)
      setPdfSaveAsInFlight(e.sender, false)
    }
  })

  // An attachment to embed: the open dialog is main-side, the bytes travel base64
  // over the same IPC the stamp images already use
  ipcMain.handle(PDF_CHANNELS.pickAttachmentFile, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, cancelled: true }
    try {
      const bytes = await readFile(file)
      return {
        ok: true as const,
        name: basename(file),
        bytesBase64: bytes.toString('base64'),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.exportAttachment,
    async (e, path: unknown, name: unknown, bytesBase64: unknown) => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false as const, reason: 'pdf: path not granted to this view' }
      }
      if (typeof name !== 'string' || typeof bytesBase64 !== 'string') {
        return { ok: false as const, reason: 'pdf: malformed export request' }
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const picked = parent
        ? await dialog.showSaveDialog(parent, { defaultPath: join(dirname(path), name) })
        : await dialog.showSaveDialog({ defaultPath: join(dirname(path), name) })
      if (picked.canceled || !picked.filePath) return { ok: false as const, cancelled: true }
      try {
        await writeFile(picked.filePath, Buffer.from(bytesBase64, 'base64'))
        return { ok: true as const, targetPath: picked.filePath }
      } catch (err) {
        return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.isUntitled, (e, path: unknown): boolean => {
    return (
      typeof path === 'string' &&
      !!allowedByWc.get(e.sender.id)?.has(path) &&
      untitledPdfPaths.has(path)
    )
  })

  ipcMain.handle(
    PDF_CHANNELS.autoRename,
    (e, path: unknown, baseName: unknown): PdfAutoRenameResult => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { renamed: false }
      }
      // Only shell-created blanks still carrying their untitled name; user-chosen names never move
      if (!untitledPdfPaths.has(path)) return { renamed: false }
      if (typeof baseName !== 'string') return { renamed: false }
      const base = sanitizeAutoRenameBase(baseName)
      if (!base) return { renamed: false }
      const dir = dirname(path)
      // The file being renamed does not occupy its own name: a proposed base equal
      // to the current stem must be a no-op, not a hop to the next numbered suffix
      let target: string | null = null
      for (let suffix = 1; suffix <= 10_000; suffix++) {
        const candidate = join(dir, suffix === 1 ? `${base}.pdf` : `${base}-${suffix}.pdf`)
        if (candidate === path) return { renamed: false }
        const result = movePdfFileNoClobber(path, candidate)
        if (result === 'moved') {
          target = candidate
          break
        }
        if (result === 'failed') {
          console.warn('[pdf] auto-rename failed')
          return { renamed: false }
        }
      }
      if (!target) return { renamed: false }

      // Replace rather than mutate the grant set: the old path is revoked in
      // the same operation that grants the new one, even if it is recreated.
      allowedByWc.set(e.sender.id, new Set([target]))
      if (openPathByWc.get(e.sender.id) === path) openPathByWc.set(e.sender.id, target)
      untitledPdfPaths.delete(path)
      try {
        pdfRenamedHook?.(e.sender, path, target)
      } catch (err) {
        // Filesystem and renderer bookkeeping are already committed. A shell
        // title/recents hook must not make the renderer keep using oldPath.
        console.warn('[pdf] auto-rename hook failed:', err)
      }
      return { renamed: true, path: target, name: basename(target) }
    },
  )

  ipcMain.handle(PDF_CHANNELS.listPageImages, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    // Lazy import like the text-edit paths: pdfium wasm only loads when the feature is used
    const { listPageImages } = await import('./image-edit')
    return listPageImages(new Uint8Array(await readFile(path)))
  })

  ipcMain.handle(PDF_CHANNELS.listStaticFormFills, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    return readStaticFormFillsAt(path)
  })

  ipcMain.handle(PDF_CHANNELS.surveyPages, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const { surveyPages } = await import('./page-survey')
    return surveyPages(path)
  })

  // A page of a million vector paths leaves gigabytes of path objects behind once
  // drawn. They live outside the script heap, which is all the engine weighs when it
  // decides to collect, so they sit there until something else triggers a collection.
  ipcMain.handle(PDF_CHANNELS.collectGarbage, async (e) => {
    const inspector = e.sender.debugger
    // devtools (or the watchdog's profile) holds the one debugger slot: skip
    if (inspector.isAttached()) return
    try {
      inspector.attach('1.3')
    } catch {
      return
    }
    try {
      await inspector.sendCommand('HeapProfiler.collectGarbage')
    } catch {
      /* the view went away */
    } finally {
      try {
        inspector.detach()
      } catch {
        /* already gone */
      }
    }
  })

  ipcMain.handle(PDF_CHANNELS.ocrPage, async (_e, png: unknown) => {
    // bad payload = failed page ([]), never "no engine" (null) — null stops the caller's pass
    if (typeof png !== 'string' || png.length === 0 || png.length > 64 * 1024 * 1024) return []
    const { ocrPagePng } = await import('./ocr')
    return ocrPagePng(png)
  })

  ipcMain.handle(
    PDF_CHANNELS.pageImagePng,
    async (
      e,
      request: {
        path: string
        pageIndex: number
        rect: [number, number, number, number]
        scale?: number
      },
    ) => {
      const { path, pageIndex, rect, scale } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        typeof pageIndex !== 'number' ||
        !Array.isArray(rect)
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      const { renderImagePng } = await import('./image-edit')
      const { pageScopedSource } = await import('./page-extract')
      const source = await pageScopedSource(path, pageIndex)
      return renderImagePng(
        source.bytes,
        source.pageIndex,
        rect,
        typeof scale === 'number' && Number.isFinite(scale) ? scale : 1,
      )
    },
  )

  ipcMain.handle(PDF_CHANNELS.pagePreviewPng, async (e, request: PagePreviewRequest) => {
    const { path, pageIndex, excludeRects, excludeAnnots, excludeText, clip, pxWidth, rotate } =
      request ?? {}
    if (
      typeof path !== 'string' ||
      !allowedByWc.get(e.sender.id)?.has(path) ||
      typeof pageIndex !== 'number' ||
      !Array.isArray(excludeRects) ||
      (excludeAnnots !== undefined && !Array.isArray(excludeAnnots)) ||
      (excludeText !== undefined && !Array.isArray(excludeText)) ||
      typeof clip !== 'object' ||
      typeof pxWidth !== 'number' ||
      typeof rotate !== 'number'
    ) {
      throw new Error('pdf: path not granted to this view')
    }
    const { renderPagePreviewPng } = await import('./image-edit')
    const { pageScopedSource } = await import('./page-extract')
    const source = await pageScopedSource(path, pageIndex)
    return renderPagePreviewPng(source.bytes, {
      pageIndex: source.pageIndex,
      excludeRects,
      excludeAnnots,
      excludeText,
      clip,
      pxWidth,
      rotate,
    })
  })

  ipcMain.handle(
    PDF_CHANNELS.savedStampPicture,
    async (e, request: SavedStampPictureRequest): Promise<SavedStampPicture | null> => {
      const { path, annot, pxSize, rotate } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        typeof annot !== 'object' ||
        annot === null ||
        !Number.isInteger(annot.pageIndex) ||
        typeof annot.objNum !== 'number' ||
        !Array.isArray(annot.rect) ||
        typeof pxSize !== 'number' ||
        typeof rotate !== 'number'
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      const { renderSavedStamp } = await import('./stamp-picture')
      const { pageScopedSource } = await import('./page-extract')
      const source = await pageScopedSource(path, annot.pageIndex)
      return renderSavedStamp(source.bytes, {
        annot: { ...annot, pageIndex: source.pageIndex },
        pxSize,
        rotate,
      })
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.validateTextEdits,
    async (e, request: ValidateTextEditsRequest): Promise<TextEditValidation[]> => {
      const { path, edits } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(edits)
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      // Same lazy import as the save path: the pdfium wasm only loads when text editing is used
      const { validateTextEdits } = await import('./text-edit')
      const pageIndex = edits[0]?.pageIndex
      if (Number.isInteger(pageIndex) && edits.every((edit) => edit?.pageIndex === pageIndex)) {
        const { pageScopedSource } = await import('./page-extract')
        const source = await pageScopedSource(path, pageIndex!)
        return validateTextEdits(
          source.bytes,
          edits.map((edit) => ({ ...edit, pageIndex: source.pageIndex })),
          request.probe === true,
        )
      }
      return validateTextEdits(new Uint8Array(await readFile(path)), edits, request.probe === true)
    },
  )

  ipcMain.handle(PDF_CHANNELS.listEditFonts, async (): Promise<string[]> => {
    const { listEditFonts } = await import('./text-edit')
    return listEditFonts()
  })

  ipcMain.handle(PDF_CHANNELS.listFontFamilies, async (): Promise<string[]> => {
    const { listFontFamilies } = await import('./text-edit')
    return listFontFamilies()
  })

  ipcMain.handle(
    PDF_CHANNELS.canDrawText,
    async (_e, text: unknown, font: unknown, bold: unknown, italic: unknown): Promise<boolean> => {
      if (typeof text !== 'string') return false
      const { canDrawText } = await import('./text-edit')
      return canDrawText(
        text,
        typeof font === 'string' ? font : undefined,
        bold === true,
        italic === true,
      )
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.extractPages,
    async (e, request: ExtractPagesRequest): Promise<ExtractPagesResult> => {
      const { path, pages, suggestedName } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages)
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await extractPagesBytes(new Uint8Array(await readFile(path)), pages)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.insertPdf,
    async (e, request: InsertPdfRequest): Promise<InsertPdfResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgInsert'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const src = await loadPdfFile(other)
        const count = await editPdfFile(path, (doc) =>
          insertPdfIn(doc, src, typeof afterPageIndex === 'number' ? afterPageIndex : -1),
        )
        return { ok: true, insertedCount: count }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  ) // Compare: pick a second document and extract its per-page text main-side —
  // the bytes and the path stay here, the renderer gets text only
  ipcMain.handle(PDF_CHANNELS.compareReadPdf, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, canceled: true }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(file)))
      return {
        ok: true as const,
        name: basename(file),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  // Compare: the open document's own text through the same pdfium engine as the
  // picked side — pdf.js and pdfium break lines differently, and a diff across
  // engines reports added and removed lines on files that are identical.
  ipcMain.handle(PDF_CHANNELS.compareReadOpen, async (e, path: unknown, password: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(path)), {
        password: typeof password === 'string' ? password : undefined,
      })
      return {
        ok: true as const,
        name: basename(path),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  // Reduce File Size: shrink a copy picked through the save dialog; the open
  // document is untouched
  ipcMain.handle(PDF_CHANNELS.reduceFileSize, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    const parent = BrowserWindow.fromWebContents(e.sender)
    const base = basename(path).replace(/\.pdf$/i, '')
    // the file name belongs in defaultPath: `title` only labels the dialog and
    // leaves the name field empty with no directory
    const filters = [{ name: tm('filterPdf'), extensions: ['pdf'] }]
    const picked = parent
      ? await dialog.showSaveDialog(parent, {
          defaultPath: base + '-small.pdf',
          filters,
        })
      : await dialog.showSaveDialog({ defaultPath: base + '-small.pdf', filters })
    if (picked.canceled || !picked.filePath) return { ok: false as const, canceled: true }
    try {
      const source = new Uint8Array(await readFile(path))
      const doc = await PDFDocument.load(source, { updateMetadata: false })
      const result = shrinkDocument(doc)
      // Object streams stay on: turning them off expands any file whose
      // producer used them — bigger output that the toast reported as a
      // reduction. A run that does not come out smaller writes nothing.
      const after = await doc.save({ useObjectStreams: true })
      if (after.length >= source.length) {
        return {
          ok: true as const,
          targetPath: picked.filePath,
          bytesBefore: source.length,
          bytesAfter: after.length,
          streamsRecompressed: result.streamsRecompressed,
          imagesDownsampled: result.imagesDownsampled,
        }
      }
      await writePdfAtomically(picked.filePath, after)
      return {
        ok: true as const,
        targetPath: picked.filePath,
        bytesBefore: source.length,
        bytesAfter: after.length,
        streamsRecompressed: result.streamsRecompressed,
        imagesDownsampled: result.imagesDownsampled,
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.insertBlankPage,
    async (e, request: InsertBlankPageRequest): Promise<InsertBlankPageResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await insertBlankPageBytes(
          new Uint8Array(await readFile(path)),
          typeof afterPageIndex === 'number' ? afterPageIndex : -1,
        )
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPdf,
    async (e, request: SplitPdfRequest): Promise<SplitPdfResult> => {
      const { path, chunkSize, baseName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgSplit'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const parts = await splitPdfBytes(
          new Uint8Array(await readFile(path)),
          typeof chunkSize === 'number' ? chunkSize : 1,
        )
        const safeBase = String(baseName || 'split').replace(/[/\\:*?"<>|]/g, '_')
        for (const [i, bytes] of parts.entries()) {
          await writeFile(join(dir, `${safeBase}-${i + 1}.pdf`), bytes)
        }
        // Many output files — don't open tabs; reveal them so success is never silent
        shell.showItemInFolder(join(dir, `${safeBase}-1.pdf`))
        return { ok: true, savedDir: dir, count: parts.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePdf,
    async (e, request: MergePdfRequest): Promise<MergePdfResult> => {
      const { path, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgMerge'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile', 'multiSelections'],
      })
      if (picked.canceled || picked.filePaths.length === 0) return { ok: true, canceled: true }
      try {
        const { base, others } = await readMergeInputs(path, picked.filePaths)
        const { merged, appended } = await mergePdfBytes(base, others)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'merged.pdf'),
        )
        await writeFile(targetPath, merged)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath, appendedCount: appended }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePages,
    async (e, request: MergePagesRequest): Promise<MergePagesResult> => {
      const { path, perSheet, direction, separator, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!Number.isInteger(perSheet) || perSheet < 2 || perSheet > 16) {
        return { ok: false, error: 'pdf: pages-per-sheet must be 2-16' }
      }
      try {
        const bytes = await mergePagesBytes(new Uint8Array(await readFile(path)), {
          perSheet,
          direction: direction === 'horizontal' ? 'horizontal' : 'vertical',
          separator: separator === true,
        })
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'merged-pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.replacePages,
    async (e, request: ReplacePagesRequest): Promise<ReplacePagesResult> => {
      const { path, pages } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgReplace'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const src = await loadPdfFile(other)
        const { removed, inserted } = await editPdfFile(path, (doc) =>
          replacePagesIn(doc, src, pages),
        )
        return { ok: true, removed, inserted }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // The file as it was around a change written at once, kept for Undo and Redo as
  // copies on disk (a clone where the file system has them) in a directory of the
  // view's own, removed with the view: nothing of the file is held in memory
  const snapshotsByWc = new Map<number, { dir: Promise<string>; files: Map<string, string> }>()
  let snapshotSeq = 0
  ipcMain.handle(
    PDF_CHANNELS.snapshotFile,
    async (e, path: unknown): Promise<SnapshotFileResult> => {
      const id = e.sender.id
      if (typeof path !== 'string' || !allowedByWc.get(id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      let kept = snapshotsByWc.get(id)
      if (!kept) {
        const dir = mkdtemp(join(app.getPath('temp'), 'genoffice-undo-'))
        kept = { dir, files: new Map() }
        snapshotsByWc.set(id, kept)
        dir.catch(() => snapshotsByWc.delete(id))
        e.sender.once('destroyed', () => {
          snapshotsByWc.delete(id)
          void dir.then((d) => rm(d, { recursive: true, force: true })).catch(() => undefined)
        })
      }
      try {
        const snapshot = `${++snapshotSeq}`
        const file = join(await kept.dir, `${snapshot}.pdf`)
        await copyFile(path, file, fsConstants.COPYFILE_FICLONE)
        kept.files.set(snapshot, file)
        return { ok: true, snapshot }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.dropSnapshots, async (e, snapshots: unknown): Promise<void> => {
    const files = snapshotsByWc.get(e.sender.id)?.files
    if (!files || !Array.isArray(snapshots)) return
    for (const snapshot of snapshots) {
      const file = typeof snapshot === 'string' ? files.get(snapshot) : undefined
      if (!file) continue
      files.delete(snapshot as string)
      await rm(file, { force: true }).catch(() => undefined)
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.restoreFile,
    async (e, request: RestoreFileRequest): Promise<RestoreFileResult> => {
      const { path, snapshot } = request ?? {}
      const file =
        typeof snapshot === 'string'
          ? snapshotsByWc.get(e.sender.id)?.files.get(snapshot)
          : undefined
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path) || !file) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        await atomicCopyFile(file, path)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.setPageSize,
    async (e, request: SetPageSizeRequest): Promise<SetPageSizeResult> => {
      const { path, width, height } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!(Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0)) {
        return { ok: false, error: 'pdf: invalid page size' }
      }
      try {
        await editPdfFile(path, (doc) => setPageSizeIn(doc, width, height))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPages,
    async (e, request: SplitPagesRequest): Promise<SplitPagesResult> => {
      const { path, perPage, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (perPage !== 2 && perPage !== 4 && perPage !== 9) {
        return { ok: false, error: 'pdf: unsupported split grid' }
      }
      try {
        const bytes = await splitPagesBytes(new Uint8Array(await readFile(path)), perPage)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'split-pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.cropPages,
    async (e, request: CropPagesRequest): Promise<CropPagesResult> => {
      const { path, pages, rect } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0 ||
        !rect
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        await editPdfFile(path, (doc) => cropPagesIn(doc, pages, rect))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.exportImages,
    async (e, request: ExportImagesRequest): Promise<ExportImagesResult> => {
      const { images, pageNumbers, baseName } = request ?? {}
      if (!Array.isArray(images) || images.length === 0)
        return { ok: false, error: 'pdf: no images' }
      if (!hasValidExportPageNumbers(pageNumbers, images.length))
        return { ok: false, error: 'pdf: invalid page numbers' }
      const ext = request?.format === 'jpg' ? 'jpg' : 'png'
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgExportImages'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const outputPaths = buildExportImagePaths(dir, baseName, pageNumbers, ext)
        for (const [i, b64] of images.entries()) {
          await writeFile(outputPaths[i]!, Buffer.from(b64, 'base64'))
        }
        // Reveal the exported images so success is never silent
        shell.showItemInFolder(outputPaths[0]!)
        return { ok: true, savedDir: dir, count: images.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // pdf-owned (unlike ai:image-search / ai:fetch-image, which the shell registers app-wide):
  // slides' ai:generate-image is only registered once a slides view exists, so pdf needs its own
  ipcMain.handle(PDF_CHANNELS.generateImage, (e, op: { prompt?: unknown; aspectRatio?: unknown }) =>
    generateImageTool(
      join(app.getPath('userData'), 'ai-settings.json'),
      {
        prompt: String(op?.prompt ?? ''),
        aspectRatio: op?.aspectRatio ? String(op.aspectRatio) : undefined,
      },
      {
        // pdf keeps its media (exported/edited images) beside the open file
        mediaRoots: documentMediaRoots(
          openPathByWc.get(e.sender.id),
          join(app.getPath('temp'), 'genoffice-pasted'),
        ),
      },
    ),
  )

  // ── Certificate (digital) signatures ──

  ipcMain.handle(
    PDF_CHANNELS.listDigitalSignatures,
    async (e, path: unknown): Promise<PdfSignatureInfo[]> => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) return []
      try {
        return await readPdfSignaturesAt(path)
      } catch {
        return []
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.pickCertificate, async (e) => {
    const parent = BrowserWindow.fromWebContents(e.sender)
    const options = {
      title: tm('dlgPickCertificate'),
      properties: ['openFile' as const],
      filters: [{ name: tm('filterCertificate'), extensions: ['p12', 'pfx'] }],
    }
    const picked = parent
      ? await dialog.showOpenDialog(parent, options)
      : await dialog.showOpenDialog(options)
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return null
    // The renderer only ever sees an opaque id; the path stays in the main process
    const certId = rememberCert(e.sender.id, { kind: 'file', path: file })
    return { certId, fileName: basename(file) }
  })

  ipcMain.handle(
    PDF_CHANNELS.listSystemCertificates,
    async (e, storePassword: unknown): Promise<ListSystemCertificatesResult> => {
      const listing = await listSystemCertificates(
        typeof storePassword === 'string' && storePassword ? storePassword : undefined,
      )
      // A fresh listing replaces the previous one; ids from the old listing stop working
      const entries = certEntriesByWc.get(e.sender.id)
      if (entries) {
        for (const [id, entry] of entries) if (entry.kind === 'system') entries.delete(id)
      }
      return {
        issues: listing.issues,
        certs: listing.certs.map((cert) => ({
          certId: rememberCert(e.sender.id, { kind: 'system', ref: cert.ref }),
          label: cert.label,
          commonName: cert.commonName,
          issuerCommonName: cert.issuerCommonName,
          validTo: cert.validTo,
          expired: cert.expired,
        })),
      }
    },
  )

  ipcMain.on(PDF_CHANNELS.releaseCertificate, (e, certId: unknown) => {
    if (typeof certId !== 'string') return
    const entries = certEntriesByWc.get(e.sender.id)
    const entry = entries?.get(certId)
    if (!entry) return
    releaseCertEntry(entry)
    // The renderer releases when its dialog closes (genoffice#2927): the id stops
    // resolving, so inspect and sign cannot start from it again
    entries!.delete(certId)
    if (entries!.size === 0) certEntriesByWc.delete(e.sender.id)
  })

  ipcMain.handle(
    PDF_CHANNELS.inspectCertificate,
    async (
      e,
      certId: unknown,
      password: unknown,
      storePassword: unknown,
    ): Promise<InspectCertificateResult> => {
      const entry = certEntryOf(e.sender.id, certId)
      if (!entry || typeof password !== 'string') return { ok: false, error: 'cert-invalid' }
      try {
        const material = await certMaterial(
          entry,
          password,
          typeof storePassword === 'string' && storePassword ? storePassword : undefined,
        )
        const opened = openMaterial(material)
        return opened.ok
          ? { ok: true, signer: opened.info[0]!, chain: opened.info }
          : { ok: false, error: opened.error }
      } catch (err) {
        return { ok: false, error: err instanceof SystemStoreError ? err.code : 'cert-invalid' }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.signWithCertificate,
    async (e, request: SignWithCertificateRequest): Promise<SignWithCertificateResult> => {
      const path = request?.path
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'sign-failed', message: 'pdf: path not granted to this view' }
      }
      const certEntry = certEntryOf(e.sender.id, request.certId)
      if (!certEntry || typeof request.password !== 'string') {
        return { ok: false, error: 'cert-invalid' }
      }
      const options = parseSignOptions(request)
      if (!options) return { ok: false, error: 'sign-failed', message: 'pdf: invalid sign request' }
      if (redactionFlows.has(e.sender.id) || saveAsWaiters.has(e.sender.id)) {
        return { ok: false, error: 'sign-failed', message: 'pdf: another save is in progress' }
      }
      // The signature covers the file on disk; edits still in the renderer would silently be left out
      if (dirtyByWc.has(e.sender.id)) {
        return {
          ok: false,
          error: 'sign-failed',
          message: 'pdf: save pending edits before signing',
        }
      }
      redactionFlows.add(e.sender.id)
      setPdfSaveAsInFlight(e.sender, true)
      try {
        const material = await certMaterial(
          certEntry,
          request.password,
          typeof request.storePassword === 'string' && request.storePassword
            ? request.storePassword
            : undefined,
        )
        // Fail on a wrong password before asking where to save
        const opened = openMaterial(material)
        if (!opened.ok) return { ok: false, error: opened.error }

        const parent = BrowserWindow.fromWebContents(e.sender)
        const base = basename(path).replace(/\.pdf$/i, '')
        const dialogOptions = {
          title: tm('dlgSignedCopy'),
          defaultPath: join(dirname(path), `${base}-signed.pdf`),
          filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        }
        const picked = parent
          ? await dialog.showSaveDialog(parent, dialogOptions)
          : await dialog.showSaveDialog(dialogOptions)
        if (picked.canceled || !picked.filePath) return { ok: false, cancelled: true }
        const target = picked.filePath
        // Never overwrite the source: the original stays exactly as the user left it
        if (isSameRedactionCopyPath(path, target)) return { ok: false, cancelled: true }

        const signed = await signPdf(new Uint8Array(await readFile(path)), {
          ...opened.sign,
          ...options,
        })
        await writePdfAtomically(target, signed)
        allowedByWc.set(e.sender.id, new Set([target]))
        openPathByWc.set(e.sender.id, target)
        try {
          pdfRedactionSavedHook?.(e.sender, target)
        } catch (err) {
          console.warn('[pdf] signed-copy hook failed:', err)
        }
        return { ok: true, path: target }
      } catch (err) {
        if (err instanceof SignError || err instanceof SystemStoreError) {
          return { ok: false, error: err.code }
        }
        return {
          ok: false,
          error: 'sign-failed',
          message: err instanceof Error ? err.message : String(err),
        }
      } finally {
        releaseCertEntry(certEntry)
        redactionFlows.delete(e.sender.id)
        setPdfSaveAsInFlight(e.sender, false)
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.listSignatures, () => withSignatures(async (list) => list))

  ipcMain.handle(PDF_CHANNELS.addSignature, (_e, data: unknown) =>
    withSignatures(async (list) => {
      if (!isSignatureData(data)) return list
      const next = addSignature(list, data)
      await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.handle(PDF_CHANNELS.removeSignature, (_e, id: unknown) =>
    withSignatures(async (list) => {
      if (typeof id !== 'string') return list
      const next = removeSignature(list, id)
      if (next.length !== list.length) await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.on(PDF_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(PDF_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    const waiter = closeSaveWaiters.get(e.sender.id)
    closeSaveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  ipcMain.on(PDF_CHANNELS.saveAsResult, (e, ok: unknown) => {
    const waiter = saveAsWaiters.get(e.sender.id)
    saveAsWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  // Language channel shared with other modules; removeHandler tolerates duplicate registration
  ipcMain.removeHandler(PDF_CHANNELS.getLanguage)
  ipcMain.handle(PDF_CHANNELS.getLanguage, () => getUiLang())
}

function grantAndTrack(wc: WebContents, openPath?: string | null): void {
  const wcId = wc.id
  const allowedPaths = new Set<string>()
  allowedByWc.set(wcId, allowedPaths)
  if (openPath && existsSync(openPath)) {
    openPathByWc.set(wcId, openPath)
    allowedPaths.add(openPath)
  }
  // External links inside the PDF (Link annots with target=_blank) go to the system browser
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    openPathByWc.delete(wcId)
    redactionPathByWc.delete(wcId)
    redactionFlows.delete(wcId)
    allowedByWc.delete(wcId)
    dirtyByWc.delete(wcId)
    certEntriesByWc.delete(wcId)
    saveAsTargetByWc.delete(wcId)
    closeSaveWaiters.get(wcId)?.(false)
    closeSaveWaiters.delete(wcId)
    saveAsWaiters.get(wcId)?.(false)
    saveAsWaiters.delete(wcId)
  })
  // reload() remounts the renderer without destroying webContents, so the
  // destroyed handler never runs. A remount discards in-memory edits; the
  // close guard must not still think the tab is dirty.
  wc.on('did-start-loading', () => {
    dirtyByWc.delete(wcId)
  })
}

export function createPdfView(openPath?: string | null): WebContentsView {
  registerPdfIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'pdf'))
  return view
}

/** Standalone window mode: `npm run dev -w @genoffice/pdf`, pdf path passed via argv */
export function startPdfStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configurePdfRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
    createDocument: createStandaloneDocument,
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ pdf: join(__dirname, '../renderer') })
    registerPdfIpc()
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
    const argPath = process.argv.slice(1).find((a) => /\.pdf$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    void win.loadURL(rendererUrl(runtime.rendererUrl, 'pdf'))
  })
  app.on('window-all-closed', () => app.quit())
}
