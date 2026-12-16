import type { Lang } from '@genoffice/i18n'

const labels = {
  zh: ['转换为 PDF', '预览', '转换'],
  'zh-TW': ['轉換為 PDF', '預覽', '轉換'],
  en: ['Convert to PDF', 'Preview', 'Convert'],
  ar: ['تحويل إلى PDF', 'معاينة', 'تحويل'],
  cs: ['Převést do PDF', 'Náhled', 'Převést'],
  de: ['In PDF konvertieren', 'Vorschau', 'Konvertieren'],
  es: ['Convertir a PDF', 'Vista previa', 'Convertir'],
  fr: ['Convertir en PDF', 'Aperçu', 'Convertir'],
  he: ['המרה ל-PDF', 'תצוגה מקדימה', 'המרה'],
  hi: ['PDF में बदलें', 'पूर्वावलोकन', 'बदलें'],
  id: ['Konversi ke PDF', 'Pratinjau', 'Konversi'],
  it: ['Converti in PDF', 'Anteprima', 'Converti'],
  ja: ['PDF に変換', 'プレビュー', '変換'],
  ko: ['PDF로 변환', '미리 보기', '변환'],
  ms: ['Tukar kepada PDF', 'Pratonton', 'Tukar'],
  nl: ['Converteren naar PDF', 'Voorbeeld', 'Converteren'],
  pl: ['Konwertuj do PDF', 'Podgląd', 'Konwertuj'],
  pt: ['Converter para PDF', 'Pré-visualizar', 'Converter'],
  ru: ['Преобразовать в PDF', 'Предпросмотр', 'Преобразовать'],
  th: ['แปลงเป็น PDF', 'ดูตัวอย่าง', 'แปลง'],
  tr: ["PDF'ye Dönüştür", 'Önizleme', 'Dönüştür'],
  vi: ['Chuyển đổi sang PDF', 'Xem trước', 'Chuyển đổi'],
} satisfies Record<Lang, [string, string, string]>

export function pdfOutputLabels(lang: Lang) {
  const [parent, preview, convert] = labels[lang]
  return { parent, preview, convert }
}
