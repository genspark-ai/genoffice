import type { Lang } from '@genoffice/i18n'

export interface RedactLabels {
  /** the default name of hidden content, before its number */
  defaultName: string
  /** the read-only row with what is about to be hidden */
  selection: string
  /** the sentence under that row */
  selectionNote: string
  /** the field with the name the AI reads */
  name: string
}

/**
 * Kept in one table rather than in each editor: the next default number is
 * looked for among the names of every language, so all of them are needed at once.
 */
export const REDACT_LABELS: Record<Lang, RedactLabels> = {
  zh: {
    defaultName: '隐藏内容',
    selection: '选中内容',
    selectionNote: '仅你可见，AI 看不到这一栏',
    name: '占位名称',
  },
  en: {
    defaultName: 'Hidden content',
    selection: 'Selection',
    selectionNote: 'Only you see this; AI does not.',
    name: 'Placeholder',
  },
  ja: {
    defaultName: '非表示の内容',
    selection: '選択範囲',
    selectionNote: 'この欄が見えるのはあなただけで、AI には見えません。',
    name: 'プレースホルダー',
  },
  ko: {
    defaultName: '숨긴 내용',
    selection: '선택 영역',
    selectionNote: '이 내용은 나만 볼 수 있으며 AI에는 보이지 않습니다.',
    name: '자리표시자',
  },
  fr: {
    defaultName: 'Contenu masqué',
    selection: 'Sélection',
    selectionNote: 'Vous seul voyez ceci ; l’IA ne le voit pas.',
    name: 'Espace réservé',
  },
  de: {
    defaultName: 'Verborgener Inhalt',
    selection: 'Auswahl',
    selectionNote: 'Nur Sie sehen das, die KI nicht.',
    name: 'Platzhalter',
  },
  es: {
    defaultName: 'Contenido oculto',
    selection: 'Selección',
    selectionNote: 'Solo tú ves esto; la IA no.',
    name: 'Marcador',
  },
  th: {
    defaultName: 'เนื้อหาที่ซ่อน',
    selection: 'ส่วนที่เลือก',
    selectionNote: 'มีเพียงคุณที่เห็นส่วนนี้ AI จะไม่เห็น',
    name: 'ตัวแทน',
  },
  id: {
    defaultName: 'Konten tersembunyi',
    selection: 'Pilihan',
    selectionNote: 'Hanya Anda yang melihat ini; AI tidak.',
    name: 'Tempat penampung',
  },
  ru: {
    defaultName: 'Скрытое содержимое',
    selection: 'Выделение',
    selectionNote: 'Это видите только вы, ИИ этого не видит.',
    name: 'Метка',
  },
  ar: {
    defaultName: 'محتوى مخفي',
    selection: 'التحديد',
    selectionNote: 'أنت وحدك ترى هذا؛ الذكاء الاصطناعي لا يراه.',
    name: 'عنصر نائب',
  },
  pt: {
    defaultName: 'Conteúdo oculto',
    selection: 'Seleção',
    selectionNote: 'Só você vê isto; a IA não.',
    name: 'Marcador',
  },
  it: {
    defaultName: 'Contenuto nascosto',
    selection: 'Selezione',
    selectionNote: 'Solo tu vedi questo; l’IA no.',
    name: 'Segnaposto',
  },
  pl: {
    defaultName: 'Ukryta treść',
    selection: 'Zaznaczenie',
    selectionNote: 'Widzisz to tylko Ty; AI tego nie widzi.',
    name: 'Symbol zastępczy',
  },
  cs: {
    defaultName: 'Skrytý obsah',
    selection: 'Výběr',
    selectionNote: 'Toto vidíte jen vy, AI ne.',
    name: 'Zástupný symbol',
  },
  nl: {
    defaultName: 'Verborgen inhoud',
    selection: 'Selectie',
    selectionNote: 'Alleen u ziet dit; de AI niet.',
    name: 'Tijdelijke aanduiding',
  },
  ms: {
    defaultName: 'Kandungan tersembunyi',
    selection: 'Pilihan',
    selectionNote: 'Hanya anda yang melihat ini; AI tidak.',
    name: 'Pemegang tempat',
  },
  he: {
    defaultName: 'תוכן מוסתר',
    selection: 'הבחירה',
    selectionNote: 'רק לך זה גלוי; ה-AI לא רואה את זה.',
    name: 'סימון',
  },
  hi: {
    defaultName: 'छिपी हुई सामग्री',
    selection: 'चयन',
    selectionNote: 'यह केवल आपको दिखता है, AI को नहीं।',
    name: 'प्लेसहोल्डर',
  },
  'zh-TW': {
    defaultName: '隱藏內容',
    selection: '選取內容',
    selectionNote: '僅你可見，AI 看不到這一欄',
    name: '佔位名稱',
  },
  vi: {
    defaultName: 'Nội dung ẩn',
    selection: 'Vùng chọn',
    selectionNote: 'Chỉ bạn thấy phần này; AI thì không.',
    name: 'Chỗ dành sẵn',
  },
  tr: {
    defaultName: 'Gizli içerik',
    selection: 'Seçim',
    selectionNote: 'Bunu yalnızca siz görürsünüz; yapay zekâ görmez.',
    name: 'Yer tutucu',
  },
  hu: {
    defaultName: 'Rejtett tartalom',
    selection: 'Kijelölés',
    selectionNote: 'Ezt csak te látod, az AI nem.',
    name: 'Helyőrző',
  },
}
