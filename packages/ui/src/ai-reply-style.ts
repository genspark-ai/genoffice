import type { Lang } from '@genoffice/i18n'

export const AI_REPLY_STYLES = ['default', 'humorous', 'professional'] as const
export type AiReplyStyle = (typeof AI_REPLY_STYLES)[number]

export interface AiReplyStyleLabels {
  readonly title: string
  readonly default: string
  readonly humorous: string
  readonly professional: string
}

/** Compact labels for the AI reply-style picker in every UI language. */
export const AI_REPLY_STYLE_LABELS: Record<Lang, AiReplyStyleLabels> = {
  zh: {
    title: '回复风格',
    default: '默认',
    humorous: '幽默风趣',
    professional: '专业严谨',
  },
  en: {
    title: 'Reply style',
    default: 'Default',
    humorous: 'Witty & playful',
    professional: 'Professional & formal',
  },
  ja: {
    title: '返信スタイル',
    default: '標準',
    humorous: 'ユーモラスで軽やか',
    professional: '丁寧でフォーマル',
  },
  ko: {
    title: '답변 스타일',
    default: '기본',
    humorous: '유머러스하고 발랄하게',
    professional: '전문적이고 격식 있게',
  },
  fr: {
    title: 'Style de réponse',
    default: 'Par défaut',
    humorous: 'Spirituel et ludique',
    professional: 'Professionnel et formel',
  },
  de: {
    title: 'Antwortstil',
    default: 'Standard',
    humorous: 'Witzig und verspielt',
    professional: 'Professionell und formell',
  },
  es: {
    title: 'Estilo de respuesta',
    default: 'Predeterminado',
    humorous: 'Ingenioso y divertido',
    professional: 'Profesional y formal',
  },
  th: {
    title: 'สไตล์การตอบกลับ',
    default: 'ค่าเริ่มต้น',
    humorous: 'ขำขันและสนุกสนาน',
    professional: 'มืออาชีพและเป็นทางการ',
  },
  id: {
    title: 'Gaya balasan',
    default: 'Bawaan',
    humorous: 'Lucu dan santai',
    professional: 'Profesional dan formal',
  },
  ru: {
    title: 'Стиль ответа',
    default: 'По умолчанию',
    humorous: 'Остроумный и игривый',
    professional: 'Профессиональный и официальный',
  },
  ar: {
    title: 'أسلوب الرد',
    default: 'الافتراضي',
    humorous: 'ذكي ومرح',
    professional: 'احترافي ورسمي',
  },
  pt: {
    title: 'Estilo de resposta',
    default: 'Padrão',
    humorous: 'Espirituoso e divertido',
    professional: 'Profissional e formal',
  },
  it: {
    title: 'Stile di risposta',
    default: 'Predefinito',
    humorous: 'Spiritoso e giocoso',
    professional: 'Professionale e formale',
  },
  pl: {
    title: 'Styl odpowiedzi',
    default: 'Domyślny',
    humorous: 'Dowcipny i żartobliwy',
    professional: 'Profesjonalny i formalny',
  },
  cs: {
    title: 'Styl odpovědi',
    default: 'Výchozí',
    humorous: 'Vtipný a hravý',
    professional: 'Profesionální a formální',
  },
  nl: {
    title: 'Antwoordstijl',
    default: 'Standaard',
    humorous: 'Geestig en speels',
    professional: 'Professioneel en formeel',
  },
  ms: {
    title: 'Gaya balasan',
    default: 'Lalai',
    humorous: 'Berjenaka dan ringan',
    professional: 'Profesional dan formal',
  },
  he: {
    title: 'סגנון תגובה',
    default: 'ברירת מחדל',
    humorous: 'שנון וקליל',
    professional: 'מקצועי ופורמלי',
  },
  hi: {
    title: 'उत्तर की शैली',
    default: 'डिफ़ॉल्ट',
    humorous: 'चतुर और मज़ेदार',
    professional: 'पेशेवर और औपचारिक',
  },
  'zh-TW': {
    title: '回覆風格',
    default: '預設',
    humorous: '幽默風趣',
    professional: '專業嚴謹',
  },
  vi: {
    title: 'Kiểu phản hồi',
    default: 'Mặc định',
    humorous: 'Hài hước và vui nhộn',
    professional: 'Chuyên nghiệp và trang trọng',
  },
  tr: {
    title: 'Yanıt stili',
    default: 'Varsayılan',
    humorous: 'Esprili ve eğlenceli',
    professional: 'Profesyonel ve resmî',
  },
  hu: {
    title: 'Válaszstílus',
    default: 'Alapértelmezett',
    humorous: 'Szellemes és játékos',
    professional: 'Szakmai és hivatalos',
  },
}
