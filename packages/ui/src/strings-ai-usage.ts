import type { Lang } from '@genoffice/i18n'

/** Tooltips for the token-usage chips under assistant replies and on the composer
 * (all editors and the kb-ask panel share them; the chips themselves are numeric). */
export interface AiUsageLabels {
  /** per-reply chip tooltip */
  runTitle: string
  /** session-total chip tooltip */
  sessionTitle: string
  /** tooltip suffix: share of the input served from the prompt cache ({pct}) */
  cacheHit: string
  /** ScreenTip line under a reply: what the request used ({in} / {out} token counts) */
  requestTip: string
  /** ScreenTip second line: the conversation's running total ({in} / {out}) */
  conversationTip: string
}

export const AI_USAGE_LABELS: Record<Lang, AiUsageLabels> = {
  zh: {
    runTitle: '本回复 token 用量',
    sessionTitle: '本次会话累计用量',
    cacheHit: '缓存命中 {pct}%',
    requestTip: '本次请求：输入 {in} · 输出 {out} token',
    conversationTip: '本会话累计：输入 {in} · 输出 {out} token',
  },
  en: {
    runTitle: 'Token usage for this reply',
    sessionTitle: 'Session token usage',
    cacheHit: '{pct}% from cache',
    requestTip: 'This request: {in} input · {out} output tokens',
    conversationTip: 'This conversation so far: {in} input · {out} output tokens',
  },
  ja: {
    runTitle: 'この回答のトークン使用量',
    sessionTitle: 'このセッションの累計',
    cacheHit: 'キャッシュ利用 {pct}%',
    requestTip: 'このリクエスト：入力 {in}・出力 {out} トークン',
    conversationTip: 'この会話の累計：入力 {in}・出力 {out} トークン',
  },
  ko: {
    runTitle: '이 답변의 토큰 사용량',
    sessionTitle: '세션 누적 사용량',
    cacheHit: '캐시 적중 {pct}%',
    requestTip: '이번 요청: 입력 {in} · 출력 {out} 토큰',
    conversationTip: '이 대화 누적: 입력 {in} · 출력 {out} 토큰',
  },
  fr: {
    runTitle: 'Tokens utilisés pour cette réponse',
    sessionTitle: 'Total de tokens de la session',
    cacheHit: '{pct} % depuis le cache',
    requestTip: 'Cette demande : {in} en entrée · {out} en sortie (tokens)',
    conversationTip: 'Conversation jusqu’ici : {in} en entrée · {out} en sortie (tokens)',
  },
  de: {
    runTitle: 'Token-Verbrauch dieser Antwort',
    sessionTitle: 'Token-Verbrauch der Sitzung',
    cacheHit: '{pct} % aus dem Cache',
    requestTip: 'Diese Anfrage: {in} Eingabe · {out} Ausgabe (Tokens)',
    conversationTip: 'Unterhaltung bisher: {in} Eingabe · {out} Ausgabe (Tokens)',
  },
  es: {
    runTitle: 'Uso de tokens de esta respuesta',
    sessionTitle: 'Uso de tokens de la sesión',
    cacheHit: '{pct} % desde caché',
    requestTip: 'Esta solicitud: {in} de entrada · {out} de salida (tokens)',
    conversationTip: 'Conversación hasta ahora: {in} de entrada · {out} de salida (tokens)',
  },
  th: {
    runTitle: 'การใช้โทเค็นของคำตอบนี้',
    sessionTitle: 'โทเค็นรวมของเซสชันนี้',
    cacheHit: 'จากแคช {pct}%',
    requestTip: 'คำขอนี้: อินพุต {in} · เอาต์พุต {out} โทเค็น',
    conversationTip: 'รวมทั้งการสนทนา: อินพุต {in} · เอาต์พุต {out} โทเค็น',
  },
  id: {
    runTitle: 'Penggunaan token balasan ini',
    sessionTitle: 'Penggunaan token sesi ini',
    cacheHit: '{pct}% dari cache',
    requestTip: 'Permintaan ini: {in} masukan · {out} keluaran (token)',
    conversationTip: 'Percakapan sejauh ini: {in} masukan · {out} keluaran (token)',
  },
  ru: {
    runTitle: 'Токены, использованные в этом ответе',
    sessionTitle: 'Токены за всю сессию',
    cacheHit: '{pct}% из кэша',
    requestTip: 'Этот запрос: ввод {in} · вывод {out} (токены)',
    conversationTip: 'Всего за разговор: ввод {in} · вывод {out} (токены)',
  },
  ar: {
    runTitle: 'استخدام الرموز لهذه الإجابة',
    sessionTitle: 'إجمالي الرموز لهذه الجلسة',
    cacheHit: '{pct}% من ذاكرة التخزين المؤقت',
    requestTip: 'هذا الطلب: الإدخال {in} · الإخراج {out} (رموز)',
    conversationTip: 'إجمالي المحادثة حتى الآن: الإدخال {in} · الإخراج {out} (رموز)',
  },
  pt: {
    runTitle: 'Uso de tokens desta resposta',
    sessionTitle: 'Uso de tokens da sessão',
    cacheHit: '{pct}% do cache',
    requestTip: 'Este pedido: {in} de entrada · {out} de saída (tokens)',
    conversationTip: 'Conversa até agora: {in} de entrada · {out} de saída (tokens)',
  },
  it: {
    runTitle: 'Token usati per questa risposta',
    sessionTitle: 'Token usati nella sessione',
    cacheHit: '{pct}% dalla cache',
    requestTip: 'Questa richiesta: {in} in ingresso · {out} in uscita (token)',
    conversationTip: 'Conversazione finora: {in} in ingresso · {out} in uscita (token)',
  },
  pl: {
    runTitle: 'Tokeny użyte w tej odpowiedzi',
    sessionTitle: 'Tokeny użyte w tej sesji',
    cacheHit: '{pct}% z pamięci podręcznej',
    requestTip: 'To żądanie: wejście {in} · wyjście {out} (tokeny)',
    conversationTip: 'Rozmowa do tej pory: wejście {in} · wyjście {out} (tokeny)',
  },
  cs: {
    runTitle: 'Tokeny použité v této odpovědi',
    sessionTitle: 'Tokeny použité v této relaci',
    cacheHit: '{pct} % z mezipaměti',
    requestTip: 'Tento požadavek: vstup {in} · výstup {out} (tokeny)',
    conversationTip: 'Konverzace dosud: vstup {in} · výstup {out} (tokeny)',
  },
  nl: {
    runTitle: 'Tokengebruik van dit antwoord',
    sessionTitle: 'Tokengebruik van deze sessie',
    cacheHit: '{pct}% uit cache',
    requestTip: 'Dit verzoek: {in} invoer · {out} uitvoer (tokens)',
    conversationTip: 'Gesprek tot nu toe: {in} invoer · {out} uitvoer (tokens)',
  },
  ms: {
    runTitle: 'Penggunaan token balasan ini',
    sessionTitle: 'Penggunaan token sesi ini',
    cacheHit: '{pct}% daripada cache',
    requestTip: 'Permintaan ini: {in} input · {out} output (token)',
    conversationTip: 'Perbualan setakat ini: {in} input · {out} output (token)',
  },
  he: {
    runTitle: 'צריכת אסימונים לתשובה זו',
    sessionTitle: 'צריכת אסימונים להפעלה זו',
    cacheHit: '{pct}% מהמטמון',
    requestTip: 'הבקשה הזו: קלט {in} · פלט {out} (אסימונים)',
    conversationTip: 'השיחה עד כה: קלט {in} · פלט {out} (אסימונים)',
  },
  hi: {
    runTitle: 'इस उत्तर का टोकन उपयोग',
    sessionTitle: 'इस सत्र का कुल टोकन उपयोग',
    cacheHit: 'कैश से {pct}%',
    requestTip: 'यह अनुरोध: इनपुट {in} · आउटपुट {out} टोकन',
    conversationTip: 'अब तक की बातचीत: इनपुट {in} · आउटपुट {out} टोकन',
  },
  vi: {
    runTitle: 'Token dùng cho câu trả lời này',
    sessionTitle: 'Token dùng trong phiên này',
    cacheHit: '{pct}% từ bộ nhớ đệm',
    requestTip: 'Yêu cầu này: đầu vào {in} · đầu ra {out} (token)',
    conversationTip: 'Cuộc trò chuyện đến giờ: đầu vào {in} · đầu ra {out} (token)',
  },
  tr: {
    runTitle: 'Bu yanıtın token kullanımı',
    sessionTitle: 'Bu oturumun token kullanımı',
    cacheHit: '%{pct} önbellekten',
    requestTip: 'Bu istek: {in} girdi · {out} çıktı (token)',
    conversationTip: 'Sohbet şimdiye kadar: {in} girdi · {out} çıktı (token)',
  },
  hu: {
    runTitle: 'A válasz tokenfelhasználása',
    sessionTitle: 'A munkamenet tokenfelhasználása',
    cacheHit: '{pct}% a gyorsítótárból',
    requestTip: 'Ez a kérés: {in} bemenet · {out} kimenet (token)',
    conversationTip: 'A beszélgetés eddig: {in} bemenet · {out} kimenet (token)',
  },
  'zh-TW': {
    runTitle: '本回覆 token 用量',
    sessionTitle: '本次工作階段累計用量',
    cacheHit: '快取命中 {pct}%',
    requestTip: '本次請求：輸入 {in} · 輸出 {out} token',
    conversationTip: '本對話累計：輸入 {in} · 輸出 {out} token',
  },
}
