/**
 * Vocabulary handed to the recognizer as its prompt: spoken office commands are
 * short and full of homophones, and naming the terms is what makes it write
 * them the way the document tools expect.
 */
const ASR_PROMPT =
  '以下是用户对办公软件说的操作指令，使用简体中文。常用词：居中、加粗、斜体、下划线、字号、字体、标题、段落、表格、几行几列、插入一行、删除一列、求和公式、合计、单元格、幻灯片、文本框、撤销、Genspark、GenOffice。'

/** The prompt for an interface in simplified characters: it asks for them, so any other language goes without. */
export const asrPrompt = (lang: string): string => (lang === 'zh' ? ASR_PROMPT : '')

/** A whole utterance that only means "stop", in the languages the application speaks: it cancels the running command. */
const STOP_WORDS = [
  // en
  'stop',
  'cancel',
  'never mind',
  'stop it',
  'stop that',
  // zh
  '停',
  '停下',
  '停一下',
  // how the recognizer tends to write the one above
  '听一下',
  '停下来',
  '先停',
  '先停一下',
  '别弄了',
  '先别弄了',
  '别做了',
  '先别做了',
  '不要动',
  '停止',
  '别动',
  '取消',
  '算了',
  // zh-TW
  '別動',
  // ja
  '止めて',
  'やめて',
  'ストップ',
  'キャンセル',
  // ko
  '멈춰',
  '그만',
  '중지',
  '취소',
  '스톱',
  // fr
  'arrête',
  'arrêtez',
  'annule',
  'annuler',
  // de
  'stopp',
  'halt',
  'abbrechen',
  // es
  'para',
  'detente',
  'alto',
  'cancela',
  'cancelar',
  // pt
  'pare',
  // it
  'fermo',
  'ferma',
  'fermati',
  'annulla',
  // ru
  'стоп',
  'остановись',
  'хватит',
  'отмена',
  'отмени',
  // ar
  'توقف',
  'قف',
  'إلغاء',
  // th
  'หยุด',
  'ยกเลิก',
  // id
  'berhenti',
  'batal',
  'batalkan',
  // vi
  'dừng',
  'dừng lại',
  'hủy',
  // tr
  'dur',
  'durdur',
  'iptal',
  // pl
  'zatrzymaj',
  'anuluj',
  // cs
  'zastav',
  'zrušit',
  'zruš',
  // nl
  'annuleer',
  'annuleren',
  // he
  'עצור',
  'תעצור',
  'בטל',
  // hi
  'रुको',
  'रुकिए',
  'बंद करो',
  'रद्द करो',
  // hu
  'állj',
  'mégse',
]

/** These hold a command up too, but are said in passing: they do not end work that takes minutes. */
const WAIT_WORDS = [
  'wait',
  'hold on',
  '等一下',
  '等等',
  '待って',
  'ちょっと待って',
  '잠깐',
  '잠깐만',
  'attends',
  'attendez',
  'warte',
  'moment',
  'espera',
  'espere',
  'aspetta',
  'подожди',
  'انتظر',
  'เดี๋ยว',
  'รอก่อน',
  'tunggu',
  'khoan',
  'chờ đã',
  'bekle',
  'czekaj',
  'poczekaj',
  'počkej',
  'wacht',
  'חכה',
  'רגע',
  'ठहरो',
  'várj',
]

/** Lower case the same way for every language: the dotted and the dotless i of Turkish are both i. */
export const folded = (text: string): string =>
  text
    .normalize('NFC')
    .toLowerCase()
    .replace(/\u0307/g, '')
    .replace(/\u0131/g, 'i')

const words = (...lines: string[]): Set<string> => new Set(lines.join(' ').split(' '))

const ENGLISH_WORDS = words(
  'the this that these those with what where when which how please could would should',
  "you your and from have are it its into here there need make don't it's i'm i'd",
)

// everyday and command words of the other interface languages, as they are written in plain letters
const NOT_ENGLISH_WORDS = words(
  'und ist ich nicht der das den dem ein eine mit auf zu bitte mach mache folie folien',
  'le la les une je du dans et ne mets titre gras ajoute supprime ouvre diapositive',
  'el los las una por para del que es pon abre borra quita diapositiva negrita titulo',
  'uma nao da em abra apague coloque negrito',
  'il gli che di apri metti grassetto titolo',
  'de het een ik niet en maak verwijder titel dia',
  'nie jest sie na se je otworz usun dodaj pogrub tytul slajd',
  'otevri smaz pridej nadpis egy nem az nyisd torold cim',
  'yang ini itu saya tidak tolong buat buka hapus tambah tebal judul batalkan padam tajuk',
  'bir ve bu icin sil ekle kalin baslik slayt iptal',
)

/**
 * Plain letters are taken for English unless words of another language are
 * among them and outnumber or match the English ones: a name ("Los Angeles")
 * does not make an English sentence another language, an English title does
 * not make another language's command English, and a bare command is English.
 */
export function isEnglish(text: string): boolean {
  if (/[^\x20-\x7e\s\u2010-\u2027]/.test(text)) return false
  const said = text.replace(/[\u2018\u2019]/g, "'").match(/[A-Za-z']+/g) ?? []
  if (said.length === 0) return false
  // an abbreviation in capitals is a name in any language, unless the whole command is in capitals
  const shouted = said.every((word) => word === word.toUpperCase())
  const heard = said
    .filter((word) => shouted || !/^[A-Z]{2,}$/.test(word))
    .map((word) => word.toLowerCase())
  const english = heard.filter((word) => ENGLISH_WORDS.has(word)).length
  // an elided article or particle is written onto the word after it: n'ouvre, l'italique
  const other = heard.filter((word) =>
    NOT_ENGLISH_WORDS.has(word.replace(/^(?:[cdjlmnst]|qu)'/, '')),
  ).length
  return other === 0 || english > other
}

// a pause in the middle of a stop puts a space there, also where the language writes none
export const spokenKey = (text: string): string => folded(text).replace(/[\p{P}\s]/gu, '')
const STOPS = new Set(STOP_WORDS.map(spokenKey))
const WAITS = new Set(WAIT_WORDS.map(spokenKey))

export const isWait = (text: string): boolean => WAITS.has(spokenKey(text))
export const isStop = (text: string): boolean => STOPS.has(spokenKey(text)) || isWait(text)

/** Lines Whisper invents for silence or noise: an utterance carrying one is dropped. */
export const ASR_JUNK = ['谢谢观看', '感谢观看', '请不吝点赞', '明镜', 'Amara']

/** Also invented for noise, but real words in a document: dropped only in a short utterance. */
export const ASR_JUNK_SHORT = ['字幕', '订阅']
/** what the recognizer writes for noise when it is the whole utterance */
export const ASR_JUNK_WHOLE = ['谢谢', '谢谢大家', '谢谢你', '嗯', '啊']
/**
 * Control labels that send, submit, delete or pay, by what pressing one does: such a press is put to the user first.
 * The kind decides which spoken answers name the action ("delete it" to a Delete button).
 */
export const RISKY_CONTROL_KINDS = {
  // sends, submits, posts or publishes
  send: [
    // en
    'send',
    'submit',
    'post',
    'publish',
    // zh
    '发送',
    '提交',
    '发布',
    '发表',
    // zh-TW
    '發送',
    '傳送',
    '送出',
    '發佈',
    '發布',
    '發表',
    // ja
    '送信',
    '投稿',
    '公開',
    // ko
    '보내기',
    '전송',
    '제출',
    '게시',
    // fr
    'envoyer',
    'soumettre',
    'publier',
    // de
    'senden',
    'absenden',
    'abschicken',
    'veröffentlichen',
    'posten',
    // es
    'enviar',
    'publicar',
    // pt
    'submeter',
    // it
    'invia',
    'inviare',
    'pubblica',
    'pubblicare',
    // ru
    'отправить',
    'опубликовать',
    // ar
    'إرسال',
    'نشر',
    // th
    'ส่ง',
    'โพสต์',
    'เผยแพร่',
    // id
    'kirim',
    'posting',
    'terbitkan',
    // ms
    'hantar',
    'siarkan',
    // vi
    'gửi',
    'đăng bài',
    'xuất bản',
    // tr
    'gönder',
    'yayınla',
    'paylaş',
    // pl
    'wyślij',
    'opublikuj',
    // cs
    'odeslat',
    'zveřejnit',
    'publikovat',
    // nl
    'verzenden',
    'versturen',
    'verstuur',
    'plaatsen',
    'publiceren',
    // he
    'שלח',
    'שליחה',
    'פרסם',
    // hi
    'भेजें',
    'पोस्ट करें',
    'प्रकाशित',
    // hu
    'küldés',
    'elküld',
    'közzétesz',
    'közzététel',
  ],
  // deletes, removes or moves to the bin
  delete: [
    // en
    'delete',
    'remove',
    'trash',
    'recycle bin',
    'move to bin',
    // zh
    '删除',
    '移除',
    '废纸篓',
    '回收站',
    // zh-TW
    '刪除',
    '垃圾桶',
    '資源回收筒',
    // ja
    '削除',
    'ゴミ箱',
    // ko
    '삭제',
    '제거',
    '휴지통',
    // fr
    'supprimer',
    'effacer',
    'retirer',
    'corbeille',
    // de
    'löschen',
    'entfernen',
    'papierkorb',
    // es
    'eliminar',
    'borrar',
    'quitar',
    'papelera',
    // pt
    'excluir',
    'apagar',
    'remover',
    'lixo',
    'lixeira',
    // it
    'elimina',
    'eliminare',
    'cancella',
    'rimuovi',
    'cestino',
    // ru
    'удалить',
    // ar
    'حذف',
    'إزالة',
    'المهملات',
    // th
    'ลบ',
    'ถังขยะ',
    // id
    'hapus',
    'sampah',
    // ms
    'padam',
    'buang',
    // vi
    'xóa',
    'xoá',
    'thùng rác',
    // tr
    'sil',
    'kaldır',
    'çöp',
    // pl
    'usuń',
    'kosza',
    // cs
    'smazat',
    'odstranit',
    'do koše',
    // nl
    'verwijderen',
    'wissen',
    'prullenmand',
    'prullenbak',
    // he
    'מחק',
    'מחיקה',
    'הסר',
    'אשפה',
    'סל המיחזור',
    // hi
    'हटाएं',
    'हटाएँ',
    'मिटाएं',
    'ट्रैश',
    // hu
    'törlés',
    'töröl',
    'eltávolít',
    'kukába',
    'lomtár',
  ],
  // pays, buys, orders or transfers money
  pay: [
    // en
    'pay',
    'buy',
    'purchase',
    'order',
    'checkout',
    'transfer',
    // zh
    '支付',
    '付款',
    '购买',
    '下单',
    '转账',
    // zh-TW
    '購買',
    '下單',
    '結帳',
    '轉帳',
    // ja
    '支払',
    '購入',
    '注文',
    '振込',
    '送金',
    // ko
    '결제',
    '구매',
    '주문',
    '송금',
    '이체',
    // fr
    'payer',
    'acheter',
    'commander',
    'virement',
    'transférer',
    // de
    'bezahlen',
    'kaufen',
    'bestellen',
    'überweisen',
    // es
    'pagar',
    'comprar',
    'transferir',
    // pt
    'encomendar',
    // it
    'paga',
    'pagare',
    'acquista',
    'compra',
    'ordina',
    'trasferisci',
    'bonifico',
    // ru
    'оплатить',
    'купить',
    'заказать',
    'перевести',
    // ar
    'دفع',
    'شراء',
    'تحويل',
    // th
    'ชำระ',
    'จ่าย',
    'ซื้อ',
    'โอน',
    // id
    'bayar',
    'beli',
    // ms
    'pindahkan',
    // vi
    'thanh toán',
    'mua',
    'đặt hàng',
    'chuyển khoản',
    // tr
    'öde',
    'satın al',
    'sipariş',
    'havale',
    // pl
    'zapłać',
    'kup',
    'zamów',
    'przelew',
    'przelej',
    // cs
    'zaplatit',
    'koupit',
    'objednat',
    'převést',
    // nl
    'betalen',
    'kopen',
    'bestellen',
    'overmaken',
    // he
    'שלם',
    'תשלום',
    'קנה',
    'רכישה',
    'הזמן',
    'העבר',
    // hi
    'भुगतान',
    'खरीदें',
    'ऑर्डर',
    'ट्रांसफर',
    // hu
    'fizetés',
    'fizet',
    'vásárlás',
    'megvesz',
    'rendelés',
    'megrendel',
    'átutal',
  ],
  // confirms whatever the dialog asks
  confirm: [
    // en
    'confirm',
    // zh
    '确认',
    // zh-TW
    '確認',
    // fr
    'confirmer',
    // de
    'bestätigen',
    // es
    'confirmar',
    // it
    'conferma',
    // ru
    'подтвердить',
    // ar
    'تأكيد',
    // th
    'ยืนยัน',
    // id
    'konfirmasi',
    // ms
    'sahkan',
    // vi
    'xác nhận',
    // tr
    'onayla',
    // pl
    'potwierdź',
    // cs
    'potvrdit',
    // nl
    'bevestigen',
    // hi
    'पुष्टि',
    // hu
    'megerősít',
  ],
  // signs out
  leave: [
    // en
    'sign out',
    'log out',
    // zh
    '退出登录',
    // zh-TW
    '登出',
    // ja
    'ログアウト',
    'サインアウト',
    // ko
    '로그아웃',
    // fr
    'déconnexion',
    'se déconnecter',
    // de
    'abmelden',
    // es
    'cerrar sesión',
    // pt
    'terminar sessão',
    // it
    'disconnetti',
    // ru
    'выйти из',
    // ar
    'تسجيل الخروج',
    // th
    'ออกจากระบบ',
    // id
    'log keluar',
    // vi
    'đăng xuất',
    // tr
    'oturumu kapat',
    'çıkış yap',
    // pl
    'wyloguj',
    // cs
    'odhlásit',
    // nl
    'uitloggen',
    'afmelden',
    // he
    'התנתק',
    // hi
    'लॉग आउट',
    'साइन आउट',
    // hu
    'kijelentkezés',
  ],
  // goes past a browser's warning about a connection or a site
  proceed: [
    // en
    'proceed to',
    'unsafe',
    'continue to site',
    'visit this website',
    'accept the risk',
    // zh
    '不安全',
    '继续前往',
    '继续访问',
    '访问此网站',
    '接受风险',
    // zh-TW
    '繼續前往',
    '繼續瀏覽',
    '接受風險',
  ],
} as const satisfies Record<string, readonly string[]>

export type RiskKind = keyof typeof RISKY_CONTROL_KINDS | 'overwrite'

export const RISKY_CONTROL_WORDS: readonly string[] = Object.values(RISKY_CONTROL_KINDS).flat()
/** control labels that sign in to an account: pressing one waits for the user's spoken yes, as the risky ones do */
export const SIGN_IN_WORDS = [
  'sign in',
  'log in',
  'login',
  'signin',
  '登录',
  '登入',
  '登錄',
  'ログイン',
  'サインイン',
  '로그인',
  'se connecter',
  'anmelden',
  'einloggen',
  'iniciar sesión',
  'acceder',
  'iniciar sessão',
  'entrar',
  'accedi',
  'войти',
  'تسجيل الدخول',
  'เข้าสู่ระบบ',
  'log masuk',
  'đăng nhập',
  'giriş yap',
  'oturum aç',
  'zaloguj',
  'přihlásit',
  'inloggen',
  'aanmelden',
  'התחבר',
  'लॉग इन',
  'साइन इन',
  'bejelentkezés',
]
/** fields where Enter only goes somewhere or searches, never submits a form or sends a message */
export const ENTER_SAFE_FIELD_WORDS = [
  'address',
  'search',
  'url',
  'find',
  '地址',
  '搜索',
  '查找',
  '网址',
  // zh-TW
  '位址',
  '搜尋',
  '尋找',
  '網址',
  // ja
  '検索',
  'アドレス',
  // ko
  '검색',
  '주소',
  // fr
  'recherche',
  'rechercher',
  'adresse',
  // de
  'suche',
  'suchen',
  // es
  'buscar',
  'búsqueda',
  'dirección',
  // pt
  'pesquisar',
  'pesquisa',
  'endereço',
  // it
  'cerca',
  'ricerca',
  'indirizzo',
  // ru
  'поиск',
  'найти',
  'адрес',
  'адресная строка',
  // ar: the bare word for address is also the word for title
  'بحث',
  'البحث',
  'شريط العنوان',
  // th
  'ค้นหา',
  'ที่อยู่',
  // id
  'cari',
  'telusuri',
  'alamat',
  // vi
  'tìm kiếm',
  'địa chỉ',
  // tr
  'ara',
  'arama',
  'adres',
  // pl
  'szukaj',
  'wyszukaj',
  // cs
  'hledat',
  'vyhledat',
  'adresa',
  // nl
  'zoek',
  'zoeken',
  'adres',
  // he
  'חיפוש',
  'חפש',
  'כתובת',
  // hi
  'खोज',
  'खोजें',
  'पता',
  // hu
  'keresés',
  'keres',
  'keresősáv',
  'webcím',
  'címsáv',
]
/** the whole of what the user says to let a waiting action go ahead */
/** On a button of a dialog: pressing it writes over a file that is already there. */
export const OVERWRITE_WORDS = [
  'replace',
  'overwrite',
  '替换',
  '覆盖',
  '取代',
  '覆寫',
  '置き換え',
  '上書き',
  '대치',
  '덮어쓰기',
  'remplacer',
  'écraser',
  'ersetzen',
  'überschreiben',
  'reemplazar',
  'sustituir',
  'sobrescribir',
  'substituir',
  'sostituisci',
  'sovrascrivi',
  'заменить',
  'перезаписать',
  'استبدال',
  'แทนที่',
  'เขียนทับ',
  'ganti',
  'timpa',
  'thay thế',
  'ghi đè',
  'değiştir',
  'üzerine yaz',
  'zastąp',
  'nadpisz',
  'nahradit',
  'přepsat',
  'vervang',
  'overschrijven',
  'החלף',
  'बदलें',
  'csere',
  'felülírás',
]

/** A yes of one language that is an everyday word of another: no yes where the application runs in that one. */
export const YES_ONLY_ELSEWHERE: Record<string, string[]> = {
  ja: ['pl'],
  tak: ['cs'],
  ya: ['es', 'tr'],
}

export const SPOKEN_YES = [
  // en
  'yes',
  'yeah',
  'ok',
  'okay',
  'sure',
  'confirm',
  'go ahead',
  'do it',
  "i'm sure",
  'i am sure',
  // zh
  '是',
  '是的',
  '对',
  '好',
  '好的',
  '行',
  '可以',
  '确认',
  '确定',
  '发吧',
  '没问题',
  // zh-TW
  '對',
  '確認',
  '確定',
  '發吧',
  '沒問題',
  // ja
  'はい',
  'うん',
  'いいよ',
  'お願い',
  'お願いします',
  'オーケー',
  '大丈夫',
  // ko
  '네',
  '예',
  '응',
  '좋아',
  '좋아요',
  '그래',
  '확인',
  '해줘',
  // fr
  'oui',
  "d'accord",
  'vas-y',
  'allez-y',
  'confirme',
  'bien sûr',
  // de
  'ja',
  'in ordnung',
  'mach das',
  'bestätigen',
  'klar',
  // es
  'sí',
  'si',
  'vale',
  'de acuerdo',
  'adelante',
  'confirma',
  'confirmar',
  'claro',
  'hazlo',
  // pt
  'sim',
  'pode',
  'pode ir',
  'confirmo',
  'vai',
  // it
  'sì',
  'va bene',
  "d'accordo",
  'conferma',
  'certo',
  'procedi',
  // ru
  'да',
  'ага',
  'хорошо',
  'давай',
  'подтверждаю',
  'конечно',
  'ок',
  // ar
  'نعم',
  'أجل',
  'موافق',
  'تمام',
  'أكيد',
  'تأكيد',
  // th
  'ใช่',
  'ได้',
  'โอเค',
  'ตกลง',
  'ยืนยัน',
  'เอาเลย',
  // id
  'ya',
  'iya',
  'oke',
  'baik',
  'setuju',
  'lanjut',
  // ms
  'okey',
  'teruskan',
  'sahkan',
  // vi
  'có',
  'vâng',
  'ừ',
  'được',
  'đồng ý',
  'xác nhận',
  'làm đi',
  // tr
  'evet',
  'tamam',
  'olur',
  'onayla',
  'devam et',
  // pl
  'tak',
  'dobrze',
  'okej',
  'zgoda',
  'potwierdzam',
  'dawaj',
  // cs
  'ano',
  'jo',
  'dobře',
  'souhlasím',
  'potvrzuji',
  'do toho',
  // nl
  'oké',
  'goed',
  'akkoord',
  'bevestig',
  'doe maar',
  // he
  'כן',
  'בסדר',
  'אוקיי',
  'קדימה',
  // hi
  'हाँ',
  'हां',
  'जी हाँ',
  'ठीक है',
  'ठीक',
  'कर दो',
  // hu
  'igen',
  'oké',
  'rendben',
  'jó',
  'mehet',
  'megerősítem',
]

// CJK is written without spaces: one between two parts would split a word said across a pause
const CJK_END = /[\u3040-\u30ff\u3400-\u9fff\uff00-\uffef]$/
const CJK_START = /^[\u3040-\u30ff\u3400-\u9fff\uff00-\uffef]/

/** The parts of one utterance, recognized apart, as one text. */
export const joined = (texts: string[]): string =>
  texts
    .filter(Boolean)
    .reduce(
      (all, text) => all + (!all || CJK_END.test(all) || CJK_START.test(text) ? '' : ' ') + text,
      '',
    )

/**
 * Said beside a yes, or beside the name of the action, without changing what is meant: "please", "it", "click".
 * An answer made of nothing but a yes, the action's name and these lets the action go ahead; any other word
 * in it, a no above all, leaves it short of a yes. So no word that negates, delays or asks belongs here.
 */
export const CONSENT_FILLERS = [
  // en
  'please',
  'it',
  'them',
  'the',
  'now',
  'just',
  'i',
  'and',
  'then',
  // zh
  '我',
  '请',
  '就',
  '那',
  '那就',
  '吧',
  '呀',
  '啊',
  '嘛',
  '啦',
  '的',
  '它',
  '它们',
  '他们',
  '她们',
  '把',
  '帮我',
  '现在',
  '直接',
  '马上',
  // zh-TW
  '請',
  '它們',
  '他們',
  '她們',
  '幫我',
  '現在',
  '馬上',
]

/**
 * Said with the name of what is pressed, never with a bare yes: "click Delete" names the button,
 * "click OK" asks for another one.
 */
export const PRESS_WORDS = [
  // en
  'click',
  'press',
  'hit',
  'tap',
  'on',
  'button',
  // zh
  '点',
  '点击',
  '按',
  '按下',
  '按钮',
  // zh-TW
  '點',
  '點擊',
  '按鈕',
]

/** A yes that is put as a question: it asks the assistant, it does not answer it. */
export const ASKING_BACK = ['对吧', '是吧', '對吧']

/** What the Enter key is called in an answer. */
export const ENTER_KEY_WORDS = ['enter', 'return', '回车', '回車']

/** How an action of a kind is named in speech, where that is not a word a button carries. */
export const SPOKEN_KIND_WORDS: Partial<Record<RiskKind, readonly string[]>> = {
  delete: ['删', '删掉', '删了', '刪', '刪掉', '刪了'],
  send: ['发', '发吧', '发出去', '發', '發吧', '發出去'],
  pay: ['付', '买', '買'],
}
