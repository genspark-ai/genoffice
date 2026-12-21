/**
 * Vocabulary handed to the recognizer as its prompt: spoken office commands are
 * short and full of homophones, and naming the terms is what makes it write
 * them the way the document tools expect.
 */
export const ASR_PROMPT =
  '以下是用户对办公软件说的操作指令，使用简体中文。常用词：居中、加粗、斜体、下划线、字号、字体、标题、段落、表格、几行几列、插入一行、删除一列、求和公式、合计、单元格、幻灯片、文本框、撤销、Genspark、GenOffice。'

/** A whole utterance that only means "stop", in the languages the application speaks: it cancels the running command. */
const STOP_WORDS = [
  // en
  'stop',
  'cancel',
  'wait',
  'hold on',
  'never mind',
  // zh
  '停',
  '停下',
  '停止',
  '别动',
  '取消',
  '等一下',
  '等等',
  '算了',
  // zh-TW
  '別動',
  // ja
  '止めて',
  'やめて',
  'ストップ',
  'キャンセル',
  '待って',
  'ちょっと待って',
  // ko
  '멈춰',
  '그만',
  '중지',
  '취소',
  '잠깐',
  '잠깐만',
  '스톱',
  // fr
  'arrête',
  'arrêtez',
  'annule',
  'annuler',
  'attends',
  'attendez',
  // de
  'stopp',
  'halt',
  'abbrechen',
  'warte',
  'moment',
  // es
  'para',
  'detente',
  'alto',
  'cancela',
  'cancelar',
  'espera',
  // pt
  'pare',
  'espere',
  // it
  'fermo',
  'ferma',
  'fermati',
  'annulla',
  'aspetta',
  // ru
  'стоп',
  'остановись',
  'хватит',
  'отмена',
  'отмени',
  'подожди',
  // ar
  'توقف',
  'قف',
  'إلغاء',
  'انتظر',
  // th
  'หยุด',
  'ยกเลิก',
  'เดี๋ยว',
  'รอก่อน',
  // id
  'berhenti',
  'batal',
  'batalkan',
  'tunggu',
  // vi
  'dừng',
  'dừng lại',
  'hủy',
  'khoan',
  'chờ đã',
  // tr
  'dur',
  'durdur',
  'iptal',
  'bekle',
  // pl
  'zatrzymaj',
  'anuluj',
  'czekaj',
  'poczekaj',
  // cs
  'zastav',
  'zrušit',
  'zruš',
  'počkej',
  // nl
  'annuleer',
  'annuleren',
  'wacht',
  // he
  'עצור',
  'תעצור',
  'בטל',
  'חכה',
  'רגע',
  // hi
  'रुको',
  'रुकिए',
  'बंद करो',
  'रद्द करो',
  'ठहरो',
  // hu
  'állj',
  'mégse',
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
const stopKey = (text: string): string => folded(text).replace(/[\p{P}\s]/gu, '')
const STOPS = new Set(STOP_WORDS.map(stopKey))

export const isStop = (text: string): boolean => STOPS.has(stopKey(text))

/** Lines Whisper invents for silence or noise: an utterance carrying one is dropped. */
export const ASR_JUNK = ['谢谢观看', '感谢观看', '请不吝点赞', '明镜', 'Amara']

/** Also invented for noise, but real words in a document: dropped only in a short utterance. */
export const ASR_JUNK_SHORT = ['字幕', '订阅']
/** what the recognizer writes for noise when it is the whole utterance */
export const ASR_JUNK_WHOLE = ['谢谢', '谢谢大家', '谢谢你', '嗯', '啊']
/** control labels that send, submit, delete or pay: pressing one waits for the user's spoken yes */
export const RISKY_CONTROL_WORDS = [
  'send',
  'submit',
  'post',
  'publish',
  'delete',
  'remove',
  'pay',
  'buy',
  'purchase',
  'order',
  'checkout',
  'transfer',
  'confirm',
  'sign out',
  'log out',
  // going past a browser's warning about a connection or a site
  'proceed to',
  'unsafe',
  'continue to site',
  'visit this website',
  'accept the risk',
  '发送',
  '提交',
  '发布',
  '发表',
  '删除',
  '移除',
  '支付',
  '付款',
  '购买',
  '下单',
  '转账',
  '确认',
  '退出登录',
  '不安全',
  '继续前往',
  '继续访问',
  '访问此网站',
  '接受风险',
  // zh-TW
  '發送',
  '傳送',
  '送出',
  '發佈',
  '發布',
  '發表',
  '刪除',
  '購買',
  '下單',
  '結帳',
  '轉帳',
  '確認',
  '登出',
  '繼續前往',
  '繼續瀏覽',
  '接受風險',
  // ja
  '送信',
  '投稿',
  '公開',
  '削除',
  '支払',
  '購入',
  '注文',
  '振込',
  '送金',
  '確認',
  'ログアウト',
  'サインアウト',
  // ko
  '보내기',
  '전송',
  '제출',
  '게시',
  '삭제',
  '제거',
  '결제',
  '구매',
  '주문',
  '송금',
  '이체',
  '로그아웃',
  // fr
  'envoyer',
  'soumettre',
  'publier',
  'supprimer',
  'effacer',
  'retirer',
  'payer',
  'acheter',
  'commander',
  'virement',
  'transférer',
  'confirmer',
  'déconnexion',
  'se déconnecter',
  // de
  'senden',
  'absenden',
  'abschicken',
  'veröffentlichen',
  'posten',
  'löschen',
  'entfernen',
  'bezahlen',
  'kaufen',
  'bestellen',
  'überweisen',
  'bestätigen',
  'abmelden',
  // es
  'enviar',
  'publicar',
  'eliminar',
  'borrar',
  'quitar',
  'pagar',
  'comprar',
  'transferir',
  'confirmar',
  'cerrar sesión',
  // pt
  'submeter',
  'excluir',
  'apagar',
  'remover',
  'encomendar',
  'terminar sessão',
  // it
  'invia',
  'inviare',
  'pubblica',
  'pubblicare',
  'elimina',
  'eliminare',
  'cancella',
  'rimuovi',
  'paga',
  'pagare',
  'acquista',
  'compra',
  'ordina',
  'trasferisci',
  'bonifico',
  'conferma',
  'disconnetti',
  // ru
  'отправить',
  'опубликовать',
  'удалить',
  'оплатить',
  'купить',
  'заказать',
  'перевести',
  'подтвердить',
  'выйти из',
  // ar
  'إرسال',
  'نشر',
  'حذف',
  'إزالة',
  'دفع',
  'شراء',
  'تحويل',
  'تأكيد',
  'تسجيل الخروج',
  // th
  'ส่ง',
  'โพสต์',
  'เผยแพร่',
  'ลบ',
  'ชำระ',
  'จ่าย',
  'ซื้อ',
  'โอน',
  'ยืนยัน',
  'ออกจากระบบ',
  // id
  'kirim',
  'posting',
  'terbitkan',
  'hapus',
  'bayar',
  'beli',
  'konfirmasi',
  'log keluar',
  // ms
  'hantar',
  'siarkan',
  'padam',
  'buang',
  'pindahkan',
  'sahkan',
  // vi
  'gửi',
  'đăng bài',
  'xuất bản',
  'xóa',
  'xoá',
  'thanh toán',
  'mua',
  'đặt hàng',
  'chuyển khoản',
  'xác nhận',
  'đăng xuất',
  // tr
  'gönder',
  'yayınla',
  'paylaş',
  'sil',
  'kaldır',
  'öde',
  'satın al',
  'sipariş',
  'havale',
  'onayla',
  'oturumu kapat',
  'çıkış yap',
  // pl
  'wyślij',
  'opublikuj',
  'usuń',
  'zapłać',
  'kup',
  'zamów',
  'przelew',
  'przelej',
  'potwierdź',
  'wyloguj',
  // cs
  'odeslat',
  'zveřejnit',
  'publikovat',
  'smazat',
  'odstranit',
  'zaplatit',
  'koupit',
  'objednat',
  'převést',
  'potvrdit',
  'odhlásit',
  // nl
  'verzenden',
  'versturen',
  'verstuur',
  'plaatsen',
  'publiceren',
  'verwijderen',
  'wissen',
  'betalen',
  'kopen',
  'bestellen',
  'overmaken',
  'bevestigen',
  'uitloggen',
  'afmelden',
  // he
  'שלח',
  'שליחה',
  'פרסם',
  'מחק',
  'מחיקה',
  'הסר',
  'שלם',
  'תשלום',
  'קנה',
  'רכישה',
  'הזמן',
  'העבר',
  'התנתק',
  // hi
  'भेजें',
  'पोस्ट करें',
  'प्रकाशित',
  'हटाएं',
  'हटाएँ',
  'मिटाएं',
  'भुगतान',
  'खरीदें',
  'ऑर्डर',
  'ट्रांसफर',
  'पुष्टि',
  'लॉग आउट',
  'साइन आउट',
  // hu
  'küldés',
  'elküld',
  'közzétesz',
  'közzététel',
  'törlés',
  'töröl',
  'eltávolít',
  'fizetés',
  'fizet',
  'vásárlás',
  'megvesz',
  'rendelés',
  'megrendel',
  'átutal',
  'megerősít',
  'kijelentkezés',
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
