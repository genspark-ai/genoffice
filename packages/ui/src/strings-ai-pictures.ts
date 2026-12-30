import type { Lang } from '@genoffice/i18n'

/** Words around the pictures pasted into an AI message box ({name} and {max} are filled in). */
export interface AiPictureLabels {
  remove: string
  /** a pasted file that is not a picture, or cannot be read */
  unreadable: string
  tooMany: string
  /** the chosen model reads text alone */
  noVision: string
}

export const AI_PICTURE_LABELS: Record<Lang, AiPictureLabels> = {
  zh: {
    remove: '移除图片',
    unreadable: '{name}: 读取失败',
    tooMany: '图片最多随消息发送 {max} 张,多余的已忽略',
    noVision: '当前模型看不了图片，请换一个模型再发送。',
  },
  en: {
    remove: 'Remove image',
    unreadable: '{name}: failed to read',
    tooMany: 'At most {max} images per message; extras were ignored',
    noVision: 'This model cannot read images. Choose another model to send them.',
  },
  ja: {
    remove: '画像を削除',
    unreadable: '{name}: 読み取りに失敗しました',
    tooMany: '画像は 1 メッセージにつき最大 {max} 枚までです。超過分は無視されました',
    noVision: 'このモデルは画像を読み取れません。別のモデルを選んで送信してください。',
  },
  ko: {
    remove: '이미지 제거',
    unreadable: '{name}: 읽기 실패',
    tooMany: '이미지는 메시지당 최대 {max}장까지 보낼 수 있으며, 초과분은 무시되었습니다',
    noVision: '이 모델은 이미지를 읽을 수 없습니다. 다른 모델을 선택해 보내세요.',
  },
  fr: {
    remove: 'Supprimer l’image',
    unreadable: '{name} : échec de la lecture',
    tooMany: 'Au plus {max} images par message ; les images en trop ont été ignorées',
    noVision: 'Ce modèle ne peut pas lire les images. Choisissez un autre modèle pour les envoyer.',
  },
  de: {
    remove: 'Bild entfernen',
    unreadable: '{name}: Lesen fehlgeschlagen',
    tooMany: 'Höchstens {max} Bilder pro Nachricht; überzählige wurden ignoriert',
    noVision: 'Dieses Modell kann keine Bilder lesen. Wählen Sie zum Senden ein anderes Modell.',
  },
  es: {
    remove: 'Quitar imagen',
    unreadable: '{name}: error de lectura',
    tooMany: 'Como máximo {max} imágenes por mensaje; las sobrantes se ignoraron',
    noVision: 'Este modelo no puede leer imágenes. Elija otro modelo para enviarlas.',
  },
  th: {
    remove: 'เอารูปออก',
    unreadable: '{name}: อ่านไม่สำเร็จ',
    tooMany: 'ส่งรูปได้สูงสุด {max} รูปต่อข้อความ ส่วนที่เกินถูกละเว้น',
    noVision: 'โมเดลนี้อ่านรูปภาพไม่ได้ เลือกโมเดลอื่นเพื่อส่งรูป',
  },
  vi: {
    remove: 'Xóa hình ảnh',
    unreadable: '{name}: không thể đọc',
    tooMany: 'Tối đa {max} hình ảnh mỗi tin nhắn; các ảnh thừa đã bị bỏ qua',
    noVision: 'Mô hình này không đọc được hình ảnh. Hãy chọn mô hình khác để gửi.',
  },
  pl: {
    remove: 'Usuń obraz',
    unreadable: '{name}: odczyt nie powiódł się',
    tooMany: 'Maksymalnie {max} obrazów na wiadomość; nadmiarowe zostały zignorowane',
    noVision: 'Ten model nie odczytuje obrazów. Aby je wysłać, wybierz inny model.',
  },
  it: {
    remove: 'Rimuovi immagine',
    unreadable: '{name}: lettura non riuscita',
    tooMany: 'Al massimo {max} immagini per messaggio; quelle in eccesso sono state ignorate',
    noVision: 'Questo modello non può leggere le immagini. Scegli un altro modello per inviarle.',
  },
  ru: {
    remove: 'Удалить изображение',
    unreadable: '{name}: не удалось прочитать',
    tooMany: 'Не более {max} изображений на сообщение; лишние проигнорированы',
    noVision: 'Эта модель не читает изображения. Чтобы отправить их, выберите другую модель.',
  },
  pt: {
    remove: 'Remover imagem',
    unreadable: '{name}: falha na leitura',
    tooMany: 'No máximo {max} imagens por mensagem; as excedentes foram ignoradas',
    noVision: 'Este modelo não consegue ler imagens. Escolha outro modelo para enviá-las.',
  },
  ms: {
    remove: 'Alih keluar imej',
    unreadable: '{name}: gagal dibaca',
    tooMany: 'Maksimum {max} imej setiap mesej; yang lebihan diabaikan',
    noVision: 'Model ini tidak dapat membaca imej. Pilih model lain untuk menghantarnya.',
  },
  id: {
    remove: 'Hapus gambar',
    unreadable: '{name}: gagal dibaca',
    tooMany: 'Maksimal {max} gambar per pesan; kelebihannya diabaikan',
    noVision: 'Model ini tidak dapat membaca gambar. Pilih model lain untuk mengirimnya.',
  },
  hi: {
    remove: 'चित्र हटाएँ',
    unreadable: '{name}: पढ़ने में विफल',
    tooMany: 'प्रति संदेश अधिकतम {max} चित्र; अतिरिक्त को अनदेखा कर दिया गया',
    noVision: 'यह मॉडल चित्र नहीं पढ़ सकता। उन्हें भेजने के लिए कोई दूसरा मॉडल चुनें।',
  },
  ar: {
    remove: 'إزالة الصورة',
    unreadable: '{name}: فشلت القراءة',
    tooMany: 'يمكن إرسال {max} صور كحد أقصى مع كل رسالة؛ تم تجاهل الزائد',
    noVision: 'لا يمكن لهذا النموذج قراءة الصور. اختر نموذجًا آخر لإرسالها.',
  },
  he: {
    remove: 'הסרת התמונה',
    unreadable: '{name}: הקריאה נכשלה',
    tooMany: 'עד {max} תמונות בהודעה; הנוספות לא נכללו',
    noVision: 'המודל הזה לא יכול לקרוא תמונות. יש לבחור מודל אחר כדי לשלוח אותן.',
  },
  tr: {
    remove: 'Görseli kaldır',
    unreadable: '{name}: okunamadı',
    tooMany: 'İleti başına en fazla {max} resim; fazlası yok sayıldı',
    noVision: 'Bu model görselleri okuyamıyor. Göndermek için başka bir model seçin.',
  },
  nl: {
    remove: 'Afbeelding verwijderen',
    unreadable: '{name}: lezen mislukt',
    tooMany: 'Maximaal {max} afbeeldingen per bericht; extra afbeeldingen zijn genegeerd',
    noVision: 'Dit model kan geen afbeeldingen lezen. Kies een ander model om ze te verzenden.',
  },
  cs: {
    remove: 'Odebrat obrázek',
    unreadable: '{name}: načtení se nezdařilo',
    tooMany: 'Nejvýše {max} obrázků na zprávu; ostatní byly ignorovány',
    noVision: 'Tento model neumí číst obrázky. K jejich odeslání vyberte jiný model.',
  },
  hu: {
    remove: 'Kép eltávolítása',
    unreadable: '{name}: a beolvasás nem sikerült',
    tooMany: 'Üzenetenként legfeljebb {max} kép lehet; a többit figyelmen kívül hagytuk',
    noVision: 'Ez a modell nem tud képeket olvasni. A küldésükhöz válasszon másik modellt.',
  },
  'zh-TW': {
    remove: '移除圖片',
    unreadable: '{name}: 讀取失敗',
    tooMany: '圖片最多隨訊息傳送 {max} 張,多餘的已忽略',
    noVision: '目前的模型無法讀取圖片，請換一個模型再傳送。',
  },
}
