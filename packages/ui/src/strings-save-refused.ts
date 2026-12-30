import type { Lang } from '@genoffice/i18n'

/** Shown instead of the raw error when a save is refused by the file or its folder (every app shares it). */
export const SAVE_REFUSED_LABELS: Record<Lang, string> = {
  zh: '文件已锁定，或当前位置没有写入权限。请使用“另存为”保存到其他位置。',
  en: 'The file is locked or this location can\u2019t be written to. Use Save As to save it somewhere else.',
  ja: 'ファイルがロックされているか、この場所に書き込めません。「名前を付けて保存」で別の場所に保存してください。',
  ko: '파일이 잠겨 있거나 이 위치에 쓸 수 없습니다. “다른 이름으로 저장”으로 다른 위치에 저장하세요.',
  fr: 'Le fichier est verrouillé ou cet emplacement n\u2019est pas accessible en écriture. Utilisez Enregistrer sous pour l\u2019enregistrer ailleurs.',
  de: 'Die Datei ist gesperrt oder an diesem Ort kann nicht geschrieben werden. Speichern Sie sie mit „Speichern unter“ an einem anderen Ort.',
  es: 'El archivo está bloqueado o no se puede escribir en esta ubicación. Use Guardar como para guardarlo en otro lugar.',
  th: 'ไฟล์ถูกล็อกหรือไม่สามารถเขียนลงในตำแหน่งนี้ได้ ใช้ “บันทึกเป็น” เพื่อบันทึกไว้ที่อื่น',
  id: 'File terkunci atau lokasi ini tidak dapat ditulisi. Gunakan Simpan Sebagai untuk menyimpannya di tempat lain.',
  ru: 'Файл заблокирован, или в это расположение нельзя записывать. Сохраните его в другом месте с помощью «Сохранить как».',
  ar: 'الملف مقفل أو لا يمكن الكتابة في هذا الموقع. استخدم «حفظ باسم» لحفظه في مكان آخر.',
  pt: 'O arquivo está bloqueado ou não é possível gravar neste local. Use Salvar como para salvá-lo em outro lugar.',
  it: 'Il file è bloccato o non è possibile scrivere in questa posizione. Usa Salva con nome per salvarlo altrove.',
  pl: 'Plik jest zablokowany lub w tej lokalizacji nie można zapisywać. Użyj polecenia Zapisz jako, aby zapisać go w innym miejscu.',
  cs: 'Soubor je uzamčen nebo do tohoto umístění nelze zapisovat. Uložte ho jinam pomocí příkazu Uložit jako.',
  nl: 'Het bestand is vergrendeld of er kan niet naar deze locatie worden geschreven. Gebruik Opslaan als om het ergens anders op te slaan.',
  ms: 'Fail dikunci atau lokasi ini tidak boleh ditulis. Gunakan Simpan Sebagai untuk menyimpannya di tempat lain.',
  he: 'הקובץ נעול או שלא ניתן לכתוב למיקום הזה. השתמשו ב״שמירה בשם״ כדי לשמור אותו במקום אחר.',
  hi: 'फ़ाइल लॉक है या इस स्थान पर लिखा नहीं जा सकता। इसे कहीं और सहेजने के लिए “इस रूप में सहेजें” का उपयोग करें।',
  'zh-TW': '檔案已鎖定，或目前位置沒有寫入權限。請使用「另存新檔」儲存到其他位置。',
  vi: 'Tệp đang bị khóa hoặc không thể ghi vào vị trí này. Hãy dùng Lưu thành để lưu vào nơi khác.',
  tr: 'Dosya kilitli veya bu konuma yazılamıyor. Başka bir yere kaydetmek için Farklı Kaydet\u2019i kullanın.',
  hu: 'A fájl zárolva van, vagy erre a helyre nem lehet írni. A Mentés másként paranccsal mentse máshová.',
}
