import { readFileSync } from 'node:fs'
import path from 'node:path'
import { app, dialog, shell } from 'electron'
import type { BrowserWindow } from 'electron'
import { autoUpdater, CancellationToken } from 'electron-updater'
import { installResumeDownload } from './update-resume'
import type { UpdateInfo } from 'electron-updater'
import { createI18n, getUiLang, htmlLang } from '@onedesk/i18n'
import type {
  UpdateChannel,
  UpdatePhase,
  UpdateUiState,
  UpdateUiStrings,
} from '../shared/update-api'
import {
  clearUpdateState,
  closeUpdateWindow,
  isUpdateWindowOpen,
  pushUpdateState,
  setUpdateParentWindow,
  showUpdateWindow,
} from './update-window'

/**
 * Full-package auto-update over the generic provider (a static feed).
 *
 * The release pipeline publishes `latest.yml` + the versioned installer to
 * GitHub Releases and mirrors them to AtomGit; the update channel prefix is
 * only served once a feed is exposed (production builds only). The packaged
 * app reads that URL from resources/app-update.yml, which electron-builder bakes in
 * from the `publish` config in apps/shell/electron-builder.cjs — the URL
 * itself is injected at build time via the ONEDESK_UPDATE_URL env var and
 * is intentionally not committed to the repo.
 *
 * UX is the strong-guidance modal card (update-window.ts), not a native
 * dialog. Windows updates through the NSIS installer (latest.yml); macOS
 * through the zip target (latest-mac.yml); Linux through latest-linux.yml,
 * which carries the AppImage and the deb. On Linux, AppImage runs self-update
 * in place (electron-updater replaces the .AppImage file, no root needed) and
 * deb installs self-update through electron-updater's DebUpdater, which reads
 * the baked resources/package-type file and installs the package behind a
 * pkexec prompt. That install is offered on the card's explicit "Restart to
 * install" button only — see `autoInstallOnAppQuit` below.
 *
 * Dev preview: ONEDESK_FAKE_UPDATE=<version> in an unpacked run opens the
 * window with a simulated download so the UI can be exercised end to end.
 */

const tUpd = createI18n({
  zh: {
    updTitle: '软件更新',
    updHeadline: '发现新版本',
    updDesc: '新版本包含性能改进与问题修复，建议立即更新。',
    updDownload: '立即更新',
    updLater: '最小化',
    updInstall: '立即重启安装',
    updDownloading: '正在下载更新…',
    updFailed: '更新下载失败，请检查网络后重试。',
    updRetry: '重试',
    updManual: '自动更新失败，请从下载页面获取最新版本并手动安装。',
    updUpToDate: '已是最新版本（{version}）。',
    updCheckFailed: '无法检查更新，请检查网络后重试。',
    updOpenDownload: '前往下载页面',
  },
  en: {
    updTitle: 'Software Update',
    updHeadline: 'A new version is available',
    updDesc:
      'This update includes performance improvements and bug fixes. We recommend updating now.',
    updDownload: 'Update Now',
    updLater: 'Minimize',
    updInstall: 'Restart & Install',
    updDownloading: 'Downloading update…',
    updFailed: 'Update download failed. Check your network and try again.',
    updRetry: 'Retry',
    updManual:
      'Automatic update failed. Please get the latest version from the download page and install it manually.',
    updUpToDate: "You're up to date (version {version}).",
    updCheckFailed: "Couldn't check for updates. Check your network and try again.",
    updOpenDownload: 'Open Download Page',
  },
  vi: {
    updTitle: 'Cập nhật phần mềm',
    updHeadline: 'Đã có phiên bản mới',
    updDesc:
      'Bản cập nhật này bao gồm các cải tiến hiệu suất và sửa lỗi. Chúng tôi khuyên bạn nên cập nhật ngay bây giờ.',
    updDownload: 'Cập nhật ngay',
    updLater: 'Thu nhỏ',
    updInstall: 'Khởi động lại & Cài đặt',
    updDownloading: 'Đang tải xuống bản cập nhật…',
    updFailed: 'Tải xuống bản cập nhật thất bại. Kiểm tra mạng của bạn và thử lại.',
    updRetry: 'Thử lại',
    updManual:
      'Cập nhật tự động thất bại. Vui lòng lấy phiên bản mới nhất từ trang tải xuống và cài đặt thủ công.',
    updUpToDate: 'Bạn đang sử dụng phiên bản mới nhất (phiên bản {version}).',
    updCheckFailed: 'Không thể kiểm tra bản cập nhật. Kiểm tra mạng của bạn và thử lại.',
    updOpenDownload: 'Mở trang tải xuống',
  },
  tr: {
    updTitle: 'Yazılım Güncellemesi',
    updHeadline: 'Yeni bir sürüm mevcut',
    updDesc:
      'Bu güncelleme performans iyileştirmeleri ve hata düzeltmeleri içerir. Şimdi güncellemenizi öneririz.',
    updDownload: 'Şimdi Güncelle',
    updLater: 'Simge Durumuna Küçült',
    updInstall: 'Yeniden Başlat ve Yükle',
    updDownloading: 'Güncelleme indiriliyor…',
    updFailed: 'Güncelleme indirilemedi. Ağ bağlantınızı kontrol edip yeniden deneyin.',
    updRetry: 'Yeniden Dene',
    updManual:
      'Otomatik güncelleme başarısız oldu. Lütfen en son sürümü indirme sayfasından alıp elle yükleyin.',
    updUpToDate: 'Güncel sürümü kullanıyorsunuz (sürüm {version}).',
    updCheckFailed: 'Güncellemeler denetlenemedi. Ağ bağlantınızı kontrol edip yeniden deneyin.',
    updOpenDownload: 'İndirme Sayfasını Aç',
  },
  hu: {
    updTitle: 'Szoftverfrissítés',
    updHeadline: 'Új verzió érhető el',
    updDesc:
      'Ez a frissítés teljesítményjavításokat és hibajavításokat tartalmaz. Javasoljuk, hogy most frissíts.',
    updDownload: 'Frissítés most',
    updLater: 'Minimalizálás',
    updInstall: 'Újraindítás és telepítés',
    updDownloading: 'Frissítés letöltése…',
    updFailed: 'Nem sikerült letölteni a frissítést. Ellenőrizd a hálózatot, és próbáld újra.',
    updRetry: 'Újra',
    updManual:
      'Az automatikus frissítés nem sikerült. Töltsd le a legújabb verziót a letöltési oldalról, és telepítsd kézzel.',
    updUpToDate: 'Naprakész vagy (verzió: {version}).',
    updCheckFailed:
      'Nem sikerült ellenőrizni a frissítéseket. Ellenőrizd a hálózatot, és próbáld újra.',
    updOpenDownload: 'Letöltési oldal megnyitása',
  },
  ja: {
    updTitle: 'ソフトウェアアップデート',
    updHeadline: '新しいバージョンがあります',
    updDesc:
      'このアップデートにはパフォーマンス改善とバグ修正が含まれます。今すぐの更新をおすすめします。',
    updDownload: '今すぐ更新',
    updLater: '最小化',
    updInstall: '再起動してインストール',
    updDownloading: 'アップデートをダウンロード中…',
    updFailed: 'ダウンロードに失敗しました。ネットワークを確認して再試行してください。',
    updRetry: '再試行',
    updManual:
      '自動更新に失敗しました。ダウンロードページから最新バージョンを取得して手動でインストールしてください。',
    updUpToDate: '最新の状態です（バージョン {version}）。',
    updCheckFailed: '更新を確認できませんでした。ネットワークを確認して再試行してください。',
    updOpenDownload: 'ダウンロードページを開く',
  },
  ko: {
    updTitle: '소프트웨어 업데이트',
    updHeadline: '새 버전이 있습니다',
    updDesc:
      '이 업데이트에는 성능 개선과 버그 수정이 포함되어 있습니다. 지금 업데이트하는 것을 권장합니다.',
    updDownload: '지금 업데이트',
    updLater: '최소화',
    updInstall: '다시 시작 및 설치',
    updDownloading: '업데이트 다운로드 중…',
    updFailed: '업데이트 다운로드에 실패했습니다. 네트워크를 확인한 후 다시 시도하세요.',
    updRetry: '다시 시도',
    updManual:
      '자동 업데이트에 실패했습니다. 다운로드 페이지에서 최신 버전을 받아 직접 설치해 주세요.',
    updUpToDate: '최신 버전입니다 (버전 {version}).',
    updCheckFailed: '업데이트를 확인할 수 없습니다. 네트워크를 확인한 후 다시 시도하세요.',
    updOpenDownload: '다운로드 페이지 열기',
  },
  fr: {
    updTitle: 'Mise à jour logicielle',
    updHeadline: 'Une nouvelle version est disponible',
    updDesc:
      'Cette mise à jour apporte des améliorations de performances et des corrections de bogues. Nous vous recommandons de mettre à jour maintenant.',
    updDownload: 'Mettre à jour',
    updLater: 'Réduire',
    updInstall: 'Redémarrer et installer',
    updDownloading: 'Téléchargement de la mise à jour…',
    updFailed: 'Échec du téléchargement. Vérifiez votre réseau et réessayez.',
    updRetry: 'Réessayer',
    updManual:
      'La mise à jour automatique a échoué. Téléchargez la dernière version depuis la page de téléchargement et installez-la manuellement.',
    updUpToDate: 'Vous êtes à jour (version {version}).',
    updCheckFailed:
      'Impossible de rechercher les mises à jour. Vérifiez votre réseau et réessayez.',
    updOpenDownload: 'Ouvrir la page de téléchargement',
  },
  de: {
    updTitle: 'Softwareaktualisierung',
    updHeadline: 'Eine neue Version ist verfügbar',
    updDesc:
      'Dieses Update enthält Leistungsverbesserungen und Fehlerbehebungen. Wir empfehlen, jetzt zu aktualisieren.',
    updDownload: 'Jetzt aktualisieren',
    updLater: 'Minimieren',
    updInstall: 'Neu starten und installieren',
    updDownloading: 'Update wird heruntergeladen…',
    updFailed:
      'Download fehlgeschlagen. Prüfen Sie Ihre Netzwerkverbindung und versuchen Sie es erneut.',
    updRetry: 'Erneut versuchen',
    updManual:
      'Automatisches Update fehlgeschlagen. Laden Sie die neueste Version von der Download-Seite herunter und installieren Sie sie manuell.',
    updUpToDate: 'Sie sind auf dem neuesten Stand (Version {version}).',
    updCheckFailed:
      'Updates konnten nicht geprüft werden. Prüfen Sie Ihre Netzwerkverbindung und versuchen Sie es erneut.',
    updOpenDownload: 'Download-Seite öffnen',
  },
  es: {
    updTitle: 'Actualización de software',
    updHeadline: 'Hay una nueva versión disponible',
    updDesc:
      'Esta actualización incluye mejoras de rendimiento y correcciones de errores. Recomendamos actualizar ahora.',
    updDownload: 'Actualizar ahora',
    updLater: 'Minimizar',
    updInstall: 'Reiniciar e instalar',
    updDownloading: 'Descargando la actualización…',
    updFailed: 'Error al descargar. Compruebe su red e inténtelo de nuevo.',
    updRetry: 'Reintentar',
    updManual:
      'La actualización automática falló. Descargue la última versión desde la página de descargas e instálela manualmente.',
    updUpToDate: 'Está actualizado (versión {version}).',
    updCheckFailed: 'No se pudo buscar actualizaciones. Compruebe su red e inténtelo de nuevo.',
    updOpenDownload: 'Abrir página de descargas',
  },
  th: {
    updTitle: 'อัปเดตซอฟต์แวร์',
    updHeadline: 'มีเวอร์ชันใหม่พร้อมใช้งาน',
    updDesc: 'การอัปเดตนี้มีการปรับปรุงประสิทธิภาพและแก้ไขข้อบกพร่อง แนะนำให้อัปเดตทันที',
    updDownload: 'อัปเดตเลย',
    updLater: 'ย่อเก็บ',
    updInstall: 'รีสตาร์ทและติดตั้ง',
    updDownloading: 'กำลังดาวน์โหลดอัปเดต…',
    updFailed: 'ดาวน์โหลดไม่สำเร็จ โปรดตรวจสอบเครือข่ายแล้วลองอีกครั้ง',
    updRetry: 'ลองอีกครั้ง',
    updManual:
      'การอัปเดตอัตโนมัติล้มเหลว โปรดดาวน์โหลดเวอร์ชันล่าสุดจากหน้าดาวน์โหลดแล้วติดตั้งด้วยตนเอง',
    updUpToDate: 'คุณใช้เวอร์ชันล่าสุดแล้ว (เวอร์ชัน {version})',
    updCheckFailed: 'ไม่สามารถตรวจหาการอัปเดตได้ โปรดตรวจสอบเครือข่ายแล้วลองอีกครั้ง',
    updOpenDownload: 'เปิดหน้าดาวน์โหลด',
  },
  id: {
    updTitle: 'Pembaruan Perangkat Lunak',
    updHeadline: 'Versi baru tersedia',
    updDesc:
      'Pembaruan ini mencakup peningkatan kinerja dan perbaikan bug. Kami menyarankan untuk memperbarui sekarang.',
    updDownload: 'Perbarui Sekarang',
    updLater: 'Minimalkan',
    updInstall: 'Mulai Ulang & Pasang',
    updDownloading: 'Mengunduh pembaruan…',
    updFailed: 'Unduhan gagal. Periksa jaringan Anda dan coba lagi.',
    updRetry: 'Coba Lagi',
    updManual:
      'Pembaruan otomatis gagal. Silakan unduh versi terbaru dari halaman unduhan dan pasang secara manual.',
    updUpToDate: 'Sudah versi terbaru (versi {version}).',
    updCheckFailed: 'Tidak dapat memeriksa pembaruan. Periksa jaringan Anda dan coba lagi.',
    updOpenDownload: 'Buka Halaman Unduhan',
  },
  ru: {
    updTitle: 'Обновление программы',
    updHeadline: 'Доступна новая версия',
    updDesc:
      'Это обновление содержит улучшения производительности и исправления ошибок. Рекомендуем обновиться сейчас.',
    updDownload: 'Обновить сейчас',
    updLater: 'Свернуть',
    updInstall: 'Перезапустить и установить',
    updDownloading: 'Загрузка обновления…',
    updFailed: 'Не удалось загрузить обновление. Проверьте сеть и повторите попытку.',
    updRetry: 'Повторить',
    updManual:
      'Автоматическое обновление не удалось. Скачайте последнюю версию со страницы загрузки и установите её вручную.',
    updUpToDate: 'У вас последняя версия ({version}).',
    updCheckFailed: 'Не удалось проверить обновления. Проверьте сеть и повторите попытку.',
    updOpenDownload: 'Открыть страницу загрузки',
  },
  ar: {
    updTitle: 'تحديث البرنامج',
    updHeadline: 'يتوفر إصدار جديد',
    updDesc: 'يتضمن هذا التحديث تحسينات في الأداء وإصلاحات للأخطاء. نوصي بالتحديث الآن.',
    updDownload: 'التحديث الآن',
    updLater: 'تصغير',
    updInstall: 'إعادة التشغيل والتثبيت',
    updDownloading: 'جارٍ تنزيل التحديث…',
    updFailed: 'فشل تنزيل التحديث. تحقق من الشبكة وحاول مرة أخرى.',
    updRetry: 'إعادة المحاولة',
    updManual: 'فشل التحديث التلقائي. يرجى تنزيل أحدث إصدار من صفحة التنزيل وتثبيته يدويًا.',
    updUpToDate: 'أنت على أحدث إصدار (الإصدار {version}).',
    updCheckFailed: 'تعذر التحقق من التحديثات. تحقق من الشبكة وحاول مرة أخرى.',
    updOpenDownload: 'فتح صفحة التنزيل',
  },
  pt: {
    updTitle: 'Atualização de Software',
    updHeadline: 'Uma nova versão está disponível',
    updDesc:
      'Esta atualização inclui melhorias de desempenho e correções de erros. Recomendamos atualizar agora.',
    updDownload: 'Atualizar agora',
    updLater: 'Minimizar',
    updInstall: 'Reiniciar e instalar',
    updDownloading: 'Baixando a atualização…',
    updFailed: 'Falha no download. Verifique sua rede e tente novamente.',
    updRetry: 'Tentar novamente',
    updManual:
      'A atualização automática falhou. Baixe a versão mais recente na página de download e instale manualmente.',
    updUpToDate: 'Você está atualizado (versão {version}).',
    updCheckFailed: 'Não foi possível procurar atualizações. Verifique sua rede e tente novamente.',
    updOpenDownload: 'Abrir página de download',
  },
  it: {
    updTitle: 'Aggiornamento software',
    updHeadline: 'È disponibile una nuova versione',
    updDesc:
      'Questo aggiornamento include miglioramenti delle prestazioni e correzioni di bug. Consigliamo di aggiornare subito.',
    updDownload: 'Aggiorna ora',
    updLater: 'Riduci a icona',
    updInstall: 'Riavvia e installa',
    updDownloading: "Download dell'aggiornamento…",
    updFailed: 'Download non riuscito. Controlla la rete e riprova.',
    updRetry: 'Riprova',
    updManual:
      "Aggiornamento automatico non riuscito. Scarica l'ultima versione dalla pagina di download e installala manualmente.",
    updUpToDate: 'Sei aggiornato (versione {version}).',
    updCheckFailed: 'Impossibile controllare gli aggiornamenti. Verifica la rete e riprova.',
    updOpenDownload: 'Apri pagina di download',
  },
  pl: {
    updTitle: 'Aktualizacja oprogramowania',
    updHeadline: 'Dostępna jest nowa wersja',
    updDesc:
      'Ta aktualizacja zawiera ulepszenia wydajności i poprawki błędów. Zalecamy aktualizację teraz.',
    updDownload: 'Aktualizuj teraz',
    updLater: 'Zminimalizuj',
    updInstall: 'Uruchom ponownie i zainstaluj',
    updDownloading: 'Pobieranie aktualizacji…',
    updFailed: 'Pobieranie nie powiodło się. Sprawdź sieć i spróbuj ponownie.',
    updRetry: 'Spróbuj ponownie',
    updManual:
      'Automatyczna aktualizacja nie powiodła się. Pobierz najnowszą wersję ze strony pobierania i zainstaluj ją ręcznie.',
    updUpToDate: 'Masz aktualną wersję ({version}).',
    updCheckFailed: 'Nie udało się sprawdzić aktualizacji. Sprawdź sieć i spróbuj ponownie.',
    updOpenDownload: 'Otwórz stronę pobierania',
  },
  cs: {
    updTitle: 'Aktualizace softwaru',
    updHeadline: 'Je k dispozici nová verze',
    updDesc:
      'Tato aktualizace obsahuje vylepšení výkonu a opravy chyb. Doporučujeme aktualizovat hned.',
    updDownload: 'Aktualizovat nyní',
    updLater: 'Minimalizovat',
    updInstall: 'Restartovat a nainstalovat',
    updDownloading: 'Stahování aktualizace…',
    updFailed: 'Stažení aktualizace se nezdařilo. Zkontrolujte síť a zkuste to znovu.',
    updRetry: 'Zkusit znovu',
    updManual:
      'Automatická aktualizace se nezdařila. Stáhněte si nejnovější verzi ze stránky pro stažení a nainstalujte ji ručně.',
    updUpToDate: 'Máte aktuální verzi ({version}).',
    updCheckFailed: 'Aktualizace se nepodařilo zkontrolovat. Zkontrolujte síť a zkuste to znovu.',
    updOpenDownload: 'Otevřít stránku pro stažení',
  },
  nl: {
    updTitle: 'Software-update',
    updHeadline: 'Er is een nieuwe versie beschikbaar',
    updDesc:
      'Deze update bevat prestatieverbeteringen en foutoplossingen. We raden aan nu bij te werken.',
    updDownload: 'Nu bijwerken',
    updLater: 'Minimaliseren',
    updInstall: 'Opnieuw starten en installeren',
    updDownloading: 'Update wordt gedownload…',
    updFailed: 'Download mislukt. Controleer uw netwerk en probeer het opnieuw.',
    updRetry: 'Opnieuw proberen',
    updManual:
      'Automatische update mislukt. Download de nieuwste versie via de downloadpagina en installeer deze handmatig.',
    updUpToDate: 'U bent up-to-date (versie {version}).',
    updCheckFailed:
      'Kan niet controleren op updates. Controleer uw netwerk en probeer het opnieuw.',
    updOpenDownload: 'Downloadpagina openen',
  },
  ms: {
    updTitle: 'Kemas Kini Perisian',
    updHeadline: 'Versi baharu tersedia',
    updDesc:
      'Kemas kini ini merangkumi penambahbaikan prestasi dan pembetulan pepijat. Kami syorkan kemas kini sekarang.',
    updDownload: 'Kemas Kini Sekarang',
    updLater: 'Minimumkan',
    updInstall: 'Mula Semula & Pasang',
    updDownloading: 'Memuat turun kemas kini…',
    updFailed: 'Muat turun gagal. Semak rangkaian anda dan cuba lagi.',
    updRetry: 'Cuba Lagi',
    updManual:
      'Kemas kini automatik gagal. Sila muat turun versi terkini dari halaman muat turun dan pasang secara manual.',
    updUpToDate: 'Anda menggunakan versi terkini (versi {version}).',
    updCheckFailed: 'Tidak dapat menyemak kemas kini. Semak rangkaian anda dan cuba lagi.',
    updOpenDownload: 'Buka Halaman Muat Turun',
  },
  he: {
    updTitle: 'עדכון תוכנה',
    updHeadline: 'גרסה חדשה זמינה',
    updDesc: 'עדכון זה כולל שיפורי ביצועים ותיקוני באגים. מומלץ לעדכן עכשיו.',
    updDownload: 'עדכן עכשיו',
    updLater: 'מזער',
    updInstall: 'הפעל מחדש והתקן',
    updDownloading: 'מוריד את העדכון…',
    updFailed: 'ההורדה נכשלה. בדוק את הרשת ונסה שוב.',
    updRetry: 'נסה שוב',
    updManual: 'העדכון האוטומטי נכשל. הורד את הגרסה העדכנית מדף ההורדות והתקן אותה ידנית.',
    updUpToDate: 'הגרסה שלך עדכנית (גרסה {version}).',
    updCheckFailed: 'לא ניתן לבדוק עדכונים. בדקו את הרשת ונסו שוב.',
    updOpenDownload: 'פתח את דף ההורדות',
  },
  hi: {
    updTitle: 'सॉफ़्टवेयर अपडेट',
    updHeadline: 'नया संस्करण उपलब्ध है',
    updDesc:
      'इस अपडेट में प्रदर्शन सुधार और बग फ़िक्स शामिल हैं। हम अभी अपडेट करने की सलाह देते हैं।',
    updDownload: 'अभी अपडेट करें',
    updLater: 'छोटा करें',
    updInstall: 'पुनरारंभ करें और इंस्टॉल करें',
    updDownloading: 'अपडेट डाउनलोड हो रहा है…',
    updFailed: 'डाउनलोड विफल रहा। अपना नेटवर्क जाँचें और पुनः प्रयास करें।',
    updRetry: 'पुनः प्रयास करें',
    updManual:
      'स्वचालित अपडेट विफल रहा। कृपया डाउनलोड पृष्ठ से नवीनतम संस्करण प्राप्त करें और मैन्युअल रूप से इंस्टॉल करें।',
    updUpToDate: 'आप अपडेटेड हैं (संस्करण {version}).',
    updCheckFailed: 'अपडेट जांच नहीं हो सकी। अपना नेटवर्क जांचें और फिर से प्रयास करें।',
    updOpenDownload: 'डाउनलोड पृष्ठ खोलें',
  },
  'zh-TW': {
    updTitle: '軟體更新',
    updHeadline: '發現新版本',
    updDesc: '新版本包含效能改進與問題修復，建議立即更新。',
    updDownload: '立即更新',
    updLater: '最小化',
    updInstall: '立即重新啟動安裝',
    updDownloading: '正在下載更新…',
    updFailed: '更新下載失敗，請檢查網路後重試。',
    updRetry: '重試',
    updManual: '自動更新失敗，請從下載頁面取得最新版本並手動安裝。',
    updUpToDate: '已是最新版本（{version}）。',
    updCheckFailed: '無法檢查更新，請檢查網路後重試。',
    updOpenDownload: '前往下載頁面',
  },
})

const FIRST_CHECK_DELAY_MS = 15_000
const RECHECK_INTERVAL_MS = 4 * 60 * 60 * 1000

// After this many failed download/apply attempts for the same version the
// dialog stops offering "retry" and guides the user to a manual download
// instead. Covers permanently broken update paths — most importantly a
// code-signing identity (Apple Team ID) change, which Squirrel.Mac rejects
// on every retry while the error looks like a download failure to the user.
const MANUAL_FALLBACK_AFTER = 2
// Last-resort manual link only: the GitHub Latest release tracks one channel
// and signing track, so a stable/legacy-track user could land on the wrong
// build. Preferred is the CDN installer derived from the user's own update
// feed (see manualDownloadUrlFor), which matches channel, track, and arch.
// GitHub Releases is the fork's primary distribution channel (every tag
// publishes installers there, mirrored to AtomGit by scripts/publish-atomgit
// .mjs — the About pane links both); until a feed URL is baked into builds
// this is also what the updater guides users to. Kept literal so the updater
// module stays free of workspace imports its tests do not mock.
const DOWNLOAD_PAGE_URL = 'https://github.com/futuremeng/OneDesk/releases/latest'

/// Trusted HTTPS base URL baked into resources/app-update.yml. Manual download
/// links are always rebuilt from this base rather than trusting URLs supplied
/// by remotely fetched update metadata.
function updateFeedBaseUrl(): string | null {
  try {
    const yml = readFileSync(path.join(process.resourcesPath, 'app-update.yml'), 'utf8')
    const value = /^url:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1]
    if (!value) return null
    const url = new URL(value)
    if (url.protocol !== 'https:' || url.username || url.password) return null
    url.pathname = `${url.pathname.replace(/\/+$/, '')}/`
    url.search = ''
    url.hash = ''
    return url.toString()
  } catch {
    return null
  }
}

/// electron-builder's FpmTarget writes a `package-type` file ("deb") next to
/// app-update.yml for the deb build, and electron-updater reads that same file
/// to pick its DebUpdater — the mechanism that lets a deb install self-update
/// (the install runs dpkg behind a pkexec prompt). AppImage runs carry no
/// package-type; their updater keys off the APPIMAGE env var instead. Anything
/// else is not an install this updater can replace, so it answers null.
///
/// Only deb is claimed here: rpm keeps `rpm.publish: null` in
/// electron-builder.cjs, so an rpm bake carries neither app-update.yml nor
/// package-type and the feed has no .rpm entry, which means RpmUpdater can
/// never be selected. Widening this to 'rpm' without publishing that target
/// would advertise an upgrade path that does not exist.
function linuxPackageType(): 'deb' | null {
  try {
    const value = readFileSync(path.join(process.resourcesPath, 'package-type'), 'utf8').trim()
    return value === 'deb' ? 'deb' : null
  } catch {
    return null
  }
}

/// Picks the manual-install artifact for this platform/arch from the update
/// feed's file list: macOS wants the dmg matching process.arch (the zip is
/// Squirrel-only), Windows the NSIS exe matching process.arch (the arm64 one
/// carries an -arm64 suffix, the x64 one no arch), Linux the package the
/// running install self-updates to — the AppImage for AppImage runs, the deb
/// for a deb install (the AppImage is a different install lineage and cannot
/// upgrade a deb). Served feeds may carry either feed-relative names or
/// absolute CDN URLs (mac-release-upload rewrites every url: entry to
/// absolute), but only their basename is used.
/// The final URL is always rebuilt against the trusted baked feed base.
function manualDownloadUrlFor(info: UpdateInfo): string | null {
  const basenames = (info.files ?? []).flatMap((file) => {
    try {
      const pathname = new URL(file.url, 'https://metadata.invalid/').pathname
      const basename = pathname.slice(pathname.lastIndexOf('/') + 1)
      return basename ? [decodeURIComponent(basename)] : []
    } catch {
      return []
    }
  })
  const pick = (match: (basename: string) => boolean): string | null =>
    basenames.find(match) ?? null
  let chosen: string | null
  if (process.platform === 'darwin') {
    const arm =
      pick((name) => name.endsWith('-arm64.dmg')) ?? pick((name) => name.endsWith('-universal.dmg'))
    const x64 = pick((name) => name.endsWith('.dmg') && !/-(arm64|universal)\.dmg$/.test(name))
    chosen = process.arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else if (process.platform === 'win32') {
    const arm = pick((name) => name.endsWith('-arm64.exe'))
    const x64 = pick((name) => name.endsWith('.exe') && !name.endsWith('-arm64.exe'))
    chosen = process.arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else {
    // a deb install must be offered the deb, not the AppImage
    const extension = !process.env.APPIMAGE && linuxPackageType() === 'deb' ? '.deb' : '.AppImage'
    chosen = pick((name) => name.endsWith(extension))
  }
  if (chosen === null) return null
  const base = updateFeedBaseUrl()
  return base === null ? null : new URL(encodeURIComponent(chosen), base).toString()
}

let started = false
// version the user declined this session — don't nag again until next launch
let dismissedVersion: string | null = null
// re-shows the ONEDESK_FAKE_UPDATE window so the manual check is
// exercisable in dev runs too
let fakeShowAgain: (() => void) | null = null
let manualCheckInFlight = false
// set by initAutoUpdater; drops the download state of the channel being left
let resetDownloadFlow: (() => void) | null = null

// electron-updater feed name per user-facing channel. The platform suffix is
// appended by electron-updater itself: 'beta' resolves to beta.yml on
// Windows, beta-mac.yml on macOS, beta-linux.yml on Linux x64.
const CHANNEL_FEED: Record<UpdateChannel, string> = { stable: 'latest', beta: 'beta' }

// true once the packaged-run updater is configured; channel switches before
// that (or in dev runs) must not touch electron-updater
let updaterActive = false

// The check in flight is quiet when a background timer started it: the package
// then downloads in the background and the app installs it when it quits
// (onedesk#2389). A check the user asked for — the Help entry, the About
// dialog button, a channel switch — opens the update card instead.
let quietCheck = false

function log(...args: unknown[]): void {
  console.log('[updater]', ...args)
}

function uiStrings(): UpdateUiStrings {
  const lang = getUiLang()
  return {
    title: tUpd(lang, 'updTitle'),
    headline: tUpd(lang, 'updHeadline'),
    desc: tUpd(lang, 'updDesc'),
    download: tUpd(lang, 'updDownload'),
    later: tUpd(lang, 'updLater'),
    install: tUpd(lang, 'updInstall'),
    downloading: tUpd(lang, 'updDownloading'),
    failed: tUpd(lang, 'updFailed'),
    retry: tUpd(lang, 'updRetry'),
    manualDesc: tUpd(lang, 'updManual'),
    openDownload: tUpd(lang, 'updOpenDownload'),
  }
}

function initialState(version: string): UpdateUiState {
  return {
    phase: 'available',
    version,
    currentVersion: app.getVersion(),
    percent: 0,
    lang: htmlLang(getUiLang()),
    strings: uiStrings(),
  }
}

export function applyUpdateChannel(channel: UpdateChannel): void {
  if (!updaterActive) return
  resetDownloadFlow?.()
  // the user asked for this channel: it gets the card, not a quiet download
  quietCheck = false
  autoUpdater.channel = CHANNEL_FEED[channel]
  // the channel setter unconditionally flips allowDowngrade to true; force it
  // back off since a beta user switching to stable must not downgrade
  autoUpdater.allowDowngrade = false
  log('channel switched:', channel)
  autoUpdater.checkForUpdates().catch((err) => log('check failed:', err?.message ?? err))
}

/** User-triggered check (Help > Check for Updates… / the About dialog button).
 * Unlike the silent launch/periodic checks, every outcome gets explicit
 * feedback: an available update opens the standard update window (even a
 * version dismissed with "later" this session — the user just asked for it),
 * up-to-date and failure each get a dialog, and installs with no self-update
 * mechanism (dev runs, an unpacked or rpm/flatpak Linux install) are pointed
 * at the download page instead of being told they're current. */
export async function checkForUpdatesNow(): Promise<void> {
  if (manualCheckInFlight) return
  manualCheckInFlight = true
  try {
    const lang = getUiLang()
    if (fakeShowAgain) {
      fakeShowAgain()
      return
    }
    if (!updaterActive) {
      const { response } = await dialog.showMessageBox({
        type: 'info',
        title: tUpd(lang, 'updTitle'),
        message: tUpd(lang, 'updManual'),
        buttons: ['OK', tUpd(lang, 'updOpenDownload')],
        defaultId: 0,
        cancelId: 0,
      })
      if (response === 1) void shell.openExternal(DOWNLOAD_PAGE_URL)
      return
    }
    dismissedVersion = null
    // the user asked for it: the card, not a quiet download
    quietCheck = false
    let result
    try {
      result = await autoUpdater.checkForUpdates()
      if (result === null) throw new Error('Update check was skipped')
    } catch (err) {
      log('manual check failed:', (err as Error)?.message ?? err)
      await dialog.showMessageBox({
        type: 'warning',
        title: tUpd(lang, 'updTitle'),
        message: tUpd(lang, 'updCheckFailed'),
        buttons: ['OK'],
        defaultId: 0,
        cancelId: 0,
      })
      return
    }
    // an available update already opened the update window via the
    // 'update-available' handler; only "nothing new" needs a dialog here
    if (result.isUpdateAvailable) return
    await dialog.showMessageBox({
      type: 'info',
      title: tUpd(lang, 'updTitle'),
      message: tUpd(lang, 'updUpToDate', { version: app.getVersion() }),
      buttons: ['OK'],
      defaultId: 0,
      cancelId: 0,
    })
  } finally {
    manualCheckInFlight = false
  }
}

export function initAutoUpdater(
  getWindow: () => BrowserWindow | null,
  initialChannel: UpdateChannel = 'stable',
  /** Settings › "Check for updates automatically"; read at every background check (onedesk#2127) */
  autoCheckEnabled: () => boolean = () => true,
  /** Settings › "Install updates silently" (off by default): a background check
   *  downloads the package quietly and installs it on quit instead of opening the card */
  silentInstallEnabled: () => boolean = () => false,
): void {
  if (started) return
  started = true
  setUpdateParentWindow(getWindow)

  // dev preview of the update window with a simulated download
  if (!app.isPackaged && process.env.ONEDESK_FAKE_UPDATE) {
    initFakeUpdate(getWindow, process.env.ONEDESK_FAKE_UPDATE)
    return
  }
  // Unpacked runs have no app-update.yml and must not hit the CDN with a
  // dev version. Windows updates via NSIS (latest.yml), macOS via the zip
  // target + latest-mac.yml (Squirrel.Mac requires a signed, notarized app
  // — dmg is first-install only), Linux via latest-linux.yml. On Linux
  // self-update is available to AppImage runs (electron-updater's
  // AppImageUpdater needs the APPIMAGE env var the AppImage runtime sets)
  // and to deb installs (electron-updater reads the baked
  // resources/package-type file and installs through DebUpdater). Prompting
  // those users to update manually — "Automatic update failed…" on a plain
  // check — because the updater never started is onedesk#2325.
  if (!app.isPackaged) return
  const isLinuxAppImage = process.platform === 'linux' && Boolean(process.env.APPIMAGE)
  const isLinuxDeb =
    process.platform === 'linux' && !isLinuxAppImage && linuxPackageType() === 'deb'
  if (
    process.platform !== 'win32' &&
    process.platform !== 'darwin' &&
    !isLinuxAppImage &&
    !isLinuxDeb
  )
    return

  updaterActive = true
  // AtomGit's static release-download path 404s on ANY query string, and
  // electron-updater forces a ?noCache= suffix onto channel-file requests —
  // the one exemption (AppUpdater.isAddNoCacheQuery) is a requestHeaders
  // entry named authorization or private-token. This header is that switch:
  // GenericProvider never consumes it, so AtomGit/CDN simply ignore it (curl
  // with the header still answers 302). Installer downloads never carry the
  // suffix anyway (Provider.js resolves those without noCache).
  autoUpdater.requestHeaders = { 'private-token': 'onedesk' }
  autoUpdater.channel = CHANNEL_FEED[initialChannel]
  // the channel setter unconditionally flips allowDowngrade to true; force it
  // back off since a beta user switching to stable must not downgrade
  autoUpdater.allowDowngrade = false
  autoUpdater.autoDownload = false
  // if the user picked "later" after download, install on normal quit. Not for
  // a deb: DebUpdater installs through `dpkg -i` behind a pkexec prompt, and a
  // root password dialog standing in front of a quit the user did not relate
  // to an update is worse than the click the explicit button asks for.
  autoUpdater.autoInstallOnAppQuit = !isLinuxDeb
  // full-package policy: never attempt blockmap differential downloads
  // (CI does not publish .blockmap files)
  autoUpdater.disableDifferentialDownload = true
  installResumeDownload(autoUpdater as unknown as Parameters<typeof installResumeDownload>[0])

  let latestSeenVersion: string | null = null
  // CDN installer link for latestSeenVersion (channel/track/arch-correct);
  // null falls back to the generic download page
  let manualDownloadUrl: string | null = null
  // consecutive failed attempts for latestSeenVersion; a download can fail
  // through the downloadUpdate() rejection OR only through the 'error' event
  // (macOS: Squirrel.Mac reports signature/apply failures natively), so both
  // paths funnel into failDownload() and the in-flight flag dedupes them
  let failedAttempts = 0
  let downloadInFlight = false
  // where latestSeenVersion got to, so re-opening the window for the same
  // version (a manual check after "later") resumes there instead of offering
  // "Update Now" over a download that is running or already finished
  let phase: UpdatePhase = 'available'
  let percent = 0
  // the running download's token plus a generation stamp, so a channel switch
  // can cancel the request and its late rejection cannot fail the next one
  let downloadToken: CancellationToken | null = null
  let downloadGen = 0

  const setPhase = (patch: { phase: UpdatePhase; percent?: number }): void => {
    phase = patch.phase
    if (patch.percent !== undefined) percent = patch.percent
    pushUpdateState(patch)
  }

  const failDownload = (): void => {
    if (!downloadInFlight) return
    downloadInFlight = false
    failedAttempts += 1
    setPhase({ phase: failedAttempts >= MANUAL_FALLBACK_AFTER ? 'manual' : 'error' })
  }

  // electron-updater cannot discard a finished download, so a package from
  // the previous channel is made stale instead: it is never installed (not on
  // quit, not via the window) and the next channel's update-available starts
  // the flow over from 'available'
  resetDownloadFlow = () => {
    if (latestSeenVersion === null) return
    log('channel switch: dropping', latestSeenVersion, 'in phase', phase)
    autoUpdater.autoInstallOnAppQuit = false
    downloadToken?.cancel()
    downloadToken = null
    downloadGen += 1
    latestSeenVersion = null
    manualDownloadUrl = null
    failedAttempts = 0
    downloadInFlight = false
    phase = 'available'
    percent = 0
    clearUpdateState()
  }

  /** Download the version on offer. The card's "Update Now" button and the
   *  quiet background download share this path. */
  const startDownload = (): void => {
    if (downloadInFlight || phase === 'downloaded') return
    downloadInFlight = true
    setPhase({ phase: 'downloading', percent: 0 })
    const gen = ++downloadGen
    downloadToken = new CancellationToken()
    autoUpdater.downloadUpdate(downloadToken).catch((err) => {
      if (gen !== downloadGen) return
      log('download failed:', err?.message ?? err)
      failDownload()
    })
  }

  const actions = {
    onDownload: startDownload,
    onInstall: () => {
      closeUpdateWindow()
      if (latestSeenVersion === null) return
      // let the window fully close before tearing the app down
      setImmediate(() => autoUpdater.quitAndInstall(true, true))
    },
    onLater: () => {
      dismissedVersion = latestSeenVersion
      closeUpdateWindow()
    },
    onOpenDownload: () => {
      void shell.openExternal(manualDownloadUrl ?? DOWNLOAD_PAGE_URL)
    },
  }

  autoUpdater.on('error', (err) => {
    // network failures during background checks are expected; only surface
    // when the user is watching a download
    log('error:', err?.message ?? err)
    failDownload()
  })

  autoUpdater.on('update-available', (info: UpdateInfo) => {
    if (info.version === dismissedVersion) return
    const sameVersionRecheck = info.version === latestSeenVersion
    // progress/downloaded/error events carry no version, so a newer release
    // landing while the previous one is downloading or already downloaded
    // stays out until that flow ends (it installs on quit and the next launch
    // picks up the newer one); it must not hijack the open window
    if (!sameVersionRecheck && (downloadInFlight || phase === 'downloaded')) {
      log('update available:', info.version, 'ignored while', latestSeenVersion, 'is', phase)
      // an explicit check still owes feedback: bring back the flow in progress
      // (a background recheck stays quiet)
      if (manualCheckInFlight && !isUpdateWindowOpen()) {
        const version = latestSeenVersion ?? info.version
        showUpdateWindow(getWindow(), { ...initialState(version), phase, percent }, actions)
      }
      return
    }
    if (!sameVersionRecheck) {
      failedAttempts = 0
      phase = 'available'
      percent = 0
    }
    latestSeenVersion = info.version
    manualDownloadUrl = manualDownloadUrlFor(info)
    log('update available:', info.version)
    if (quietCheck && silentInstallEnabled() && !isLinuxDeb) {
      // quiet path: no card, the package downloads in the background and the
      // app installs it when it quits (onedesk#2389). Not for a deb: its
      // install is the pkexec-backed `dpkg -i` that only the explicit
      // "Restart to install" button may start, so a silent download with no
      // card would leave the package sitting there uninstalled
      startDownload()
      return
    }
    // a periodic recheck resolving to the version the open dialog already
    // shows must not reset its phase to 'available' — that would wipe an
    // in-progress download or a terminal 'manual' fallback back to the
    // "Update Now" offer
    if (sameVersionRecheck && isUpdateWindowOpen()) return
    showUpdateWindow(getWindow(), { ...initialState(info.version), phase, percent }, actions)
  })

  autoUpdater.on('download-progress', (progress) => {
    if (!downloadInFlight) return
    setPhase({ phase: 'downloading', percent: progress.percent })
  })

  autoUpdater.on('update-downloaded', (info: UpdateInfo) => {
    if (info.version !== latestSeenVersion) {
      log('downloaded:', info.version, 'ignored (stale after channel switch)')
      return
    }
    log('downloaded:', info.version)
    // a deb install stays on the explicit "Restart to install" button (see the
    // pkexec note above); every other platform installs on quit as before
    autoUpdater.autoInstallOnAppQuit = !isLinuxDeb
    downloadInFlight = false
    failedAttempts = 0
    setPhase({ phase: 'downloaded', percent: 100 })
  })

  const check = (): void => {
    // turned off: only an explicit check (Help › Check for Updates…, a channel switch) asks the feed
    if (!autoCheckEnabled()) return
    // a background check is quiet: the package downloads in the background and
    // the app installs it when it quits (onedesk#2389)
    quietCheck = true
    autoUpdater.checkForUpdates().catch((err) => log('check failed:', err?.message ?? err))
  }
  setTimeout(check, FIRST_CHECK_DELAY_MS)
  setInterval(check, RECHECK_INTERVAL_MS)
}

/** unpacked-run simulation: real window + IPC, fake download that completes */
function initFakeUpdate(getWindow: () => BrowserWindow | null, version: string): void {
  let timer: NodeJS.Timeout | null = null
  const actions = {
    onDownload: () => {
      let pct = 0
      pushUpdateState({ phase: 'downloading', percent: 0 })
      timer = setInterval(() => {
        pct += 4
        if (pct >= 100) {
          if (timer) clearInterval(timer)
          pushUpdateState({ phase: 'downloaded', percent: 100 })
        } else {
          pushUpdateState({ phase: 'downloading', percent: pct })
        }
      }, 100)
    },
    onInstall: () => {
      log('[fake] install requested')
      closeUpdateWindow()
    },
    onLater: () => {
      if (timer) clearInterval(timer)
      closeUpdateWindow()
    },
    onOpenDownload: () => {
      log('[fake] open download page requested')
    },
  }
  fakeShowAgain = () => showUpdateWindow(getWindow(), initialState(version), actions)
  setTimeout(() => fakeShowAgain?.(), 1500)
}
