import type { zh } from './zh'

export const tr = {
  windowTitle: 'Sesle kontrol (deneysel)',
  takeoverBadge: 'Sesle kontrol çalışıyor · Durdurmak için Esc',
  takeoverPaused: 'Siz fareyi veya klavyeyi kullanırken bekliyor · Durdurmak için Esc',
  micTurnOn: 'Mikrofonu aç',
  micTurnOff: 'Mikrofonu kapat',
  idle: 'Hazır',
  listening: 'Dinliyor',
  hearing: 'Sizi duyuyor…',
  transcribing: 'Tanınıyor…',
  thinking: 'Çalışıyor…',
  replying: 'Konuşuyor…',
  micOffState: 'Mikrofon kapalı — başlatmak için tıklayın',
  noDocument: 'Açık belge yok',
  fastNotReady:
    'Hızlı model ayarlanmamış. Genspark\u2019a giriş yapın veya Ayarlar \u203a Genel \u203a Sesle kontrol modelleri bölümünde doldurun.',
  asrNotReady:
    'Konuşma tanıma ayarlanmamış, bu yüzden yalnızca yazılan komutlar çalışır. Genspark\u2019a giriş yapın veya Ayarlar \u203a Genel \u203a Sesle kontrol modelleri bölümünde doldurun.',
  ttsNotReady:
    'Sesli yanıtlar ayarlanmamış, bu yüzden yanıtlar yalnızca metin olarak gösterilir. Genspark\u2019a giriş yapın veya Ayarlar \u203a Genel \u203a Sesle kontrol modelleri bölümünde doldurun.',
  micDenied: 'Mikrofon erişimi reddedildi.',
  micMissing: 'Mikrofon bulunamadı. Bir mikrofon bağlayıp yeniden deneyin.',
  micBusy: 'Mikrofon açılamadı. Başka bir uygulama kullanıyor olabilir.',
  micSilent:
    'Mikrofondan ses gelmiyor. Sessize alınmadığını kontrol edin veya başka bir mikrofon seçin.',
  micBlockedWindows:
    'Windows mikrofonu engelliyor. Ayarlar > Gizlilik ve güvenlik > Mikrofon bölümünden masaüstü uygulamalarının erişimine izin verin.',
  microphone: 'Mikrofon',
  placeholder: 'Veya bir komut yazın',
  attach: 'Dosya ekle',
  removeFile: 'Kaldır',
  fileType: '{name}: bu türde dosya eklenemez.',
  fileSize: '{name}: dosya çok büyük.',
  fileCount: '{name}: çok fazla dosya eklendi.',
  send: 'Gönder',
  stop: 'Geçerli görevi durdur',
  clear: 'Konuşmayı temizle',
  stopped: 'Durduruldu.',
  done: 'Tamamlandı.',
  nothingDone: 'Hiçbir şey değiştirilmedi. Başka bir şekilde söylemeyi deneyin.',
  unfinished:
    'İşlem tamamlanmadan durdu. Nereye kadar geldiğine bakın, sonra kalan kısmı söyleyin.',
  title: 'Sesle kontrol modelleri',
  asr: 'Konuşma tanıma',
  tts: 'Sesli yanıtlar',
  fast: 'Hızlı model',
  genspark: 'Genspark',
  main: 'Ana model',
  custom: 'Özel (OpenAI uyumlu)',
  voice: 'Ses',
  asrGenspark: 'Genspark hesabınız üzerinden, siz konuşurken tanır.',
  ttsGenspark: 'Genspark hesabınız üzerinden sesler.',
  fastGenspark:
    'Genspark hesabınız üzerinden DeepSeek V4.1 Flash Ultra-fast. Her komutu anlar ve eylemi seçer.',
  fastMain:
    'AI Modeli bölümünde seçilen modeli kullanır (şu an: {model}). Araç çağrılarını ve görüntü girdisini desteklemelidir; daha yavaş bir model her komutu yavaşlatır.',
  fastMainNone: 'AI Modeli bölümünde henüz ayarlanmış bir model yok.',
  fastMainSignIn:
    'AI Modeli bölümünde seçilen model Genspark\u2019ın modeli. Genspark\u2019a giriş yapın veya orada başka bir model seçin.',
  asrUrlHint: '/audio/transcriptions sunmalıdır',
  ttsUrlHint: '/audio/speech sunmalıdır',
  fastUrlHint: 'Araç çağrıları ve görüntü girdisiyle /chat/completions sunmalıdır',
  signedOut:
    'Genspark\u2019a giriş yapmadınız. Üçü için de Genspark\u2019ı kullanmak üzere giriş yapın veya aşağıya kendi sağlayıcılarınızı girin.',
  notSetUp: 'Ayarlanmamış',
  needsSignIn: 'Genspark\u2019a giriş yapın',
  needs: 'Ayarlanmamış: {blocks}',
  prefsTitle: 'Sesle denetim tercihleri',
  shortcut: 'Kısayol',
  shortcutHint:
    'Ses penceresini herhangi bir uygulamadan öne getirir. Tıklayın, ardından istediğiniz tuşlara basın.',
  shortcutPress: 'Tuşlara basın…',
  shortcutTaken: 'Bu kısayolu başka bir uygulama kullanıyor.',
  shortcutReset: 'Sıfırla',
  pace: 'Diğer uygulamalardaki tempo',
  paceHint:
    'Yavaş seçildiğinde her tıklama ve tuş basışından önce kısa bir duraklama olur; böylece izleyebilirsiniz.',
  paceNormal: 'Normal',
  paceSlow: 'Yavaş',
  notes: 'Akılda tutulacaklar',
  notesHint:
    'Her komutta uygulanır: size nasıl hitap edileceği, yanıt dili, tercih ettiğiniz uygulamalar. Sesle satır eklemek için “hatırla…” deyin.',
} satisfies Record<keyof typeof zh, string>
