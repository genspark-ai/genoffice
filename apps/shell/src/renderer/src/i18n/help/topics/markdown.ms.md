# Editor Markdown

Penyunting Markdown membuka .md / .markdown — dan .txt / .json, terus ke paparan sumber — dengan sumber dan pratonton terterjemah.

- **Buka**: daripada Laman Utama atau melalui Fail ▸ Buka, dan baris arahan turut berfungsi.
- **Sunting**: penyuntingan teks biasa. Sambungan GFM seperti jadual, senarai tugasan, teks bergaris, dan pautan automatik dipaparkan dalam pratonton.
- **Pratonton**: dipaparkan secara langsung, dengan sumber relatif seperti imej diselesaikan berhampiran dokumen.
- **Simpanan** mengekalkan setiap bait dengan tepat. Tanda BOM, aksara CRLF, dan kehadiran baris akhir kosong semuanya dikekalkan, dan simpanan tanpa perubahan tidak menulis semula fail.
- **Cari dan ganti**: ctrl+F mencari dalam sumber, dan Ganti Semua menulis hasilnya ke fail.
- **AI**: Butang tetapan awal membolehkan pembantu menulis semula, melanjutkan, atau menterjemah dokumen tersebut. Pemilihan boleh disembunyikan daripada AI (lihat bab panel AI).
- **Navigasi peti simpanan**: `[[wiki links]]` diselesaikan dan dibuka seperti dalam Obsidian, dengan pelengkapan nota selepas `[[` dan `![[embeds]]`; pautan beralias hanya memaparkan aliasnya, manakala panel **Pautan Balik** dan paparan graf memetakan nota yang saling bersambung.
- **Nota & tanda dalam talian**: bar sisi **Tag** mengumpulkan setiap `#tag` dalam peti simpanan, ID blok memberikan pautan yang boleh disalin ke mana-mana blok, dan nota kaki (`[^label]` dengan takrifan `[^label]:`) serta `==highlight==` melengkapkan tanda dalam talian.

## Bar alat

Satu baris butang di atas editor (halakan penuding ke atasnya untuk melihat tooltip):

![Bar alat Markdown](img/md-toolbar.png)

- **Fail dan sejarah**: Simpan, Simpan Sebagai, Buat Asal, Buat Semula, dan Cari. Togol **Autosimpan** di sebelah kanan menulis perubahan ke cakera secara berkala.
- **Butang AI** membuka panel AI, dan bersetunya terdapat tetapan awal untuk menulis semula, melanjutkan, dan menterjemah.
- **Gaya perenggan** dalam senarai lungsur membolehkan anda bertukar antara teks biasa dan pelbagai tahap tajuk.
- **Pemformatan dalam talian** merangkumi tebal, condong, teks bergaris, kod dalam talian, dan pautan.
- **Senarai** merangkumi senarai bertindan, bernombor, dan senarai tugasan.
- **Sisip** merangkumi jadual, imej, dan garis mendatar.
- **Sifat** memasukkan atau melompat ke blok YAML front matter di bahagian atas fail.
- **Kerangka** membolehkan anda melompat mengikut hierarki tajuk.
- **Semakan ejaan** menyalakan atau mematikan pemeriksaan ejaan bagi dokumen ini.
- **Tetapan hos imej**: imej yang ditampal dan dijatuhkan pergi dahulu ke storan anda sendiri — serasi S3 (R2/OSS/COS/MinIO), SM.MS atau GitHub — salinan assets setempat kekal sebagai sandaran.
- **Tema kertas & saiz halaman**: pilih tema dokumen terbina dalam (Notion, Drake, Blubook, Nord, Newsprint) atau tambah fail CSS sendiri dalam folder tema, kemudian pilih saiz kertas yang digunakan untuk cetakan.

Tiga contoh pantas:

- **Tajuk**: letakkan kursor pada baris tersebut, pilih gaya perenggan daripada senarai lungsur, dan pilih "Tajuk 1".
- **Jadual**: klik **Sisip jadual**, seret untuk memilih bilangan baris dan lajur, kemudian taip ke dalam sel. Pratonton akan memaparkannya serta-merta.
- **Senarai tugasan**: pilih beberapa baris, klik **Senarai tugasan**, dan setiap baris akan menjadi `- [ ]` yang dipaparkan sebagai kotak semak dalam pratonton.

## Eksport

Menu Fail, semuanya setempat dan semuanya akan bertanya di mana hasilnya perlu disimpan:

- **Eksport sebagai Word…** dan **Eksport sebagai PDF…** menulis .docx atau .pdf yang sebenar.
- **Eksport sebagai imej…** menulis satu PNG bagi setiap halaman ke dalam folder yang anda pilih.
- **Tukar dan buka dalam Docs** menukar kepada .docx dan membukanya dalam tab Docs terbina dalam di dalam aplikasi ini — ia bukan serah kepada apa-apa dalam awan, dan salinan yang ditukar tinggal dalam folder cache yang dibersihkan selepas kira-kira seminggu.

## Paparan sumber

Reben itu membawa togol **Sumber** (dilocalkan bersama aplikasi). Hidupkan ia, dan editor akan digantikan oleh Markdown asal: betul-betul teks yang ditulis oleh sesuatu simpanan, tiada yang dicantikkan, dan tiada apa-apa yang dinormalkan di bawah anda.

- **Penyuntingan mengekalkan setiap bait dengan tepat.** Simpanan daripada paparan sumber menghasilkan bait yang sama seperti simpanan daripada editor — BOM, CRLF dan kehadiran baris akhir kosong semuanya kekal.
- **Ia dokumen yang sama.** Anda boleh bergantian antara paparan ini dan editor dengan bebas; sumber itu ialah teks editor itu sendiri, bukan salinan yang perlu digabungkan.
- **Bar alat pemformatan tidak tersedia** semasa ia terbuka, kerana kebanyakan butang itu memasukkan konstruksi editor yang hanya bermakna pada sisi yang dipaparkan. Ia kembali apabila anda menutup paparan tersebut.
- **.txt dan .json** dibuka di sini terus dalam paparan sumber: tiada apa untuk diterjemahkan, maka sumber itulah dokumennya.
- **Balut baris**: kepala paparan sumber mempunyai togol **Balut baris** untuk melipat baris panjang dalam panel dan bukannya menatal ke sisi. Ia dimatikan secara lalai agar Markdown yang dibalut secara manual, jadual dan kod mengekalkan susun aturnya; pilihan disimpan dalam `markdown-settings.json`, dan menghidupkannya hanya mengubah cara teks dipaparkan — simpanan masih menulis pemenggalan baris asal fail.
