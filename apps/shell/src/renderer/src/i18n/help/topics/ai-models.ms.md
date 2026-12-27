# Model AI dan tetapan

## Pembekal dan model

Model dan kunci dikonfigurasikan dalam Tetapan, melalui baris akaun di penjuru kiri bawah pada Laman Utama:

![Tetingkap Tetapan](img/settings-general.png)

- **Genspark dihoskan**: log masuk dan gunakannya terus. Tiada konfigurasi diperlukan.
- **Titik akhir tersuai (BYOK)**: Tetapan ▸ Model AI menerima URL asas dan kunci API bagi setiap protokol, termasuk yang serasi dengan OpenAI, Anthropic, Gemini, DeepSeek, DashScope (qwen), dan lain-lain. Kunci disimpan dalam fail tetapan aplikasi pada mesin ini dan dihantar hanya dalam pengepala permintaan. Atlas Cloud antara protokol terbina dalam.
- Anda boleh memilih model yang berbeza bagi setiap keupayaan, iaitu sembang dan penjanaan, penjanaan imej, dan analisis imej.
- **MiniMax H3-Image** dan **MiniMax H3-Image Highspeed** tersedia untuk penjanaan imej bersama image-01 (sehingga 16 imej rujukan setiap suntingan).
- **Usaha penalaran & model baharu**: usaha penalaran bagi setiap model (termasuk DeepSeek) dan protokol OpenAI Responses bagi titik akhir tersuai; pembekal seperti MiniMax, SiliconFlow, PPIO, Stability AI, FLUX dan SearchApi, serta model termasuk Hy4, Ling 3.x dan Kimi K3.1 Pro.
- **Uji sambungan** menyemak ketercapaian titik akhir dan keterlihatan model sebelum disimpan.
- URL asas boleh mengandungi laluan dan rentetan pertanyaan, dan laluan titik akhir ditambah dengan betul.

## Integrasi baris arahan

- Tetapan menerima laluan program baris arahan tempatan. Direktori rumah yang menggunakan aksara bukan ASCII dan awalan ~ juga berfungsi, dan ~ akan dikembangkan secara automatik. Fungsi semak model akan menyoal baris arahan itu tentang model yang ada.
- Pengesahan hanya menyemak sama ada laluan itu wujud dan tiada sekatan set aksara.

## Bila perubahan berkuat kuasa

- Perubahan pada model dan titik akhir berkuat kuasa serta-merta. Perbualan yang sedang berjalan akan menggunakan konfigurasi lama sehingga pusingan seterusnya.
