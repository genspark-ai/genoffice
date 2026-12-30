<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — 開源 AI 辦公套件：Docs、Sheets、Slides、PDF、Markdown 與 HTML，內建 AI 面板" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>全球首款功能完整的開源 AI 辦公套件。</b><br>
Word、Excel、PowerPoint 與 PDF 檔案，由你與你的 AI 共同編輯，並以原生格式存回。</p>

<p align="center"><b>新功能：</b><a href="#voice-control"><b>語音控制——類似 OpenAI Skydive，但開源</b></a>。<br>
說一句指令，它就直接修改真實檔案，支援 Mac、Windows 與 Linux。預設關閉。</p>

<p align="center"><b>新功能：</b><a href="#narrated-video"><b>會自己講解的投影片——講解影片與短片</b></a>。<br>
一份簡報變成一段帶講解的影片，用預設聲音或你自己的聲音，把內容講給觀眾聽。每一句都可以改。</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="在 X 上追蹤 @merrickbuilds"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <b>繁體中文</b> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>下載</b></a> ·
  <a href="#voice-control"><b>語音控制</b></a> ·
  <a href="#narrated-video"><b>講解影片</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>官網</b></a> ·
  <a href="https://genoffice.ai/join"><b>社群</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>隱私權</b></a>
</p>

GenOffice 是一套免費、開源的 Microsoft Office 替代方案，支援 macOS、
Windows 與 Linux。它能開啟並儲存原生的 `.docx`、`.xlsx` 與 `.pptx`
檔案，也能編輯 PDF、Markdown 與 HTML，並在每份文件旁放上一個 AI
代理——不是硬塞在旁邊的聊天視窗，而是真正讀懂檔案、動手修改，
並清楚告訴你它改了哪裡的編輯器。ODF 檔案（`.odt`、`.ods`、`.odp` 以及
`.ott`/`.ots`/`.otp` 範本）會以可編輯的 OOXML 副本開啟，舊版 Word
`.doc`/`.dot`、Excel 97 `.xls`、PowerPoint 97–2003 `.ppt` 檔案以及 Hancom
文件（`.hwp`、`.hwpx`）也是如此；這類匯入是「僅開啟」式的——儲存時寫出的
始終是 OOXML，絕不會是來源格式。

- **原生格式，位元級保留。** 只有你編輯的部分會被重寫，檔案裡其他
  內容都會原樣保留，文件在 Word、Excel 與 PowerPoint 中依然能正常運作。
- **AI 的每一步都能檢視。** 編輯以追蹤修訂與差異呈現，一鍵即可回復。
  試算表拿到的是即時公式，不是貼上的數字。投影片與頁面會直接生成在
  畫面上，且完全可再編輯。把 Docs 的選取範圍或 Sheets 的儲存格範圍對
  模型隱藏，AI 就只會看到一個具名佔位符；原文仍保留在檔案中，隨時可以
  恢復。隱藏只涵蓋這個應用程式內的 AI——CLI、MCP 工具與無介面匯出會
  直接讀取檔案，仍然看得到這些原文。
- **本機優先的設計。** 檔案的開啟、編輯、儲存與轉換都在你的裝置上完成。
  PDF → Word / Excel / PowerPoint、Markdown → Word、HTML → Word 全部
  在本機執行。只有 AI 呼叫會離開這台裝置，且僅送往你選擇的服務商。
- **依內容找檔案。** 主畫面會從本機的 SQLite 索引搜尋 `.docx`、`.xlsx`、
  `.pptx`、PDF、Markdown 與 HTML 檔案的名稱、資料夾與全文，也支援 CJK
  文字。還可以選擇讓 System One 判斷模型
  **[TypeSafe Jev](https://typesafe.ai/)** 為排名最前面的結果重新排序，
  讓真正回答你問題的檔案排在第一位。
- **向你的檔案提問，並附上來源。** 為一組文件加上星號，主畫面的
  **Ask AI** 就能跨這些文件回答問題，每一項說法都會引用背後的檔案，
  方便你開啟查證。
- **用你自己的金鑰，或完全不用。** 用 Genspark 登入即可省去金鑰設定，
  或自行帶入 Claude、OpenAI、Gemini、DeepSeek、Kimi、GLM、Qwen、
  Doubao、MiniMax、Grok、Mistral、OpenRouter、Requesty、Opper、
  Cheaper Inference、Atlas Cloud，或任何相容 OpenAI 介面的服務端點，
  也支援本機伺服器。
- **直接開口說。** 語音控制，理念與 OpenAI Skydive 相同，而且開源：說一句 "make a three-slide deck from this" 或 "undo that"，GenOffice 就會修改目前開啟的檔案。預設關閉——詳見[語音控制](#voice-control)。
- **把講解一起寄出去，不只是投影片。** Slides 會為每張投影片寫好講稿、配上語音，匯出帶字幕與指示標記的影片，講到哪裡就指到哪裡——也可以把整份簡報重新編排成一段短片。詳見[會自己講解的投影片](#narrated-video)。
- **可寫成腳本，也隨時能交給代理。** 應用程式內建 `genoffice` 命令列，
  並附上一份給 Claude Code、Codex、Cursor、Gemini CLI、GitHub Copilot、
  OpenCode 與 Windsurf 使用的 agent skill，讓程式開發代理不必開啟任何
  視窗，就能在你的裝置上建立、轉換、讀取與編輯真正的 Office 檔案。

**立即取得：** [macOS](https://github.com/genspark-ai/genoffice/releases/latest)（Apple Silicon 與 Intel）·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest)（x64 與 Arm）·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest)（deb、rpm、AppImage）——
詳細內容與系統需求請見[下載](#download)。

## <a id="voice-control"></a>語音控制——類似 OpenAI Skydive，但開源

**說出來，GenOffice 就照做——改的是真實檔案。** Skydive 讓大家看到和電腦對話可以是什麼樣子。GenOffice 把同樣的想法帶進一套你讀得到原始碼的辦公套件：說一句指令，它就修改目前開啟的文件、以它為基礎產生一份新文件，並在你說 "undo that" 時復原上一步。

<img src="../assets/readme/voice-control-motion.webp" alt="GenOffice 語音控制影片的靜音循環畫面：在設定中開啟語音控制，一句語音指令把九月裡超過 100,000 的儲存格填成紅色，另一句將它復原；由活頁簿產生一份簡報，標題被放大並改成藍色；在白板上畫出一張流程圖；產生一個咖啡店的登陸頁面，接著改名、換色" width="100%">

影片中的每個畫面都是應用程式執行字幕中那句指令的實錄；等待的部分經過加速，指令則由腳本送到語音視窗。

- **"Give every September figure above one hundred thousand a red background."** 工作表上多了一條條件式格式設定。**"Undo that."**——它就不見了。
- **"Make a three-slide deck from this."** 活頁簿被交給 Slides，回來時是一份可編輯的 `.pptx`。**"Make the title bigger and turn it blue."** 標題就在你眼前的投影片上變了。
- **"Open a whiteboard and draw our order approval flow."** 新增一塊白板，上面畫好了泳道圖。
- **"Make a landing page for a small neighborhood coffee shop."** 先寫出一個頁面，接著 **"Change the shop name to Blue Door Coffee."** 與 **"Make the buttons green."** 繼續修改它。

|          | GenOffice 語音控制                                             | OpenAI Skydive                  |
| -------- | -------------------------------------------------------------- | ------------------------------- |
| 執行平台 | macOS、Windows、Linux                                          | macOS（Windows 版開發中）       |
| 原始碼   | 開源，Apache-2.0                                               | 閉源                            |
| 使用方式 | 應用程式免費；登入 Genspark 或自帶模型                         | ChatGPT Pro 與 Business Premium |
| 操作對象 | GenOffice 中開啟的文件，以及 macOS 與 Windows 上的其他應用程式 | 你 Mac 上的應用程式             |

**預設關閉。** 在 **Settings › Voice** 中開啟後，分頁列上會出現一個麥克風按鈕。可以直接說，也可以把同樣的指令輸入語音視窗。登入 Genspark 時，你的語音與指令會傳送到 Genspark 進行辨識與執行；否則請在 **Settings › Voice › Voice control models** 中填入你自己的模型。每句指令怎麼執行由模型決定，所以同一句話不一定每次都走同一條路——某一步不是你要的，就說 "undo that"。操作其他應用程式需要系統的輔助使用與螢幕錄製權限，在 macOS 與 Windows 上可用。

## <a id="narrated-video"></a>會自己講解的投影片——講解影片與短片

**寄出去的簡報，到了對方手上，你並不在旁邊講。現在它可以把講解一起帶過去。** Slides 寫出簡報者在每張投影片會說的話，逐句配音，再匯出一個 `.mp4`，影片裡簡報從頭講解一遍：投影片下方有字幕，每句話講到的圖表、數字或那行文字上有指示標記。可以在通話前傳給客戶，傳給沒趕上會議的同事，或是直接發布——誰都不必坐下來錄音。

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="GenOffice Slides 為一款虛構的義式咖啡機 Brio One 的八張投影片發表簡報製作講解影片的靜音循環畫面：在講解設定中選好預設聲音、游標指示與輕柔的音樂，把某張投影片講稿裡的一句話重新輸入，只有這一句重新配音，匯出影片，成品裡游標移到每句話講到的內容上並把這句話顯示為字幕，同一份簡報做成的短片則播放它的重點數字" width="100%">

循環畫面裡的內容都是應用程式的實錄；等待的部分經過加速，畫面沒有聲音。

- **講稿看得見，不是黑盒子。** 每張投影片的講稿就在旁邊的 Script 窗格裡。改寫一句、加一句、讓它指向另一個元素，或是請 AI 重寫某一張——只有改過的句子會重新配音。
- **預設聲音，或你自己的聲音。** 從多種語言的預設聲音中挑一個，或使用你在 **Settings › Voice** 中錄下的聲音。語速、影片裡的指示方式（游標、醒目提示框或聚光燈）、是否顯示字幕、背景音樂，都可以選。
- **一份簡報，兩種影片。** **講解影片**照你簡報的方式把投影片一張張講過去，適合內容本身最重要的時候。**短片**把整份簡報重新編排成 20 到 40 秒、帶配樂的動態畫面，適合得先抓住注意力的時候。
- **它仍然是一份簡報。** 講稿與講解語音都存在 `.pptx` 裡，檔案照樣能當作投影片開啟、編輯與放映。

兩者都在 Slides 的 **Video** 索引標籤中：先 **Create Narrated Video**，再 **Export Video**；或是 **Generate short film**。配音需要登入 Genspark，短片由 AI 面板中設定的模型撰寫。在終端機或代理中，`genoffice slides narrate deck.pptx` 會以同樣的方式為簡報配音——詳見[命令列與 agent skill](#command-line-and-agent-skill)。

## <a id="demo"></a>Demo

七款應用程式，一個 AI 面板，一套由 TypeSafe Jev 重新排序的檔案搜尋，
一個根據你加星號的檔案作答並附上來源的 Ask AI，再加上一套給程式開發
代理使用的命令列。
每張截圖都是在 macOS 上實際操作的真實畫面，AI 的動作皆由面板中可見的
提示詞驅動。

### 1 · Docs — 開啟並編輯 `.docx`，每一步 AI 編輯都能檢視

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs 呈現一份雙欄年度報告頁面，含滿版封面圖片、灰底 KPI 表格、頁首與頁尾，縮放 80%，AI 面板收合"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs：一份含橫幅圖片的公司概覽；AI 精簡了概覽段落並插入新的條列區塊，面板提供一鍵回復"></td>
</tr>
<tr>
<td><b>依 Word 排版方式開啟檔案</b>——雙欄版面、滿版出血圖片、灰底表格、
頁首頁尾，分頁依 Word 的行距量測。樣式、註解、追蹤修訂、公式、手寫
筆跡與內容控制項都能原樣往返不受影響。<b>Mailings</b> 索引標籤能把文件
變成合併列印範本：挑選 <code>.xlsx</code> 或 <code>.csv</code> 收件者清單，插入真正的
<code>MERGEFIELD</code>，逐筆預覽，然後合併成一份文件，或每筆記錄各產出一份
<code>.docx</code>。</td>
<td><b>直接說出想要的修改</b>——AI 只讀取需要的區塊，重寫概覽段落並插入
新的條列區塊。每一次 AI 操作都是可回復的快照；開啟<b>追蹤修訂</b>後，
編輯會以 Word 樣式修訂呈現。改為要求一張心智圖，得到的則是整份文件的
互動式圖表：分支可收合，支援縮放與平移，點選節點即可追問，引用還能
跳回它所來自的區塊。</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` 有即時公式與圖表，不是貼上的數字

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets：AI 新增了一張摘要工作表，用 SUMIF 公式按地區與類別統計營收，並加上直條圖，回報套用了 43 項變更並提供復原按鈕"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets：詢問哪個地區在第二季營收領先，AI 回答歐洲並附上分類明細，同時將使用到的儲存格以連結形式引用，旁邊是訂單工作表"></td>
</tr>
<tr>
<td><b>直接建好</b>——只憑一句話，代理就能新增一張摘要工作表，用真正的
<code>SUMIF</code> 公式依地區與類別統計，插入直條圖，並把 43 項變更
整合成一次可復原的批次操作。</td>
<td><b>直接詢問</b>——對工作簿的提問會附上推理過程，並把實際使用的
儲存格做成可點擊的引用連結。背後是自研的 Rust <code>.xlsx</code> 引擎、樞紐分析表、
篩選器、條件格式、公式追蹤，以及以 Excel 原生 rich value 形式嵌入儲存格的
圖片——Excel 重新開啟時，圖片仍然在儲存格中。儲存格備註可以帶圖片，顯示在備註彈出視窗的下方。</td>
</tr>
</table>

### 3 · Slides — 從一句提示詞到一份 `.pptx` 投影片

<img src="../assets/readme/slides-generate.webp" alt="GenOffice Slides 產生 Aurora Home 投資人簡報的縮時過程：AI 在面板中規劃故事線，投影片依序出現在畫布上，最終簡報以收尾的訴求結束" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides：畫面上是 AI 生成的 Aurora Home 投資人簡報封面投影片，附原始的一行提示詞與 AI 在面板中對已完成內容的摘要"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides：同一份 11 頁投影片的收尾頁設計完成，左側是縮圖列，AI 面板總結了整份簡報的敘事脈絡"></td>
</tr>
<tr>
<td><b>只需一句話</b>——「為 Aurora Home 製作一份 10 頁的投資人簡報……」。
GenOffice 會規劃敘事脈絡、研究相關數據，並把每一頁直接生成在畫面上，
成為一份真正的 <code>.pptx</code>。</td>
<td><b>拿到的是完整成品</b>——十一頁設計完整的投影片，字體排版、圖像
風格一致，並以行動呼籲收尾；可繼續用母片、版面配置、智慧輔助線與
不破壞原圖的裁切功能編輯，或請面板重新設計風格、改寫文字、調整順序。
插入 <code>.glb</code>，它就是真正的 3D 模型：在編輯器中拖曳即可轉動方向，
以 PowerPoint 儲存 3D 的方式保存，在 PowerPoint 裡依然是一個 3D 模型。</td>
</tr>
</table>

**Slide Show → Record** 可以為簡報逐頁錄製旁白，支援暫停與繼續。錄製的
旁白與據此量測到的自動換片時間會一併存入 `.pptx`，PowerPoint 會以同樣的
方式播放。想讓簡報自動配好講解，請看
[會自己講解的投影片](#narrated-video)。

### 4 · PDF — 就地編輯 PDF 文字，在本機把 PDF 轉成 Word

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF：編輯文字模式為頁面上每個文字區塊畫出框線以供就地編輯，同時 AI 面板正在回答一則關於報告的問題並附上頁碼引用"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs 顯示由 Helios 季度報告 PDF 在本機轉換而成的 Word 文件，於第二個分頁開啟，旁邊是原始 PDF"></td>
</tr>
<tr>
<td><b>直接在頁面內編輯</b>——編輯文字模式為每個文字區塊畫出框線以供
重新輸入；內容串流是透過 PDFium 用原始字體重寫，而不是覆蓋式的注解。
向 AI 詢問長篇報告的問題，也能得到附頁碼引用的回答。</td>
<td><b>在本機完成轉換</b>——<b>PDF 轉換器 → PDF 轉 Word</b> 會產生可
編輯的 <code>.docx</code>，在 Docs 中與來源檔並排開啟，標題、統計列與段落皆完整
保留。Excel 與 PowerPoint 的轉換方式相同；掃描頁面則交由系統 OCR 處理。</td>
</tr>
</table>

### 5 · HTML — 先出設計簡報，再由 AI 建立網頁與介面

說明這個網頁是做什麼用的、給誰看。AI 會先提出一份**設計簡報**——
主打亮點、色盤、字體與風格方向——再依這些設計標記建出一個完整
獨立的 `.html` 檔案。

<img src="../assets/readme/html-restyle-motion.webp" alt="GenOffice HTML 重新設計 Lumen 到達頁面的縮時過程：面板中一次 Restyle 請求就把深色的 Midnight Studio 頁面變成暖色的 Solar Daybreak 版本，而每個區塊與所有文案都維持不變" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML：以深色 Midnight Studio 風格方向生成的太陽能桌燈登陸頁，畫面顯示即時預覽，AI 面板總結了剛完成的頁面"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="同一份 Lumen 登陸頁由 AI 重新設計成溫暖的 Solar Daybreak 風格方向：紙質背景、襯線標題與橘色重點色，所有版塊與文案皆保留"></td>
</tr>
<tr>
<td><b>一句提示詞就能生成</b>——為 Lumen 打造的醒目主視覺、功能卡片、
價格方案與候補名單表單，皆以 Midnight Studio 風格方向建成。點選任何
元素即可重新設計樣式，雙擊即可編輯文字，也能切換到 CodeMirror
原始碼視圖。</td>
<td><b>同一份設計，換個方向</b>——一次<b>重新設計</b>請求就會換掉設計簡報
的標記，頁面隨之調整：溫暖的紙感、雜誌風襯線字體、日落橘重點色，
文案完全不重寫。可全螢幕展示，或匯出為 PDF 或原生可編輯的 Word 文件。</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML：為自由接案設計師生成的個人儀表板介面，採溫暖亞麻風格，含左側導覽列、襯線問候語與四張指標卡片"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML：以報紙版式生成的電動車市場數據報告，含襯線報頭、一項 1730 萬的頭條數字與一列統計數據"></td>
</tr>
<tr>
<td><b>介面原型</b>——「個人儀表板」範本能把一個人物設定變成可用的
版面：左側導覽列、問候語、計費工時走勢圖、發票與使用率卡片，全都是
可以直接交給工程師的真實 HTML。</td>
<td><b>數據敘事</b>——「數據報告」範本會建出一份雜誌式報紙版面：襯線
報頭、一個頭條數字、以分隔線隔開的統計列、內嵌 SVG 圖表，以及一段
方法論說明。</td>
</tr>
</table>

### 6 · Markdown — 以區塊編輯器編輯純 `.md`，並內建 Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown：選取一段文字後出現 Ask AI 彈出視窗，內含輸入的指令與建議選項，如「潤飾」「更精簡」「擴寫」「修正語法」，並附「立即送出」與「加入佇列」按鈕"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown 呈現一份上線公告文件，內含表格、Mermaid 流程圖與待辦清單，左側是 AI 面板的起手提示詞"></td>
</tr>
<tr>
<td><b>針對選取內容詢問 AI</b>——選取任意段落即會出現<b>Ask AI</b>選項：
輸入指令或挑選建議，可立即送出，也能把多個定位好的編輯加入佇列一次
執行。這個入口在每個應用程式中都相同。</td>
<td><b>渲染顯示，仍以純 Markdown 儲存</b>——標題、清單、表格、圖片、
程式碼區塊與 Mermaid 圖表都在 Tiptap 區塊編輯器中呈現，存回時仍是
純 <code>.md</code>，並支援完全在本機執行的 <b>Markdown → Word</b> 匯出。</td>
</tr>
</table>

**類 Obsidian 的互連筆記。** `[[wiki links]]` 點擊即可跳至它所指名的筆記，
輸入 `[[` 會提供筆記名稱的自動補全，`![[…]]` 則把一則筆記或一張圖片內嵌
進來。**Backlinks** 面板列出所有指向目前筆記的筆記，**Graph** 視圖則以
圖譜形式呈現整個筆記庫的連結關係。

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · 搜尋 — 用 TypeSafe Jev 找出能回答問題的那個檔案

工作資料夾裡的每個檔案都會在本機建立索引：名稱、資料夾，以及從 Word、
Excel、PowerPoint、PDF、Markdown 與 HTML 檔案擷取出的文字，全都存進一個
支援 CJK 斷詞的 SQLite 全文索引。開啟 **Jev search reranking** 之後，
本機排名前 20 的結果會交由
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev)
評判——這個 System One 模型不生成文字，而是在一次呼叫中為每份文件回傳
一個經過校準的相關性分數。清單會依這個分數重新排序；如果呼叫失敗或
逾時，就維持本機的排序。

<img src="../assets/readme/search-jev-motion.webp" alt="GenOffice 主畫面的螢幕錄影：輸入 laptop refresh policy 後，瀏覽器快取政策、品牌更新計畫與儀表板重新整理排程排在最前面，設備標準文件則排在最後；設定頁面顯示「AI 媒體與搜尋」下的 Jev search reranking 已開啟，並選用 TypeSafe 端點；接著同樣的搜尋把設備標準文件排在第一位，結果數量旁邊多了一個 Jev 徽章" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="查詢 laptop refresh policy 的兩份結果清單並排呈現：未使用 Jev 時，儀表板重新整理排程、品牌更新計畫與瀏覽器快取重新整理政策排在前面，公司設備標準文件排第五；使用 Jev 時，載明筆電三年汰換週期的設備標準文件排在第一位"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="GenOffice 設定的「AI 媒體與搜尋」頁面：「本機檔案搜尋」區塊，內含 Jev search reranking 開關、OpenRouter 與 TypeSafe 的端點選項，以及 API 金鑰欄位"></td>
</tr>
<tr>
<td><b>同樣的字詞，不同的答案</b>——「laptop refresh policy」與瀏覽器快取重新整理政策、品牌更新計畫和儀表板重新整理排程逐字相符，所以全文排名會把它們排在最前面。Jev 讀過摘錄之後，把載明三年汰換週期的設備標準文件移到最上方。結果數量旁邊的 <b>Jev</b> 徽章會顯示目前的排序是否出自模型。</td>
<td><b>預設關閉，一個開關就能開啟</b>——設定 → AI 媒體與搜尋 → 本機檔案搜尋。選擇 OpenRouter 或直連 TypeSafe，貼上金鑰，按下「測試連線」。只有在開關開啟時，排名前面的結果摘錄才會離開裝置；索引本身永遠不會。</td>
</tr>
</table>

### 8 · Ask AI — 你加星號的檔案，附上來源作答

為常用的檔案加上星號，主畫面的 **Ask AI** 就會把它們當成一座知識庫。
用白話提問即可；代理會搜尋加星號的檔案，讀取需要的那幾個，並在每一項
說法後面附上引用。點一下引用，檔案就會在對應的應用程式中開啟。可以用
拖曳、貼上或 **+** 選單把檔案附加到問題上——圖片會以視覺輸入的形式
送給模型——而且每個問題都會保存為獨立的對話：可以在對話之間切換、
開新對話、刪除對話，清單在重新啟動後依然保留。

<img src="../assets/readme/home-ask-ai-motion.webp" alt="GenOffice Ask AI 的螢幕錄影：在主畫面輸入問題 quick summary, what drove our Q3 growth and how did Asia-Pacific perform；代理讀取兩個加星號的檔案，以 Aurora X1 上市與亞太區擴張作答，每一項說法後面都有一個引用標籤，標明出自季度報告或區域銷售活頁簿；點一下活頁簿的標籤，它就在 Sheets 中開啟，亞太區那一列會被醒目提示" width="100%">

Ask AI 搜尋的是與
[搜尋](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
相同的本機全文索引，並以分頁方式讀取檔案，因此模型只會看到搜尋結果與它
要求的段落，而且是透過你選擇的服務商。它也能呼叫內建的 `genoffice` CLI
直接建立檔案；每個檔案都會以成品卡片的形式出現在回答下方，點一下即可
開啟。

### 9 · CLI — 讓你的程式開發代理在本機驅動 GenOffice

GenOffice 內建 `genoffice` 命令列與一份 agent skill。安裝這份 skill 之後，
Claude Code、Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode 或 Windsurf
就能透過與應用程式相同的引擎，建立、轉換、讀取與編輯真正的 Office 檔案，
完全不必開啟視窗。

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides 顯示一份由程式開發代理透過 genoffice 命令列建立的八頁太陽系簡報：畫布上是封面投影片，左側有八張縮圖，AI 面板處於開啟狀態" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="太陽系簡報渲染出的八張投影片並排呈現：封面、探索時間線、四個關鍵數字、行星直徑長條圖、岩質行星與巨行星的對比、太陽佔 99.8% 的主視覺數字、四大巨行星的格狀排列與重點整理"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice 設定的「整合」頁面：genoffice skill 已安裝到 Claude Code，Codex 與 Cursor 旁邊顯示著「安裝」按鈕"></td>
</tr>
<tr>
<td><b>對代理下一句提示詞</b>——「做一份關於太陽系的八頁簡報。」代理讀取 skill，
寫出一份樣式表、一份大綱與每張投影片各一份的頁面規格，用
<code>genoffice image</code> 生成兩張照片，再讓 <code>genoffice slides check</code>
擋下所有溢出或重疊的內容，最後由 <code>genoffice create</code> 組裝出
<code>.pptx</code>，並以 <code>slides render</code> 交回每張投影片各一張 PNG
供你檢視。</td>
<td><b>在設定 → 整合中一次安裝</b>——GenOffice 會列出在這台電腦上找到的
程式開發代理，並把 skill 寫入你勾選的每一個。也可以把 skill 下載成 zip
壓縮檔，或執行 <code>npx skills add genspark-ai/genoffice</code>。命令與完整
工作流程請見<a href="#command-line-and-agent-skill">命令列與 agent skill</a>。</td>
</tr>
</table>

### 10 · MCP — 透過 Model Context Protocol 提供相同的工具

每一個 `genoffice` 命令同時也是一個 MCP 工具。Claude Code、Claude Desktop、
Cursor 及任何其他 MCP 用戶端都能自行啟動 `genoffice mcp`，不必安裝 skill，
也不必開啟任何視窗，就能取得 29 個工具以及以資源形式提供的操作參考文件。
應用程式內建的第二個 HTTP 伺服器，還能讓代理在一個可見的編輯器分頁中
建立 Word 文件，讓你即時查看。

<img src="../assets/readme/mcp-deck-motion.webp" alt="Claude Code 透過 genoffice MCP 伺服器建立一份八頁再生能源投資簡報的縮時畫面：它會搜尋圖表與照片，並用 media 檢查每一張候選圖片，deck_start 寫入樣式表與大綱，deck_page 逐頁新增經過檢查的頁面，deck_build 組裝出 .pptx，slides_render 傳回每一頁的圖片；完成的簡報接著會在 GenOffice Slides 中開啟" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides 顯示 Claude Code 透過 genoffice MCP 伺服器建立的八頁再生能源 2026 簡報：畫布上是帶有風力發電場照片的封面投影片，左側有八張縮圖"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice 設定的「整合」頁面，MCP 部分：Claude Code 適用的一行 claude mcp add 指令、Cursor、Claude Desktop 與其他 MCP 用戶端適用的 JSON 程式碼區塊，以及下方的本機 HTTP 伺服器選項"></td>
</tr>
<tr>
<td><b>一句提示詞，三十八次工具呼叫，不用終端機</b>——「做一份關於 2026 年再生能源的八頁投資簡報，封面和其他合適的地方都配上真實照片。」代理先用 <code>search</code> 蒐集圖表與照片，再用 <code>media</code> 確認每一張候選圖片是不是真實照片，然後帶著樣式表與大綱呼叫 <code>deck_start</code>，接著逐頁呼叫 <code>deck_page</code>；每一頁都會先對照大綱與配色方案檢查通過才會保留，接著 <code>deck_build</code> 組裝出 <code>.pptx</code>，<code>slides_audit</code> 檢查是否溢出，<code>slides_render</code> 為每一頁交回一張供模型檢視的 PNG 圖片內容，最後 <code>deck_replace</code> 修復了它不滿意的三頁。</td>
<td><b>在設定 → 整合中連接一次即可</b>——複製 Claude Code 適用的 <code>claude mcp add</code> 指令，或把 JSON 程式碼區塊貼進 Cursor、Claude Desktop 或任何其他 MCP 用戶端。選項 B 會開啟本機 HTTP 伺服器，供可見的 Word 編輯器使用。兩者都在<a href="#mcp-server">MCP 伺服器</a>中有詳細說明。</td>
</tr>
</table>

### 11 · 舊格式檔案 — 2000 年代的 `.doc`、`.xls` 和 `.ppt` 也能開啟

Word 97–2003 的 `.doc`、Excel 的 `.xls` 或 PowerPoint 的 `.ppt` 會在本機轉換成 `.docx`、`.xlsx` 或 `.pptx` 副本後開啟，原檔案不會被改動。圖片、表格、公式、數字格式、填滿和版面配置都會保留。各格式會保留與捨棄哪些內容，請見[舊格式與 ODF 檔案會以轉換後的副本開啟](#legacy-and-odf-files-open-as-converted-copies)。

<img src="../assets/readme/legacy-formats-motion.webp" alt="GenOffice 依序開啟一份虛構的 2004 年度報告的 .ppt、.doc 和 .xls 檔案的縮時畫面，接著是同一張投影片在 PowerPoint 中的原件與在 GenOffice 中的轉換結果並排對照" width="100%">

### 12 · 白板 — 一句話畫出圖，AI 還能接著改

描述一個系統、一個流程或一個團隊，AI 就把它畫到白板上，畫出來的是可以移動、可以改樣式的物件：流程圖、泳道圖、組織圖、心智圖、分層架構圖和循序圖。再說一句，它就替現有的物件改顏色、移動、連線或加註解。Visio `.vsdx` 圖面會以可編輯物件開啟，Mermaid、draw.io 和 Excalidraw 檔案可以匯入，白板可以匯出為 PNG、SVG、PDF 或 Visio，也可以直接插入 Docs 頁面或 Slides 投影片。

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="GenOffice 白板的縮時畫面：AI 面板裡的一句話變成一張四層的線上商店架構圖，包含用戶端、API 閘道、三個服務和各自的資料庫；第二句請求把付款路徑改成橘色並加上一張便利貼；接著匯出面板把白板插入一份新的 Slides 簡報" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="GenOffice 白板：架構圖中付款路徑為橘色，旁邊有一張便利貼，左側 AI 面板顯示請求和已套用的變更"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides：新簡報的第一頁放著白板架構圖的圖片"></td>
</tr>
<tr>
<td><b>說一句就能改</b> —— 「把付款路徑上的所有物件改成橘色，並在圖旁邊加一張便利貼。」回覆先列出要改什麼（<i>Edit 4 · Add 1</i>），按下套用才會動白板。</td>
<td><b>從白板到簡報</b> —— Export board → Insert into Slides 把白板的圖片放到投影片上。同一個面板還能匯出 PNG、SVG、PDF 和 Visio <code>.vsdx</code>。</td>
</tr>
</table>

## 為什麼選 GenOffice

- **開源**，採用 Apache-2.0 授權，在 GitHub 上公開開發。
- **由你掌控。** macOS、Windows 與 Linux 原生應用程式；檔案留在本機硬碟，每一次
  編輯、儲存與轉換都在你的裝置上完成。
- **真正的 Office 檔案。** 原生 `.docx`、`.xlsx` 與 `.pptx`，位元級保留：未變更
  的部分會原樣複製。
- **AI 直接編輯文件本身。** Docs 中的追蹤修訂、Sheets 中即時運算的公式與圖表、
  直接在畫布上生成的投影片，每一次 AI 操作都會留下可回復的快照。
- **自帶模型，自帶金鑰。** 使用 Genspark 登入，或帶上 Claude、OpenAI、Gemini、
  DeepSeek 等服務的金鑰，同時支援本機伺服器與任何相容 OpenAI 的服務端點。
- **認真做好 PDF。** 直接在頁面內編輯文字，並在本機將 PDF 轉換為 Word、Excel 或
  PowerPoint，掃描檔案支援系統 OCR。
- **同樣支援 Markdown 與 HTML**，共用同一套 AI 面板，並可在本機匯出為 Word。
- **找到的是答案，不只是關鍵字。** 對資料夾中的每份文件做全文搜尋，
  索引建立在本機，還可以選擇由 System One 判斷模型 TypeSafe Jev 重新排序。
- **跨檔案的 Ask AI。** 為重要的檔案加上星號，用白話提問；每個回答都會
  引用出處的檔案，點一下就能開啟。
- **Skills。** 內建的現成 skill，或你自己的 `SKILL.md`，在任一 AI 面板的 **+** 選單中附帶。
- **可寫成腳本。** `genoffice` 命令列、agent skill 與 MCP 伺服器讓每一個引擎
  都能供 Claude Code、Claude Desktop、Codex、Cursor 及其他代理使用，而且依然
  在本機執行。
- **免費**，個人與團隊皆可使用。

## AI 後端

**用 Genspark 登入**就完全不用設定：模型呼叫會透過 Genspark 代理路由
（涵蓋 Claude、GPT 與 Gemini 家族），代理也能使用網頁與圖片搜尋、
圖片生成，以及圖片／音訊／影片分析。

**或自帶金鑰。**「設定 → AI」列出了 Claude、OpenAI、Gemini、DeepSeek、
Kimi、GLM、Qwen、Doubao、MiniMax、Grok、Mistral、OpenRouter、Requesty、Opper、Cheaper Inference、Atlas Cloud、SiliconFlow、PPIO、Command Code 與
OpenCode Zen/Go，另外還有一個自訂欄位可填入任何相容 OpenAI 的服務端點
（base URL + 金鑰），也包括本機模型伺服器。搜尋與媒體功能則各自在
**AI 媒體與搜尋**下設定獨立的服務商：網頁搜尋可選 Serper、Serply、
SearchApi、
Tavily、Parallel、Keenable、Exa 或 Firecrawl；圖片生成與圖片／影片分析可選
OpenAI、Gemini、Doubao/Seedream、GLM、Grok、Qwen、MiniMax、Stability、FLUX，
或任何相容 OpenAI 的圖片服務端點，圖片分析另外還可選 DeepSeek V4.1 Flash。

**TypeSafe Jev** 會為主畫面的檔案搜尋重新排序。在 **AI 媒體與搜尋 →
本機檔案搜尋**下開啟 Jev search reranking，並選擇一個端點：
[OpenRouter](https://openrouter.ai/typesafe)（模型 `typesafe/jev-1.13`）或
TypeSafe 自家的 API。金鑰只會儲存在這台裝置上。這項功能預設關閉；開啟後，
本機排名前 20 的結果摘錄會送出評判，除此之外沒有任何資料離開這台裝置。

**Parallel** 不需要帳號就能使用：只要沒有設定 Genspark 登入或搜尋金鑰，
它的免費 Search MCP（有速率限制）就是預設的網頁搜尋，而且優先於
DuckDuckGo 擷取。在「網頁搜尋」下選擇 Parallel 並輸入
[Parallel](https://platform.parallel.ai/) 金鑰，即可改用 Search API。
Keenable 同樣免金鑰；設定金鑰只會提高速率限制。

整套軟體支援亮色、深色與跟隨系統三種主題。主題只會改變畫面顯示：
匯出、列印與儲存的檔案永遠保留文件本身的原始色彩。

## <a id="skills"></a>Skills

Skill 是一份 `SKILL.md`，告訴 AI 怎樣把一件事做好：週報、保密協議、教案。
GenOffice 內建了一批，也接受你自己的，格式與程式開發代理所用的相同。

- **設定 → Skills。** **安裝**推薦的 skill，或**匯入**資料夾、zip 或單一 `SKILL.md`。匯入不會執行任何東西。 **全部**標籤頁把整個推薦目錄列在一處，說明隨應用程式語言顯示。
- **在聊天中。** 開啟任一 AI 面板輸入框旁的 **+** 選單，選 **Skills**，勾選一個，送出。Skill 只隨這一則訊息送出。

---

## <a id="command-line-and-agent-skill"></a>命令列與 agent skill

應用程式能對檔案做的每一件事，`genoffice` 命令列都能在終端機裡完成：
檢視、轉換、建立、讀取與編輯 Word、Excel、PowerPoint、PDF、Markdown 與
HTML，用的是同一套引擎，且無需介面。它隨 GenOffice 一起安裝，不需要
自己的執行環境，也絕不會把文件送到任何地方。搭配內建的 **agent skill**，
它能把程式開發代理變成一位文件工作者，產出真正的 Office 檔案，而不是
用 Markdown 勉強充數。

**支援：** Claude Code、Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode
與 Windsurf 開箱即用，任何其他能讀取 skill 的代理，以及透過
[MCP 伺服器](#mcp-server) 支援的 Claude Desktop 與所有 MCP 用戶端。

### 安裝 skill

| 方式                                   | 效果                                                                                                                          |
| -------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------- |
| 應用程式內的 **設定 → 整合**           | 列出在這台電腦上找到的代理；按一下就把 skill 寫入你選擇的每一個。當 GenOffice 新版本附帶更新的 skill 時，會出現**更新**按鈕。 |
| 同一頁面上的 **下載為 zip**            | claude.ai、Claude 桌面版應用程式與其他助理可作為上傳 skill 接受的目錄結構。                                                   |
| `npx skills add genspark-ai/genoffice` | 從本儲存庫安裝到任何相容 skills 的代理。                                                                                      |

接著開一個新的對話，請它幫你做一份文件。這份 skill 會教代理何時該使用
`genoffice`、編輯前如何先讀取檔案，以及如何檢查自己的成果。

### 從終端機快速上手

```bash
genoffice --version
genoffice info report.docx --json                  # headings and blocks; or sheets, slides, pages
genoffice convert report.md --to pdf               # md/html/docx/xlsx/pptx → pdf, pdf → docx/xlsx/pptx/md/html, odt/ods/odp → docx/xlsx/pptx, doc/dot → docx, ppt → pptx, …
genoffice create --type docx --from notes.md --out notes.docx
genoffice create --type xlsx --from table.json --out sales.xlsx   # "=SUM(B2:B9)" cells stay live formulas
genoffice docs read report.docx --range 0-9 --json # then `docs apply --ops edits.json` edits in place
genoffice docs compare original.docx revised.docx --out redline.docx   # the differences as tracked Word revisions
genoffice render report.docx --out shots/          # one PNG per page, to look at what you made
genoffice open sales.xlsx                          # hand the result to the editor
```

每個命令都會印出一行摘要，加上 `--json` 則輸出單一 JSON 物件。編輯是
原子性的：被拒絕的操作不會動到檔案，並會回傳附有指引的錯誤訊息。
`genoffice help` 列出目前的命令集合；完整參考請見
[packages/cli/README.md](../../packages/cli/README.md)。

### 代理實際執行了什麼

[Demo](#demo) 中的太陽系簡報，在 Claude Code 裡只用了一句提示詞。在它背後，
代理依照 skill 的分階段工作流程逐步進行，而 CLI 會在每個階段開始下一步
之前先做檢查：

```bash
genoffice capabilities --json                        # which cloud tools GenOffice has configured
genoffice guide slides design                        # the deck workflow and layout library
genoffice image "the eight planets in a row …" --aspect 16:9 --out deck/assets/cover.jpg
genoffice slides check deck/outline.json --json      # 8 pages, no findings
genoffice slides check deck/pages/01.json --json     # builds one slide, audits overflow and overlap
…                                                    # one page file per slide, fixed until each check is clean
genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/solar-system.pptx --json
genoffice slides render deck/solar-system.pptx --out deck/shots --json
genoffice slides audit deck/solar-system.pptx --json    # 8 slides, no layout issues
genoffice slides replace deck/solar-system.pptx --slide 4 --spec deck/pages/05.json --json
genoffice open deck/solar-system.pptx
```

`genoffice` 內部不會發出任何模型呼叫：思考由代理負責，建置與檢查由 CLI
負責，成品則以一份普通的 `.pptx` 在 GenOffice 或 PowerPoint 中開啟。

### <a id="mcp-server"></a>MCP 伺服器

同樣這些命令也以 [Model Context Protocol](https://modelcontextprotocol.io) 工具
的形式提供，供那些無法執行終端機、或你不想給它終端機權限的助理使用。接入
方式有兩種，**設定 → 整合 → MCP** 中都提供了可直接複製的程式碼片段：

| 方式                                | 內容                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| ----------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`**（建議使用） | 一個由助理自行啟動的 stdio 伺服器，GenOffice 不需要處於開啟狀態。每個命令對應一個工具（`info`、`convert`、`create_docx`、`create_xlsx`、`create_pptx`、`create_pdf`、`docs_read` / `docs_apply` / `docs_check`、`sheet_*`、`slides_*`、`render`、`guide`、`search`、`image`、`media`、`open`），再加上分階段的簡報建立流程 `deck_start` → `deck_page` → `deck_build` → `deck_replace`。Ops、spec 與 Markdown 都以內嵌方式傳入，因此沒有檔案系統的用戶端也能正常運作。 |
| **B · 本機 HTTP 伺服器**            | 執行於 GenOffice 應用程式內部，位址為 `http://127.0.0.1:3093/mcp`（Streamable HTTP，並相容舊版 SSE）。它的工具會驅動一個可見的 Word 編輯器分頁：`create_session`、`insert_content`、`replace_blocks`、`apply_ops`、`read_document`、`save_session`，你可以即時看著文件成形。預設為關閉；在同一個設定面板中開啟。                                                                                                                                                      |
| **C · `genoffice mcp --http`**      | 把 stdio 的那套工具以 Streamable HTTP 伺服器的形式提供給其他機器上的用戶端：容器、沙箱，或你網路上的一台共用主機。檔案會隨呼叫一起傳遞：`PUT /files/<name>` 上傳一個檔案並回傳 URL，每個 `file` 參數都接受 http(s) URL，而會寫出檔案的工具則以下載 URL 交回成果，檔案不大時還會附上位元組內容作為 MCP 資源。`--host 0.0.0.0` 把它開放給網路，`--token` 則為它加上保護。                                                                                               |

```bash
# Claude Code
claude mcp add --transport stdio genoffice -- genoffice mcp
```

```jsonc
// Cursor, Claude Desktop or any other MCP client
{ "mcpServers": { "genoffice": { "command": "genoffice", "args": ["mcp"] } } }
```

```bash
# On the machine that has GenOffice (private network; add --token for a shared box)
genoffice mcp --http 3093 --host 0.0.0.0 --token "$GENOFFICE_MCP_TOKEN"

# From the client: upload, then use the URL wherever a tool takes a file
curl -T report.docx -H "Authorization: Bearer $GENOFFICE_MCP_TOKEN" http://server:3093/files/
#   → { "url": "http://server:3093/files/<id>/report.docx", ... }
#   docs_read({ "file": "http://server:3093/files/<id>/report.docx" })
#   docs_apply(...) → output_url, downloadable with curl -o
```

透過 HTTP 時，每個工作階段都有一個私有的暫存資料夾，相對路徑與簡報資料夾
都會解析到其中，不提供 `open`，而且在未設定 `GENOFFICE_ALLOWED_ROOTS` 的
情況下，工具無法離開伺服器自己的檔案儲存區。`render`、轉換為 PDF 的
`convert` 與 `create_pdf` 仍會啟動一個隱藏的 GenOffice 行程，因此無介面的
主機需要安裝應用程式，並備妥虛擬顯示器（`xvfb-run`）。

這裡的 `genoffice` 就是應用程式內建的那個命令列（在 macOS 上位於
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`；設定面板
會印出你本機安裝的確切路徑）。這個伺服器自帶工作流程說明，並把操作參考
文件以 `genoffice://guide/*` 資源的形式公開，因此不需要額外的 skill；
skill 與 MCP 伺服器可以共存，由助理自行選擇要用哪一個。雲端功能
（`search`、`image`、`media`）仍會透過 GenOffice 中設定的服務商完成；
其餘一切都在本機執行，`GENOFFICE_ALLOWED_ROOTS` 會把每個工具都限制在
你列出的資料夾之內。

[Demo](#demo) 中的再生能源簡報，就是僅接上 `genoffice` MCP 伺服器時，
Claude Code 裡一句提示詞從協定層面呈現出的樣子：

```text
capabilities · guide(slides, spec) · guide(slides, design)
search(query) ×4                         → IEA, BNEF and IRENA figures for the slides
search(query, images) ×7 · media(url, ask) ×7
                                         → candidate photos, each one checked to be a real photograph
deck_start(dir, style, outline)          → outline checked: 8 pages to write
deck_page(dir, 0, page) … deck_page(dir, 7, page)
                                         → each page checked against the outline and the palette; one page sent again
deck_build(dir, out)                     → renewables-2026.pptx, no image failures
slides_audit(file) · slides_render(file, out)
                                         → no layout findings; 8 PNGs come back as image content
deck_replace(dir, n, page) ×3 · slides_render(file, out)
                                         → three pages fixed after looking at the renders
```

三十八次呼叫，大約十三分鐘，助理全程沒有碰過終端機：圖表、照片、指南、檢查與渲染結果都是以 MCP 工具結果的形式傳遞。只有 `search` 與 `media` 離開過本機，傳送至 GenOffice 中設定的服務供應商。

## <a id="download"></a>下載

| 平台                                 | 系統需求                                               | 下載                                                                                     |
| ------------------------------------ | ------------------------------------------------------ | ---------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon（arm64）   | macOS 11 以上                                          | [最新版 `.dmg`（arm64）](https://github.com/genspark-ai/genoffice/releases/latest)       |
| **macOS** — Intel（x64）             | macOS 11 以上                                          | [最新版 `.dmg`（x64）](https://github.com/genspark-ai/genoffice/releases/latest)         |
| **Windows**（x64，一般 PC）          | Windows 10 以上，Intel/AMD                             | [最新版 `-x64.exe` 安裝程式](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** on Arm（ARM64）          | Windows 11 on Arm（Snapdragon X 及同類機型）           | [最新版 `-arm64.exe` 安裝程式](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64，glibc 2.34+（Ubuntu 22.04 或以上）             | [最新版 `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                |
| **Linux** — Fedora / RHEL / openSUSE | x86_64，glibc 2.34+（Fedora 35+、RHEL 9+、Leap 15.6+） | [最新版 `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                |
| **Linux** — 其他發行版               | x86_64，glibc 2.34+，FUSE 2                            | [最新版 `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)           |

所有版本皆由 `main` 分支建置，macOS 與 Windows 安裝程式皆有簽署。
較舊版本可在[發行頁面](https://github.com/genspark-ai/genoffice/releases)找到。

<details>
<summary><b>在 Linux 上安裝</b></summary>

deb 套件可用 apt 安裝——會自動處理相依套件，並將 GenOffice 加入
應用程式選單：

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

在 Fedora / RHEL 家族 / openSUSE 上，改安裝 rpm 套件：

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

deb 與 rpm 套件還會為 KDE Plasma 的 Dolphin 加入空白範本：在資料夾中按
右鍵 → **Create New** 會列出 _GenOffice Document_、_GenOffice Spreadsheet_
與 _GenOffice Presentation_。這些範本位於 `/usr/share/templates`，會隨套件
一併移除。

AppImage 可直接就地執行：先安裝 FUSE 2 執行環境
（`sudo apt install libfuse2`；Ubuntu 24.04 上的套件名稱是
`libfuse2t64`），再將檔案設為可執行，然後執行它：

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

在 Chromebook 上，同樣的安裝套件可以在 Linux 環境（Crostini）中執行——詳見 [docs/platforms/chromeos.md](../platforms/chromeos.md)。

</details>

## 運作原理

七個 Electron 應用程式——Docs、Sheets、Slides、PDF、Markdown、HTML
與分頁式外殼——共用一層純 TypeScript 套件所構成的引擎，再加上一個
處理 `.xlsx` 的 Rust sidecar。原始檔案永遠是唯一的真相來源：編輯以
局部差異的方式套用，編輯器沒動過的內容在往返過程中完全不受影響。

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

各套件（docx/pptx 引擎、`pdf2docx`、`html2docx`、代理核心與各服務商）
的逐一介紹，收錄在 [CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages)。

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>舊格式與 ODF 檔案會以轉換後的副本開啟

GenOffice 無法寫回的格式——舊版 Word `.doc`/`.dot`、Hancom
`.hwp`/`.hwpx`、Excel 97 `.xls`、`.tsv`、舊版 PowerPoint `.ppt`，以及
OpenDocument 家族（`.odt`、`.ott`、`.ods`、`.ots`、`.odp`、`.otp`）——
屬於匯入，而不是原生檔案。
開啟這類檔案時，會在本機把它轉換成 `.docx`、`.xlsx` 或 `.pptx` 副本，
並開啟這份副本；原始檔案之後不會再被讀取，也永遠不會被寫入。

- Docs 與 Slides 會先詢問副本要放在哪裡（預設是原始檔案旁邊的同名
  `.docx`/`.pptx`），之後每一次儲存都會寫到那裡。`.ppt` 轉換時會帶上
  母片、圖形幾何、填滿、圖片與文字格式，因此簡報看起來和 PowerPoint
  顯示的一樣；備忘稿、動畫、轉場與超連結目前尚未帶入。
- Sheets 會直接開啟轉換後的活頁簿，第一次儲存則會導向「另存新檔」，
  存成一份全新的 `.xlsx`。`.csv` 是例外：它維持原本的身分，儲存時會像
  Excel 一樣把值寫回 `.csv`。
- 轉換是單向的，來源格式具備但 OOXML 沒有的功能可能會遺失。`.doc`、
  `.ppt`、`.hwp` 與 ODF 格式會顯示確認對話方塊加以說明；勾選
  「Convert without asking next time」即可略過，在設定 → 一般中開啟
  「Ask before converting legacy files」則會恢復詢問。

## 開發

```bash
npm install
npm run fixtures     # generate test .docx fixtures
npm test             # engine + app unit tests (docs/sheets/slides need no display)
npm run typecheck    # tsc --noEmit across every workspace
npm run dev          # all six editors + shell against Vite dev servers
npm run dev:docs     # a single app (same pattern works per workspace)
npm run dist:mac     # package macOS dmg (regenerates third-party notices)
npm run dist:win     # package Windows nsis installer
npm run dist:linux   # package Linux AppImage + deb + rpm
```

sheets 應用程式還需要 Rust 工具鏈來編譯其 xlsx sidecar
（`cargo` 需在 PATH 中）；執行 `npm run build -w @genoffice/sheets`
會自動完成編譯。每次變更需要通過哪些檢查、PR 如何合併，詳見
[CONTRIBUTING.md](../../CONTRIBUTING.md)。

## 社群

GenOffice 正在積極開發中，你的意見回饋會影響它的方向。

- 在 [GitHub Issues](https://github.com/genspark-ai/genoffice/issues)
  **回報問題或提出功能需求**。
- 到 [GenTeam](https://genoffice.ai/join) **加入 GenOffice 群組聊天**，
  和團隊及其他使用者交流。
- **在 X 上追蹤 [@merrickbuilds](https://x.com/merrickbuilds)**，掌握版本
  說明、展示影片與接下來的開發動向。
- 如果 GenOffice 對你有幫助，**幫這個專案按個星星**——這是支持這個
  專案最簡單的方式。

## 常見問題

<details>
<summary><b>GenOffice 是免費的嗎？</b></summary>

是的。GenOffice 以 Apache-2.0 授權免費開源——應用程式本身沒有試用期，
也沒有付費方案。

</details>

<details>
<summary><b>GenOffice 能開啟 Microsoft Word、Excel 與 PowerPoint 檔案嗎？</b></summary>

可以。GenOffice 能開啟並儲存原生的 `.docx`、`.xlsx` 與 `.pptx` 檔案。
儲存時採位元級保留：你沒動過的部分會原樣寫回，文件在 Microsoft
Office 中依然能正常使用。
舊版 `.doc`/`.dot`、`.xls` 與 `.ppt` 檔案也能開啟，會轉換成
`.docx`/`.xlsx`/`.pptx` 副本——請見[舊格式與 ODF 檔案會以轉換後的副本
開啟](#legacy-and-odf-files-open-as-converted-copies)。

</details>

<details>
<summary><b>GenOffice 能離線使用嗎？</b></summary>

文件編輯完全在本機執行——檔案在開啟、編輯、儲存或轉換的過程中
都不會離開你的裝置。AI 功能（代理、搜尋、圖片工具）需要網路連線，
可透過 Genspark 登入或使用你自己的模型 API 金鑰。

</details>

<details>
<summary><b>GenOffice 能編輯 PDF 檔案嗎？</b></summary>

可以——這是真正的 PDF 文字與圖片編輯，會重寫頁面內容串流並保留
原始字體，而不是用覆蓋式的注解來遮蓋。

</details>

<details>
<summary><b>GenOffice 能把 PDF 轉換成 Word、Excel 或 PowerPoint 嗎？</b></summary>

可以——完全在本機完成：透過 PDFium 進行字元層級擷取，再搭配以幾何
資訊為基礎的版面分析，不經雲端服務，也不需要上傳檔案。掃描頁面
同樣支援：在 macOS 與 Windows 上會由系統 OCR 讀取內容，因此轉出的
是可編輯文字，而不是頁面圖片。

</details>

<details>
<summary><b>我可以使用自己的 AI 模型或 API 金鑰嗎？</b></summary>

可以。除了免金鑰的 Genspark 登入之外，GenOffice 也支援自帶金鑰，
涵蓋 Claude、OpenAI、Gemini、DeepSeek、Kimi、GLM、Qwen、Doubao、
MiniMax、Grok、Mistral、OpenRouter、Requesty、Opper、Cheaper Inference、
Atlas Cloud 與 OpenCode Zen/Go，以及任何相容 OpenAI 的服務端點——包括本機模型伺服器。搜尋、圖片生成與圖片／影片
分析則在「設定 → AI 媒體與搜尋」下使用各自獨立的金鑰。

</details>

<details>
<summary><b>我可以關閉 AI 面板嗎？</b></summary>

可以。「設定 → AI」裡有一個 **Show the AI sidebar**（顯示 AI 側邊欄）開關。
關閉之後，所有編輯器都會隱藏側邊欄，新文件也不再自動開啟它。明確的
AI 動作——例如功能區按鈕或選單項目——仍會為該文件開啟面板，關閉後
面板會恢復隱藏。

</details>

<details>
<summary><b>GenOffice 能把 HTML 轉換成 Word 嗎？</b></summary>

可以——HTML 應用程式中的「匯出為 Word」會完全在本機產生原生、
可編輯的 `.docx`。頁面會在內建的 Chromium 中渲染，再轉換成真正的
Word 結構：標題、段落、清單、表格、卡片、KPI 列、表單欄位與頁面
背景；只有沒有對應 Word 結構的視覺元素（圖表、圖示、裝飾方塊）
才會以圖片形式嵌入。

</details>

<details>
<summary><b>我可以從 Claude Code、Codex、Cursor 或指令碼驅動 GenOffice 嗎？</b></summary>

可以。GenOffice 會安裝一個 `genoffice` 命令列，以無介面的方式執行同一套
引擎：在終端機或指令碼中檢視、轉換、建立、讀取與編輯文件，並提供
`--json` 輸出供程式使用。內建的 agent skill 會教 Claude Code、Codex、Cursor、
Gemini CLI、GitHub Copilot、OpenCode 與 Windsurf 使用它；請在 **設定 → 整合**
中安裝。詳見[命令列與 agent skill](#command-line-and-agent-skill)。

</details>

<details>
<summary><b>GenOffice 會收集任何資料嗎？</b></summary>

官方打包版本預設會傳送有限的使用分析資料，你隨時可以在「設定 → 一般」
中關閉這項回報。分析資料絕不會包含文件內容、檔案名稱、檔案路徑、
帳號身分或電子郵件地址。完整的事件與資料揭露內容請見
[GenOffice 隱私權政策](../../PRIVACY.md)。

</details>

## 安全性

行程層級的安全防護措施（渲染器沙箱化、IPC 驗證、外部連結攔截）
以及針對 AI 生成內容的威脅模型，詳見 [SECURITY.md](../../SECURITY.md)。

## 致謝

沒有以下這些開源專案，就不會有 GenOffice：

- [Electron](https://www.electronjs.org/) — 每個應用程式所使用的桌面
  執行環境。
- [Univer](https://github.com/dream-num/univer)（Apache-2.0）— Sheets
  延伸使用的試算表 UI 核心。
- [PDFium](https://pdfium.googlesource.com/pdfium/)（BSD-3-Clause，
  透過 [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)
  引入）— 支撐真正的 PDF 文字與圖片編輯的內容串流引擎。
- [pdf.js](https://github.com/mozilla/pdf.js)（Apache-2.0）與
  [pdf-lib](https://github.com/Hopding/pdf-lib)（MIT）— PDF 渲染與
  文件組裝。
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/)
  — Docs 與 Markdown 所使用的區塊編輯器。
- [CodeMirror](https://codemirror.net/)（MIT）— HTML 應用程式中的
  原始碼編輯器。
- [Konva](https://konvajs.org/) — Slides 與 Sheets 圖表所使用的畫布
  渲染引擎。
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz)（wasm）— 複雜文字
  系統的文字排版度量。
- [calamine](https://github.com/tafia/calamine) 與
  [IronCalc](https://github.com/ironcalc/IronCalc) — Rust xlsx sidecar
  的讀取與計算層。
- [libeot](https://github.com/umanwizard/libeot)（MPL-2.0）— 用於內嵌
  PowerPoint 字型的 MicroType Express 解碼器，已移植為 TypeScript。
- [rhwp](https://github.com/edwardkim/rhwp)（MIT）— 把二進位 `.hwp` 文件
  讀成 HWPX，供 Hancom 匯入使用；它的 WebAssembly 建置包含第三方授權聲明中
  列出的 Rust crate 與 Volexity hwp-extract 移植版。"한글"、"한컴"、"HWP" 與
  "HWPX" 是 Hancom Inc. 的註冊商標；GenOffice 與 Hancom 沒有任何關聯。
- [React](https://react.dev/)（MIT）— 每個應用程式的 UI 層。
- [Mermaid](https://mermaid.js.org/)（MIT）與 [KaTeX](https://katex.org/)
  （MIT）— Markdown 與 Docs 中的圖表與數學公式。
- [opentype.js](https://opentype.js.org/)（MIT）— 用於度量資訊解析與字形
  查詢的字型解析程式庫。
- [JSZip](https://stuk.github.io/jszip/)（MIT）與
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  （MIT）— OOXML 容器與 XML 層。
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  （MIT）— 各功能區所使用的圖示集。
- [electron-updater](https://www.electron.build/)（MIT）— 應用程式內更新。
- Liberation、Carlito、Caladea 與 Noto CJK 字型（OFL/Apache-2.0）—
  隨附的文件字型。

執行 `npm run notices` 會重新產生內建的第三方授權摘要
（`tools/gen-third-party-notices.mjs`）；所有執行期相依套件皆採用
MIT/Apache-2.0/BSD-3-Clause/OFL 授權。

## 授權

GenOffice 採用 [Apache License 2.0](../../LICENSE) 授權，唯一例外是
`ee/` 目錄，該目錄保留給未來的企業模組，適用
[GenOffice 企業授權](../../ee/LICENSE)。

GenOffice 與 Genspark 的名稱與標誌皆為 Mainfunc, Inc. 的商標。
Apache-2.0 授權並未授予使用這些商標的權利（詳見第 6 節）；
基於本專案的分支請使用自己的品牌識別。
