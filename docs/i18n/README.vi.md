<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — bộ ứng dụng văn phòng AI mã nguồn mở: Docs, Sheets, Slides, PDF, Markdown và HTML với panel AI tích hợp sẵn" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>Bộ ứng dụng văn phòng AI mã nguồn mở đầy đủ tính năng đầu tiên trên thế giới.</b><br>
Tệp Word, Excel, PowerPoint và PDF do bạn và AI của bạn cùng chỉnh sửa, được lưu lại đúng định dạng gốc.</p>

<p align="center"><b>Mới:</b> <a href="#voice-control"><b>điều khiển bằng giọng nói — giống OpenAI Skydive, nhưng mã nguồn mở</b></a>.<br>
Nói một câu lệnh và nó chỉnh sửa tệp thật, trên Mac, Windows và Linux. Tắt theo mặc định.</p>

<p align="center"><b>Mới:</b> <a href="#narrated-video"><b>slide tự thuyết trình — video thuyết minh và phim ngắn</b></a>.<br>
Bộ slide trở thành một video dẫn người xem đi qua từng phần, bằng giọng có sẵn hoặc giọng của chính bạn. Câu nào cũng sửa được.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Follow @merrickbuilds on X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <b>Tiếng Việt</b> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Tải xuống</b></a> ·
  <a href="#voice-control"><b>Điều khiển bằng giọng nói</b></a> ·
  <a href="#narrated-video"><b>Video thuyết minh</b></a> ·
  <a href="#skills"><b>Skill</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Trang chủ</b></a> ·
  <a href="https://genoffice.ai/join"><b>Cộng đồng</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Quyền riêng tư</b></a>
</p>

GenOffice là lựa chọn thay thế Microsoft Office miễn phí, mã nguồn mở cho
macOS, Windows và Linux. Ứng dụng mở và lưu các tệp `.docx`, `.xlsx` và
`.pptx` gốc, chỉnh sửa PDF, Markdown và HTML, và đặt một agent AI bên cạnh
mọi tài liệu — không phải một ô chat gắn thêm bên hông, mà là một trình
soạn thảo đọc tệp, thực hiện thay đổi, và chỉ cho bạn chính xác những gì nó
đã động tới. Các tệp ODF (`.odt`, `.ods`, `.odp` cùng các mẫu
`.ott`/`.ots`/`.otp`) được mở dưới dạng bản sao OOXML chỉnh sửa được, và
các tệp Word cũ `.doc`/`.dot`, Excel 97 `.xls`, PowerPoint 97–2003 `.ppt`
cùng tài liệu Hancom (`.hwp`, `.hwpx`) cũng vậy; việc nhập chỉ theo chiều
mở — lưu thì ghi OOXML, không bao giờ ghi định dạng nguồn.

- **Định dạng gốc, giữ nguyên từng byte.** Chỉ những phần bạn chỉnh sửa mới
  được ghi lại. Mọi thứ khác trong tệp được giữ nguyên từng byte, nên tài
  liệu vẫn mở và hoạt động bình thường trong Word, Excel và PowerPoint.
- **AI có thể kiểm tra lại.** Thay đổi của AI được ghi dưới dạng theo dõi
  thay đổi (tracked changes) và diff, hoàn tác một cú bấm. Bảng tính nhận
  công thức sống, không phải con số dán vào. Slide và trang được tạo trực
  tiếp lên khung vẽ và vẫn chỉnh sửa được toàn bộ. Ẩn một vùng chọn trong
  Docs hay một dải ô trong Sheets khỏi mô hình và AI chỉ thấy một
  placeholder có tên; chữ gốc vẫn nằm trong tệp và quay lại như cũ. Việc ẩn
  chỉ bao phủ AI của ứng dụng này — CLI, công cụ MCP và xuất headless đọc
  thẳng tệp nên vẫn thấy các chữ đó.
- **Cục bộ ngay từ thiết kế.** Tệp được mở, chỉnh sửa, lưu và chuyển đổi
  ngay trên máy của bạn. PDF → Word / Excel / PowerPoint, Markdown → Word
  và HTML → Word đều chạy trên máy. Chỉ các lời gọi AI mới rời khỏi máy,
  đến nhà cung cấp bạn chọn.
- **Tìm tệp theo nội dung của nó.** Màn hình chính tìm kiếm theo tên, thư
  mục và toàn văn của các tệp `.docx`, `.xlsx`, `.pptx`, PDF, Markdown và
  HTML qua một chỉ mục SQLite cục bộ, có hỗ trợ CJK. Nếu muốn, các kết quả
  hàng đầu được xếp lại thứ hạng bởi **[TypeSafe
  Jev](https://typesafe.ai/)** — mô hình phán đoán System One — để tệp trả
  lời được câu hỏi của bạn đứng lên đầu.
- **Hỏi chính tệp của bạn, kèm nguồn.** Gắn sao một nhóm tài liệu và
  **Ask AI** trên màn hình chính sẽ trả lời câu hỏi trên toàn bộ nhóm đó,
  mỗi thông điệp đều trích dẫn tệp nguồn để bạn mở ra kiểm chứng.
- **Khoá của bạn, hoặc không cần khoá.** Đăng nhập Genspark để khỏi cần
  khoá, hoặc mang khoá riêng của bạn cho Claude, OpenAI, Gemini, DeepSeek,
  Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty,
  Opper, Cheaper Inference, Atlas Cloud, hoặc bất kỳ điểm cuối tương thích
  OpenAI nào, kể cả máy chủ mô hình cục bộ.
- **Nói chuyện với nó.** Điều khiển bằng giọng nói, theo tinh thần
  của OpenAI Skydive và mã nguồn mở: nói "make a three-slide deck from this"
  hoặc "undo that" và GenOffice chỉnh sửa tệp đang mở. Tắt theo mặc định — xem
  [Điều khiển bằng giọng nói](#voice-control).
- **Gửi cả bài nói, không chỉ slide.** Slides viết kịch bản cho từng slide,
  lồng tiếng, rồi xuất một video có phụ đề và con trỏ chỉ vào đúng nội dung
  đang được nói — hoặc dựng lại bộ slide thành một phim ngắn. Xem
  [Slide tự thuyết trình](#narrated-video).
- **Viết script được và sẵn sàng cho agent.** Ứng dụng đi kèm dòng lệnh
  `genoffice` và một skill cho Claude Code, Codex, Cursor, Gemini CLI,
  GitHub Copilot, OpenCode và Windsurf, để agent lập trình có thể tạo,
  chuyển đổi, đọc và chỉnh sửa tệp Office thật ngay trên máy của bạn mà
  không cần mở cửa sổ nào.

**Tải ngay:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon và Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 và Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
chi tiết và yêu cầu hệ thống xem mục [Tải xuống](#download).

## <a id="voice-control"></a>Điều khiển bằng giọng nói — giống OpenAI Skydive, nhưng mã nguồn mở

**Nói ra, và GenOffice làm — ngay trong tệp thật.** Skydive đã cho thấy việc trò
chuyện với máy tính có thể mang lại cảm giác thế nào. GenOffice đưa cùng ý tưởng
đó vào một bộ ứng dụng văn phòng mà bạn đọc được mã nguồn: nói một câu lệnh và
nó chỉnh sửa tài liệu đang mở, tạo một tài liệu mới từ đó, và hoàn tác bước vừa
rồi khi bạn nói "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="Video điều khiển bằng giọng nói của GenOffice phát lặp lại không có tiếng: điều khiển bằng giọng nói được bật trong Cài đặt, một câu lệnh nói tô đỏ các ô tháng Chín trên 100.000 và một câu lệnh khác hoàn tác việc đó, một bộ slide được tạo từ sổ làm việc và tiêu đề của nó được làm to hơn và chuyển sang màu xanh dương, một lưu đồ được vẽ trên bảng trắng, và một trang landing cho quán cà phê được tạo, đổi tên và đổi màu" width="100%">

Mọi thứ trong video đều là bản ghi ứng dụng thực hiện câu lệnh trong phụ đề;
thời gian chờ được tua nhanh và các câu lệnh được một script gửi tới cửa sổ
giọng nói.

- **"Give every September figure above one hundred thousand a red background."**
  Một định dạng có điều kiện được áp lên trang tính. **"Undo that."** — nó biến
  mất.
- **"Make a three-slide deck from this."** Sổ làm việc được chuyển cho Slides và
  trở về dưới dạng một tệp `.pptx` chỉnh sửa được. **"Make the title bigger and
  turn it blue."** Tiêu đề thay đổi trên slide ngay trước mắt bạn.
- **"Open a whiteboard and draw our order approval flow."** Một bảng trắng mới,
  với sơ đồ làn bơi trên đó.
- **"Make a landing page for a small neighborhood coffee shop."** Một trang được
  viết ra, rồi **"Change the shop name to Blue Door Coffee."** và **"Make the
  buttons green."** tiếp tục chỉnh sửa nó.

|                | Điều khiển bằng giọng nói của GenOffice                                      | OpenAI Skydive                       |
| -------------- | ---------------------------------------------------------------------------- | ------------------------------------ |
| Chạy trên      | macOS, Windows, Linux                                                        | macOS (Windows đang được phát triển) |
| Mã nguồn       | Mở, Apache-2.0                                                               | Đóng                                 |
| Quyền truy cập | Ứng dụng miễn phí; đăng nhập Genspark hoặc dùng mô hình của riêng bạn        | ChatGPT Pro và Business Premium      |
| Hoạt động trên | Tài liệu đang mở trong GenOffice, và các ứng dụng khác trên macOS và Windows | Các ứng dụng trên máy Mac của bạn    |

**Tắt theo mặc định.** Bật tại **Settings › Voice**; một nút micrô xuất hiện trên thanh tab. Hãy nói, hoặc gõ cùng
câu lệnh đó vào cửa sổ giọng nói. Khi bạn đã đăng nhập Genspark, giọng nói và
câu lệnh của bạn được gửi tới Genspark để nhận dạng và thực hiện; nếu không, hãy
điền mô hình của riêng bạn tại **Settings › Voice › Voice control models**. Mô
hình quyết định cách thực hiện từng câu lệnh, nên cùng một câu không phải lúc
nào cũng đi theo cùng một cách — hãy nói "undo that" khi một bước không đúng ý
bạn. Việc điều khiển các ứng dụng khác cần quyền trợ năng và ghi màn hình của hệ
thống, và có trên macOS và Windows.

## <a id="narrated-video"></a>Slide tự thuyết trình — video thuyết minh và phim ngắn

**Bộ slide bạn gửi đi sẽ đến nơi mà không có bạn. Giờ nó có thể mang theo cả
bài nói.** Slides viết ra những gì người thuyết trình sẽ nói ở mỗi slide, lồng
tiếng từng câu, rồi xuất một tệp `.mp4` trong đó bộ slide được trình bày trọn
vẹn: phụ đề nằm dưới slide, và con trỏ chỉ vào biểu đồ, con số hay dòng chữ mà
mỗi câu đang nói tới. Gửi cho khách hàng trước cuộc gọi, cho đồng nghiệp lỡ
buổi họp, hoặc đăng lên — không ai phải ngồi xuống ghi âm gì cả.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Đoạn lặp không tiếng cho thấy GenOffice Slides tạo video thuyết minh cho bộ slide ra mắt gồm tám slide của một máy pha espresso hư cấu tên Brio One: một giọng có sẵn, kiểu chỉ bằng con trỏ và nhạc nhẹ được chọn trong phần cài đặt thuyết minh, một câu trong kịch bản của một slide được gõ lại và chỉ câu đó được lồng tiếng lại, video được xuất, video hoàn chỉnh cho thấy con trỏ di chuyển tới nội dung mà mỗi câu đang nói tới với câu đó làm phụ đề, và một phim ngắn dựng từ cùng bộ slide trình chiếu các con số nổi bật của nó" width="100%">

Mọi thứ trong đoạn lặp đều là bản ghi từ ứng dụng; thời gian chờ được tua
nhanh, và đoạn lặp không có tiếng.

- **Một kịch bản, không phải hộp đen.** Kịch bản của mỗi slide nằm ngay bên
  cạnh, trong ngăn Script. Gõ lại một câu, thêm một câu, cho nó chỉ vào một
  phần tử khác, hoặc nhờ AI viết lại cả slide — chỉ những câu đã thay đổi mới
  được lồng tiếng lại.
- **Giọng có sẵn, hoặc giọng của bạn.** Chọn một trong các giọng có sẵn ở
  nhiều ngôn ngữ, hoặc giọng bạn đã ghi tại **Settings › Voice**. Chọn tốc độ,
  cách video chỉ vào nội dung — con trỏ, khung tô sáng hoặc đèn rọi — có hiện
  phụ đề hay không, và nhạc nền.
- **Hai kiểu video từ một bộ slide.** **Video thuyết minh** đi qua các slide
  đúng như cách bạn sẽ trình bày, dành cho lúc nội dung là điều quan trọng.
  **Phim ngắn** dựng lại cả bộ slide thành 20 đến 40 giây chuyển động kèm nhạc
  nền, dành cho lúc bộ slide cần thu hút sự chú ý trước đã.
- **Vẫn là một bộ slide.** Kịch bản và lời thuyết minh được lưu trong `.pptx`,
  nên tệp vẫn mở, chỉnh sửa và trình chiếu như slide bình thường.

Cả hai đều nằm trên thẻ **Video** trong Slides: **Create Narrated Video**, rồi
**Export Video**; hoặc **Generate short film**. Giọng đọc cần đăng nhập
Genspark, còn phim ngắn do mô hình đặt trong panel AI viết. Từ terminal hoặc
từ một agent, `genoffice slides narrate deck.pptx` lồng tiếng cho bộ slide
theo cùng cách — xem
[Dòng lệnh và agent skill](#command-line-and-agent-skill).

## Demo

Bảy ứng dụng, một panel AI, tìm kiếm tệp được xếp lại thứ hạng bởi TypeSafe
Jev, một Ask AI trả lời từ các tệp bạn gắn sao kèm nguồn, và một dòng lệnh
cho agent lập trình của bạn. Mọi ảnh chụp màn hình đều là ứng dụng thật
trên macOS, với AI được điều khiển bằng chính prompt bạn đọc được trong panel.

### 1 · Docs — mở và chỉnh sửa `.docx` với AI có thể kiểm tra lại

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs hiển thị một trang báo cáo thường niên hai cột với ảnh bìa tràn khổ, bảng KPI có nền tô, header và footer, ở mức zoom 80% với panel AI đang thu gọn"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: một trang tổng quan công ty có ảnh banner; AI đã cô đọng phần Tổng quan và chèn một mục gạch đầu dòng mới, panel đưa nút hoàn tác một cú bấm"></td>
</tr>
<tr>
<td><b>Mở tệp đúng như Word trình bày</b> — các phần nhiều cột, ảnh tràn khổ,
bảng có nền tô, header và footer, phân trang theo thước dòng của Word.
Style, comment, theo dõi thay đổi, công thức toán, mực viết tay và content
control được giữ nguyên hai chiều. Tab <b>Mailings</b> biến tài liệu thành
một mẫu trộn thư: chọn danh sách người nhận <code>.xlsx</code> hoặc
<code>.csv</code>, chèn <code>MERGEFIELD</code> thật, xem trước từng bản
ghi, rồi trộn ra một tài liệu duy nhất hoặc mỗi bản ghi một
<code>.docx</code>.</td>
<td><b>Yêu cầu AI chỉnh</b> — AI đọc những khối nó cần, viết lại phần Tổng
quan và chèn một mục gạch đầu dòng mới. Mỗi lượt AI là một bản chụp có thể
hoàn tác; bật <b>Theo dõi thay đổi</b> thì chỉnh sửa đến dưới dạng revision
theo chuẩn Word. Hỏi xin một sơ đồ tư duy thì câu trả lời là một sơ đồ
tương tác của cả tài liệu: nhánh gập mở được, thu phóng và kéo di chuyển,
bấm vào một node là hỏi tiếp, còn trích dẫn thì nhảy ngược về đúng khối mà
nó đến từ.</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` với công thức sống và biểu đồ, không phải con số dán vào

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: AI đã thêm một sheet Tổng hợp với doanh thu theo vùng và theo ngành dùng công thức SUMIF, kèm biểu đồ cột, và báo cáo 43 thay đổi đã áp dụng với nút Undo"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: được hỏi vùng nào dẫn đầu doanh thu quý 2, AI trả lời châu Âu kèm phân rã theo ngành và trích dẫn các ô đã dùng dưới dạng liên kết, cạnh sheet Đơn hàng"></td>
</tr>
<tr>
<td><b>Xây dựng</b> — từ một câu, agent thêm một sheet Tổng hợp với công thức
<code>SUMIF</code> thật theo vùng và theo ngành, chèn biểu đồ cột, và áp 43
thay đổi thành một lô hoàn tác được cùng lúc.</td>
<td><b>Hỏi nó</b> — câu hỏi về sổ tính được trả lời kèm cách suy luận và
đúng những ô đã dùng dưới dạng trích dẫn bấm được. Bên dưới: một engine
<code>.xlsx</code> Rust tự phát triển, pivot table, slicer, định dạng có
điều kiện, truy vết công thức, và ảnh nhúng trong ô dưới dạng rich value
gốc của Excel — mở lại trong Excel chúng vẫn nằm trong ô. Ghi chú của ô có thể kèm ảnh, hiển thị bên dưới cửa sổ ghi chú.</td>
</tr>
</table>

### 3 · Slides — từ một prompt thành bộ slide `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Quay lệch thời gian GenOffice Slides tạo bộ slide đầu tư Aurora Home: AI lập mạch truyện trong panel, các slide lần lượt xuất hiện trên khung vẽ, và bộ slide hoàn tất khép lại bằng lời kêu gọi đầu tư" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: slide bìa của bộ slide đầu tư Aurora Home do AI tạo trên khung vẽ, với prompt gốc một dòng và phần AI tóm tắt những gì nó đã làm trong panel"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: slide khép lại đã thiết kế của cùng bộ 11 slide, với dải ảnh thu nhỏ bên trái và panel AI tóm tắt mạch truyện"></td>
</tr>
<tr>
<td><b>Một dòng vào</b> — "Tạo bộ slide pitch đầu tư 10 slide cho Aurora
Home…". GenOffice lập mạch truyện, tra số liệu, và phác từng slide lên khung
vẽ dưới dạng <code>.pptx</code> thật.</td>
<td><b>Một bộ slide hoàn chỉnh ra</b> — mười một slide được thiết kế với
typography, hình ảnh nhất quán và lời kêu gọi hành động ở slide cuối; tiếp
tục chỉnh với master, layout, smart guide và cắt ảnh không phá hủy, hoặc
bảo panel đổi phong cách, viết lại và sắp lại thứ tự. Chèn một tệp
<code>.glb</code> và nó là một mô hình 3D thật: xoay bằng cách kéo trong
trình soạn thảo, được lưu đúng cách PowerPoint lưu 3D, và vẫn là 3D trong
PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** ghi lời thuyết trình cho bộ slide từng slide một,
có tạm dừng và tiếp tục. Lời thuyết trình cùng các mốc thời gian tự chuyển
slide mà nó đo được được lưu vào `.pptx`, và PowerPoint phát lại đúng như
vậy. Nếu muốn bộ slide được thuyết minh sẵn thay cho bạn, xem
[Slide tự thuyết trình](#narrated-video).

### 4 · PDF — chỉnh sửa chữ PDF tại chỗ, chuyển PDF sang Word ngay trên máy

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: chế độ Edit text khoanh vùng mọi khối chữ trên trang để sửa tại chỗ trong khi panel AI trả lời câu hỏi về báo cáo kèm trích dẫn trang"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs hiển thị tài liệu Word được chuyển đổi cục bộ từ PDF Helios quarterly review, mở trong tab thứ hai cạnh bản PDF gốc"></td>
</tr>
<tr>
<td><b>Sửa bên trong trang</b> — chế độ Edit text khoanh vùng mọi khối chữ
để gõ lại tại chỗ; content stream được viết lại qua PDFium với phông gốc
được giữ, không phải lớp chú thích che đậy. Hỏi AI về một báo cáo dài và
nhận câu trả lời kèm trích dẫn trang.</td>
<td><b>Chuyển đổi trên máy</b> — <b>PDF Converter → PDF to Word</b> tạo ra
<code>.docx</code> chỉnh sửa được, mở trong Docs cạnh bản gốc, giữ nguyên
tiêu đề, hàng số liệu và đoạn văn. Đích Excel và PowerPoint hoạt động như
thế; trang scan đi qua OCR của hệ điều hành.</td>
</tr>
</table>

### 5 · HTML — trình xây dựng trang web và UI bằng AI, khởi đầu từ design brief

Hãy nói trang đó dành cho việc gì và dành cho ai. AI đề xuất **design
brief** trước — hook, bảng màu, typography và các hướng phong cách — rồi
xây một tệp `.html` tự chứa duy nhất theo các token đó.

<img src="../assets/readme/html-restyle-motion.webp" alt="Quay lệch thời gian GenOffice HTML đổi phong cách trang landing Lumen: một yêu cầu Restyle trong panel biến trang Midnight Studio tối màu thành phiên bản Solar Daybreak ấm áp trong khi mọi section và toàn bộ chữ giữ nguyên vị trí" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: trang landing được tạo cho một đèn bàn năng lượng mặt theo hướng Midnight Studio tối màu, hiển thị trong bản xem trước sống với panel AI tóm tắt trang vừa xây"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="Cùng trang landing Lumen được AI đổi sang hướng Solar Daybreak ấm áp: nền giấy, tiêu đề serif và điểm nhấn màu cam, mọi section và toàn bộ chữ được giữ lại"></td>
</tr>
<tr>
<td><b>Tạo từ một prompt</b> — hero ấn tượng, thẻ tính năng, bảng giá và
form danh sách chờ cho Lumen, xây theo hướng Midnight Studio. Bấm vào phần
tử nào cũng đổi được phong cách, nhấp đúp để sửa chữ, hoặc chuyển sang chế
độ xem mã CodeMirror.</td>
<td><b>Cùng thiết kế, hướng mới</b> — một yêu cầu <b>Restyle</b> thay các
token của brief và trang theo ngay: giấy ấm, serif kiểu báo chí, điểm nhấn
cam nắng, không gì bị viết lại. Trình chiếu toàn màn hình, hoặc xuất ra PDF
hay tài liệu Word gốc chỉnh sửa được.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: giao diện dashboard cá nhân được tạo cho một designer tự do theo phong cách linen ấm, với rail bên trái, lời chào serif và bốn thẻ số liệu"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: báo cáo dữ liệu thị trường xe điện được tạo theo phong cách broadsheet, với đầu đề serif, con số nổi bật 17,3 triệu và một hàng số liệu"></td>
</tr>
<tr>
<td><b>Mockup UI</b> — mẫu "dashboard cá nhân" biến một chân dung người dùng
thành layout chạy được: rail trái, lời chào, sparkline giờ tính phí, thẻ
hoá đơn và mức sử dụng — toàn bộ là HTML thật bạn có thể đưa thẳng cho lập
trình viên.</td>
<td><b>Câu chuyện dữ liệu</b> — mẫu "báo cáo dữ liệu" dựng một trang báo
kiểu editorial: đầu đề serif, một con số tiêu đề, hàng số liệu phân tách
bằng kẻ ngang, biểu đồ SVG nhúng và chú thích phương pháp.</td>
</tr>
</table>

### 6 · Markdown — trình soạn thảo khối trên `.md` thuần, kèm Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: một đoạn đang chọn hiển thị popover Ask AI với hướng dẫn đã gõ và các chip gợi ý như Làm mượt, Ngắn gọn hơn, Mở rộng và Sửa ngữ pháp, cùng nút Gửi ngay và Thêm vào hàng đợi"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown hiển thị tài liệu ghi chú ra mắt với một bảng, một sơ đồ Mermaid và danh sách việc cần làm, với các prompt khởi đầu của panel AI bên trái"></td>
</tr>
<tr>
<td><b>Hỏi AI về một đoạn chọn</b> — chọn bất kỳ đoạn nào và một chip
<b>Ask AI</b> xuất hiện: gõ hướng dẫn hoặc chọn gợi ý, gửi ngay, hoặc xếp
hàng đợi nhiều chỉnh sửa có neo và chạy một lượt. Cửa vào giống hệt tồn tại
trong mọi ứng dụng.</td>
<td><b>Hiển thị đẹp, lưu dạng Markdown thuần</b> — tiêu đề, danh sách, bảng,
ảnh, khối mã và sơ đồ Mermaid trong trình soạn thảo khối Tiptap, ghi ngược
thành <code>.md</code> thuần, với xuất <b>Markdown → Word</b> hoàn toàn cục bộ.</td>
</tr>
</table>

**Ghi chú liên kết với nhau, theo đúng cách Obsidian làm.** `[[wiki links]]`
bấm vào là nhảy tới đúng ghi chú được nêu tên, gõ `[[` được gợi ý hoàn
thiện tên ghi chú, và `![[…]]` nhúng một ghi chú hay một ảnh ngay tại chỗ.
Panel **Backlinks** liệt kê mọi ghi chú đang trỏ tới ghi chú đang mở, và
chế độ xem **Graph** vẽ bản đồ liên kết của toàn bộ vault.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Search — tìm ra tệp trả lời được câu hỏi, với TypeSafe Jev

Mọi tệp trong thư mục làm việc của bạn được lập chỉ mục ngay trên máy: tên,
thư mục và văn bản trích xuất của các tệp Word, Excel, PowerPoint, PDF,
Markdown và HTML, trong một chỉ mục toàn văn SQLite có phân tách từ nhận
biết CJK. Bật **Jev search reranking** và 20 kết quả cục bộ hàng đầu được
phán đoán bởi [TypeSafe
Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev) — mô
hình System One trả về một điểm liên quan hiệu chuẩn cho mỗi tài liệu trong
một lần gọi thay vì sinh văn bản. Danh sách được sắp lại theo điểm đó; nếu
lời gọi thất bại hoặc quá thời gian, thứ tự cục bộ được giữ nguyên.

<img src="../assets/readme/search-jev-motion.webp" alt="Bản ghi màn hình màn hình chính GenOffice: gõ laptop refresh policy thì chính sách bộ nhớ đệm trình duyệt, kế hoạch làm mới thương hiệu và lịch làm mới dashboard đứng đầu trong khi tài liệu tiêu chuẩn trang thiết bị đứng cuối; trang Cài đặt cho thấy Jev search reranking đang bật dưới AI Media & Search với điểm cuối TypeSafe; cùng câu tìm kiếm đó sau đó hiển thị tài liệu tiêu chuẩn trang thiết bị đứng đầu với huy hiệu Jev cạnh số đếm kết quả" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Hai danh sách kết quả cho truy vấn laptop refresh policy đặt cạnh nhau: không có Jev thì lịch làm mới dashboard, kế hoạch làm mới thương hiệu và chính sách bộ nhớ đệm dẫn đầu còn tài liệu tiêu chuẩn trang thiết bị đứng thứ năm; có Jev thì tài liệu tiêu chuẩn trang thiết bị — nơi nêu chu kỳ thay thế laptop ba năm — đứng đầu"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="GenOffice Settings, trang AI Media & Search: khối Local file search với công tắc Jev search reranking, lựa chọn điểm cuối giữa OpenRouter và TypeSafe, và ô khoá API"></td>
</tr>
<tr>
<td><b>Cùng chữ, khác câu trả lời</b> — "laptop refresh policy" khớp chữ với
chữ với một chính sách bộ nhớ đệm, một kế hoạch làm mới thương hiệu và một
lịch làm mới dashboard, nên thứ hạng toàn văn đẩy chúng lên đầu. Jev đọc
đoạn trích và đưa tài liệu tiêu chuẩn trang thiết bị — tài liệu nêu chu kỳ
thay thế ba năm — lên đầu. Huy hiệu <b>Jev</b> cạnh số đếm kết quả cho biết
khi nào thứ tự đến từ mô hình.</td>
<td><b>Mặc định tắt, một công tắc để bật</b> — Settings → AI Media &
Search → Local file search. Chọn OpenRouter hoặc TypeSafe trực tiếp, dán
khoá, bấm Test connection. Chỉ khi công tắc bật, đoạn trích của các kết quả
hàng đầu mới rời khỏi máy; bản thân chỉ mục thì không bao giờ.</td>
</tr>
</table>

### 8 · Ask AI — các tệp bạn gắn sao, được trả lời kèm nguồn

Gắn sao những tệp bạn đang làm việc và **Ask AI** trên màn hình chính coi
chúng là một cơ sở tri thức. Đặt câu hỏi bằng ngôn ngữ thường ngày; agent
tìm trong các tệp đã gắn sao, đọc những tệp nó cần và trả lời với một trích
dẫn sau mỗi thông điệp. Bấm vào trích dẫn và tệp mở trong đúng ứng dụng.
Đính kèm tệp vào câu hỏi bằng cách kéo thả, dán hoặc từ menu **+** — ảnh
được đưa cho mô hình dưới dạng đầu vào thị giác — và mỗi câu hỏi được giữ
như một cuộc trò chuyện riêng: chuyển giữa chúng, tạo cuộc mới, xóa bớt,
danh sách vẫn còn sau khi khởi động lại.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Bản ghi màn hình Ask AI của GenOffice: câu hỏi tóm tắt nhanh, điều gì thúc đẩy tăng trưởng quý 3 của chúng ta và khu vực châu Á – Thái Bình Dương thể hiện ra sao, được gõ trên màn hình chính; agent đọc hai tệp đã gắn sao và trả lời với việc ra mắt Aurora X1 và mở rộng châu Á – Thái Bình Dương, mỗi thông điệp theo sau là một chip trích dẫn nêu tên báo cáo quý hoặc sổ doanh số theo vùng; bấm vào chip sổ tính mở nó trong Sheets với hàng châu Á – Thái Bình Dương được tô sáng" width="100%">

Ask AI tìm kiếm trên cùng chỉ mục toàn văn trên máy với
[Search](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
và đọc tệp theo từng trang, nên mô hình chỉ thấy các kết quả trùng và đúng
đoạn nó cần, qua nhà cung cấp bạn đã chọn. Nó cũng có thể gọi CLI
`genoffice` tích hợp sẵn để tạo thẳng các tệp; mỗi tệp hiện ra dưới dạng
một thẻ artifact dưới câu trả lời, bấm vào là mở.

### 9 · CLI — agent lập trình của bạn điều khiển GenOffice, ngay trên máy của bạn

GenOffice đi kèm dòng lệnh `genoffice` và một agent skill. Cài skill và
Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode hay
Windsurf có thể tạo, chuyển đổi, đọc và chỉnh sửa tệp Office thật qua cùng
những engine với các ứng dụng, mà không mở cửa sổ nào.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides hiển thị bộ slide Tệp Mặt Trời tám slide do một agent lập trình dựng qua dòng lệnh genoffice: slide bìa trên khung vẽ, tám ảnh thu nhỏ bên trái và panel AI đang mở" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Tám slide đã kết xuất của bộ Tệp Mặt Trời đặt cạnh nhau: bìa, dòng thời gian thăm dò, bốn con số chủ chốt, biểu đồ cột đường kính hành tinh, các hành tinh đá đối với các khổng lồ, con số 99,8% của Mặt Trời, lưới bốn hành tinh khổng lồ và những điểm cần nhớ"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice Settings, trang Integrations: skill genoffice đã cài vào Claude Code, với nút Install cạnh Codex và Cursor"></td>
</tr>
<tr>
<td><b>Một prompt cho agent của bạn</b> — "Dựng bộ slide tám phần về Hệ Mặt
Trời." Agent đọc skill, viết một style sheet, một dàn ý và đặc tả từng trang,
tạo hai bức ảnh bằng <code>genoffice image</code>, và để
<code>genoffice slides check</code> chối mọi thứ tràn hoặc chồng lấn trước
khi <code>genoffice create</code> lắp <code>.pptx</code> và
<code>slides render</code> trả về một PNG mỗi slide để xem.</td>
<td><b>Cài một lần, từ Settings → Integrations</b> — GenOffice liệt kê các
agent lập trình tìm thấy trên máy này và ghi skill vào mỗi agent bạn chọn.
Hoặc tải skill dưới dạng zip, hoặc chạy <code>npx skills add
genspark-ai/genoffice</code>. Các lệnh và toàn bộ quy trình nằm ở
<a href="#command-line-and-agent-skill">Dòng lệnh và agent skill</a>.</td>
</tr>
</table>

### 10 · MCP — cùng bộ công cụ qua Model Context Protocol

Mỗi lệnh `genoffice` cũng là một công cụ MCP. Claude Code, Claude Desktop,
Cursor và bất kỳ MCP client nào khác có thể tự chạy `genoffice mcp`, không
cần cài skill, không cần mở cửa sổ, và nhận 29 công cụ cùng các tài liệu
tham chiếu op dưới dạng resources. Một máy chủ HTTP thứ hai bên trong ứng
dụng cho phép agent dựng một tài liệu Word trong một tab trình soạn thảo
hiện rõ trong khi bạn xem.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Quay lệch thời gian Claude Code dựng một bản báo cáo đầu tư năng lượng tái tạo tám slide qua máy chủ MCP genoffice: nó tìm số liệu và ảnh, kiểm tra từng ảnh ứng viên bằng media, deck_start ghi style sheet và dàn ý, deck_page thêm từng trang đã kiểm tra, deck_build lắp .pptx và slides_render trả về ảnh của từng slide; bộ slide hoàn tất sau đó mở trong GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides hiển thị bộ slide Renewable Energy 2026 tám slide mà Claude Code dựng qua máy chủ MCP genoffice: slide bìa với ảnh trang trại gió trên khung vẽ và tám ảnh thu nhỏ bên trái"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice Settings, trang Integrations, phần MCP: lệnh claude mcp add một dòng cho Claude Code, khối JSON cho Cursor, Claude Desktop và các MCP client khác, và tuỳ chọn máy chủ HTTP cục bộ bên dưới"></td>
</tr>
<tr>
<td><b>Một prompt, 38 lần gọi công cụ, không cần shell</b> — "Dựng một bản
báo cáo đầu tư tám slide về năng lượng tái tạo năm 2026, có ảnh thật ở bìa
và ở mọi chỗ một bức ảnh giúp được." Agent kéo số liệu và ảnh bằng
<code>search</code>, hỏi <code>media</code> từng ảnh ứng viên có phải ảnh
chụp thật không, gọi <code>deck_start</code> với style sheet và dàn ý, rồi
<code>deck_page</code> mỗi slide một lần; mỗi trang được kiểm tra với dàn ý
và bảng màu trước khi được giữ, <code>deck_build</code> lắp
<code>.pptx</code>, <code>slides_audit</code> rà tràn khung,
<code>slides_render</code> trả về một PNG mỗi slide dưới dạng nội dung ảnh
mô hình xem được, và <code>deck_replace</code> sửa ba trang nó ưng chưa.</td>
<td><b>Kết nối một lần, từ Settings → Integrations</b> — sao chép dòng
<code>claude mcp add</code> cho Claude Code, hoặc khối JSON vào Cursor,
Claude Desktop hay MCP client khác. Tuỳ chọn B bật máy chủ HTTP cục bộ cho
trình soạn thảo Word hiện rõ. Cả hai được mô tả ở
<a href="#mcp-server">Máy chủ MCP</a>.</td>
</tr>
</table>

### 11 · Tệp cũ — `.doc`, `.xls` và `.ppt` từ những năm 2000 cũng mở được

Tệp `.doc` của Word 97–2003, `.xls` của Excel hoặc `.ppt` của PowerPoint được mở dưới dạng bản sao `.docx`, `.xlsx` hoặc `.pptx` đã chuyển đổi ngay trên máy của bạn; tệp gốc không bao giờ bị thay đổi. Hình ảnh, bảng, công thức, định dạng số, màu tô và bố cục đều được giữ lại. Mỗi định dạng giữ lại gì và bỏ đi gì được nêu ở mục [Tệp định dạng cũ và ODF được mở dưới dạng bản sao đã chuyển đổi](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Video tua nhanh GenOffice mở các tệp .ppt, .doc và .xls của một báo cáo thường niên giả định năm 2004, sau đó là một slide hiển thị trong PowerPoint bên cạnh bản trình bày đã chuyển đổi trong GenOffice" width="100%">

### 12 · Bảng trắng — từ một câu thành sơ đồ, và AI tiếp tục chỉnh sửa

Mô tả một hệ thống, một quy trình hoặc một nhóm, AI sẽ vẽ lên bảng thành các đối tượng bạn có thể di chuyển và đổi kiểu: lưu đồ, sơ đồ làn bơi, sơ đồ tổ chức, sơ đồ tư duy, kiến trúc phân lớp và sơ đồ tuần tự. Yêu cầu thêm lần nữa, AI sẽ đổi màu, di chuyển, nối hoặc ghi chú cho những gì đã có. Bản vẽ Visio `.vsdx` mở ra thành các đối tượng chỉnh sửa được, tệp Mermaid, draw.io và Excalidraw có thể nhập vào, và bảng xuất ra PNG, SVG, PDF hoặc Visio — hoặc chèn thẳng vào trang Docs hay slide của Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Video tua nhanh bảng trắng GenOffice: một câu trong panel AI trở thành sơ đồ kiến trúc cửa hàng trực tuyến bốn tầng; yêu cầu thứ hai tô cam đường thanh toán và thêm một ghi chú dán; sau đó bảng xuất chèn bảng vào một bản trình chiếu Slides mới" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Bảng trắng GenOffice: sơ đồ kiến trúc với đường thanh toán màu cam và một ghi chú dán, bên cạnh panel AI hiển thị các thay đổi đã áp dụng"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: bản trình chiếu mới có hình sơ đồ từ bảng trắng trên slide đầu tiên"></td>
</tr>
<tr>
<td><b>Chỉnh sửa bằng lời</b> — “Tô cam mọi thứ trên đường thanh toán và thêm một ghi chú dán bên cạnh sơ đồ.” Câu trả lời liệt kê những gì sẽ thay đổi (<i>Edit 4 · Add 1</i>) và không có gì thay đổi cho đến khi bạn áp dụng.</td>
<td><b>Từ bảng vào bản trình chiếu</b> — Export board → Insert into Slides đặt hình của bảng lên một slide. Cùng bảng điều khiển đó xuất PNG, SVG, PDF và Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Vì sao chọn GenOffice

- **Mã nguồn mở**, Apache-2.0, xây công khai trên GitHub.
- **Thuộc về bạn để chạy.** Ứng dụng gốc cho macOS, Windows và Linux; tệp
  nằm trên đĩa của bạn và mọi lần chỉnh, lưu hay chuyển đổi đều xảy ra trên
  máy của bạn.
- **Tệp Office thật.** `.docx`, `.xlsx` và `.pptx` gốc, giữ nguyên từng
  byte: những phần của tệp bạn không đụng tới được sao chép chính xác như
  chúng vốn có.
- **Một AI tự chỉnh tài liệu.** Theo dõi thay đổi trong Docs, công thức và
  biểu đồ sống trong Sheets, slide vẽ thẳng lên khung vẽ, mỗi lượt AI là
  một bản chụp hoàn tác được.
- **Mô hình của bạn, khoá của bạn.** Đăng nhập Genspark, hoặc mang khoá cho
  Claude, OpenAI, Gemini, DeepSeek và nhiều nhà cung cấp khác, gồm cả máy
  chủ mô hình cục bộ và bất kỳ điểm cuối tương thích OpenAI nào.
- **PDF được làm đúng kiểu.** Sửa chữ bên trong trang, và chuyển PDF sang
  Word, Excel hay PowerPoint ngay trên máy, với OCR hệ điều hành cho trang scan.
- **Markdown và HTML cũng thế**, cùng panel AI và xuất cục bộ ra Word.
- **Tìm kiếm tìm ra câu trả lời, không phải từ khoá.** Tìm kiếm toàn văn
  trên mọi tài liệu trong thư mục của bạn, lập chỉ mục trên máy, với tuỳ
  chọn xếp lại thứ hạng bằng TypeSafe Jev — mô hình phán đoán System One.
- **Ask AI trên toàn bộ tệp của bạn.** Gắn sao những tệp quan trọng và hỏi
  bằng ngôn ngữ thường ngày; mọi câu trả lời đều trích dẫn tệp nguồn, cách
  một cú bấm.
- **Skill.** Skill có sẵn hoặc `SKILL.md` của riêng bạn, đính kèm từ menu **+** của bất kỳ bảng AI nào.
- **Viết script được.** Dòng lệnh `genoffice`, một agent skill và một máy
  chủ MCP đặt mọi engine phục vụ Claude Code, Claude Desktop, Codex, Cursor
  và các agent khác — vẫn ngay trên máy.
- **Miễn phí**, cho cả cá nhân lẫn nhóm.

## Các backend AI

**Đăng nhập Genspark** và không có gì phải cấu hình: các lời gọi mô hình đi
qua proxy Genspark (họ Claude, GPT và Gemini) và các agent có tìm kiếm web
và ảnh, tạo ảnh, cùng phân tích ảnh/âm thanh/video.

**Hoặc mang khoá riêng của bạn.** Settings → AI liệt kê Claude, OpenAI,
Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral,
OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow,
PPIO, Command Code và OpenCode Zen/Go, cùng một ô tuỳ biến cho bất kỳ điểm cuối tương thích OpenAI nào
(base URL + khoá), kể cả máy chủ mô hình cục bộ. Search và media có nhà
cung cấp riêng theo từng khả năng dưới **AI Media & Search**: Serper,
Serply, SearchApi, Tavily, Parallel, Keenable, Exa hoặc Firecrawl cho tìm kiếm web;
OpenAI, Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax, Stability, FLUX
hoặc bất kỳ điểm
cuối ảnh tương thích OpenAI nào cho tạo ảnh và phân tích ảnh/video, cùng
DeepSeek V4.1 Flash cho phân tích ảnh.

**TypeSafe Jev** xếp lại thứ hạng tìm kiếm tệp trên màn hình chính. Dưới
**AI Media & Search → Local file search**, bật Jev search reranking và chọn
điểm cuối: [OpenRouter](https://openrouter.ai/typesafe) (mô hình
`typesafe/jev-1.13`) hoặc API của chính TypeSafe. Khoá chỉ được lưu trên
chính thiết bị này. Mặc định tính năng tắt; khi bật, đoạn trích của 20 kết
quả cục bộ hàng đầu được gửi đi để phán đoán và không gì khác rời khỏi máy.

**Parallel** hoạt động không cần tài khoản: Search MCP miễn phí của nó
(giới hạn tần suất) là tìm kiếm web mặc định khi chưa có đăng nhập
Genspark hay khoá tìm kiếm, và chạy trước bước scrape DuckDuckGo. Chọn
Parallel dưới Web search và nhập khoá
[Parallel](https://platform.parallel.ai/) để dùng Search API thay thế.
Keenable cũng không cần khoá; khoá chỉ giúp nâng giới hạn tần suất.

Toàn bộ bộ ứng dụng có giao diện sáng, tối và theo hệ thống. Giao diện chỉ
thay đổi những gì trên màn hình: xuất, in và tệp đã lưu luôn giữ màu riêng
của tài liệu.

## <a id="skills"></a>Skill

Skill là một tệp `SKILL.md` chỉ cho AI cách làm tốt một việc: báo cáo tuần, NDA, giáo án.
GenOffice đi kèm một bộ skill và nhận cả skill của bạn, cùng định dạng mà các agent lập trình dùng.

- **Cài đặt → Skill.** **Cài** một skill được đề xuất, hoặc **Nhập** một thư mục, một tệp zip hay một `SKILL.md` đơn lẻ. Không có gì chạy khi nhập. Tab **Tất cả** liệt kê toàn bộ danh mục được đề xuất ở một nơi, với mô tả theo ngôn ngữ của ứng dụng.
- **Trong trò chuyện.** Mở menu **+** cạnh ô nhập của bất kỳ bảng AI nào, chọn **Skill**, tích một cái rồi gửi. Skill chỉ đi kèm đúng tin nhắn đó.

---

## <a id="command-line-and-agent-skill"></a>Dòng lệnh và agent skill

Mọi thứ các ứng dụng làm được với một tệp, dòng lệnh `genoffice` làm được
từ terminal: soát, chuyển đổi, tạo, đọc và chỉnh sửa Word, Excel,
PowerPoint, PDF, Markdown và HTML trên cùng những engine, không giao diện.
Nó cài cùng GenOffice, không cần runtime riêng, và không bao giờ gửi tài
liệu đi đâu. Ghép với **agent skill** đi kèm, nó biến một agent lập trình
thành người thợ tài liệu tạo ra tệp Office thật thay vì các bản xấp xỉ
Markdown.

**Hoạt động với:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode và Windsurf ngay từ đầu, bất kỳ agent nào đọc được skill, và, qua
[máy chủ MCP](#mcp-server), Claude Desktop cùng mọi MCP client.

### Cài skill

| Cách                                       | Điều gì xảy ra                                                                                                                                                      |
| ------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Settings → Integrations** trong ứng dụng | Liệt kê các agent tìm thấy trên máy này; một cú bấm ghi skill vào từng agent bạn chọn. Nút **Update** xuất hiện khi một bản phát hành GenOffice mang skill mới hơn. |
| **Download as zip** trên cùng trang        | Đúng cấu trúc claude.ai, ứng dụng Claude desktop và các trợ lý khác chấp nhận như skill tải lên.                                                                    |
| `npx skills add genspark-ai/genoffice`     | Cài từ kho lưu trữ này vào bất kỳ agent tương thích skills nào.                                                                                                     |

Sau đó mở một cuộc trò chuyện mới và yêu cầu một tài liệu. Skill dạy agent
khi nào nên dùng tới `genoffice`, cách đọc tệp trước khi sửa, và cách tự
kiểm tra sản phẩm của mình.

### Quickstart từ terminal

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

Mỗi lệnh in một dòng tóm tắt, hoặc một đối tượng JSON duy nhất với `--json`.
Chỉnh sửa là nguyên tử: một op bị chối bỏ giữ nguyên tệp và trả về lỗi có
hướng dẫn. `genoffice help` liệt kê bề mặt lệnh hiện tại; tài liệu tham
chiếu đầy đủ nằm ở [packages/cli/README.md](../../packages/cli/README.md).

### Agent thực sự chạy những gì

Bộ slide Hệ Mặt Trời trong [demo](#demo) chỉ tốn một prompt trong Claude
Code. Phía sau, agent đi theo quy trình từng bước của skill và CLI kiểm tra
mỗi giai đoạn trước khi giai đoạn sau bắt đầu:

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

Không có lời gọi mô hình nào diễn ra bên trong `genoffice`: agent là người
suy nghĩ, CLI là người dựng và kiểm tra, và kết quả mở trong GenOffice hay
PowerPoint như một `.pptx` bình thường.

### <a id="mcp-server"></a>Máy chủ MCP

Các lệnh này cũng có sẵn dưới dạng công cụ
[Model Context Protocol](https://modelcontextprotocol.io), cho những trợ lý
không chạy được terminal hoặc mà bạn không muốn trao terminal. Có hai lối
vào, cả hai đều có snippet sao-chép-ngay trong **Settings → Integrations →
MCP**:

| Cách                                  | Là gì                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| ------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **A · `genoffice mcp`** (khuyến nghị) | Một máy chủ stdio trợ lý tự khởi động; GenOffice không cần mở. Một công cụ cho mỗi lệnh (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) cùng luồng deck theo giai đoạn `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Ops, spec và Markdown được truyền inline, nên client không có hệ thống tệp vẫn dùng được. |
| **B · Máy chủ HTTP cục bộ**           | Chạy bên trong ứng dụng GenOffice tại `http://127.0.0.1:3093/mcp` (Streamable HTTP, kèm SSE kiểu cũ). Các công cụ của nó điều khiển một tab trình soạn thảo Word hiện rõ: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, và bạn xem tài liệu thành hình. Mặc định tắt; bật trong cùng pane cài đặt.                                                                                                                             |
| **C · `genoffice mcp --http`**        | Bộ công cụ stdio dưới dạng máy chủ Streamable HTTP cho client trên máy khác: một container, một sandbox, một máy dùng chung trong mạng của bạn. Tệp đi cùng lời gọi: `PUT /files/<name>` tải lên một tệp và trả về URL, mọi tham số `file` nhận URL http(s), và công cụ ghi tệp trả lại dưới dạng URL tải xuống cùng, khi tệp nhỏ, các byte dưới dạng MCP resource. `--host 0.0.0.0` mở ra mạng; bind ngoài loopback bị từ chối nếu không có `--token` — các công cụ đọc và ghi tệp  |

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

Qua HTTP, mỗi phiên có một thư mục riêng, đường dẫn tương đối và thư mục
deck được phân giải bên trong nó, `open` không được cung cấp, và khi
`GENOFFICE_ALLOWED_ROOTS` chưa đặt các công cụ không thể ra khỏi kho tệp
của chính máy chủ. `render`, `convert` sang PDF và `create_pdf` vẫn khởi
một tiến trình GenOffice ẩn, nên máy chủ không giao diện cần cài ứng dụng
và một màn hình ảo (`xvfb-run`).

`genoffice` ở đây là CLI đi trong ứng dụng (trên macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; pane cài
đặt in đúng đường dẫn cho bản cài của bạn). Máy chủ mang theo hướng dẫn quy
trình riêng và cung cấp các tài liệu tham chiếu op dưới dạng resources
`genoffice://guide/*`, nên không cần skill; skill và máy chủ MCP có thể
cùng tồn tại và trợ lý tự chọn một. Tính năng đám mây (`search`, `image`,
`media`) vẫn đi qua nhà cung cấp cấu hình trong GenOffice; mọi thứ khác
chạy cục bộ, và `GENOFFICE_ALLOWED_ROOTS` giới hạn mọi công cụ trong các
thư mục bạn liệt kê.

Bộ slide năng lượng tái tạo trong [demo](#demo) là cảnh một prompt trong
Claude Code chỉ gắn đúng máy chủ MCP `genoffice` trông ra sao từ phía giao
thức:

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

Ba mươi tám lần gọi, khoảng mười ba phút, và trợ lý không hề đụng vào một
shell: số liệu, ảnh, hướng dẫn, kiểm tra và bản kết xuất đều đi như kết quả
công cụ MCP. Chỉ `search` và `media` rời khỏi máy, đến nhà cung cấp cấu
hình trong GenOffice.

## <a id="download"></a>Tải xuống

| Nền tảng                             | Yêu cầu                                               | Tải xuống                                                                                   |
| ------------------------------------ | ----------------------------------------------------- | ------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                             | [`.dmg` mới nhất (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)         |
| **macOS** — Intel (x64)              | macOS 11+                                             | [`.dmg` mới nhất (x64)](https://github.com/genspark-ai/genoffice/releases/latest)           |
| **Windows** (x64, đa số máy tính)    | Windows 10+, Intel/AMD                                | [Trình cài `-x64.exe` mới nhất](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** on Arm (ARM64)           | Windows 11 on Arm (Snapdragon X và tương tự)          | [Trình cài `-arm64.exe` mới nhất](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 trở lên)            | [`.deb` mới nhất](https://github.com/genspark-ai/genoffice/releases/latest)                 |
| **Linux** — Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [`.rpm` mới nhất](https://github.com/genspark-ai/genoffice/releases/latest)                 |
| **Linux** — các bản phân phối khác   | x86_64, glibc 2.34+, FUSE 2                           | [`.AppImage` mới nhất](https://github.com/genspark-ai/genoffice/releases/latest)            |

Mọi bản dựng đều đến từ `main`; trình cài macOS và Windows có ký số. Các
phiên bản cũ nằm trên trang
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Cài trên Linux</b></summary>

Bản deb cài bằng apt — nó kéo các phụ thuộc và thêm GenOffice vào menu
ứng dụng:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Trên Fedora / họ RHEL / openSUSE, cài bản rpm:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Bản deb và rpm còn thêm các mẫu trống cho Dolphin của KDE Plasma: bấm chuột
phải trong một thư mục → **Create New** sẽ liệt kê _GenOffice Document_,
_GenOffice Spreadsheet_ và _GenOffice Presentation_. Chúng nằm trong
`/usr/share/templates` và được gỡ cùng với gói.

AppImage chạy tại chỗ: cài runtime FUSE 2
(`sudo apt install libfuse2`; trên Ubuntu 24.04 gói tên là `libfuse2t64`),
đặt bit thực thi rồi chạy:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Trên Chromebook, các gói này chạy trong môi trường Linux (Crostini) — xem chi tiết tại [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Kiến trúc hoạt động

Bảy ứng dụng Electron — Docs, Sheets, Slides, PDF, Markdown, HTML và shell
đa tab — dùng chung một tầng engine gồm các package TypeScript thuần cộng
với một sidecar Rust cho `.xlsx`. Tệp gốc luôn là nguồn chân lý: chỉnh sửa
được áp dụng như các bản vá hẹp, và mọi thứ trình soạn thảo không đụng tới
sống sót qua vòng lưu-gỡ nguyên vẹn.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

Chuyến tham quan từng package (engine docx/pptx, `pdf2docx`, `html2docx`,
phần lõi agent và các nhà cung cấp) nằm ở
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Tệp định dạng cũ và ODF được mở dưới dạng bản sao đã chuyển đổi

Những định dạng GenOffice không ghi ngược lại được — Word cũ `.doc`/`.dot`,
Hancom `.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, PowerPoint cũ `.ppt`, và họ
OpenDocument (`.odt`, `.ott`, `.ods`, `.ots`, `.odp`, `.otp`) — là tệp nhập,
không phải tệp gốc.
Mở một tệp như vậy là chuyển đổi nó ngay trên máy của bạn thành một bản sao
`.docx`, `.xlsx` hoặc `.pptx` rồi mở bản sao đó; tệp gốc không bao giờ được
đọc lại và không bao giờ bị ghi.

- Docs và Slides hỏi trước nơi đặt bản sao (mặc định là tệp `.docx`/`.pptx`
  cùng tên nằm cạnh tệp gốc), nên mọi lần Save về sau đều ghi vào đó. Một tệp
  `.ppt` được chuyển đổi cùng master, hình dạng shape, màu tô, ảnh và định
  dạng chữ, nên bộ slide trông đúng như PowerPoint hiển thị; ghi chú, hoạt
  ảnh, hiệu ứng chuyển slide và siêu liên kết hiện chưa được mang theo.
- Sheets mở ngay sổ tính đã chuyển đổi và đưa lần Save đầu tiên qua Save As
  sang một tệp `.xlsx` mới. `.csv` là ngoại lệ: nó giữ nguyên danh tính và
  Save ghi giá trị ngược lại vào `.csv`, như Excel vẫn làm.
- Việc chuyển đổi là một chiều và có thể làm mất những tính năng định dạng
  nguồn có mà OOXML không có. `.doc`, `.ppt`, `.hwp` và các định dạng ODF
  hiện một hộp thoại xác nhận nói rõ điều đó; tích "Convert without asking
  next time" để bỏ qua nó, và "Ask before converting legacy files" trong
  Settings → General bật nó trở lại.

## Phát triển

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

Ứng dụng sheets cần thêm một toolchain Rust cho xlsx sidecar của nó
(`cargo` trên PATH); `npm run build -w @genoffice/sheets` tự biên dịch nó.
Xem [CONTRIBUTING.md](../../CONTRIBUTING.md) để biết các kiểm tra mọi thay
đổi phải qua và cách pull request được hợp nhất.

## Cộng đồng

GenOffice đang được phát triển liên tục và phản hồi của bạn định hình nó.

- **Báo lỗi hoặc đề xuất tính năng** trong
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Tham gia trò chuyện nhóm GenOffice** trên
  [GenTeam](https://genoffice.ai/join) để nói chuyện với đội ngũ và những
  người dùng khác.
- **Theo dõi [@merrickbuilds](https://x.com/merrickbuilds) trên X** để nhận
  ghi chú phát hành, demo và những gì đang được xây tiếp.
- **Gắn sao cho kho mã** nếu GenOffice hữu ích với bạn — đó là cách tốt nhất
  để ủng hộ dự án.

## Câu hỏi thường gặp

<details>
<summary><b>GenOffice có miễn phí không?</b></summary>

Có. GenOffice miễn phí và mã nguồn mở theo giấy phép Apache-2.0 — không
dùng thử, không bậc trả phí cho chính các ứng dụng.

</details>

<details>
<summary><b>GenOffice có mở được tệp Microsoft Word, Excel và PowerPoint không?</b></summary>

Có. GenOffice mở và lưu các tệp `.docx`, `.xlsx` và `.pptx` gốc. Việc lưu
giữ nguyên từng byte: những phần của tệp bạn không đụng tới được ghi lại
nguyên vẹn từng byte, nên tài liệu vẫn hoạt động bình thường trong
Microsoft Office. Các tệp cũ `.doc`/`.dot`, `.xls` và `.ppt` cũng mở được,
dưới dạng bản sao `.docx`/`.xlsx`/`.pptx` đã chuyển đổi — xem [Tệp định dạng
cũ và ODF được mở dưới dạng bản sao đã chuyển
đổi](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>GenOffice có chạy ngoại tuyến không?</b></summary>

Chỉnh sửa tài liệu hoàn toàn cục bộ — tệp không bao giờ rời máy của bạn để
được mở, sửa, lưu hay chuyển đổi. Các tính năng AI (agent, tìm kiếm, công
cụ ảnh) cần kết nối mạng, với đăng nhập Genspark hoặc khoá API mô hình của
riêng bạn.

</details>

<details>
<summary><b>GenOffice có chỉnh được tệp PDF không?</b></summary>

Có — chỉnh sửa chữ và ảnh PDF thật sự, viết lại content stream của trang
với phông gốc được giữ, không phải các chú thích che đậy.

</details>

<details>
<summary><b>GenOffice có chuyển PDF sang Word, Excel hay PowerPoint được không?</b></summary>

Có — hoàn toàn trên máy: trích xuất ký tự mức PDFium cộng phân tích bố cục
theo hình học, không dịch vụ đám mây, không tải lên. Trang scan cũng được
lo: trên macOS và Windows, OCR của hệ điều hành đọc chúng, nên chúng chuyển
thành chữ chỉnh sửa được thay vì một ảnh trang.

</details>

<details>
<summary><b>Có thể dùng mô hình AI hay khoá API riêng không?</b></summary>

Có. Ngoài đăng nhập Genspark không cần khoá, GenOffice hỗ trợ mang khoá
riêng cho Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao,
MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference,
Atlas Cloud và OpenCode Zen/Go, cùng bất kỳ điểm cuối tương thích OpenAI
nào — kể cả máy chủ mô hình cục bộ. Tìm kiếm, tạo ảnh và phân tích
ảnh/video nhận khoá riêng dưới Settings → AI Media & Search.

</details>

<details>
<summary><b>Có thể tắt panel AI không?</b></summary>

Có. Settings → AI có một công tắc **Show the AI sidebar**. Tắt đi thì mọi
trình soạn thảo đều ẩn sidebar; tài liệu mới không còn tự mở nó. Một hành
động AI tường minh — một nút trên ribbon, một mục trong menu — vẫn mở panel
cho tài liệu đó, và đóng nó lại là trở về trạng thái ẩn.

</details>

<details>
<summary><b>GenOffice có chuyển HTML sang Word được không?</b></summary>

Có — Export as Word trong ứng dụng HTML tạo ra một `.docx` gốc chỉnh sửa
được hoàn toàn trên máy. Trang được kết xuất trong Chromium tích hợp và
thu gọn thành các cấu trúc Word thật: tiêu đề, đoạn văn, danh sách, bảng,
thẻ, hàng KPI, trường form và nền trang; chỉ những phần hiển thị không có
đối tác Word (biểu đồ, icon, hộp trang trí) được nhúng dưới dạng ảnh.

</details>

<details>
<summary><b>Có thể điều khiển GenOffice từ Claude Code, Codex, Cursor hoặc một script không?</b></summary>

Có. GenOffice cài dòng lệnh `genoffice` chạy cùng những engine ở chế độ
headless: soát, chuyển đổi, tạo, đọc và chỉnh sửa tài liệu từ terminal hoặc
script, với đầu ra `--json` cho chương trình. Agent skill đi kèm dạy Claude
Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode và Windsurf cách
dùng nó; cài từ **Settings → Integrations**. Xem
[Dòng lệnh và agent skill](#command-line-and-agent-skill).

</details>

<details>
<summary><b>GenOffice có thu thập dữ liệu nào không?</b></summary>

Các bản dựng đóng gói chính thức gửi phân tích sử dụng giới hạn theo mặc
định, và bạn có thể tắt báo cáo bất cứ lúc nào dưới Settings → General.
Phân tích không bao giờ gửi nội dung tài liệu, tên tệp, đường dẫn tệp, định
danh tài khoản hay địa chỉ email. Xem [GenOffice
Privacy](../../PRIVACY.md) để biết đầy đủ các kê khai sự kiện và dữ liệu.

</details>

## Bảo mật

Xem [SECURITY.md](../../SECURITY.md) để biết tư thế bảo mật của quy trình
(cô lập renderer, kiểm định IPC, kiểm soát liên kết ngoài) và các mô hình
mối đe dọa cho nội dung do AI tạo ra.

## Lời cảm ơn

GenOffice sẽ không thể có được nếu thiếu các dự án mã nguồn mở này:

- [Electron](https://www.electronjs.org/) — runtime desktop cho mọi ứng dụng.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — lõi giao
  diện bảng tính mà Sheets mở rộng.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, đóng gói
  qua [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) —
  engine content-stream đằng sau việc chỉnh sửa chữ và ảnh PDF thật sự.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) và
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — kết xuất PDF và lắp
  ráp tài liệu.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  các trình soạn thảo khối trong Docs và Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — trình soạn thảo mã trong HTML.
- [Konva](https://konvajs.org/) — kết xuất canvas cho biểu đồ Slides và Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — số liệu định
  hình chữ cho các hệ chữ phức tạp.
- [calamine](https://github.com/tafia/calamine) và
  [IronCalc](https://github.com/ironcalc/IronCalc) — tầng đọc và tầng tính
  của sidecar xlsx Rust.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — bộ giải mã
  MicroType Express cho phông nhúng PowerPoint, được chuyển sang TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — đọc tài liệu `.hwp` nhị
  phân thành HWPX cho việc nhập Hancom; bản dựng WebAssembly của nó mang theo
  các crate Rust và bản port hwp-extract của Volexity được liệt kê trong
  thông báo bên thứ ba. "한글", "한컴", "HWP" và "HWPX" là nhãn hiệu đã đăng ký
  của Hancom Inc.; GenOffice không liên kết với Hancom.
- [React](https://react.dev/) (MIT) — tầng giao diện của mọi ứng dụng.
- [Mermaid](https://mermaid.js.org/) (MIT) và [KaTeX](https://katex.org/)
  (MIT) — sơ đồ và công thức toán trong Markdown và Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — phân tích phông cho số
  liệu bố cục và tra glyph.
- [JSZip](https://stuk.github.io/jszip/) (MIT) và
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — các tầng container OOXML và XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — bộ icon trên các ribbon.
- [electron-updater](https://www.electron.build/) (MIT) — cập nhật ngay
  trong ứng dụng.
- Các phông Liberation, Carlito, Caladea và Noto CJK (OFL/Apache-2.0) —
  phông tài liệu đóng gói sẵn.

`npm run notices` tái tạo bản tóm tắt giấy phép bên thứ ba đóng gói
(`tools/gen-third-party-notices.mjs`); mọi phụ thuộc thời gian chạy đều là
MIT/Apache-2.0/BSD-3-Clause/OFL.

## Giấy phép

GenOffice được cấp phép theo [Giấy phép Apache
2.0](../../LICENSE), với một ngoại lệ: thư mục `ee/` được dành cho các mô
đun doanh nghiệp tương lai và chịu sự điều chỉnh của [GenOffice Enterprise
License](../../ee/LICENSE).

Tên và logo GenOffice và Genspark là nhãn hiệu của Mainfunc, Inc. Giấy phép
Apache-2.0 không cấp quyền sử dụng chúng (xem mục 6); các fork nên dùng
thương hiệu riêng của mình.
