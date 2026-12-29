# Bắt đầu nhanh: giao diện và những điều cơ bản

GenOffice là bộ ứng dụng văn phòng chạy hoàn toàn trên máy của bạn: một cửa sổ, một hàng thẻ, chứa bảy trình soạn thảo — Docs (xử lý văn bản), Sheets (bảng tính), Slides (trình chiếu), PDF, Markdown, HTML và Whiteboard (sơ đồ). Tập tin đều là .docx / .xlsx / .pptx / .pdf thật, hoàn toàn tương thích với Word, Excel và PowerPoint. Không cần mạng.

## Tổng quan giao diện

![Màn hình Trang chủ](img/home-screen.png)

Cửa sổ gồm ba phần:

- **Dải thẻ (phía trên)**: mỗi tập tin đang mở là một thẻ. Thẻ Trang chủ ngoài cùng bên trái luôn tồn tại và không thể đóng; các thẻ còn lại là tài liệu của bạn. Nhấp đúp vào một thẻ để đổi tên tập tin ngay tại chỗ.
- **Vùng nội dung**: trình soạn thảo (hoặc Trang chủ) thuộc thẻ đang hoạt động.
- **Dải menu**: trên dải menu hệ thống của macOS, ở trên cửa sổ trên Windows/Linux. Các menu File/Edit/View đổi theo trình soạn thảo đang hoạt động.
- **Tỷ lệ giao diện**: **Xem ▸ Phóng to giao diện / Thu nhỏ giao diện / Đặt lại mức phóng giao diện về 100%** thu phóng toàn bộ cửa sổ trong khoảng 80%–150% (⌘⌃= / ⌘⌃- / ⌘⌃0 trên macOS; ctrl+alt+= / ctrl+alt+- / ctrl+alt+0 ở nơi khác).

## Tạo tài liệu

Bất kỳ cách nào sau đây:

- Nhấp vào một thẻ tạo nhanh trong mục [Bắt đầu nhanh](help://getting-started) của **Trang chủ** (AI Docs, AI Sheets, AI Slides, ...).
- Menu **File ▸ Mới**: Docs (⌘N/ctrl+N), Sheets, Slides, Markdown, HTML hoặc PDF.
- Kéo một tập tin vào cửa sổ, hoặc nhấp đúp vào nó trong trình quản lý tập tin (nếu GenOffice là ứng dụng mặc định).

Tài liệu mới mở ra chưa có tiêu đề; tập tin trên đĩa chỉ được tạo ở lần lưu đầu tiên.

## Mở tập tin

- Menu **File ▸ Mở** (⌘O/ctrl+O) mở bộ chọn của hệ thống: .docx / .doc / .xlsx / .xls / .csv / .tsv / .pptx / .ppt / .pdf / .md / .html.
- Nhấp vào bất kỳ mục nào trong danh sách **Gần đây** của Trang chủ.
- `genoffice <file>` từ terminal cũng mở được tập tin.

## Mô hình lưu

- **Lưu thủ công**: ⌘S/ctrl+S, hoặc File ▸ Lưu / Lưu dưới dạng. Lần lưu đầu tiên sẽ hỏi vị trí và tên.
- **Tự động lưu** chỉ bật sau khi bạn đã lưu tay tập tin đó ít nhất một lần — một tập tin PDF bạn chỉ đọc sẽ không bao giờ bị ghi lại trong im lặng. Tự động lưu chạy ngay sau khi nội dung thay đổi.
- Đóng một thẻ có thay đổi chưa lưu sẽ hỏi Lưu / Bỏ / Hủy trước.
- Mọi lần ghi đều diễn ra theo kiểu nguyên tử (tập tin tạm + đổi tên), nên mất điện không thể để lại một tập tin dở dang.

## Phím tắt thường dùng

| Thao tác       | macOS | Windows / Linux |
| -------------- | ----- | --------------- |
| Tài liệu mới   | ⌘N    | ctrl+N          |
| Mở             | ⌘O    | ctrl+O          |
| Lưu            | ⌘S    | ctrl+S          |
| Đóng thẻ       | ⌘W    | ctrl+W          |
| Mở sổ tay này  | F1    | F1              |
| Thu gọn Ribbon | ⌥⌘R   | Ctrl+F1         |

**Thu gọn Ribbon** hoạt động trong mọi trình soạn thảo. Hàng thẻ vẫn còn nguyên, còn dải lệnh bên dưới sẽ ẩn đi; thẻ đang chọn kiêm luôn là nút thu gọn, nên khi Ribbon còn thu gọn thì không thẻ nào được chọn, và bấm thẻ bất kỳ sẽ đưa dải lệnh trở lại. Bấm đúp vào một thẻ cũng cho kết quả tương tự. Trạng thái bạn để lại được ghi nhớ riêng cho từng trình soạn thảo. Docs thêm mật độ trung gian: **⌥⌘K** / Ctrl+Alt+K nén dải chỉ còn biểu tượng, cũng được ghi nhớ như vậy.

Các phím tắt bên trong từng trình soạn thảo (công cụ định dạng, tìm và thay thế, thao tác bảng, ...) nằm trong chương tương ứng; Docs còn có hộp thoại phím tắt bàn phím có thể tìm kiếm (**⌘/**) (xem chương của nó).

## Các phím tắt Option+Command

Option+Command là lớp mà Word dành riêng cho các bước nhảy có cấu trúc, và GenOffice lấp đầy lớp đó theo đúng cách. Docs chiếm phần lớn, Sheets chiếm hai phím riêng để tương đương với Excel, và có một tổ hợp dùng được ở mọi nơi.

**Docs**

| Phím tắt (macOS) | Tác dụng                     | Windows / Linux    |
| ---------------- | ---------------------------- | ------------------ |
| ⌥⌘1 / ⌥⌘2 / ⌥⌘3  | Tiêu đề 1 / 2 / 3            | Ctrl+Alt+1 / 2 / 3 |
| ⌥⌘0              | Bình thường                  | Ctrl+Alt+0         |
| ⌥⌘M              | Đoạn văn                     | Ctrl+Alt+M         |
| ⌥⌘A              | Nhận xét mới                 | Ctrl+Alt+A         |
| ⌥⌘F              | Chèn chú thích cuối trang    | Ctrl+Alt+F         |
| ⌥⌘E              | Chèn chú thích cuối tài liệu | Ctrl+Alt+D         |
| ⌥⌘G              | Đi tới                       | Ctrl+G             |

Trong đó hai phím đổi trên Windows, vì lý do mà Word cũng tách chúng ra. **macOS đã giữ ⌥⌘D** — dùng để hiện và ẩn Dock — nên chèn chú thích cuối tài liệu là ⌥⌘E trên Mac và Ctrl+Alt+D ở mọi nơi khác. Còn **Đi tới** thì bỏ Alt: Ctrl+G, trong khi phím tắt bên Mac vẫn mang theo Alt.

**Sheets**, khi lưới đang có tiêu điểm

| Phím tắt (macOS) | Tác dụng   | Windows / Linux |
| ---------------- | ---------- | --------------- |
| ⌥⌘0              | Viền ngoài | Ctrl+Shift+7    |
| ⌥⌘−              | Không viền | Ctrl+Shift+−    |

Windows không phải bản viết lại của cặp phím trên Mac. Excel cho Mac trao cho Sheets **cả hai**: ⌘⇧7 và ⌥⌘0 là hai phím cho cùng một kiểu viền ngoài, nên trên Windows lệnh này vẫn giữ chỗ Ctrl+Shift vốn đã có, còn lớp Option đơn giản là không có.

Lưu ý rằng **⌥⌘0 nghĩa là Bình thường trong Docs và Viền ngoài trong Sheets**. Chúng không bao giờ xuất hiện trong cùng một trình soạn thảo, nên khi dùng không có gì xung đột, nhưng ⌥⌘0 đã bị chiếm và không dùng được làm phím tắt toàn cục.

**Mọi trình soạn thảo**: **⌥⌘R / Ctrl+F1** thu gọn Ribbon, như đã mô tả ở trên.

Như vậy ⌥⌘D vẫn còn trống để GenOffice dùng trên macOS, nếu một lệnh nào trong tương lai cần đến nó.

## Nên đọc tiếp ở đâu

- Tập tin nằm ở đâu: [Màn hình Trang chủ](help://home-screen).
- Quản lý nhiều tập tin đang mở: [Quản lý thẻ và cửa sổ](help://tabs-and-windows).
- Để AI làm việc giúp: [Bảng điều khiển trợ lý AI](help://ai-panel).
- Ngôn ngữ, chủ đề, ứng dụng mặc định: [Cài đặt, ngôn ngữ, chủ đề và tích hợp MCP](help://settings-integrations).
