# AI 模型與設定

## 服務商與模型

模型與金鑰在設定中配置（首頁左下角的帳戶列即可開啟）：

![設定視窗](img/settings-general.png)

- **Genspark 官方**：登入（裝置碼流程）即可使用——完全免設定。
- **自訂端點（BYOK）**：設定 ▸ AI 中可依協定填寫 Base URL 與 API 金鑰——OpenAI 相容、Anthropic、Gemini、DeepSeek、DashScope（qwen）等。金鑰儲存在本機的應用程式設定檔中，傳送時只放在請求標頭裡。 Atlas Cloud 也在內建協定之列。
- 不同能力可以分別挑選模型：對話／生成、圖像生成、圖像分析。
- 影像生成新增 **MiniMax H3-Image** 與 **MiniMax H3-Image Highspeed**（保留 image-01；編輯時最多可帶 16 張參考圖）。
- **思考力度與新模型**：自訂端點可依模型設定推理力度（含 DeepSeek），並支援 OpenAI Responses 協定；服務商包括 MiniMax、SiliconFlow、PPIO、Stability AI、FLUX 與 SearchApi，模型涵蓋 Hy4、Ling 3.x 與 Kimi K3.1 Pro。
- **測試連線**：在儲存前先確認端點可連線且模型可見。
- Base URL 可以帶上路徑與查詢字串（閘道形式）；端點路徑會正確地接在其後。

## CLI 整合（Codex 類）

- 設定中可指定本機 CLI 程式的路徑（非 ASCII 的家目錄與 ~ 前綴都支援，~ 會自動展開）；「偵測模型」會探測該 CLI 可用的模型。
- 路徑驗證只檢查是否存在——不限制字元集。

## 變更何時生效

- 模型與端點的變更立即生效；進行中的對話會沿用舊的設定，直到它的下一輪為止。
