# AI 模型与设置

## 服务商与模型

模型与密钥在设置里配置（主屏左下角的账号行打开）：

![设置窗口](img/settings-general.png)

- **Genspark 官方**：登录 Genspark 账号（设备码流程）即可用，免配置。
- **自定义端点（BYOK）**：设置 ▸ AI 里为每家协议填 base URL 与 API key——OpenAI 兼容、Anthropic、Gemini、DeepSeek、DashScope(qwen) 等。key 存在本机的应用设置文件里，发送时只进请求头。 Atlas Cloud 也在内置协议之列。
- 每类能力可选不同模型：对话/生成、图像生成、图像理解（看图）。
- 图像生成除 image-01 外，还可以用 **MiniMax H3-Image** 和 **MiniMax H3-Image Highspeed**（一次编辑最多 16 张参考图）。
- **思考强度与新模型**：自定义端点支持按模型设置推理力度（含 DeepSeek）以及 OpenAI Responses 协议；服务商包括 MiniMax、SiliconFlow、PPIO、Stability AI、FLUX 和 SearchApi，模型涵盖 Hy4、Ling 3.x 与 Kimi K3.1 Pro。
- **连接测试**：保存前可测试端点连通与模型可见性。
- base URL 支持带路径与查询串（如网关地址），App 会正确拼接端点路径。

## CLI 集成（Codex 类）

- 设置里可指定本机 CLI 程序路径（支持非 ASCII 用户目录与 ~ 前缀，会自动展开）；「检测模型」会探测该 CLI 可用模型。
- 路径校验只查存在性，不限制字符集。

## 何时生效

- 模型与端点改动即时生效；正在进行的对话继续用旧配置直到下一轮。
