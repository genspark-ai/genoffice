# AI models and settings

## Providers and models

Models and keys are configured in Settings (the account row at the bottom left of Home):

![The Settings window](img/settings-general.png)

- **Genspark hosted**: sign in (device-code flow) and use it — zero configuration.
- **Custom endpoints (BYOK)**: Settings ▸ AI takes a base URL and API key per protocol — OpenAI-compatible, Anthropic, Gemini, DeepSeek, DashScope (qwen) and more. Keys are stored in the app's settings file on this machine and sent only in request headers. Atlas Cloud is among the built-in protocols.
- A different model can be picked per capability: chat/generation, image generation, image analysis.
- **MiniMax H3-Image** and **MiniMax H3-Image Highspeed** are available for image generation alongside image-01 (up to 16 reference images for an edit).
- **Thinking effort & new models**: per-model reasoning effort (including DeepSeek) and the OpenAI Responses protocol for custom endpoints; providers such as MiniMax, SiliconFlow, PPIO, Stability AI, FLUX and SearchApi, with models including Hy4, Ling 3.x and Kimi K3.1 Pro.
- **Connection test**: verify endpoint reachability and model visibility before saving.
- Base URLs may carry a path and query string (gateway-style); endpoint paths are appended correctly.

## CLI integration (Codex-class)

- Settings accept a local CLI program path (non-ASCII home directories and a ~ prefix work; ~ is expanded automatically); Detect models probes the CLI's available models.
- Validation checks existence only — no charset restrictions.

## When changes apply

- Model and endpoint changes apply immediately; an in-flight conversation keeps the old configuration until its next turn.
