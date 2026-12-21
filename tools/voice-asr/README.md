# voice-asr

A local Whisper service (Apple Silicon only, through MLX), kept for experiments.
GenOffice does not call it: voice control recognizes speech through Genspark or
an OpenAI-compatible endpoint set under Settings > General > Voice control
models, and this service does not speak that protocol.

```bash
python3 -m venv .venv && .venv/bin/pip install mlx-whisper numpy
.venv/bin/python asr_server.py --model mlx-community/whisper-large-v3-turbo
```

`--model` also takes a local directory holding the converted weights. The
service listens on `127.0.0.1:8795`.
