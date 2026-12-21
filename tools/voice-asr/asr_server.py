"""Local speech recognizer for GenOffice's experimental voice control.

Runs Whisper (MLX, Apple Silicon) behind a loopback HTTP endpoint so audio
never leaves the machine:

    POST /transcribe   body: mono PCM16, sample rate in X-Sample-Rate (default 16000)
                       X-Prompt: URL-encoded vocabulary hint (optional)
                       -> {"text": "...", "seconds": 0.5}
    GET  /health       -> {"ok": true, "model": "..."}

Usage:  python asr_server.py --model <dir or HF repo> [--port 8795] [--language zh]
"""

import argparse
import json
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote

import mlx_whisper
import numpy as np

MAX_BODY = 16000 * 2 * 60  # one minute of audio
LOCK = threading.Lock()
ARGS = None


def resample(samples, rate):
    if rate == 16000:
        return samples
    n = int(len(samples) * 16000 / rate)
    return np.interp(np.linspace(0, len(samples) - 1, n), np.arange(len(samples)), samples).astype(np.float32)


# Whisper writes fluent nonsense for noise. Its own scores tell the two apart:
# keyboard clicks and room noise scored -2..-5 (or repeated one phrase, ratio 7),
# spoken commands -0.1..-0.8 with a ratio under 1 (measured 2026-12-17).
MIN_AVG_LOGPROB = -1.2
MAX_COMPRESSION_RATIO = 2.4


def transcribe(samples, prompt):
    with LOCK:
        result = mlx_whisper.transcribe(
            samples,
            path_or_hf_repo=ARGS.model,
            language=ARGS.language or None,
            initial_prompt=prompt or None,
            condition_on_previous_text=False,
            temperature=(0.0, 0.2, 0.4, 0.6),
            compression_ratio_threshold=2.0,
        )
    kept = [
        segment["text"]
        for segment in result["segments"]
        if segment["avg_logprob"] >= MIN_AVG_LOGPROB and segment["compression_ratio"] <= MAX_COMPRESSION_RATIO
    ]
    return "".join(kept).strip()


def dump(raw, rate):
    # debugging aid: keep what the recognizer was given, to listen to a bad transcript
    import os
    import wave

    os.makedirs(ARGS.dump, exist_ok=True)
    with wave.open(os.path.join(ARGS.dump, time.strftime("%H%M%S") + f"-{int(time.time() * 1000) % 1000:03d}.wav"), "wb") as out:
        out.setnchannels(1)
        out.setsampwidth(2)
        out.setframerate(rate)
        out.writeframes(raw)


class Handler(BaseHTTPRequestHandler):
    def reply(self, code, payload):
        body = json.dumps(payload, ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def local(self):
        # a web page must not be able to reach the recognizer through the browser
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost") and not self.headers.get("Origin")

    def do_GET(self):
        if not self.local():
            return self.reply(403, {"error": "forbidden"})
        if self.path == "/health":
            return self.reply(200, {"ok": True, "model": ARGS.model})
        self.reply(404, {"error": "not found"})

    def do_POST(self):
        if not self.local():
            return self.reply(403, {"error": "forbidden"})
        if self.path != "/transcribe":
            return self.reply(404, {"error": "not found"})
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0 or length > MAX_BODY:
            return self.reply(413, {"error": "bad length"})
        raw = self.rfile.read(length)
        pcm = np.frombuffer(raw, dtype=np.int16).astype(np.float32) / 32768
        rate = int(self.headers.get("X-Sample-Rate") or 16000)
        if ARGS.dump:
            dump(raw, rate)
        started = time.time()
        text = transcribe(resample(pcm, rate), unquote(self.headers.get("X-Prompt") or ""))
        self.reply(200, {"text": text, "seconds": round(time.time() - started, 2)})

    def log_message(self, fmt, *args):
        pass


def main():
    global ARGS
    parser = argparse.ArgumentParser()
    parser.add_argument("--model", required=True)
    parser.add_argument("--port", type=int, default=8795)
    parser.add_argument("--language", default="zh")
    parser.add_argument("--dump", default="", help="directory to keep each utterance in (debugging)")
    ARGS = parser.parse_args()
    transcribe(np.zeros(16000, dtype=np.float32), "")  # load the weights before the first request
    print(f"voice-asr ready on http://127.0.0.1:{ARGS.port}", flush=True)
    ThreadingHTTPServer(("127.0.0.1", ARGS.port), Handler).serve_forever()


if __name__ == "__main__":
    main()
