from __future__ import annotations

import argparse
import base64
import json
import os
import struct
import subprocess
import tempfile
import urllib.error
import urllib.request
import uuid
import wave
from pathlib import Path


def audio_duration_seconds(wav_path: Path) -> float:
    with wave.open(str(wav_path), "rb") as wav_file:
        return wav_file.getnframes() / float(wav_file.getframerate())


def write_silence_wav(output_path: Path, seconds: float, sample_rate: int = 22050) -> None:
    frame_count = max(1, int(sample_rate * seconds))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    silence = b"\x00\x00" * frame_count
    with wave.open(str(output_path), "wb") as wav_file:
        wav_file.setnchannels(1)
        wav_file.setsampwidth(2)
        wav_file.setframerate(sample_rate)
        wav_file.writeframes(silence)


def repair_streaming_wav_header(wav_path: Path) -> None:
    data = bytearray(wav_path.read_bytes())
    if len(data) < 44 or data[:4] != b"RIFF" or data[8:12] != b"WAVE":
        return
    riff_size = struct.unpack_from("<I", data, 4)[0]
    if riff_size != 0xFFFFFFFF:
        return

    offset = 12
    data_chunk_offset = None
    while offset + 8 <= len(data):
        chunk_id = data[offset : offset + 4]
        chunk_size = struct.unpack_from("<I", data, offset + 4)[0]
        if chunk_id == b"data":
            data_chunk_offset = offset
            break
        offset += 8 + chunk_size + (chunk_size % 2)

    if data_chunk_offset is None:
        return

    actual_data_size = len(data) - (data_chunk_offset + 8)
    struct.pack_into("<I", data, 4, len(data) - 8)
    struct.pack_into("<I", data, data_chunk_offset + 4, actual_data_size)
    wav_path.write_bytes(data)


def synthesize_with_sapi(
    *,
    script_path: Path,
    output_path: Path,
    text: str,
    voice: str,
    rate: int,
) -> None:
    with tempfile.NamedTemporaryFile("w", suffix=".txt", encoding="utf-8", delete=False) as temp_file:
        temp_file.write(text)
        temp_text_path = Path(temp_file.name)
    try:
        cmd = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            "-TextFile",
            str(temp_text_path),
            "-OutputFile",
            str(output_path),
            "-Voice",
            voice,
            "-Rate",
            str(rate),
        ]
        subprocess.run(cmd, check=True)
    finally:
        temp_text_path.unlink(missing_ok=True)


def synthesize_with_openai(
    *,
    output_path: Path,
    text: str,
    api_key: str,
    model: str,
    voice: str,
    instructions: str,
    base_url: str,
    timeout: int,
) -> None:
    payload = {
        "model": model,
        "voice": voice,
        "input": text,
        "response_format": "wav",
    }
    if instructions.strip():
        payload["instructions"] = instructions
    request = urllib.request.Request(
        url=base_url.rstrip("/") + "/audio/speech",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        audio_bytes = response.read()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(audio_bytes)


def synthesize_with_doubao(
    *,
    output_path: Path,
    text: str,
    app_id: str,
    access_token: str,
    voice: str,
    speed_ratio: float,
    endpoint: str,
    resource_id: str,
    timeout: int,
) -> None:
    payload = {
        "user": {
            "uid": "codex-ppt-video",
        },
        "req_params": {
            "text": text,
            "speaker": voice,
            "audio_params": {
                "format": "wav",
                "sample_rate": 24000,
            },
            "additions": json.dumps({"speed_ratio": speed_ratio}, ensure_ascii=False),
        }
    }
    request = urllib.request.Request(
        url=endpoint,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "X-Api-App-Id": app_id,
            "X-Api-Access-Key": access_token,
            "X-Api-Resource-Id": resource_id,
            "X-Api-Request-Id": str(uuid.uuid4()),
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        audio_chunks: list[bytes] = []
        for raw_line in response:
            line = raw_line.decode("utf-8", errors="ignore").strip()
            if not line or not line.startswith("data:"):
                continue
            payload_line = line[5:].strip()
            if not payload_line:
                continue
            body = json.loads(payload_line)
            code = body.get("code")
            if code not in (0, 20000000):
                raise RuntimeError(f"Doubao TTS failed: {json.dumps(body, ensure_ascii=False)}")
            audio_base64 = body.get("data")
            if audio_base64:
                audio_chunks.append(base64.b64decode(audio_base64))
        audio_bytes = b"".join(audio_chunks)
    if not audio_bytes:
        raise RuntimeError("Doubao TTS returned no audio data.")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(audio_bytes)
    repair_streaming_wav_header(output_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate per-slide narration audio.")
    parser.add_argument("--input", required=True, help="Polished notes JSON.")
    parser.add_argument("--output-dir", required=True, help="Directory for WAV files.")
    parser.add_argument("--manifest", required=True, help="Output JSON manifest with durations.")
    parser.add_argument("--engine", choices=["sapi", "openai", "doubao"], default="sapi")
    parser.add_argument("--voice", default="Microsoft Huihui Desktop")
    parser.add_argument("--rate", type=int, default=0, help="SAPI rate from -10 to 10.")
    parser.add_argument("--speed-ratio", type=float, default=1.0, help="TTS speed ratio for Doubao.")
    parser.add_argument("--model", default="gpt-4o-mini-tts", help="OpenAI TTS model.")
    parser.add_argument(
        "--instructions",
        default="",
        help="Optional OpenAI TTS voice instructions, for example speaking style guidance.",
    )
    parser.add_argument("--base-url", default="https://api.openai.com/v1", help="OpenAI API base URL.")
    parser.add_argument(
        "--doubao-endpoint",
        default="https://openspeech.bytedance.com/api/v3/tts/unidirectional/sse",
        help="Doubao big-model TTS endpoint.",
    )
    parser.add_argument("--doubao-resource-id", default="seed-tts-2.0", help="Doubao big-model resource id.")
    parser.add_argument("--timeout", type=int, default=180, help="OpenAI timeout in seconds.")
    parser.add_argument(
        "--api-key-env",
        default="OPENAI_API_KEY",
        help="Environment variable containing the OpenAI API key.",
    )
    parser.add_argument("--doubao-app-id-env", default="DOUBAO_TTS_APP_ID", help="Environment variable containing the Doubao app id.")
    parser.add_argument("--doubao-access-key-env", default="DOUBAO_TTS_ACCESS_KEY", help="Legacy fallback environment variable containing the Doubao access token.")
    args = parser.parse_args()

    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = Path(args.manifest)
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    input_items = json.loads(Path(args.input).read_text(encoding="utf-8"))

    api_key = os.environ.get(args.api_key_env) if args.engine == "openai" else None
    if args.engine == "openai" and not api_key:
        raise SystemExit(f"Environment variable {args.api_key_env} is not set.")
    doubao_app_id = os.environ.get(args.doubao_app_id_env) if args.engine == "doubao" else None
    doubao_access_key = os.environ.get(args.doubao_access_key_env) if args.engine == "doubao" else None
    doubao_access_token = os.environ.get("DOUBAO_TTS_ACCESS_TOKEN") if args.engine == "doubao" else None
    if args.engine == "doubao":
        if not doubao_app_id:
            raise SystemExit(f"Environment variable {args.doubao_app_id_env} is not set.")
        if not doubao_access_token and not doubao_access_key:
            raise SystemExit(
                "Environment variable DOUBAO_TTS_ACCESS_TOKEN is not set. "
                f"Fallback variable {args.doubao_access_key_env} is also not set."
            )

    sapi_script = Path(__file__).with_name("synthesize_sapi.ps1")
    manifest: list[dict] = []

    for item in input_items:
        slide_number = int(item["slide_number"])
        text = (item.get("polished_note") or item.get("note") or "").strip()
        if not text:
            text = " "
        output_path = output_dir / f"slide_{slide_number:02d}.wav"

        if args.engine == "sapi":
            if text.strip():
                synthesize_with_sapi(
                    script_path=sapi_script,
                    output_path=output_path,
                    text=text,
                    voice=args.voice,
                    rate=args.rate,
                )
            else:
                write_silence_wav(output_path, 1.5)
        elif args.engine == "openai":
            try:
                synthesize_with_openai(
                    output_path=output_path,
                    text=text,
                    api_key=api_key or "",
                    model=args.model,
                    voice=args.voice,
                    instructions=args.instructions,
                    base_url=args.base_url,
                    timeout=args.timeout,
                )
            except urllib.error.HTTPError as exc:
                error_body = exc.read().decode("utf-8", errors="replace")
                raise SystemExit(f"OpenAI TTS failed with HTTP {exc.code}: {error_body}") from exc
        else:
            try:
                synthesize_with_doubao(
                    output_path=output_path,
                    text=text,
                    app_id=doubao_app_id or "",
                    access_token=doubao_access_token or doubao_access_key or "",
                    voice=args.voice,
                    speed_ratio=args.speed_ratio,
                    endpoint=args.doubao_endpoint,
                    resource_id=args.doubao_resource_id,
                    timeout=args.timeout,
                )
            except urllib.error.HTTPError as exc:
                error_body = exc.read().decode("utf-8", errors="replace")
                raise SystemExit(f"Doubao TTS failed with HTTP {exc.code}: {error_body}") from exc
            except RuntimeError as exc:
                raise SystemExit(str(exc)) from exc

        manifest.append(
            {
                "slide_number": slide_number,
                "title": item.get("title", f"Slide {slide_number}"),
                "text": text,
                "audio_path": str(output_path.resolve()),
                "duration_seconds": round(audio_duration_seconds(output_path), 3),
            }
        )

    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
