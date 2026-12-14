"""video_probe_and_trim: ffprobe metadata + FFmpeg trim (lossless first)."""
from __future__ import annotations

import json
import shutil
import subprocess
from pathlib import Path

from .common import ensure_output_path, file_result


def _require(tool: str) -> str:
    found = shutil.which(tool)
    if not found:
        raise RuntimeError(f"{tool} is not installed or not on PATH")
    return found


def probe_video(input_path: str) -> dict:
    ffprobe = _require("ffprobe")
    src = Path(input_path).expanduser()
    if not src.is_file():
        raise ValueError(f"input video not found: {input_path}")
    proc = subprocess.run(
        [ffprobe, "-v", "quiet", "-print_format", "json",
         "-show_format", "-show_streams", str(src)],
        capture_output=True, text=True, timeout=60,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffprobe failed: {proc.stderr.strip()[:500]}")
    raw = json.loads(proc.stdout)
    fmt = raw.get("format", {})
    video = next((s for s in raw.get("streams", []) if s.get("codec_type") == "video"), {})
    audio = next((s for s in raw.get("streams", []) if s.get("codec_type") == "audio"), {})
    return {
        "duration_seconds": float(fmt.get("duration", 0) or 0),
        "size_bytes": int(fmt.get("size", 0) or 0),
        "bit_rate": int(fmt.get("bit_rate", 0) or 0),
        "format_name": fmt.get("format_name"),
        "video_codec": video.get("codec_name"),
        "width": video.get("width"),
        "height": video.get("height"),
        "audio_codec": audio.get("codec_name"),
    }


def video_probe_and_trim(input_path: str, start_seconds: float,
                         end_seconds: float, output_path: str,
                         lossless: bool = True) -> dict:
    ffmpeg = _require("ffmpeg")
    src = Path(input_path).expanduser()
    if not src.is_file():
        raise ValueError(f"input video not found: {input_path}")
    start, end = float(start_seconds), float(end_seconds)
    if start < 0 or end <= start:
        raise ValueError("require 0 <= start_seconds < end_seconds")
    out = ensure_output_path(
        output_path, {".mp4", ".mov", ".mkv", ".webm", ".m4v", ".avi"})
    if src.resolve() == out.resolve():
        raise ValueError("output_path must differ from input_path")

    before = probe_video(str(src))
    duration = before["duration_seconds"]
    clamped = False
    if duration and end > duration:
        end, clamped = duration, True
    if duration and start >= duration:
        raise ValueError("start_seconds is beyond the video duration")
    length = end - start

    def run(args):
        return subprocess.run(args, capture_output=True, text=True, timeout=600)

    method = "reencode"
    if lossless:
        proc = run([ffmpeg, "-y", "-ss", str(start), "-i", str(src),
                    "-t", str(length), "-c", "copy",
                    "-avoid_negative_ts", "make_zero", str(out)])
        if proc.returncode == 0 and out.is_file() and out.stat().st_size > 0:
            # Stream copy can only cut on keyframes; keep it only if the
            # resulting duration is close to what was requested.
            copied = probe_video(str(out))["duration_seconds"]
            if abs(copied - length) <= max(0.5, length * 0.1):
                method = "stream_copy_lossless"
    if method == "reencode":
        proc = run([ffmpeg, "-y", "-ss", str(start), "-i", str(src),
                    "-t", str(length), "-c:v", "libx264", "-preset", "veryfast",
                    "-crf", "20", "-c:a", "aac", "-movflags", "+faststart",
                    str(out)])
        if proc.returncode != 0:
            raise RuntimeError(f"ffmpeg trim failed: {proc.stderr.strip()[-500:]}")

    after = probe_video(str(out))
    result = file_result(out)
    result.update({
        "method": method,
        "requested_start_seconds": start,
        "requested_end_seconds": float(end_seconds),
        "effective_end_seconds": end,
        "end_clamped_to_duration": clamped,
        "source": before,
        "output": after,
    })
    return result
