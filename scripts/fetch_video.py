#!/usr/bin/env python3
"""Fetch a reference PPT/motion video from URL or local file and inspect its stream metadata."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

def _skill_bundled(name: str) -> list[str]:
    """Locate ffmpeg/ffprobe shipped under the WorkBuddy binaries dir of the current user."""
    roots = [
        Path.home() / ".workbuddy" / "binaries" / "ffmpeg",
        Path(os.environ.get("USERPROFILE", "")) / ".workbuddy" / "binaries" / "ffmpeg",
    ]
    hits: list[str] = []
    for root in roots:
        if root.is_dir():
            hits.extend(str(p) for p in sorted(root.glob(f"*/bin/{name}.exe")))
    return hits


FFMPEG_CANDIDATES = [shutil.which("ffmpeg"), *_skill_bundled("ffmpeg")]
FFPROBE_CANDIDATES = [shutil.which("ffprobe"), *_skill_bundled("ffprobe")]


def find_bin(candidates: list[str | None], name: str) -> str:
    for c in candidates:
        if c and Path(c).exists():
            return str(Path(c))
    raise FileNotFoundError(f"Could not locate {name}. Please install {name} or add it to PATH.")


def probe_video(video_path: Path, ffprobe_bin: str) -> dict:
    cmd = [
        ffprobe_bin,
        "-v",
        "quiet",
        "-print_format",
        "json",
        "-show_format",
        "-show_streams",
        str(video_path),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=True)
    data = json.loads(res.stdout)
    vstream = next((s for s in data.get("streams", []) if s.get("codec_type") == "video"), None)
    if not vstream:
        raise RuntimeError(f"No video stream found in {video_path}")
    r_frame_rate = vstream.get("r_frame_rate", "30/1")
    num, den = (int(x) for x in r_frame_rate.split("/")) if "/" in r_frame_rate else (int(r_frame_rate), 1)
    fps = round(num / den, 3) if den else 30.0
    return {
        "file": str(video_path),
        "width": int(vstream.get("width", 0)),
        "height": int(vstream.get("height", 0)),
        "fps": fps,
        "r_frame_rate": r_frame_rate,
        "duration_s": round(float(data.get("format", {}).get("duration", vstream.get("duration", 0)) or 0), 3),
        "nb_frames": int(vstream.get("nb_frames", 0) or 0),
        "codec": vstream.get("codec_name", "unknown"),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Download or ingest reference video for PPT deconstruction.")
    parser.add_argument("source", help="Video URL or local video path")
    parser.add_argument("--case-dir", type=Path, required=True, help="Target case directory")
    parser.add_argument(
        "--cookies-from-browser",
        default="",
        help="Optional browser name for yt-dlp (e.g. edge, chrome) when platform requires login",
    )
    args = parser.parse_args()

    ffmpeg_bin = find_bin(FFMPEG_CANDIDATES, "ffmpeg")
    ffprobe_bin = find_bin(FFPROBE_CANDIDATES, "ffprobe")

    args.case_dir.mkdir(parents=True, exist_ok=True)
    src_path = Path(args.source) if len(args.source) < 260 else Path("__not_a_path__")
    target_video = args.case_dir / "source_video.mp4"

    if not (src_path.exists() and src_path.is_file()):
        # Xiaohongshu / Douyin share text often looks like
        # "【标题】 ... http://xhslink.com/a/xxxx 复制本条信息..." -> extract the URL only
        import re

        m = re.search(r"https?://[^\s，。！？、）)】\"'<>]+", args.source)
        if not m:
            print(f"[ERROR] No URL or existing file found in: {args.source}", file=sys.stderr)
            return 2
        args.source = m.group(0)
        print(f"Resolved URL: {args.source}")

    if src_path.exists() and src_path.is_file():
        if src_path.suffix.lower() == ".mp4":
            shutil.copy2(src_path, target_video)
        else:
            subprocess.run(
                [ffmpeg_bin, "-y", "-i", str(src_path), "-c:v", "libx264", "-crf", "18", "-c:a", "aac", str(target_video)],
                check=True,
            )
    else:
        out_tmpl = str(args.case_dir / "source_video.%(ext)s")
        cmd = [
            sys.executable,
            "-m",
            "yt_dlp",
            "--no-playlist",
            "--ffmpeg-location",
            str(Path(ffmpeg_bin).parent),
            "-f",
            "bv*[ext=mp4]+ba[ext=m4a]/b[ext=mp4]/b",
            "--merge-output-format",
            "mp4",
            "-o",
            out_tmpl,
        ]
        if args.cookies_from_browser:
            cmd.extend(["--cookies-from-browser", args.cookies_from_browser])
        cmd.append(args.source)

        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            print(proc.stdout)
            print(proc.stderr, file=sys.stderr)
            print(
                "\n[BLOCKED] yt-dlp failed to fetch this URL directly. "
                "Try --cookies-from-browser edge (or chrome), or download the video via browser into the case folder.",
                file=sys.stderr,
            )
            return proc.returncode

        if not target_video.exists():
            candidates = sorted(args.case_dir.glob("source_video.*"))
            if not candidates:
                raise FileNotFoundError("yt-dlp exited 0 but no source_video.* file was written.")
            if candidates[0].suffix.lower() != ".mp4":
                subprocess.run([ffmpeg_bin, "-y", "-i", str(candidates[0]), str(target_video)], check=True)
            else:
                target_video = candidates[0]

    meta = probe_video(target_video, ffprobe_bin)
    meta["source"] = args.source
    meta_path = args.case_dir / "source_meta.json"
    meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(meta, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
