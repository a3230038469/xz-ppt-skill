#!/usr/bin/env python3
"""
Verify PPTX decks using the locally installed Microsoft PowerPoint COM API:
  1. Check clean open (no repair/corruption).
  2. Export all slides to high-res PNGs for static aesthetic review.
  3. Export real MP4 video with Morph & animations (CreateVideo) for 0.1s motion review.
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

_PS_SCRIPT = r"""
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
[Console]::InputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$pptxPath = [Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_PPTX")
$slidesDir = [Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_SLIDES")
$videoOut = [Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_VIDEO")
$defaultSec = [int][Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_DEFAULT_SEC")
$vertRes = [int][Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_RES")
$fps = [int][Environment]::GetEnvironmentVariable("XIANGZI_VERIFY_FPS")

$pp = $null
$pres = $null
$owns = $false

try {
    try {
        $pp = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    } catch {
        $pp = New-Object -ComObject PowerPoint.Application
        $owns = $true
    }
    $pp.DisplayAlerts = 1 # ppAlertsNone

    $pres = $pp.Presentations.Open($pptxPath, $true, $false, $false) # ReadOnly, Untitled=false, WithWindow=false
    Write-Host ("OPEN_OK slides={0} width={1} height={2}" -f $pres.Slides.Count, $pres.PageSetup.SlideWidth, $pres.PageSetup.SlideHeight)

    if ($slidesDir) {
        New-Item -ItemType Directory -Path $slidesDir -Force | Out-Null
        for ($i = 1; $i -le $pres.Slides.Count; $i++) {
            $outPng = Join-Path $slidesDir ("slide_{0:D2}.png" -f $i)
            $pres.Slides.Item($i).Export($outPng, "PNG", 1920, 1080)
        }
        Write-Host ("SLIDES_EXPORTED count={0} dir={1}" -f $pres.Slides.Count, $slidesDir)
    }

    if ($videoOut) {
        $parentDir = Split-Path -Parent $videoOut
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
        if (Test-Path $videoOut) { Remove-Item $videoOut -Force }
        $pres.CreateVideo($videoOut, $true, $defaultSec, $vertRes, $fps, 85)
        $deadline = (Get-Date).AddMinutes(10)
        while ($pres.CreateVideoStatus -eq 1) { # ppMediaTaskStatusInProgress
            if ((Get-Date) -gt $deadline) { throw "CreateVideo timed out after 10 minutes." }
            Start-Sleep -Milliseconds 500
        }
        if ($pres.CreateVideoStatus -ne 3) { # ppMediaTaskStatusDone
            throw ("CreateVideo failed with status={0}" -f $pres.CreateVideoStatus)
        }
        Write-Host ("VIDEO_EXPORTED path={0}" -f $videoOut)
    }
}
finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pres) } catch {}
    }
    if ($null -ne $pp) {
        if ($owns) {
            try { $pp.Quit() } catch {}
        }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify PPTX via real Microsoft PowerPoint.")
    parser.add_argument("pptx", type=Path, help="Path to .pptx file")
    parser.add_argument("--slides-dir", type=Path, default=None, help="Directory to export slide PNGs")
    parser.add_argument("--video-out", type=Path, default=None, help="Path to export real .mp4 video")
    parser.add_argument("--default-sec", type=int, default=2, help="Default seconds per slide if untimed")
    parser.add_argument("--res", type=int, default=720, help="Video vertical resolution (e.g. 720 or 1080)")
    parser.add_argument("--fps", type=int, default=30, help="Video FPS")
    parser.add_argument("--deconstruct", action="store_true", help="Also run deconstruct_video.py on exported mp4")
    parser.add_argument("--audit", action="store_true", help="Run visual_audit.py on exported slide PNGs (contact_sheet + audit report)")
    parser.add_argument("--orig-dir", type=Path, default=None, help="Optional original slide images dir for --audit comparison")
    parser.add_argument("--manifest", type=Path, default=None, help="Optional *_manifest.json path for --audit")
    args = parser.parse_args()

    pptx_abs = args.pptx.resolve()
    if not pptx_abs.exists():
        print(f"File not found: {pptx_abs}", file=sys.stderr)
        return 1

    slides_dir = args.slides_dir
    if args.audit and slides_dir is None:
        slides_dir = pptx_abs.parent / "verify" / "slides"

    env = os.environ.copy()
    env["XIANGZI_VERIFY_PPTX"] = str(pptx_abs)
    env["XIANGZI_VERIFY_SLIDES"] = str(slides_dir.resolve()) if slides_dir else ""
    env["XIANGZI_VERIFY_VIDEO"] = str(args.video_out.resolve()) if args.video_out else ""
    env["XIANGZI_VERIFY_DEFAULT_SEC"] = str(args.default_sec)
    env["XIANGZI_VERIFY_RES"] = str(args.res)
    env["XIANGZI_VERIFY_FPS"] = str(args.fps)

    proc = subprocess.run(
        ["powershell", "-NoProfile", "-Command", _PS_SCRIPT],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if proc.stdout:
        print(proc.stdout.strip())
    if proc.stderr:
        print(proc.stderr.strip(), file=sys.stderr)
    if proc.returncode != 0:
        return proc.returncode

    if args.audit and slides_dir is not None:
        audit_script = Path(__file__).resolve().parent / "visual_audit.py"
        cmd = [sys.executable, str(audit_script), str(slides_dir.resolve())]
        if args.orig_dir:
            cmd.extend(["--orig-dir", str(args.orig_dir.resolve())])
        manifest_p = args.manifest
        if manifest_p is None:
            auto_m = pptx_abs.with_name(f"{pptx_abs.stem}_manifest.json")
            if auto_m.exists():
                manifest_p = auto_m
        if manifest_p and manifest_p.exists():
            cmd.extend(["--manifest", str(manifest_p.resolve())])
        subprocess.run(cmd, check=True)

    if args.deconstruct and args.video_out and args.video_out.exists():
        decon_script = Path(__file__).resolve().parent / "deconstruct_video.py"
        subprocess.run(
            [sys.executable, str(decon_script), str(args.video_out.resolve()), "--out-dir", str(args.video_out.parent / "verify_breakdown")],
            check=True,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
