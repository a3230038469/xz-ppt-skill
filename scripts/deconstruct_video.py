#!/usr/bin/env python3
"""
High-precision (0.1s / frame-level) PPT video deconstruction engine.

Measures both global frame difference and localized peak block motion so
even subtle 0.1s-0.3s intra-slide micro-animations (staggered text rises,
badge pops, progress wipes, cursor sweeps) are detected and exported as
timestamped motion strips with non-occluding difference masks below each frame.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFont


def _load_font(size: int = 16) -> ImageFont.ImageFont:
    for p in [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\consola.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]:
        if Path(p).exists():
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _longest_active_run(mask: np.ndarray, max_gap: int = 4) -> tuple[int, int] | None:
    """在 1D 布尔数组中寻找允许短暂间隙的最长连续 True 区间 [start, end)。"""
    n = len(mask)
    if n == 0 or not mask.any():
        return None
    filled = mask.copy()
    i = 0
    while i < n:
        if filled[i]:
            j = i + 1
            while j < n and filled[j]:
                j += 1
            k = j
            while k < n and not filled[k] and (k - j) <= max_gap:
                k += 1
            if k < n and filled[k]:
                filled[j:k] = True
                i = k
                continue
            i = j
        else:
            i += 1
    best_len, best_span = 0, None
    i = 0
    while i < n:
        if filled[i]:
            j = i + 1
            while j < n and filled[j]:
                j += 1
            if (j - i) > best_len:
                best_len = j - i
                best_span = (i, j)
            i = j
        else:
            i += 1
    return best_span


def _detect_crop(video_path: Path, samples: int = 32, dark_thresh: int = 20) -> tuple[tuple[int, int, int, int], bool]:
    """
    Detect true letterbox / pillarbox / split-screen dynamic playfield
    (e.g. 16:9 deck inside a 3:4 or 9:16 phone video) WITHOUT eating into a slide's own background.
    Returns (crop_box, split_screen_detected).
    """
    cap = cv2.VideoCapture(str(video_path))
    total = int(cap.get(cv2.CAP_PROP_FRAME_COUNT)) or 1
    w = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
    h = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
    stack = []
    for i in np.linspace(0, max(0, total - 1), samples).astype(int):
        cap.set(cv2.CAP_PROP_POS_FRAMES, int(i))
        ok, fr = cap.read()
        if ok:
            stack.append(cv2.cvtColor(fr, cv2.COLOR_BGR2GRAY).astype(np.int16))
    cap.release()
    if not stack:
        return (0, 0, w, h), False
    arr = np.stack(stack)  # (n, h, w)

    # 1. Pure black bars (valid on any aspect ratio)
    row_max = arr.max(axis=(0, 2))
    col_max = arr.max(axis=(0, 1))
    ys_black = np.where(row_max > dark_thresh)[0]
    xs_black = np.where(col_max > dark_thresh)[0]
    if len(ys_black) >= h * 0.25 and len(xs_black) >= w * 0.25:
        y0, y1 = int(ys_black[0]), int(ys_black[-1]) + 1
        x0, x1 = int(xs_black[0]), int(xs_black[-1]) + 1
    else:
        x0, y0, x1, y1 = 0, 0, w, h

    split_detected = False
    # 2. Split-screen / non-black phone wrappers on portrait/near-square videos (w/h < 1.25)
    if (x1 - x0) / max(1, (y1 - y0)) < 1.25:
        temporal_std = arr.std(axis=0)  # (h, w)
        row_changing = (temporal_std > 4.0).mean(axis=1) > 0.10
        v_run = _longest_active_run(row_changing, max_gap=max(4, int(h * 0.015)))
        if v_run is not None:
            cy0, cy1 = v_run
            col_changing = (temporal_std[cy0:cy1, :] > 4.0).mean(axis=0) > 0.08
            h_run = _longest_active_run(col_changing, max_gap=max(6, int(w * 0.02)))
            cx0, cx1 = h_run if h_run is not None else (x0, x1)
            cw, ch = cx1 - cx0, cy1 - cy0
            cand_ar = cw / max(1, ch)
            if 1.25 <= cand_ar <= 2.30 and (cw * ch) >= 0.12 * (w * h):
                x0, y0, x1, y1 = cx0, cy0, cx1, cy1
                split_detected = True

    if y0 < h * 0.02:
        y0 = 0
    if h - y1 < h * 0.02:
        y1 = h
    if x0 < w * 0.02:
        x0 = 0
    if w - x1 < w * 0.02:
        x1 = w
    return (x0, y0, x1, y1), split_detected


def _compute_motion_metrics(
    video_path: Path,
    crop: tuple[int, int, int, int] | None = None,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    cap = cv2.VideoCapture(str(video_path))
    if not cap.isOpened():
        raise RuntimeError(f"Cannot open video: {video_path}")

    fps = cap.get(cv2.CAP_PROP_FPS) or 30.0
    src_w = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
    src_h = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
    x0, y0, x1, y1 = crop or (0, 0, src_w, src_h)
    width, height = x1 - x0, y1 - y0

    prev_gray: np.ndarray | None = None
    metrics: list[dict[str, Any]] = []
    idx = 0

    while True:
        ret, frame = cap.read()
        if not ret:
            break
        t_ms = cap.get(cv2.CAP_PROP_POS_MSEC)
        t_s = t_ms / 1000.0 if t_ms > 0 or idx == 0 else idx / fps
        frame = frame[y0:y1, x0:x1]
        small = cv2.resize(frame, (320, 180), interpolation=cv2.INTER_AREA)
        gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY).astype(np.float32)

        if prev_gray is None:
            mean_diff = 0.0
            max_block_diff = 0.0
            active_area_pct = 0.0
        else:
            diff = np.abs(gray - prev_gray)
            mean_diff = float(np.mean(diff))
            # 16x16 block max mean diff catches small localized 0.1s animations
            blocks = diff[:176, :320].reshape(11, 16, 20, 16).mean(axis=(1, 3))
            max_block_diff = float(np.max(blocks))
            active_area_pct = float(np.mean(diff > 8.0) * 100.0)

        metrics.append(
            {
                "frame": idx,
                "t": round(t_s, 3),
                "mean_diff": round(mean_diff, 3),
                "max_block_diff": round(max_block_diff, 3),
                "active_area_pct": round(active_area_pct, 2),
            }
        )
        prev_gray = gray
        idx += 1

    cap.release()
    duration_s = round(metrics[-1]["t"] if metrics else 0.0, 3)
    meta = {
        "video": str(video_path),
        "source_width": src_w,
        "source_height": src_h,
        "crop_box": [x0, y0, x1, y1],
        "width": width,
        "height": height,
        "fps": round(fps, 3),
        "frame_count": len(metrics),
        "duration_s": duration_s,
    }
    return meta, metrics


def _segment_timeline(
    metrics: list[dict[str, Any]],
    fps: float,
    mean_thresh: float = 0.9,
    block_thresh: float = 5.5,
    merge_gap_s: float = 0.14,
    min_burst_s: float = 0.09,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    if not metrics:
        return [], []

    active = [
        (m["mean_diff"] > mean_thresh or m["max_block_diff"] > block_thresh)
        for m in metrics
    ]

    # Fill tiny gaps (< merge_gap_s) so multi-stagger waves inside one page stay grouped
    gap_frames = max(1, int(round(merge_gap_s * fps)))
    i = 0
    n = len(active)
    while i < n:
        if active[i]:
            j = i + 1
            while j < n and active[j]:
                j += 1
            # Look ahead across brief pauses
            k = j
            while k < n and not active[k] and (k - j) <= gap_frames:
                k += 1
            if k < n and active[k]:
                for z in range(j, k):
                    active[z] = True
                i = k
                continue
            i = j
        else:
            i += 1

    bursts: list[dict[str, Any]] = []
    holds: list[dict[str, Any]] = []

    def push_seg(is_act: bool, s_idx: int, e_idx: int) -> None:
        t0 = metrics[s_idx]["t"]
        t1 = metrics[e_idx]["t"]
        dur = round(max(0.0, t1 - t0), 3)
        seg_metrics = metrics[s_idx : e_idx + 1]
        if is_act:
            if dur < min_burst_s and (e_idx - s_idx + 1) < 2:
                return
            energies = [m["max_block_diff"] + m["mean_diff"] * 2.0 for m in seg_metrics]
            peak_local_idx = int(np.argmax(energies))
            peak_ratio = round(peak_local_idx / max(1, len(energies) - 1), 2)
            avg_area = round(float(np.mean([m["active_area_pct"] for m in seg_metrics])), 1)
            if peak_ratio <= 0.35:
                easing_hint = "疑似 Ease-Out（变化量前置，需看胶片确认）"
            elif peak_ratio >= 0.68:
                easing_hint = "疑似 Ease-In / 末端冲刺（需看胶片确认）"
            else:
                easing_hint = "疑似 Ease-In-Out / 匀速（需看胶片确认）"
            kind_guess = "全幅转场/大面积运动" if avg_area >= 35.0 else "页内微动效/局部编排"
            bursts.append(
                {
                    "id": len(bursts) + 1,
                    "start_frame": s_idx,
                    "end_frame": e_idx,
                    "start_s": t0,
                    "end_s": t1,
                    "duration_s": dur,
                    "avg_active_area_pct": avg_area,
                    "peak_velocity_ratio": peak_ratio,
                    "easing_hint": easing_hint,
                    "kind_guess": kind_guess,
                }
            )
        else:
            if dur >= 0.20:
                holds.append(
                    {
                        "id": len(holds) + 1,
                        "start_frame": s_idx,
                        "end_frame": e_idx,
                        "start_s": t0,
                        "end_s": t1,
                        "duration_s": dur,
                        # Pick ~75% into hold window so entrance finishes cleanly
                        "rep_frame": s_idx + int((e_idx - s_idx) * 0.75),
                    }
                )

    cur = active[0]
    start = 0
    for idx in range(1, n):
        if active[idx] != cur:
            push_seg(cur, start, idx - 1)
            cur = active[idx]
            start = idx
    push_seg(cur, start, n - 1)
    return bursts, holds


def _render_energy_chart(
    meta: dict[str, Any],
    metrics: list[dict[str, Any]],
    bursts: list[dict[str, Any]],
    holds: list[dict[str, Any]],
    out_path: Path,
) -> None:
    w, h = 1600, 420
    img = Image.new("RGB", (w, h), (18, 20, 26))
    draw = ImageDraw.Draw(img)
    font = _load_font(15)
    small_font = _load_font(12)

    pad_l, pad_r, pad_t, pad_b = 70, 30, 55, 55
    plot_w = w - pad_l - pad_r
    plot_h = h - pad_t - pad_b
    dur = max(0.01, meta["duration_s"])

    draw.text(
        (pad_l, 15),
        f"Motion Energy Timeline | {Path(meta['video']).name} | {dur:.2f}s @ {meta['fps']}fps | "
        f"{len(holds)} Static Holds, {len(bursts)} Motion Bursts",
        fill=(235, 240, 248),
        font=font,
    )

    # Highlight bursts (amber) and static holds (teal)
    for b in bursts:
        x0 = pad_l + int((b["start_s"] / dur) * plot_w)
        x1 = max(x0 + 2, pad_l + int((b["end_s"] / dur) * plot_w))
        draw.rectangle([x0, pad_t, x1, pad_t + plot_h], fill=(55, 42, 22))
        draw.text((x0 + 2, pad_t + 4), f"B{b['id']}", fill=(255, 195, 70), font=small_font)

    for hld in holds:
        x0 = pad_l + int((hld["start_s"] / dur) * plot_w)
        x1 = max(x0 + 2, pad_l + int((hld["end_s"] / dur) * plot_w))
        draw.text((x0 + 2, pad_t + plot_h - 18), f"P{hld['id']}", fill=(110, 220, 200), font=small_font)

    # Plot curves
    max_block = max([m["max_block_diff"] for m in metrics] + [10.0])
    max_mean = max([m["mean_diff"] for m in metrics] + [5.0])

    pts_block = []
    pts_mean = []
    for m in metrics:
        x = pad_l + int((m["t"] / dur) * plot_w)
        yb = pad_t + plot_h - int((m["max_block_diff"] / max_block) * (plot_h - 24))
        ym = pad_t + plot_h - int((m["mean_diff"] / max_mean) * (plot_h - 24))
        pts_block.append((x, yb))
        pts_mean.append((x, ym))

    if len(pts_block) > 1:
        draw.line(pts_block, fill=(255, 180, 60), width=2)
        draw.line(pts_mean, fill=(80, 200, 255), width=2)

    draw.rectangle([pad_l, pad_t, pad_l + plot_w, pad_t + plot_h], outline=(90, 96, 110), width=1)
    # Time ticks
    tick_step = 1 if dur <= 15 else (2 if dur <= 35 else 5)
    for sec in range(0, int(dur) + 1, tick_step):
        x = pad_l + int((sec / dur) * plot_w)
        draw.line([(x, pad_t + plot_h), (x, pad_t + plot_h + 6)], fill=(150, 160, 175), width=1)
        draw.text((x - 8, pad_t + plot_h + 10), f"{sec}s", fill=(180, 190, 205), font=small_font)

    draw.text(
        (pad_l, h - 24),
        "Orange = Localized Peak Motion (catches 0.1s micro-animations) | Blue = Global Frame Diff",
        fill=(170, 180, 195),
        font=small_font,
    )
    img.save(out_path)


_ACTIVE_CROP: tuple[int, int, int, int] | None = None


def _read_frame_at(cap: cv2.VideoCapture, frame_idx: int) -> np.ndarray | None:
    cap.set(cv2.CAP_PROP_POS_FRAMES, frame_idx)
    ok, frame = cap.read()
    if not ok:
        return None
    if _ACTIVE_CROP is not None:
        x0, y0, x1, y1 = _ACTIVE_CROP
        frame = frame[y0:y1, x0:x1]
    return frame


def _classify_bursts(
    video_path: Path,
    bursts: list[dict[str, Any]],
    holds: list[dict[str, Any]],
    layout_thresh: float = 14.0,
) -> None:
    """
    Distinguish cross-page transitions from intra-page micro-animations by
    comparing the settled frame BEFORE a burst with the settled frame AFTER it.
    Area-only heuristics mislabel Morph transitions (small moving area, but the
    page layout changes) as intra-page animation.
    """
    cap = cv2.VideoCapture(str(video_path))

    def gray_at(idx: int) -> np.ndarray | None:
        fr = _read_frame_at(cap, idx)
        if fr is None:
            return None
        return cv2.cvtColor(cv2.resize(fr, (320, 180), interpolation=cv2.INTER_AREA), cv2.COLOR_BGR2GRAY).astype(np.float32)

    def edges_of(gray: np.ndarray) -> np.ndarray:
        gx = cv2.Sobel(gray, cv2.CV_32F, 1, 0, ksize=3)
        gy = cv2.Sobel(gray, cv2.CV_32F, 0, 1, ksize=3)
        mag = cv2.magnitude(gx, gy)
        return mag > 28.0

    for b in bursts:
        prev_holds = [h for h in holds if h["end_frame"] <= b["start_frame"]]
        next_holds = [h for h in holds if h["start_frame"] >= b["end_frame"]]
        if not prev_holds and b["start_s"] < 0.35:
            b["layout_change"] = None
            b["net_changed_area_pct"] = None
            b["retained_structure_ratio"] = None
            b["kind_guess"] = "片头/首屏元素入场"
            continue

        before = prev_holds[-1]["end_frame"] if prev_holds else max(0, b["start_frame"] - 2)
        after = next_holds[0]["rep_frame"] if next_holds else (b["end_frame"] + 2)
        g0, g1 = gray_at(before), gray_at(after)
        if g0 is None or g1 is None:
            b["layout_change"] = None
            continue
        diff = np.abs(g1 - g0)
        layout_change = float(np.mean(diff))
        changed_area = float(np.mean(diff > 18.0) * 100.0)

        e0, e1 = edges_of(g0), edges_of(g1)
        # Dilate e1 by 1px to forgive tiny video compression jitter
        e1_dil = cv2.dilate(e1.astype(np.uint8), np.ones((3, 3), np.uint8)) > 0
        e0_count = int(np.sum(e0))
        retained = float(np.sum(e0 & e1_dil) / e0_count) if e0_count >= 25 else 1.0

        b["layout_change"] = round(layout_change, 2)
        b["net_changed_area_pct"] = round(changed_area, 1)
        b["retained_structure_ratio"] = round(retained, 2)

        if changed_area < 1.0:
            b["kind_guess"] = "页内往返微动效（强调/循环/呼吸）"
        elif retained >= 0.80 and b["avg_active_area_pct"] < 35.0:
            b["kind_guess"] = "页内元素入场/局部状态变化"
        elif b["avg_active_area_pct"] >= 35.0 or retained < 0.65 or layout_change >= layout_thresh or changed_area >= 35.0:
            b["kind_guess"] = "跨页转场/版面重构（含 Morph）"
        else:
            b["kind_guess"] = "页内元素入场/局部状态变化"
    cap.release()


def _detect_morph_candidates(
    video_path: Path,
    bursts: list[dict[str, Any]],
    canvas_w_in: float = 13.333,
    canvas_h_in: float = 7.5,
) -> None:
    """对中长爆发段追踪主前景母题轮廓轨迹，区分纯滚动录屏 vs 跨页 Morph 变形。"""
    cap = cv2.VideoCapture(str(video_path))
    for b in bursts:
        if b["duration_s"] < 0.30 and "转场" not in b.get("kind_guess", "") and "Morph" not in b.get("kind_guess", ""):
            b["morph_likelihood"] = "LOW"
            continue

        s_idx, e_idx = int(b["start_frame"]), int(b["end_frame"])
        sample_f = [int(round(x)) for x in np.linspace(s_idx, e_idx, 5)]
        frames_rgb: list[np.ndarray] = []
        for fi in sample_f:
            fr = _read_frame_at(cap, fi)
            if fr is not None:
                sm = cv2.resize(cv2.cvtColor(fr, cv2.COLOR_BGR2RGB), (320, 180), interpolation=cv2.INTER_AREA)
                frames_rgb.append(sm)
        if len(frames_rgb) < 3:
            b["morph_likelihood"] = "LOW"
            continue

        # 1) 判断是否为纯全幅垂直滚动（phaseCorrelate 垂直位移）
        scroll_like = False
        g_start = cv2.cvtColor(frames_rgb[0], cv2.COLOR_RGB2GRAY).astype(np.float32)
        g_mid = cv2.cvtColor(frames_rgb[len(frames_rgb) // 2], cv2.COLOR_RGB2GRAY).astype(np.float32)
        try:
            (dx_pc, dy_pc), resp = cv2.phaseCorrelate(g_start, g_mid)
            if resp > 0.35 and abs(dy_pc) >= 6.0 and abs(dx_pc) < 2.5:
                scroll_like = True
        except Exception:
            pass

        # 2) 追踪最大前景连通块质心与面积变化
        centroids: list[tuple[float, float]] = []
        areas: list[float] = []
        for fr in frames_rgb:
            border = np.concatenate([fr[:6].reshape(-1, 3), fr[-6:].reshape(-1, 3)], axis=0)
            bg = np.median(border, axis=0).astype(np.float32)
            diff = np.linalg.norm(fr.astype(np.float32) - bg[None, None, :], axis=2)
            fg = (diff > 24.0).astype(np.uint8)
            fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
            n_cc, _, stats, cents = cv2.connectedComponentsWithStats(fg, connectivity=8)
            if n_cc >= 2:
                best = int(np.argmax(stats[1:, cv2.CC_STAT_AREA])) + 1
                a_px = float(stats[best, cv2.CC_STAT_AREA])
                if a_px >= 120.0:
                    centroids.append((float(cents[best][0]) / 320.0, float(cents[best][1]) / 180.0))
                    areas.append(a_px)

        b["scroll_like"] = bool(scroll_like)
        if not scroll_like and len(centroids) >= 3:
            dx_n = centroids[-1][0] - centroids[0][0]
            dy_n = centroids[-1][1] - centroids[0][1]
            disp_pct = float(np.hypot(dx_n, dy_n) * 100.0)
            area_ratio = float(max(areas) / max(1.0, min(areas)))
            if disp_pct >= 12.0 or area_ratio >= 1.45:
                lvl = "HIGH" if (disp_pct >= 12.0 and area_ratio >= 1.35) or disp_pct >= 18.0 else "MEDIUM"
            elif disp_pct >= 8.0 or area_ratio >= 1.35:
                lvl = "MEDIUM"
            else:
                lvl = "LOW"
            b["morph_likelihood"] = lvl
            if lvl in ("HIGH", "MEDIUM"):
                b["morph_track"] = {
                    "start_pos_in": [round(centroids[0][0] * canvas_w_in, 2), round(centroids[0][1] * canvas_h_in, 2)],
                    "end_pos_in": [round(centroids[-1][0] * canvas_w_in, 2), round(centroids[-1][1] * canvas_h_in, 2)],
                    "disp_pct": round(disp_pct, 1),
                    "area_ratio": round(area_ratio, 2),
                }
        else:
            b["morph_likelihood"] = "LOW"
    cap.release()


def _export_pages_and_strips(
    video_path: Path,
    meta: dict[str, Any],
    metrics: list[dict[str, Any]],
    bursts: list[dict[str, Any]],
    holds: list[dict[str, Any]],
    out_dir: Path,
    step_s: float,
) -> None:
    pages_dir = out_dir / "02_pages"
    strips_dir = out_dir / "03_motion_strips"
    pages_dir.mkdir(parents=True, exist_ok=True)
    strips_dir.mkdir(parents=True, exist_ok=True)

    cap = cv2.VideoCapture(str(video_path))
    font = _load_font(15)
    small_font = _load_font(13)

    # 1. Static hold representative frames + Contact Sheet
    page_thumbs: list[tuple[str, Image.Image]] = []
    for hld in holds:
        fidx = hld["rep_frame"]
        frame = _read_frame_at(cap, fidx)
        if frame is None:
            continue
        rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        pil_img = Image.fromarray(rgb)
        t_val = metrics[fidx]["t"]
        fname = f"p{hld['id']:02d}_{t_val:06.2f}s.png"
        pil_img.save(pages_dir / fname)
        page_thumbs.append((f"P{hld['id']:02d} @ {t_val:.2f}s (hold {hld['duration_s']:.2f}s)", pil_img))

    if page_thumbs:
        cols = min(4, len(page_thumbs))
        rows = (len(page_thumbs) + cols - 1) // cols
        tw = 440
        th = int(tw * meta["height"] / max(1, meta["width"]))
        header_h = 28
        sheet = Image.new("RGB", (cols * tw + (cols + 1) * 12, rows * (th + header_h) + (rows + 1) * 12), (24, 26, 32))
        draw = ImageDraw.Draw(sheet)
        for idx, (label, pim) in enumerate(page_thumbs):
            r, c = divmod(idx, cols)
            x = 12 + c * (tw + 12)
            y = 12 + r * (th + header_h + 12)
            draw.text((x + 4, y + 4), label, fill=(130, 230, 210), font=small_font)
            sheet.paste(pim.resize((tw, th), Image.Resampling.LANCZOS), (x, y + header_h))
        sheet.save(out_dir / "02_pages_contact_sheet.jpg", quality=92)

    # 2. High-density 0.1s motion strips with clean diff masks below each frame
    fps = meta["fps"]
    for b in bursts:
        s_idx = max(0, b["start_frame"] - 1)
        e_idx = min(len(metrics) - 1, b["end_frame"] + 1)
        # Adaptive tighter sampling if burst is ultra-short (< 0.45s)
        local_step = min(step_s, 0.06) if b["duration_s"] < 0.45 else step_s
        frame_step = max(1, int(round(local_step * fps)))

        sample_indices = list(range(s_idx, e_idx + 1, frame_step))
        if sample_indices[-1] != e_idx:
            sample_indices.append(e_idx)
        # Cap super long bursts at 22 frames per strip by adjusting step slightly
        if len(sample_indices) > 22:
            sample_indices = [
                int(round(x))
                for x in np.linspace(s_idx, e_idx, 20)
            ]

        tw = 360
        th = int(tw * meta["height"] / max(1, meta["width"]))
        diff_h = int(th * 0.48)
        head_h = 46
        pad = 8
        cols = min(6, len(sample_indices))
        rows = (len(sample_indices) + cols - 1) // cols

        cell_h = head_h + th + diff_h + 10
        canvas = Image.new(
            "RGB",
            (cols * tw + (cols + 1) * pad, rows * cell_h + 52),
            (18, 20, 25),
        )
        draw = ImageDraw.Draw(canvas)
        draw.text(
            (pad, 10),
            f"Burst #{b['id']:02d} | {b['start_s']:.2f}s -> {b['end_s']:.2f}s (dur={b['duration_s']:.2f}s) | "
            f"{b['kind_guess']} | {b['easing_hint']}",
            fill=(255, 205, 90),
            font=font,
        )

        prev_small: np.ndarray | None = None
        for idx_in_strip, fidx in enumerate(sample_indices):
            frame = _read_frame_at(cap, fidx)
            if frame is None:
                continue
            rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            small_rgb = cv2.resize(rgb, (tw, th), interpolation=cv2.INTER_AREA)
            small_gray = cv2.cvtColor(small_rgb, cv2.COLOR_RGB2GRAY).astype(np.float32)

            if prev_small is None:
                diff_vis = np.zeros((diff_h, tw, 3), dtype=np.uint8) + 28
            else:
                d = np.abs(small_gray - prev_small)
                d_norm = np.clip((d - 6.0) * 6.0, 0, 255).astype(np.uint8)
                d_resized = cv2.resize(d_norm, (tw, diff_h), interpolation=cv2.INTER_AREA)
                diff_vis = np.zeros((diff_h, tw, 3), dtype=np.uint8)
                diff_vis[:, :, 1] = d_resized  # Green/Cyan channel for moving pixels
                diff_vis[:, :, 2] = d_resized
                diff_vis[:, :, 0] = (d_resized * 0.2).astype(np.uint8)
            prev_small = small_gray

            r, c = divmod(idx_in_strip, cols)
            x = pad + c * (tw + pad)
            y = 44 + r * cell_h
            t_cur = metrics[fidx]["t"]
            dt_ms = round((t_cur - b["start_s"]) * 1000)
            draw.text(
                (x + 4, y + 4),
                f"t={t_cur:.2f}s (+{dt_ms}ms) | area={metrics[fidx]['active_area_pct']:.1f}%",
                fill=(220, 230, 242),
                font=small_font,
            )
            canvas.paste(Image.fromarray(small_rgb), (x, y + 26))
            canvas.paste(Image.fromarray(diff_vis), (x, y + 26 + th + 4))

        out_strip = strips_dir / f"burst_{b['id']:02d}_{b['start_s']:05.2f}s-{b['end_s']:05.2f}s.jpg"
        canvas.save(out_strip, quality=90)

    cap.release()


def _write_skeleton_md(
    meta: dict[str, Any],
    bursts: list[dict[str, Any]],
    holds: list[dict[str, Any]],
    out_dir: Path,
) -> None:
    lines = [
        f"# 逐帧级动态拉片底稿：{Path(meta['video']).name}",
        "",
        f"> 视频规格：{meta['width']}×{meta['height']} | {meta['fps']} fps | 总时长 **{meta['duration_s']:.2f}s**",
        f"> 自动侦测：**{len(holds)} 个稳定停留窗**（`02_pages/`）、**{len(bursts)} 段动态爆发窗**（`03_motion_strips/`）",
        "",
        "## 一、全片静动节奏骨架（客观测量数据）",
        "",
        "| 片段类型 | 编号 | 起止时间 | 时长 | 性质/缓动初判 | 对应资产 |",
        "|---|---|---|---:|---|---|",
    ]
    timeline = [(b["start_s"], "burst", b) for b in bursts] + [(h["start_s"], "hold", h) for h in holds]
    timeline.sort(key=lambda x: x[0])
    for _, kind, obj in timeline:
        if kind == "hold":
            lines.append(
                f"| 稳定停留 | P{obj['id']:02d} | {obj['start_s']:.2f}s–{obj['end_s']:.2f}s | {obj['duration_s']:.2f}s | 页面稳态 | `02_pages/p{obj['id']:02d}_...` |"
            )
        else:
            lines.append(
                f"| 运动爆发 | B{obj['id']:02d} | {obj['start_s']:.2f}s–{obj['end_s']:.2f}s | {obj['duration_s']:.2f}s | {obj['kind_guess']} · {obj['easing_hint']} | `03_motion_strips/burst_{obj['id']:02d}_...` |"
            )

    lines.extend(
        [
            "",
            "## 二、0.1 秒级微运动编排拆解（请结合 `03_motion_strips/` 胶片逐段填入）",
            "",
            "> 阅读提示：每张 Strip 上方为真实画面，下方青色亮区为该 0.10s 窗口内真实发生位移/变形的像素区域。",
            "",
        ]
    )
    for b in bursts:
        lines.extend(
            [
                f"### B{b['id']:02d}（{b['start_s']:.2f}s → {b['end_s']:.2f}s，历时 {b['duration_s']:.2f}s）",
                f"- **机器测量初判：** {b['kind_guess']}｜速度峰值位于区间 `{b['peak_velocity_ratio']*100:.0f}%` 处（{b['easing_hint']}）｜平均变动面积 `{b['avg_active_area_pct']:.1f}%`",
            ]
        )
        if b.get("morph_likelihood") in ("HIGH", "MEDIUM") and b.get("morph_track"):
            mt = b["morph_track"]
            lines.append(
                f"- ⚠️ **疑似 Morph 跨页母题联动（{b['morph_likelihood']}）：** 主轮廓轨迹 "
                f"`{mt['start_pos_in']}` → `{mt['end_pos_in']}`in（位移 `{mt['disp_pct']}%`，缩放 `{mt['area_ratio']}×`）。"
                "请肉眼核对 `03_motion_strips` 并用 `kind=\"custom_shape\"` + `morph_anchor` 复刻，禁止无脑降级 push/fade！"
            )
        lines.extend(
            [
                "- **领舞主角（Lead）与起止态：** [待观察填充]",
                "- **伴舞/错峰次序（Stagger Δt）与静止锚点：** [待观察填充，精确到 0.05–0.1s]",
                "- **运动物理学与设计意图（为什么用这个动画）：** [待推理填充]",
                "- **PowerPoint 原生可复刻解法：** [Morph / 自定义路径+淡入+decel / 擦除等]",
                "",
            ]
        )

    (out_dir / "04_breakdown_skeleton.md").write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="0.1s-level PPT video deconstruction.")
    parser.add_argument("video", type=Path, help="Input video file")
    parser.add_argument("--out-dir", type=Path, default=None, help="Output directory")
    parser.add_argument("--step", type=float, default=0.10, help="Sampling step in seconds (default 0.10)")
    parser.add_argument("--mean-thresh", type=float, default=0.9, help="Global mean diff threshold")
    parser.add_argument("--block-thresh", type=float, default=5.5, help="Local 16x16 block diff threshold")
    parser.add_argument("--no-crop", action="store_true", help="Disable automatic letterbox/pillarbox cropping")
    parser.add_argument("--crop", type=str, default=None, help="Manual crop x0,y0,x1,y1 in pixels")
    args = parser.parse_args()

    out_dir = args.out_dir or (args.video.parent / "breakdown")
    out_dir.mkdir(parents=True, exist_ok=True)

    global _ACTIVE_CROP
    split_detected = False
    if args.crop:
        parts = [int(x.strip()) for x in args.crop.split(",") if x.strip()]
        if len(parts) != 4:
            raise SystemExit("--crop 必须为 x0,y0,x1,y1 四个整数")
        crop = (parts[0], parts[1], parts[2], parts[3])
    elif args.no_crop:
        crop = None
    else:
        crop, split_detected = _detect_crop(args.video)
    _ACTIVE_CROP = crop

    meta, metrics = _compute_motion_metrics(args.video, crop)
    meta["split_screen_detected"] = split_detected
    bursts, holds = _segment_timeline(
        metrics,
        meta["fps"],
        mean_thresh=args.mean_thresh,
        block_thresh=args.block_thresh,
    )
    _classify_bursts(args.video, bursts, holds)
    _detect_morph_candidates(args.video, bursts)
    _render_energy_chart(meta, metrics, bursts, holds, out_dir / "01_motion_energy.png")
    _export_pages_and_strips(args.video, meta, metrics, bursts, holds, out_dir, args.step)
    _write_skeleton_md(meta, bursts, holds, out_dir)

    summary = {
        "meta": meta,
        "bursts": bursts,
        "holds": holds,
    }
    (out_dir / "04_motion_timeline.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"Deconstructed {args.video.name}: {len(holds)} holds, {len(bursts)} bursts -> {out_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
