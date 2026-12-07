#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
页面骨架与文字块探测器
======================
批量提取每页 PPT 截图中文字块的像素 bbox 与 16:9 英寸坐标：
- 同时支持「浅底深字（dark_on_light）」与「深底浅字（light_on_dark）」局部对比度检测
- 自动区分「横排（horizontal）」与「竖排（vertical）」文本块（含单列竖排与多列古诗竖排）
- 附带逐页与全册分辨率体检摘要（标出 <600px / <400px 风险页与等效 DPI）
- 全程 Windows 中文路径安全

用法：
    python analyze_pages.py <页目录> [起始页] [结束页]
    python analyze_pages.py <页目录> 1 19 --out bbox_summary.json
"""
from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
from pathlib import Path
from typing import Any

import cv2
import numpy as np

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

W_IN, H_IN = 13.333, 7.5
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}


def imread_unicode(path: Path) -> np.ndarray | None:
    """Windows 中文路径安全读图。"""
    try:
        data = np.fromfile(str(path), dtype=np.uint8)
        if data.size == 0:
            return None
        return cv2.imdecode(data, cv2.IMREAD_COLOR)
    except Exception:  # noqa: BLE001
        return None


def _page_index(path: Path, fallback: int) -> int:
    m = re.search(r"(\d+)", path.stem)
    return int(m.group(1)) if m else fallback


def _resolution_health(w: int, h: int, w_in: float = W_IN) -> dict[str, Any]:
    dpi = round(w / max(1e-6, w_in), 1)
    ar = round(w / max(1.0, float(h)), 3)
    if w >= 1200:
        tier, advice = "high", "高清，坐标与细节可靠"
    elif w >= 600:
        tier, advice = "medium", "中清，适合反推版式骨架（±5~10px 误差）"
    elif w >= 400:
        tier, advice = "low", "低清缩略图，仅作宏观布局参考，禁止直接裁切位图素材"
    else:
        tier, advice = "critical", "极低清(<400px)，坐标误差大且严禁抠图，必须重新生图或矢量化"
    return {
        "width_px": w,
        "height_px": h,
        "dpi": dpi,
        "aspect_ratio": ar,
        "tier": tier,
        "advice": advice,
    }


def _extract_stroke_masks(
    img: np.ndarray,
    min_stroke_contrast: int = 40,
) -> tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """多尺度 Black-Hat / Top-Hat + 局部背景差分，同时提取浅底深字与深底浅字笔画。"""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    k_small = max(9, int(round(h * 0.032)) | 1)
    k_med = max(19, int(round(h * 0.075)) | 1)
    se_s = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k_small, k_small))
    se_m = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k_med, k_med))

    bh_s = cv2.morphologyEx(gray, cv2.MORPH_BLACKHAT, se_s)
    bh_m = cv2.morphologyEx(gray, cv2.MORPH_BLACKHAT, se_m)
    th_s = cv2.morphologyEx(gray, cv2.MORPH_TOPHAT, se_s)
    th_m = cv2.morphologyEx(gray, cv2.MORPH_TOPHAT, se_m)

    dark_resp = np.maximum(bh_s, (bh_m.astype(np.float32) * 0.85).astype(np.uint8))
    light_resp = np.maximum(th_s, (th_m.astype(np.float32) * 0.85).astype(np.uint8))

    # 局部均值背景校验：过滤纯色大块四角产生的假响应
    k_loc = max(15, int(round(h * 0.055)) | 1)
    loc_bg = cv2.GaussianBlur(gray, (k_loc, k_loc), 0).astype(np.int16)
    g16 = gray.astype(np.int16)

    dark_mask = ((dark_resp >= min_stroke_contrast) & ((loc_bg - g16) >= 16)).astype(np.uint8) * 255
    light_mask = ((light_resp >= min_stroke_contrast) & ((g16 - loc_bg) >= 16)).astype(np.uint8) * 255

    def clean_strokes(mask: np.ndarray) -> np.ndarray:
        num, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
        out = np.zeros_like(mask)
        min_px = max(4, int((w * h) * 0.000008))
        max_cc_w = int(w * 0.35)
        max_cc_h = int(h * 0.35)
        for i in range(1, num):
            cw = int(stats[i, cv2.CC_STAT_WIDTH])
            ch = int(stats[i, cv2.CC_STAT_HEIGHT])
            area = int(stats[i, cv2.CC_STAT_AREA])
            if area < min_px:
                continue
            # 过滤长细分隔线与细框线
            if (cw > w * 0.20 and ch <= max(5, int(h * 0.014))) or (
                ch > h * 0.22 and cw <= max(5, int(w * 0.010))
            ):
                continue
            # 过滤大块插图/色块连通域
            if cw > max_cc_w or ch > max_cc_h or area > w * h * 0.04:
                continue
            out[labels == i] = 255
        return out

    return gray, clean_strokes(dark_mask), clean_strokes(light_mask), dark_resp, light_resp


def _verify_polarity(
    gray: np.ndarray,
    x: int,
    y: int,
    cw: int,
    ch: int,
    stroke_crop: np.ndarray,
    expected_polarity: str,
) -> tuple[bool, float]:
    """用外圈局部底色中值与笔画中值做极性确认，消除跨极性重影。"""
    h, w = gray.shape[:2]
    pad = max(4, min(10, int(min(cw, ch) * 0.25)))
    ox0, oy0 = max(0, x - pad), max(0, y - pad)
    ox1, oy1 = min(w, x + cw + pad), min(h, y + ch + pad)
    ring_mask = np.ones((oy1 - oy0, ox1 - ox0), dtype=bool)
    ring_mask[(y - oy0):(y - oy0 + ch), (x - ox0):(x - ox0 + cw)] = False
    ring_vals = gray[oy0:oy1, ox0:ox1][ring_mask]
    if ring_vals.size == 0:
        return True, 0.0
    bg_luma = float(np.median(ring_vals))
    fg_vals = gray[y:y + ch, x:x + cw][stroke_crop > 0]
    if fg_vals.size == 0:
        return False, 0.0
    fg_luma = float(np.median(fg_vals))
    signed_diff = fg_luma - bg_luma
    if expected_polarity == "dark_on_light":
        return (signed_diff <= -20.0 and bg_luma >= 85.0), abs(signed_diff)
    return (signed_diff >= 20.0 and bg_luma <= 185.0), abs(signed_diff)


def _classify_orientation(stroke_crop: np.ndarray) -> str:
    """结合宽高比、X/Y 投影行距/列距空谷、相邻字形位移向量判断横排或竖排。"""
    ch, cw = stroke_crop.shape[:2]
    ar = cw / max(1.0, float(ch))
    if ar >= 2.2:
        return "horizontal"
    if ar <= 0.45:
        return "vertical"

    bin_m = (stroke_crop > 0).astype(np.uint8)
    row_prof = bin_m.mean(axis=1)
    col_prof = bin_m.mean(axis=0)
    r_empty = float((row_prof < 0.025).mean())
    c_empty = float((col_prof < 0.025).mean())

    def count_runs(prof: np.ndarray, thr: float, min_run: int) -> int:
        runs = 0
        cur = 0
        for v in prof >= thr:
            if v:
                cur += 1
            else:
                if cur >= min_run:
                    runs += 1
                cur = 0
        if cur >= min_run:
            runs += 1
        return runs

    h_lines = count_runs(row_prof, 0.025, max(2, int(ch * 0.02)))
    v_cols = count_runs(col_prof, 0.025, max(2, int(cw * 0.02)))

    num, _, stats, cents = cv2.connectedComponentsWithStats(bin_m, connectivity=8)
    pts = [(cents[i][0], cents[i][1]) for i in range(1, num) if stats[i, cv2.CC_STAT_AREA] >= 4]
    h_links, v_links = 0, 0
    if 3 <= len(pts) <= 400:
        arr = np.array(pts, dtype=np.float32)
        for i in range(len(arr)):
            d = arr - arr[i]
            dist = np.hypot(d[:, 0], d[:, 1])
            dist[i] = 1e9
            for j in np.argsort(dist)[:2]:
                dx, dy = abs(float(d[j, 0])), abs(float(d[j, 1]))
                if dx > dy * 1.4:
                    h_links += 1
                elif dy > dx * 1.4:
                    v_links += 1

    v_score = c_empty * 2.5 + (0.35 if v_cols >= 2 and c_empty > r_empty + 0.05 else 0.0)
    h_score = r_empty * 2.5 + (0.35 if h_lines >= 2 and r_empty > c_empty + 0.05 else 0.0)
    if h_links + v_links > 0:
        tot = h_links + v_links
        v_score += (v_links / tot) * 1.2
        h_score += (h_links / tot) * 1.2
    if ar < 0.85:
        v_score += 0.25
    elif ar > 1.25:
        h_score += 0.25
    return "vertical" if v_score > h_score + 0.12 else "horizontal"


def _iou(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> float:
    ay, ax, aw, ah = a
    by, bx, bw, bh = b
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    union = aw * ah + bw * bh - inter
    return inter / union if union > 0 else 0.0


def detect(img: np.ndarray, *, min_contrast: float = 52.0) -> list[dict[str, Any]]:
    """探测页面中的文字块，返回含 px/orientation/polarity/contrast 的列表。"""
    h, w = img.shape[:2]
    gray, dark_m, light_m, dark_r, light_r = _extract_stroke_masks(img)
    hsv = cv2.cvtColor(img, cv2.COLOR_BGR2HSV)
    raw: list[tuple[int, int, int, int, str, str, float]] = []

    kx_h = max(8, int(round(w * 0.017)))
    ky_h = max(2, int(round(h * 0.005)))
    kx_v = max(2, int(round(w * 0.009)))
    ky_v = max(8, int(round(h * 0.032)))
    min_area = max(180, int(w * h * 0.0005))

    for polarity, mask, resp in (("dark_on_light", dark_m, dark_r), ("light_on_dark", light_m, light_r)):
        # 1. 先提取竖排单列，再将同排相邻竖列聚合成多列竖排文本块（避免被横排闭运算抹乱）
        grp_v = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (kx_v, ky_v)))
        used = np.zeros_like(mask)
        v_cnts, _ = cv2.findContours(grp_v, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        v_cols: list[tuple[int, int, int, int]] = []
        for c in v_cnts:
            x, y, cw, ch = cv2.boundingRect(c)
            if ch < h * 0.12 or cw > w * 0.18 or (ch / max(1, cw)) < 2.2:
                continue
            crop = mask[y:y + ch, x:x + cw]
            ink_ratio = float((crop > 0).mean())
            if not (0.04 <= ink_ratio <= 0.65):
                continue
            ok_pol, _ = _verify_polarity(gray, x, y, cw, ch, crop, polarity)
            if not ok_pol:
                continue
            v_cols.append((x, y, cw, ch))

        v_cols.sort(key=lambda b: b[0])
        v_groups: list[list[tuple[int, int, int, int]]] = []
        for vc in v_cols:
            placed = False
            for g in v_groups:
                gx1 = max(b[0] + b[2] for b in g)
                gy0 = min(b[1] for b in g)
                gy1 = max(b[1] + b[3] for b in g)
                avg_w = float(np.mean([b[2] for b in g]))
                y_ov = min(gy1, vc[1] + vc[3]) - max(gy0, vc[1])
                if abs(vc[0] - gx1) <= max(avg_w * 2.2, w * 0.035) and y_ov > min(gy1 - gy0, vc[3]) * 0.35:
                    g.append(vc)
                    placed = True
                    break
            if not placed:
                v_groups.append([vc])

        for g in v_groups:
            x0, y0 = min(b[0] for b in g), min(b[1] for b in g)
            x1, y1 = max(b[0] + b[2] for b in g), max(b[1] + b[3] for b in g)
            cw, ch = x1 - x0, y1 - y0
            crop = mask[y0:y1, x0:x1]
            ok_pol, ldiff = _verify_polarity(gray, x0, y0, cw, ch, crop, polarity)
            contrast = float(resp[y0:y1, x0:x1][crop > 0].mean()) if (crop > 0).any() else 0.0
            if ok_pol and max(contrast, ldiff) >= min_contrast and _classify_orientation(crop) == "vertical":
                used[y0:y1, x0:x1] = 255
                raw.append((y0, x0, cw, ch, "vertical", polarity, round(max(contrast, ldiff), 1)))

        # 2. 对剩余笔画按横排分组
        rem = cv2.bitwise_and(mask, cv2.bitwise_not(used))
        grp_h = cv2.morphologyEx(rem, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (kx_h, ky_h)))
        h_cnts, _ = cv2.findContours(grp_h, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for c in h_cnts:
            x, y, cw, ch = cv2.boundingRect(c)
            if cw * ch < min_area or ch > h * 0.55 or cw > w * 0.96:
                continue
            if cw < w * 0.024 and ch < h * 0.038:
                continue
            crop = rem[y:y + ch, x:x + cw]
            ink_ratio = float((crop > 0).mean())
            if not (0.04 <= ink_ratio <= 0.72):
                continue
            ok_pol, ldiff = _verify_polarity(gray, x, y, cw, ch, crop, polarity)
            if not ok_pol:
                continue
            contrast = float(resp[y:y + ch, x:x + cw][crop > 0].mean()) if (crop > 0).any() else 0.0
            score_c = max(contrast, ldiff)
            if score_c < min_contrast:
                continue

            # 过滤大面积多色插图/照片（仅针对既宽又高的方形大图块，不误伤单行彩字标题）
            if cw > w * 0.16 and ch > h * 0.16:
                sat = hsv[y:y + ch, x:x + cw, 1]
                sat_ratio = float((sat > 42).mean())
                hue_std = float(hsv[y:y + ch, x:x + cw, 0][sat > 42].std()) if (sat > 42).sum() > 80 else 0.0
                if sat_ratio > 0.30 and hue_std > 18.0:
                    continue

            orient = _classify_orientation(crop)
            raw.append((y, x, cw, ch, orient, polarity, round(score_c, 1)))

    # 跨极性去重（高对比度优先）
    raw.sort(key=lambda b: b[6], reverse=True)
    kept: list[tuple[int, int, int, int, str, str, float]] = []
    for b in raw:
        if any(_iou(b[:4], k[:4]) > 0.45 for k in kept):
            continue
        kept.append(b)
    kept.sort(key=lambda b: (b[0], b[1]))

    return [
        {
            "px": [x, y, cw, ch],
            "orientation": orient,
            "polarity": polarity,
            "contrast": contrast,
        }
        for y, x, cw, ch, orient, polarity, contrast in kept
    ]


def analyze_directory(
    src: Path,
    lo: int = 1,
    hi: int = 999,
    *,
    out_path: Path | None = None,
    min_contrast: float = 52.0,
    w_in: float = W_IN,
    h_in: float = H_IN,
) -> dict[str, Any]:
    files = sorted([p for p in src.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS])
    if not files:
        print(f"✗ {src} 里没有支持的图片文件")
        return {}

    pages_out: dict[str, Any] = {}
    widths: list[int] = []
    tier_counts = {"high": 0, "medium": 0, "low": 0, "critical": 0}
    low_res_pages: list[str] = []
    critical_pages: list[str] = []
    orient_counts = {"horizontal": 0, "vertical": 0}
    pol_counts = {"dark_on_light": 0, "light_on_dark": 0}

    for seq, p in enumerate(files, 1):
        idx = _page_index(p, seq)
        if not (lo <= idx <= hi):
            continue
        img = imread_unicode(p)
        if img is None:
            print(f"  ✗ 读不出 {p.name}")
            continue
        h, w = img.shape[:2]
        sx, sy = w_in / w, h_in / h
        res = _resolution_health(w, h, w_in=w_in)
        widths.append(w)
        tier_counts[res["tier"]] += 1

        pid = f"P{idx:02d}"
        if pid in pages_out:
            pid = f"P{idx:02d}_{seq}"
        if res["tier"] == "low":
            low_res_pages.append(f"{pid}({w}x{h})")
        elif res["tier"] == "critical":
            critical_pages.append(f"{pid}({w}x{h})")

        blocks = detect(img, min_contrast=min_contrast)
        rows: list[dict[str, Any]] = []
        n_v = sum(1 for b in blocks if b["orientation"] == "vertical")
        n_ld = sum(1 for b in blocks if b["polarity"] == "light_on_dark")
        print(f"\n--- {pid} ({p.name})  {w}x{h} [{res['tier']} / {res['dpi']} DPI]  "
              f"检出 {len(blocks)} 块 (竖排 {n_v} / 深底浅字 {n_ld}) ---")

        for b in blocks:
            x, y, cw, ch = b["px"]
            row = {
                "px": [x, y, cw, ch],
                "in": [round(x * sx, 2), round(y * sy, 2), round(cw * sx, 2), round(ch * sy, 2)],
                "orientation": b["orientation"],
                "polarity": b["polarity"],
                "contrast": b["contrast"],
            }
            rows.append(row)
            orient_counts[b["orientation"]] += 1
            pol_counts[b["polarity"]] += 1
            xi, yi, wi, hi_ = row["in"]
            tag_o = "竖" if b["orientation"] == "vertical" else "横"
            tag_p = "深底浅字" if b["polarity"] == "light_on_dark" else "浅底深字"
            print(f"  [{tag_o}|{tag_p}] x={xi:5.2f} y={yi:5.2f} w={wi:5.2f} h={hi_:4.2f}  "
                  f"(px {x},{y},{cw},{ch} | c={b['contrast']:.0f})")

        pages_out[pid] = {
            "file": p.name,
            "size": [w, h],
            "resolution": res,
            "blocks": rows,
        }

    # 全册分辨率体检摘要
    if critical_pages:
        advice = "存在 <400px 极低清页，严禁直接裁切素材，建议重新生图或矢量重绘。"
    elif low_res_pages:
        advice = "存在 400~599px 低清缩略页，坐标仅作骨架参考，插图与装饰件请重新生图。"
    else:
        advice = "全册分辨率满足骨架反推要求。"

    res_summary = {
        "total_pages": len(widths),
        "min_width_px": min(widths) if widths else 0,
        "max_width_px": max(widths) if widths else 0,
        "median_width_px": int(statistics.median(widths)) if widths else 0,
        "tier_counts": tier_counts,
        "low_res_pages": low_res_pages,
        "critical_pages": critical_pages,
        "advice": advice,
    }
    summary = {
        "source_dir": str(src),
        "canvas_in": [w_in, h_in],
        "orientation_counts": orient_counts,
        "polarity_counts": pol_counts,
        "resolution_summary": res_summary,
    }

    result: dict[str, Any] = {"_summary": summary, **pages_out}
    dst = out_path if out_path is not None else (src.parent / f"bbox_{lo:02d}_{hi:02d}.json")
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print("\n" + "=" * 62)
    print(f"分辨率体检摘要：共 {res_summary['total_pages']} 页 | "
          f"宽 {res_summary['min_width_px']}~{res_summary['max_width_px']}px（中位 {res_summary['median_width_px']}px）")
    print(f"  分级统计：high={tier_counts['high']} / medium={tier_counts['medium']} / "
          f"low={tier_counts['low']} / critical={tier_counts['critical']}")
    print(f"  文本块统计：横排={orient_counts['horizontal']} / 竖排={orient_counts['vertical']} | "
          f"浅底深字={pol_counts['dark_on_light']} / 深底浅字={pol_counts['light_on_dark']}")
    if low_res_pages:
        print(f"  ⚠ 低清页({len(low_res_pages)}): " + ", ".join(low_res_pages[:8])
              + (f" 等" if len(low_res_pages) > 8 else ""))
    if critical_pages:
        print(f"  ✗ 极低清页({len(critical_pages)}): " + ", ".join(critical_pages[:8]))
    print(f"  建议：{advice}")
    print(f"已保存 → {dst}")
    print("=" * 62)
    return result


def main() -> int:
    ap = argparse.ArgumentParser(description="页面骨架与文字块探测（支持深浅双底、横竖排区分与分辨率体检）")
    ap.add_argument("src", nargs="?", default="pages", help="单页图片目录（默认 pages）")
    ap.add_argument("start", nargs="?", type=int, default=1, help="起始页号（默认 1）")
    ap.add_argument("end", nargs="?", type=int, default=999, help="结束页号（默认 999）")
    ap.add_argument("--out", default=None, help="自定义输出 JSON 路径（默认写到 <src父目录>/bbox_<起>_<止>.json）")
    ap.add_argument("--min-contrast", type=float, default=52.0, help="最小局部对比度阈值（默认 52.0）")
    ap.add_argument("--width-in", type=float, default=W_IN, help=f"画布宽度英寸（默认 {W_IN}）")
    ap.add_argument("--height-in", type=float, default=H_IN, help=f"画布高度英寸（默认 {H_IN}）")
    args = ap.parse_args()

    src = Path(args.src)
    if not src.is_dir():
        print(f"✗ 找不到页目录: {src}")
        return 2

    res = analyze_directory(
        src,
        args.start,
        args.end,
        out_path=Path(args.out) if args.out else None,
        min_contrast=args.min_contrast,
        w_in=args.width_in,
        h_in=args.height_in,
    )
    return 0 if res else 1


if __name__ == "__main__":
    sys.exit(main())
