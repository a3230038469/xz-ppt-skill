#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
模板展示长图 → 单页 PPT 切分器
==============================
小红书/作品集展示常把多页 16:9 PPT 拼成一张竖版长图（带品牌栏、底部编号，
可能有细黑框，也可能是无黑框白卡 + 柔和阴影 + 2×2 缩略卡拼图）。
本脚本通过多线索自适应检测（多尺度边缘 + 2D 渐变背景差分投影 + 沟槽分割 +
边缘对齐精修 + 嵌套子图去重）自动裁出单页，并输出每张卡的像素分辨率。

用法：
    python slice_pages.py <输入目录> <输出目录>
    python slice_pages.py <输入目录> <输出目录> --header-ratio 0.08 --footer-ratio 0.04
    python slice_pages.py <输入目录> <输出目录> --inset 4 --json slice_manifest.json
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

import cv2
import numpy as np

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

DEFAULT_HEADER_RATIO = 0.08      # 默认跳过顶部品牌栏高度比例（可由 CLI 覆盖）
DEFAULT_FOOTER_RATIO = 0.04      # 默认跳过底部编号高度比例（可由 CLI 覆盖）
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


def imwrite_unicode(path: Path, img: np.ndarray, *, quality: int = 95) -> bool:
    """Windows 中文路径安全写图。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    ext = path.suffix.lower() or ".jpg"
    params: list[int] = []
    if ext in (".jpg", ".jpeg"):
        params = [int(cv2.IMWRITE_JPEG_QUALITY), int(quality)]
    elif ext == ".png":
        params = [int(cv2.IMWRITE_PNG_COMPRESSION), 3]
    elif ext == ".webp":
        params = [int(cv2.IMWRITE_WEBP_QUALITY), int(quality)]
    ok, buf = cv2.imencode(ext, img, params)
    if not ok:
        return False
    buf.tofile(str(path))
    return True


def _estimate_bg_lab(roi: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
    """用左右边距条做行级中值 + 纵向平滑 + 水平线性插值，拟合平色或渐变底色。"""
    rh, rw = roi.shape[:2]
    lab = cv2.cvtColor(roi, cv2.COLOR_BGR2LAB).astype(np.float32)
    m = max(6, int(rw * 0.018))
    left_med = np.median(lab[:, :m, :], axis=1)
    right_med = np.median(lab[:, rw - m:, :], axis=1)
    k = max(21, (rh // 15) | 1)
    left_s = cv2.GaussianBlur(left_med.reshape(rh, 1, 3), (1, k), 0).reshape(rh, 1, 3)
    right_s = cv2.GaussianBlur(right_med.reshape(rh, 1, 3), (1, k), 0).reshape(rh, 1, 3)
    t = np.linspace(0.0, 1.0, rw, dtype=np.float32).reshape(1, rw, 1)
    bg = left_s * (1.0 - t) + right_s * t
    return lab, bg


def _find_bands(vec: np.ndarray, thr: float, min_len: int, max_gap: int = 3) -> list[tuple[int, int]]:
    idx = np.flatnonzero(vec > thr)
    if not len(idx):
        return []
    out: list[tuple[int, int]] = []
    s = int(idx[0])
    prev = s
    for v in idx[1:]:
        iv = int(v)
        if iv - prev > max_gap:
            if prev - s + 1 >= min_len:
                out.append((s, prev + 1))
            s = iv
        prev = iv
    if prev - s + 1 >= min_len:
        out.append((s, prev + 1))
    return out


def _iou(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    union = aw * ah + bw * bh - inter
    return inter / union if union > 0 else 0.0


def _contain_ratio(inner: tuple[int, int, int, int], outer: tuple[int, int, int, int]) -> float:
    ax, ay, aw, ah = inner
    bx, by, bw, bh = outer
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    return inter / max(1, aw * ah)


def _edge_score(box: tuple[int, int, int, int], gx: np.ndarray, gy: np.ndarray) -> float:
    x, y, cw, ch = box
    rh, rw = gx.shape
    x0, y0 = max(0, x), max(0, y)
    x1, y1 = min(rw - 1, x + cw - 1), min(rh - 1, y + ch - 1)
    if x1 - x0 < 10 or y1 - y0 < 10:
        return 0.0
    top_e = gy[max(0, y0 - 2):min(rh, y0 + 3), x0:x1].max(axis=0)
    bot_e = gy[max(0, y1 - 2):min(rh, y1 + 3), x0:x1].max(axis=0)
    lef_e = gx[y0:y1, max(0, x0 - 2):min(rw, x0 + 3)].max(axis=1)
    rig_e = gx[y0:y1, max(0, x1 - 2):min(rw, x1 + 3)].max(axis=1)
    cov = float(np.mean([
        (top_e > 10.0).mean(),
        (bot_e > 10.0).mean(),
        (lef_e > 10.0).mean(),
        (rig_e > 10.0).mean(),
    ]))
    ar = cw / max(1.0, float(ch))
    ar_bonus = max(0.0, 1.0 - abs(ar - 16.0 / 9.0) / 0.4)
    return cov * 2.0 + ar_bonus * 0.5


def _trim_box_to_edges(
    box: tuple[int, int, int, int],
    gx: np.ndarray,
    gy: np.ndarray,
    min_ar: float,
    max_ar: float,
) -> tuple[int, int, int, int]:
    """将候选框向内贴合到真实卡片锐利边线，剔除页边装饰线条与外溢软阴影。"""
    x, y, cw, ch = box
    rh, rw = gx.shape
    x0, y0 = max(0, x), max(0, y)
    x1, y1 = min(rw, x + cw), min(rh, y + ch)
    px = max(6, int(cw * 0.08))
    py = max(6, int(ch * 0.08))
    iy0, iy1 = min(y0 + 12, y1 - 1), max(y1 - 12, y0 + 1)
    ix0, ix1 = min(x0 + 12, x1 - 1), max(x1 - 12, x0 + 1)

    nx0, nx1, ny0, ny1 = x0, x1, y0, y1

    sl = gx[iy0:iy1, x0:min(rw, x0 + px)]
    if sl.shape[1] > 0:
        scores = (sl > 8.0).mean(axis=0)
        strong = np.flatnonzero(scores >= 0.45)
        if len(strong):
            nx0 = x0 + int(strong[0])
        elif float(scores.max()) >= 0.30:
            nx0 = x0 + int(np.argmax(scores))

    sr_start = max(0, x1 - px)
    sr = gx[iy0:iy1, sr_start:x1]
    if sr.shape[1] > 0:
        scores = (sr > 8.0).mean(axis=0)
        strong = np.flatnonzero(scores >= 0.45)
        if len(strong):
            nx1 = sr_start + int(strong[-1]) + 1
        elif float(scores.max()) >= 0.30:
            nx1 = sr_start + int(np.argmax(scores)) + 1

    st = gy[y0:min(rh, y0 + py), ix0:ix1]
    if st.shape[0] > 0:
        scores = (st > 8.0).mean(axis=1)
        strong = np.flatnonzero(scores >= 0.45)
        if len(strong):
            ny0 = y0 + int(strong[0])
        elif float(scores.max()) >= 0.30:
            ny0 = y0 + int(np.argmax(scores))

    sb_start = max(0, y1 - py)
    sb = gy[sb_start:y1, ix0:ix1]
    if sb.shape[0] > 0:
        scores = (sb > 8.0).mean(axis=1)
        strong = np.flatnonzero(scores >= 0.45)
        if len(strong):
            ny1 = sb_start + int(strong[-1]) + 1
        elif float(scores.max()) >= 0.30:
            ny1 = sb_start + int(np.argmax(scores)) + 1

    ncw, nch = nx1 - nx0, ny1 - ny0
    if ncw > rw * 0.22 and nch > rh * 0.10 and min_ar <= (ncw / nch) <= max_ar:
        return (nx0, ny0, ncw, nch)
    return box


def merge_overlaps(
    boxes: list[tuple[int, int, int, int]],
    gx: np.ndarray | None = None,
    gy: np.ndarray | None = None,
) -> list[tuple[int, int, int, int]]:
    """聚类合并重复框，识别 2×2 拼图外包框，并剔除被大卡包含的内部子图框。"""
    if not boxes:
        return []

    def score_of(b: tuple[int, int, int, int]) -> float:
        if gx is not None and gy is not None:
            return _edge_score(b, gx, gy)
        ar = b[2] / max(1.0, float(b[3]))
        return max(0.0, 1.0 - abs(ar - 16.0 / 9.0) / 0.4)

    # 1. 聚类近似重合候选（IoU > 0.60），每簇取边线质量最高者
    clusters: list[list[tuple[tuple[int, int, int, int], float]]] = []
    for b in boxes:
        sc = score_of(b)
        placed = False
        for cl in clusters:
            if any(_iou(b, other[0]) > 0.60 for other in cl):
                cl.append((b, sc))
                placed = True
                break
        if not placed:
            clusters.append([(b, sc)])
    reps = [max(cl, key=lambda item: item[1])[0] for cl in clusters]

    # 2. 若一个大框内部包含 >=3 张互不重叠的高边线得分小卡（典型 2×2 拼图合框），舍弃外包大框
    filtered: list[tuple[int, int, int, int]] = []
    for b in reps:
        inner = [
            o for o in reps
            if o != b
            and (o[2] * o[3]) < (b[2] * b[3]) * 0.45
            and _contain_ratio(o, b) > 0.80
            and (score_of(o) >= 1.15 if gx is not None else True)
        ]
        non_ov: list[tuple[int, int, int, int]] = []
        for ic in sorted(inner, key=lambda x: x[2] * x[3], reverse=True):
            if all(_iou(ic, k) < 0.20 for k in non_ov):
                non_ov.append(ic)
        if len(non_ov) >= 3:
            continue
        filtered.append(b)

    # 3. 面积降序去重 + 嵌套子图抑制（剔除单张卡片内部的插图/色块）
    filtered.sort(key=lambda b: b[2] * b[3], reverse=True)
    kept: list[tuple[int, int, int, int]] = []
    for b in filtered:
        if any(_iou(b, k) > 0.45 or _contain_ratio(b, k) > 0.60 for k in kept):
            continue
        kept.append(b)

    # 4. 按行聚类，行内从左到右自然阅读顺序排序
    kept.sort(key=lambda b: b[1])
    rows: list[list[tuple[int, int, int, int]]] = []
    for b in kept:
        cy = b[1] + b[3] / 2.0
        for r in rows:
            rcy = r[0][1] + r[0][3] / 2.0
            if abs(cy - rcy) < min(b[3], r[0][3]) * 0.40:
                r.append(b)
                break
        else:
            rows.append([b])

    ordered: list[tuple[int, int, int, int]] = []
    for r in rows:
        r.sort(key=lambda b: b[0])
        ordered.extend(r)
    return ordered


def find_cards(
    img: np.ndarray,
    *,
    header_ratio: float = DEFAULT_HEADER_RATIO,
    footer_ratio: float = DEFAULT_FOOTER_RATIO,
    min_ar: float = 1.45,
    max_ar: float = 2.05,
    min_width: int = 200,
) -> list[tuple[int, int, int, int]]:
    """自适应识别展示长图中的所有 16:9 PPT 卡片（兼顾细黑框、无黑框阴影卡与 2×2 缩略卡）。"""
    h, w = img.shape[:2]
    top = max(0, min(h - 1, int(round(h * header_ratio))))
    bot = max(top + 1, min(h, int(round(h * (1.0 - footer_ratio)))))
    roi = img[top:bot, :]
    rh, rw = roi.shape[:2]

    lab, bg = _estimate_bg_lab(roi)
    diff = np.linalg.norm(lab - bg, axis=2)
    m = max(6, int(rw * 0.018))
    bdiff = np.concatenate([diff[:, :m], diff[:, rw - m:]], axis=1)
    noise = float(np.percentile(bdiff, 65))
    thr = max(4.0, noise * 2.5 + 2.5)

    gx = np.sqrt(sum(cv2.Sobel(lab[:, :, c], cv2.CV_32F, 1, 0, ksize=3) ** 2 for c in range(3)))
    gy = np.sqrt(sum(cv2.Sobel(lab[:, :, c], cv2.CV_32F, 0, 1, ksize=3) ** 2 for c in range(3)))
    grad = np.hypot(gx, gy)
    gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)

    min_cw = max(min_width, int(rw * 0.25))
    min_ch = max(100, int(rh * 0.12))
    cands: list[tuple[int, int, int, int]] = []

    # 线索 1：多尺度 Canny 轮廓（细黑框 & 明显明暗边卡片）
    for lo, hi, dil, cls in ((40, 120, 3, 7), (18, 60, 2, 5)):
        edges = cv2.Canny(gray, lo, hi)
        edges = cv2.dilate(edges, np.ones((dil, dil), np.uint8), iterations=1)
        edges = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, np.ones((cls, cls), np.uint8))
        cnts, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for c in cnts:
            x, y, cw, ch = cv2.boundingRect(c)
            if cw < min_cw or ch < min_ch:
                continue
            if min_ar <= (cw / ch) <= max_ar:
                cands.append((x, y, cw, ch))

    # 线索 2：2D 渐变背景差分 + 梯度投影（捕获无黑框/淡米白缩略卡）
    fg = ((diff > thr) | (grad > 12.0)).astype(np.uint8) * 255
    fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    x_pad = max(12, int(rw * 0.04))
    row_cov = (fg[:, x_pad:rw - x_pad] > 0).mean(axis=1)

    for y0, y1 in _find_bands(row_cov, 0.25, min_ch, max_gap=3):
        band_fg = fg[y0:y1, :]
        band_grad = grad[y0:y1, :]
        col_cov = (band_fg > 0).mean(axis=0)
        col_g = (band_grad > 10.0).mean(axis=0)
        for x0, x1 in _find_bands(col_cov, 0.25, min_cw, max_gap=3):
            cw, ch = x1 - x0, y1 - y0
            ar = cw / ch if ch else 0.0
            if min_ar <= ar <= max_ar:
                cands.append((x0, y0, cw, ch))
            elif ar > 2.7:
                # 窄沟槽粘连的并排 2 卡 / 3 卡：按梯度与前景联合谷值切开
                n_cols = 2 if ar < 4.5 else 3
                gutter_signal = 0.65 * col_g + 0.35 * col_cov
                splits = [x0]
                for k in range(1, n_cols):
                    center = x0 + int(cw * k / n_cols)
                    win = max(12, int(cw * 0.06))
                    s0, s1 = max(x0 + 10, center - win), min(x1 - 10, center + win)
                    if s1 > s0:
                        sp = s0 + int(np.argmin(gutter_signal[s0:s1]))
                        splits.append(sp)
                splits.append(x1)
                for a, b in zip(splits[:-1], splits[1:]):
                    scw = b - a
                    if scw >= min_cw and min_ar <= (scw / ch) <= max_ar:
                        cands.append((a, y0, scw, ch))

    refined = [_trim_box_to_edges(b, gx, gy, min_ar, max_ar) for b in cands]
    kept = merge_overlaps(refined, gx=gx, gy=gy)

    # 兜底：若未检出子卡但整图本身就是 16:9 单页图，直接保留整图
    if not kept and min_ar <= (w / max(1.0, float(h))) <= max_ar and w >= min_width:
        return [(0, 0, w, h)]

    return [(x, y + top, cw, ch) for x, y, cw, ch in kept]


def slice_directory(
    src: Path,
    dst: Path,
    *,
    header_ratio: float = DEFAULT_HEADER_RATIO,
    footer_ratio: float = DEFAULT_FOOTER_RATIO,
    inset: int = 4,
    min_ar: float = 1.45,
    max_ar: float = 2.05,
    min_width: int = 200,
    quality: int = 95,
    fmt: str = "jpg",
    json_out: Path | None = None,
) -> dict[str, Any]:
    dst.mkdir(parents=True, exist_ok=True)
    imgs = sorted([p for p in src.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS])
    if not imgs:
        print(f"✗ {src} 里没有支持的图片文件")
        return {"total": 0, "cards": []}

    ext = "." + fmt.lstrip(".").lower()
    cards: list[dict[str, Any]] = []
    total = 0
    low_res_count = 0

    for p in imgs:
        img = imread_unicode(p)
        if img is None:
            print(f"  ✗ 读不出 {p.name}")
            continue
        ih, iw = img.shape[:2]
        boxes = find_cards(
            img,
            header_ratio=header_ratio,
            footer_ratio=footer_ratio,
            min_ar=min_ar,
            max_ar=max_ar,
            min_width=min_width,
        )
        print(f"{p.name} ({iw}x{ih}): 检出 {len(boxes)} 页")
        for x, y, bw, bh in boxes:
            s = max(0, min(inset, bw // 12, bh // 12))
            x0, y0 = max(0, x + s), max(0, y + s)
            x1, y1 = min(iw, x + bw - s), min(ih, y + bh - s)
            crop = img[y0:y1, x0:x1]
            ch, cw = crop.shape[:2]
            if cw <= 0 or ch <= 0:
                continue
            total += 1
            out = dst / f"{total:02d}{ext}"
            ok = imwrite_unicode(out, crop, quality=quality)
            ar = round(cw / ch, 3) if ch else 0.0
            low_res = cw < 600
            if low_res:
                low_res_count += 1
            flag = "  ⚠ 低清(<600px)" if low_res else ""
            if not ok:
                flag += "  ✗ 写出失败"
            print(f"   {out.name}  输出 {cw}x{ch}px (AR {ar:.2f})  源框 ({x},{y},{bw},{bh}){flag}")
            cards.append({
                "index": total,
                "output": out.name,
                "source": p.name,
                "source_box_px": [x, y, bw, bh],
                "crop_box_px": [x0, y0, cw, ch],
                "width_px": cw,
                "height_px": ch,
                "aspect_ratio": ar,
                "low_res": low_res,
            })

    summary = {
        "source_dir": str(src),
        "output_dir": str(dst),
        "header_ratio": header_ratio,
        "footer_ratio": footer_ratio,
        "inset_px": inset,
        "total": total,
        "low_res_count": low_res_count,
        "min_width_px": min((c["width_px"] for c in cards), default=0),
        "max_width_px": max((c["width_px"] for c in cards), default=0),
        "cards": cards,
    }

    print(f"\n共导出 {total} 页 → {dst}")
    if cards:
        print(f"分辨率范围: {summary['min_width_px']}px ~ {summary['max_width_px']}px 宽"
              + (f"（其中 {low_res_count} 张 <600px，仅适合作版式参考，不建议直接抠图）" if low_res_count else ""))

    if json_out is not None:
        json_out.parent.mkdir(parents=True, exist_ok=True)
        json_out.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"✓ 切页清单已保存 → {json_out}")
    return summary


def main() -> int:
    ap = argparse.ArgumentParser(description="模板展示长图 → 单页 PPT 自适应切分器")
    ap.add_argument("src", help="输入展示长图目录（如 cases/<案名>/02_pages）")
    ap.add_argument("dst", help="输出单页图目录（如 cases/<案名>/pages）")
    ap.add_argument("--header-ratio", type=float, default=DEFAULT_HEADER_RATIO,
                    help=f"顶部品牌栏裁切比例（默认 {DEFAULT_HEADER_RATIO}）")
    ap.add_argument("--footer-ratio", type=float, default=DEFAULT_FOOTER_RATIO,
                    help=f"底部编号栏裁切比例（默认 {DEFAULT_FOOTER_RATIO}）")
    ap.add_argument("--inset", type=int, default=4,
                    help="向内收缩像素数，去掉卡边阴影残边（默认 4）")
    ap.add_argument("--min-ar", type=float, default=1.45, help="最小宽高比（默认 1.45）")
    ap.add_argument("--max-ar", type=float, default=2.05, help="最大宽高比（默认 2.05）")
    ap.add_argument("--min-width", type=int, default=200, help="最小卡片宽度像素（默认 200）")
    ap.add_argument("--quality", type=int, default=95, help="JPEG/WebP 导出质量（默认 95）")
    ap.add_argument("--format", choices=("jpg", "png", "webp"), default="jpg", help="输出图片格式（默认 jpg）")
    ap.add_argument("--json", default=None, help="可选：保存每张切出卡的像素分辨率与坐标清单 JSON")
    args = ap.parse_args()

    src = Path(args.src)
    dst = Path(args.dst)
    if not src.is_dir():
        print(f"✗ 找不到输入目录: {src}")
        return 2

    res = slice_directory(
        src,
        dst,
        header_ratio=args.header_ratio,
        footer_ratio=args.footer_ratio,
        inset=args.inset,
        min_ar=args.min_ar,
        max_ar=args.max_ar,
        min_width=args.min_width,
        quality=args.quality,
        fmt=args.format,
        json_out=Path(args.json) if args.json else None,
    )
    return 0 if res["total"] > 0 else 1


if __name__ == "__main__":
    sys.exit(main())
