#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
模板展示长图 → 单页 PPT 切分器
==============================
小红书上的「作品集模板」常把多页 PPT 拼成一张竖版长图（带品牌栏、底部编号）。
本脚本自动识别图中的 PPT 卡页并裁出单页。

    python slice_pages.py <输入目录> <输出目录>
"""
from __future__ import annotations

import sys
from pathlib import Path

import cv2
import numpy as np

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

HEADER_RATIO = 0.09      # 顶部品牌栏占高度比例，直接切掉
FOOTER_RATIO = 0.055     # 底部编号占高度比例


def find_cards(img: np.ndarray) -> list[tuple[int, int, int, int]]:
    """用边缘检测找出图中所有接近 16:9 的矩形卡片。"""
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    # 只看内容区，避开顶部品牌栏和底部编号
    top = int(h * HEADER_RATIO)
    bot = int(h * (1 - FOOTER_RATIO))
    roi = gray[top:bot, :]

    # 自适应阈值 + 边缘，抓卡片边框（这些卡片都有 1px 细黑框）
    edges = cv2.Canny(roi, 40, 120)
    kernel = np.ones((3, 3), np.uint8)
    edges = cv2.dilate(edges, kernel, iterations=1)
    edges = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))

    cnts, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    boxes = []
    for c in cnts:
        x, y, cw, ch = cv2.boundingRect(c)
        area = cw * ch
        if area < (roi.shape[0] * roi.shape[1]) * 0.02:      # 太小
            continue
        ar = cw / ch if ch else 0
        if 1.4 <= ar <= 2.1:                                  # 接近 16:9
            boxes.append((x, y + top, cw, ch))
    return boxes


def merge_overlaps(boxes: list[tuple[int, int, int, int]]) -> list[tuple[int, int, int, int]]:
    """去掉互相包含的重复框，保留最大的。"""
    boxes = sorted(boxes, key=lambda b: b[2] * b[3], reverse=True)
    kept = []
    for b in boxes:
        x, y, w, h = b
        dup = False
        for kx, ky, kw, kh in kept:
            if (abs(x - kx) < 12 and abs(y - ky) < 12):
                dup = True
                break
        if not dup:
            kept.append(b)
    return sorted(kept, key=lambda b: (b[1], b[0]))


def main() -> int:
    src = Path(sys.argv[1] if len(sys.argv) > 1 else "cases/蓝天小镇/02_pages")
    dst = Path(sys.argv[2] if len(sys.argv) > 2 else "cases/蓝天小镇/pages")
    dst.mkdir(parents=True, exist_ok=True)

    imgs = sorted([p for p in src.glob("*") if p.suffix.lower() in (".jpg", ".png", ".webp")])
    if not imgs:
        print(f"✗ {src} 里没有图片")
        return 1

    total = 0
    for p in imgs:
        img = cv2.imdecode(np.fromfile(str(p), dtype=np.uint8), cv2.IMREAD_COLOR)
        if img is None:
            print(f"  ✗ 读不出 {p.name}")
            continue
        boxes = merge_overlaps(find_cards(img))
        print(f"{p.name}: 检出 {len(boxes)} 页")
        for i, (x, y, w, h) in enumerate(boxes, 1):
            # 内缩几像素，去掉卡片外阴影残边
            s = 6
            crop = img[y + s:y + h - s, x + s:x + w - s]
            total += 1
            out = dst / f"{total:02d}.jpg"
            ok, buf = cv2.imencode(".jpg", crop, [int(cv2.IMWRITE_JPEG_QUALITY), 95])
            if ok:
                buf.tofile(str(out))
            print(f"   {out.name}  {w}x{h}  @ ({x},{y})")

    print(f"\n共导出 {total} 页 → {dst}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
