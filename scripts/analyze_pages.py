#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
页面骨架探测：批量提取每页文字块/卡片的像素 bbox，并换算成 16:9 英寸坐标。
用法: python analyze_pages.py <页目录> [起始] [结束]
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import cv2
import numpy as np

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

W_IN, H_IN = 13.333, 7.5


def detect(img: np.ndarray) -> list[tuple[int, int, int, int]]:
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    # 深色文字（大多数页文字是深墨色压在浅底上）
    _, dark = cv2.threshold(gray, 115, 255, cv2.THRESH_BINARY_INV)
    k = cv2.getStructuringElement(cv2.MORPH_RECT, (22, 3))
    dark = cv2.morphologyEx(dark, cv2.MORPH_CLOSE, k)
    cnts, _ = cv2.findContours(dark, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    boxes = []
    for c in cnts:
        x, y, cw, ch = cv2.boundingRect(c)
        if cw * ch < 500 or ch > h * 0.5 or cw > w * 0.98:
            continue
        boxes.append((y, x, cw, ch))
    boxes.sort()
    return boxes


def main() -> int:
    src = Path(sys.argv[1] if len(sys.argv) > 1 else "pages")
    lo = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    hi = int(sys.argv[3]) if len(sys.argv) > 3 else 99

    files = sorted([p for p in src.glob("*") if p.suffix.lower() in (".jpg", ".png")])
    out = {}
    for p in files:
        idx = int(p.stem)
        if not (lo <= idx <= hi):
            continue
        img = cv2.imdecode(np.fromfile(str(p), dtype=np.uint8), cv2.IMREAD_COLOR)
        if img is None:
            continue
        h, w = img.shape[:2]
        sx, sy = W_IN / w, H_IN / h
        boxes = detect(img)
        rows = []
        print(f"\n--- P{idx:02d}  ({w}x{h})  检出 {len(boxes)} 块 ---")
        for y, x, cw, ch in boxes:
            row = {
                "px": [x, y, cw, ch],
                "in": [round(x * sx, 2), round(y * sy, 2), round(cw * sx, 2), round(ch * sy, 2)],
            }
            rows.append(row)
            xi, yi, wi, hi_ = row["in"]
            print(f"  x={xi:5.2f} y={yi:5.2f} w={wi:5.2f} h={hi_:4.2f}   (px {x},{y},{cw},{ch})")
        out[f"P{idx:02d}"] = {"size": [w, h], "blocks": rows}

    dst = src.parent / f"bbox_{lo:02d}_{hi:02d}.json"
    dst.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"\n已保存 {dst}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
