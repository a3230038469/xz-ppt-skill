#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deck_model.py —— 蓝图 2.0 解析层

2.0 相比 1.0 多了三样东西：
1. **tokens**：字号阶、行距、收缩容差、图片默认适配方式。槽位可以只写 role 不写字号。
2. **archetypes（页型）**：同一类页只写一份默认槽位，每页用 overrides 只写差异。
3. **fit**：图片 contain / cover / stretch + focal 焦点；文字按框自动微缩（≤tolerance）。

本模块只做纯计算，不碰 pptx，方便被 build_deck.py 与 lint_deck.py 共用。
"""

from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any

DEFAULT_SCALE = {
    "hero": 180.0, "title": 30.0, "subhead": 18.0,
    "body": 12.0, "caption": 9.0, "numeral": 40.0,
}

DEFAULT_TOKENS: dict[str, Any] = {
    "version": "2.0",
    "type_scale": DEFAULT_SCALE,
    "shrink_tolerance": 0.08,          # 自动微缩上限（8%）
    "line_spacing": {"title": 1.15, "body": 1.45},
    "image_fit_default": "cover",      # 照片类默认铺满裁切（框是描出来的，AR 对不上，contain 会留白边）
    "floor_pt": 8.0,                   # 低于此字号视为错误
    "canvas_tolerance_in": 0.05,       # 越界容差（出血/-0.06 这类允许）
}

CJK_EM = 1.0        # 中文字宽 ≈ 1 em
ASCII_EM = 0.56     # 西文/数字平均字宽 ≈ 0.56 em


# ---------------------------------------------------------------- 读写与合并

def load_blueprint(path: Path) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def tokens_of(bp: dict[str, Any]) -> dict[str, Any]:
    t = copy.deepcopy(DEFAULT_TOKENS)
    for k, v in (bp.get("tokens") or {}).items():
        if k == "type_scale":
            t["type_scale"].update(v or {})
        elif k == "line_spacing" and isinstance(v, dict):
            t["line_spacing"].update(v)
        else:
            t[k] = v
    return t


def _deep_merge(base: dict, patch: dict) -> dict:
    """patch 覆盖 base；值为 None 表示"删除这个键"。"""
    out = copy.deepcopy(base)
    for k, v in patch.items():
        if v is None:
            out.pop(k, None)
        elif isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def resolve_pages(bp: dict[str, Any]) -> list[dict[str, Any]]:
    """把 archetypes + overrides 展开成每页完整的槽位列表。"""
    arch = bp.get("archetypes") or {}
    pages: list[dict[str, Any]] = []
    for pg in bp.get("slides", []):
        a = arch.get(pg.get("archetype")) or {}
        base_slots = {s["slot_id"]: s for s in (a.get("slots") or [])}
        overrides = pg.get("overrides") or {}
        slots: list[dict[str, Any]] = []

        for sid, base in base_slots.items():
            ov = overrides.get(sid)
            if ov is not None and ov.get("_remove"):
                continue
            slots.append(_deep_merge(base, ov or {}))

        for sid, ov in overrides.items():
            if sid in base_slots or (ov or {}).get("_remove"):
                continue
            slots.append(copy.deepcopy(ov))

        for extra in pg.get("slots") or []:
            slots.append(copy.deepcopy(extra))

        pages.append({
            "slide_id": pg.get("slide_id") or pg.get("page"),
            "archetype": pg.get("archetype"),
            "transition": pg.get("transition") or a.get("transition"),
            "slots": slots,
        })
    return pages


# ---------------------------------------------------------------- 文字度量

def _char_w(ch: str, size_pt: float) -> float:
    em = size_pt / 72.0
    return em * (CJK_EM if ord(ch) > 127 else ASCII_EM)


def text_width_in(text: str, size_pt: float) -> float:
    return sum(_char_w(c, size_pt) for c in text)


def wrap_lines(text: str, w_in: float, size_pt: float) -> list[str]:
    """贪心按字符宽度折行，模拟 PowerPoint 的中文折行。"""
    out: list[str] = []
    for raw in str(text).split("\n"):
        if not raw:
            out.append("")
            continue
        cur, cur_w = "", 0.0
        for ch in raw:
            cw = _char_w(ch, size_pt)
            if cur and cur_w + cw > w_in * 0.98:
                out.append(cur)
                cur, cur_w = ch, cw
            else:
                cur += ch
                cur_w += cw
        out.append(cur)
    return out


def fit_text(slot: dict[str, Any], tokens: dict[str, Any]) -> dict[str, Any]:
    """算这个文字槽实际该用多大字号，返回度量结果（不修改 slot）。"""
    ts = slot.get("text_spec") or {}
    box = slot.get("box") or {}
    text = str(ts.get("content") or "")
    w = float(box.get("w_in", 1.0))
    h = float(box.get("h_in", 1.0))

    role = ts.get("role") or ("title" if ts.get("font_role") == "heading" else "body")
    size = float(ts.get("font_size_pt") or tokens["type_scale"].get(role, 12.0))
    spacing = float(ts.get("line_spacing")
                    or tokens["line_spacing"]["title" if role in ("hero", "title", "subhead") else "body"])

    max_lines = int(ts.get("max_lines") or (1 if ts.get("single_line") else 0) or 1)
    wrap = max_lines != 1
    tol = float(tokens.get("shrink_tolerance", 0.08))

    def measure(sz: float):
        lines = wrap_lines(text, w, sz) if wrap else text.split("\n")
        need_h = max(1, len(lines)) * sz / 72.0 * spacing
        widest = max((text_width_in(ln, sz) for ln in lines), default=0.0)
        return lines, need_h, widest

    lines, need_h, widest = measure(size)
    fitted = size
    if need_h > h * 1.02 or widest > w * 1.03:
        scaled = size * max(min(1.0, h * 1.02 / max(need_h, 1e-6)), 1.0 - tol)
        if not wrap and widest > 0:
            scaled = min(scaled, size * max(1.0 - tol, w * 1.03 / widest))
        fitted = round(scaled, 1)
        lines, need_h, widest = measure(fitted)

    overflow_h = max(0.0, need_h / max(h, 1e-6) - 1.0)
    overflow_w = max(0.0, widest / max(w, 1e-6) - 1.0)
    max_chars = ts.get("max_chars")
    chars = len(text.replace("\n", ""))
    return {
        "slot_id": slot.get("slot_id"),
        "size_pt": round(fitted, 1),
        "size_declared": round(size, 1),
        "shrunk_pct": round((size - fitted) / size * 100, 1) if size else 0.0,
        "lines": len(lines),
        "need_h_in": round(need_h, 3),
        "widest_in": round(widest, 3),
        "box_w_in": w,
        "box_h_in": h,
        "overflow_h": round(overflow_h, 3),
        "overflow_w": round(overflow_w, 3),
        "chars": chars,
        "max_chars": max_chars,
        "over_chars": chars - int(max_chars) if max_chars else 0,
        "ok": overflow_h <= 0.03 and overflow_w <= 0.03,
    }


# ---------------------------------------------------------------- 图片适配

def image_placement(box: dict[str, Any], iw: int, ih: int,
                    fit: str = "contain", focal: tuple[float, float] = (0.5, 0.5)
                    ) -> dict[str, Any]:
    """返回 add_picture 的位置尺寸 + 需要施加的裁切比例。

    contain：整图缩放进框，居中（可能留白，但绝不裁切/变形）
    cover  ：铺满框，按 focal 决定保留哪一侧（裁切，不变形）
    stretch：直接铺满框（旧行为，会把图拉变形，只在装饰件上用）
    """
    bx, by = float(box.get("x_in", 0)), float(box.get("y_in", 0))
    bw, bh = float(box.get("w_in", 1)), float(box.get("h_in", 1))
    if iw <= 0 or ih <= 0:
        return {"x": bx, "y": by, "w": bw, "h": bh, "crop": (0, 0, 0, 0), "fit": "stretch"}

    ar_i = iw / ih
    ar_b = bw / bh if bh else ar_i
    fx, fy = focal

    if fit == "stretch":
        return {"x": bx, "y": by, "w": bw, "h": bh, "crop": (0, 0, 0, 0), "fit": "stretch"}

    if fit == "cover":
        if ar_i >= ar_b:                     # 图更宽 → 左右裁
            keep = ar_b / ar_i
            total = 1.0 - keep
            crop = (total * fx, total * (1.0 - fx), 0.0, 0.0)
        else:                                # 图更高 → 上下裁
            keep = ar_i / ar_b
            total = 1.0 - keep
            crop = (0.0, 0.0, total * fy, total * (1.0 - fy))
        return {"x": bx, "y": by, "w": bw, "h": bh,
                "crop": tuple(round(c, 5) for c in crop), "fit": "cover"}

    # contain
    if ar_i >= ar_b:
        w, h = bw, bw / ar_i
    else:
        h, w = bh, bh * ar_i
    x = bx + (bw - w) / 2.0
    y = by + (bh - h) / 2.0
    return {"x": x, "y": y, "w": w, "h": h, "crop": (0, 0, 0, 0), "fit": "contain"}


def image_size(path: Path) -> tuple[int, int]:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size
    except Exception:
        return 0, 0
