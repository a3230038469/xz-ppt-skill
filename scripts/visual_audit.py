#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""visual_audit.py —— 渲染后像素级自检与中文标注总览图生成器（MIT）

输入 render_verify 导出的幻灯片 PNG 目录（可选 --orig-dir 与 --manifest），输出：
  1. contact_sheet.jpg : 带真实中文字体标注的拼接总览图（杜绝 □□□ 豆腐块）
  2. visual_audit.json : 每页像素级自检数据（空白页 / 贴边硬切 / 大面积空洞 / 局部低对比 / 原图版面与色彩对比）
  3. visual_audit.md   : 汇总表 + 像素风险清单 + 供独立视觉终审使用的逐页核查清单

全程兼容 Windows 中文路径，仅依赖 stdlib + PIL/cv2/numpy/fontTools。
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
from pathlib import Path
from typing import Any, Sequence

import cv2
import numpy as np
from fontTools.ttLib import TTFont
from PIL import Image, ImageDraw, ImageFont

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
FONT_INDEX_PATH = HERE.parent / "references" / "font_index.json"
FONT_DIRS = [
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
    Path(os.environ.get("LOCALAPPDATA", os.path.expanduser(r"~\AppData\Local")))
    / "Microsoft" / "Windows" / "Fonts",
]

REQUIRED_UI_CHARS = "第页总览正常告警风险核查空白贴边空洞对比原稿终版"


def _font_covers_chars(font_path: Path, chars: str) -> bool:
    try:
        kw: dict[str, Any] = {"lazy": True}
        if font_path.suffix.lower() in (".ttc", ".otc"):
            kw["fontNumber"] = 0
        with TTFont(str(font_path), **kw) as tt:
            cmap = tt.getBestCmap() or {}
            return all(ord(c) in cmap for c in chars if not c.isspace())
    except Exception:
        return False


def locate_chinese_ui_font() -> Path:
    """自动定位带完整中文字符集的清晰无衬线/黑体 UI 字体，彻底消灭 □□□ 豆腐块。"""
    preferred_files = [
        "msyh.ttc", "msyhbd.ttc", "msyhl.ttc",
        "Deng.ttf", "Dengb.ttf",
        "simhei.ttf", "simsun.ttc", "NotoSansSC-Regular.otf",
        "SourceHanSansSC-Regular.otf", "STXIHEI.TTF",
    ]
    for d in FONT_DIRS:
        if not d.exists():
            continue
        for fn in preferred_files:
            p = d / fn
            if p.exists() and _font_covers_chars(p, REQUIRED_UI_CHARS):
                return p

    # 兜底查 font_index.json
    if FONT_INDEX_PATH.exists():
        try:
            data = json.loads(FONT_INDEX_PATH.read_text(encoding="utf-8"))
            items = data.get("fonts") if isinstance(data, dict) else data
            if isinstance(items, list):
                for item in items:
                    fp = item.get("path") or item.get("file")
                    cov = float(item.get("cov") or 0.0)
                    if fp and cov >= 0.95 and Path(fp).exists():
                        p = Path(fp)
                        if _font_covers_chars(p, REQUIRED_UI_CHARS):
                            return p
        except Exception:
            pass

    # 最后兜底遍历系统字体目录
    for d in FONT_DIRS:
        if not d.exists():
            continue
        for ext in ("*.ttc", "*.ttf", "*.otf"):
            for p in sorted(d.glob(ext)):
                if _font_covers_chars(p, REQUIRED_UI_CHARS):
                    return p

    raise RuntimeError("系统未找到可用中文字体，无法生成带中文标注的总览图")


def _natural_key(p: Path) -> tuple[Any, ...]:
    parts = re.split(r"(\d+)", p.stem.lower())
    return tuple(int(x) if x.isdigit() else x for x in parts)


def discover_slides(slides_dir: Path) -> list[Path]:
    """智能发现渲染页图：优先 slide_*.png，避免误扫目录内的局部放大图/旧总览图。"""
    if not slides_dir.exists():
        raise FileNotFoundError(f"目录不存在: {slides_dir}")
    primary = sorted(slides_dir.glob("slide_*.png"), key=_natural_key)
    if primary:
        return primary
    secondary = sorted(
        [p for p in slides_dir.glob("s[0-9]*.png") if re.match(r"^s\d+", p.stem.lower())],
        key=_natural_key,
    )
    if secondary:
        return secondary

    ignore_prefixes = ("_", "contact_sheet", "总览", "对照", "z")
    cands = []
    for ext in ("*.png", "*.jpg", "*.jpeg"):
        for p in slides_dir.glob(ext):
            low = p.name.lower()
            if any(low.startswith(pref) for pref in ignore_prefixes):
                continue
            cands.append(p)
    return sorted(cands, key=_natural_key)


def _load_manifest_by_index(manifest_path: Path | None) -> list[tuple[str, dict[str, Any]]]:
    return [(sid, slots) for sid, slots, _ in _load_manifest_entries(manifest_path)]


def _load_manifest_entries(manifest_path: Path | None) -> list[tuple[str, dict[str, Any], dict[str, Any]]]:
    if not manifest_path or not manifest_path.exists():
        return []
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("slides"), list):
        out = []
        for idx, item in enumerate(data["slides"], 1):
            sid = item.get("slide_id") or f"P{idx:02d}"
            slots = item.get("slots") if isinstance(item.get("slots"), dict) else item
            intent = item.get("design_intent") if isinstance(item.get("design_intent"), dict) else {}
            out.append((sid, slots, intent))
        return out
    if isinstance(data, dict):
        return [(k, v, {}) for k, v in data.items() if isinstance(v, dict)]
    return []


def _estimate_bg_color(rgb: np.ndarray) -> np.ndarray:
    """稳健估计幻灯片底色（取全图与外缘像素众数/中位数）。"""
    h, w = rgb.shape[:2]
    b = max(4, min(14, h // 40))
    border = np.concatenate([
        rgb[:b].reshape(-1, 3), rgb[-b:].reshape(-1, 3),
        rgb[:, :b].reshape(-1, 3), rgb[:, -b:].reshape(-1, 3),
    ], axis=0)
    # 量化到 8 级桶找最常见底色，避免半屏大图拉偏中位数
    q = (border // 8) * 8 + 4
    vals, counts = np.unique(q.reshape(-1, 3), axis=0, return_counts=True)
    return vals[int(np.argmax(counts))].astype(np.float32)


def _approx_ssim(g1: np.ndarray, g2: np.ndarray) -> float:
    x = g1.astype(np.float32)
    y = g2.astype(np.float32)
    c1, c2 = (0.01 * 255) ** 2, (0.03 * 255) ** 2
    mu_x, mu_y = x.mean(), y.mean()
    sig_x = ((x - mu_x) ** 2).mean()
    sig_y = ((y - mu_y) ** 2).mean()
    sig_xy = ((x - mu_x) * (y - mu_y)).mean()
    num = (2 * mu_x * mu_y + c1) * (2 * sig_xy + c2)
    den = (mu_x ** 2 + mu_y ** 2 + c1) * (sig_x + sig_y + c2)
    return float(np.clip(num / max(den, 1e-6), -1.0, 1.0))


def analyze_slide(
    img_path: Path,
    slide_id: str,
    orig_path: Path | None = None,
    manifest_slots: dict[str, Any] | None = None,
    design_intent: dict[str, Any] | None = None,
) -> dict[str, Any]:
    with Image.open(img_path) as im0:
        im = im0.convert("RGB")
        full_w, full_h = im.size
        rgb_full = np.asarray(im)

    # 降采样到 960px 宽加速统计
    work_w = min(960, full_w)
    work_h = max(1, int(round(full_h * work_w / full_w)))
    rgb = cv2.resize(rgb_full, (work_w, work_h), interpolation=cv2.INTER_AREA)

    bg_rgb = _estimate_bg_color(rgb)
    bg_hex = "#{:02X}{:02X}{:02X}".format(int(bg_rgb[0]), int(bg_rgb[1]), int(bg_rgb[2]))
    diff_bg = np.linalg.norm(rgb.astype(np.float32) - bg_rgb[None, None, :], axis=2)
    content_mask = (diff_bg > 22.0).astype(np.uint8)
    content_ratio = float(content_mask.mean())

    alerts: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    exemptions: list[dict[str, Any]] = []
    intent = design_intent or {}

    # 1) 空白页 / 近空白页检测
    if content_ratio < 0.025:
        alerts.append({
            "code": "blank_slide",
            "detail": f"非背景有效像素仅 {content_ratio:.2%}，疑似空白页或渲染丢失",
        })

    # 2) 边缘贴边硬切预警（检查四边 3px 内是否出现局部高反差笔触紧贴 0px 边缘）
    gray_full = cv2.cvtColor(rgb_full, cv2.COLOR_RGB2GRAY)
    diff_full = np.linalg.norm(rgb_full.astype(np.float32) - bg_rgb[None, None, :], axis=2)
    allow_bleed_any = any(
        isinstance(v, dict) and v.get("allow_bleed")
        for v in (manifest_slots or {}).values()
    )

    edge_strips = {
        "top": (diff_full[:3, :], gray_full[:6, :]),
        "bottom": (diff_full[-3:, :], gray_full[-6:, :]),
        "left": (diff_full[:, :3].T, gray_full[:, :6].T),
        "right": (diff_full[:, -3:].T, gray_full[:, -6:].T),
    }
    clipped_edges: list[str] = []
    for side, (d_strip, g_strip) in edge_strips.items():
        # 紧贴 0px 行的显眼异色像素占比
        edge_hit = (d_strip.max(axis=0) > 45.0)
        frac = float(edge_hit.mean())
        # 局部高反差（占比 0.6%~32%，避开满幅纯色块/大背景）且边缘行有陡峭笔划跳变
        if 0.006 <= frac <= 0.32:
            # 统计沿边高反差跳变次数（文字/印章被切通常有多次密集笔画跳变）
            transitions = int(np.abs(np.diff(edge_hit.astype(np.int8))).sum())
            grad_local = float(np.abs(np.diff(g_strip.astype(np.float32), axis=1)).max())
            if transitions >= 4 and grad_local > 45.0:
                clipped_edges.append(side)

    if clipped_edges:
        intent_bleed = intent.get("intentional_bleed")
        bleed_exempt = allow_bleed_any or (intent_bleed is True) or (
            isinstance(intent_bleed, list) and all(s in intent_bleed for s in clipped_edges)
        )
        entry = {
            "code": "edge_touch_warn",
            "sides": clipped_edges,
            "allow_bleed_declared": allow_bleed_any,
            "detail": f"边缘贴边硬切（{','.join(clipped_edges)} 边 0px 处有高反差笔画截断）"
                      + ("（已按设计意图豁免）" if bleed_exempt else ""),
        }
        if bleed_exempt:
            exemptions.append(entry)
        else:
            warnings.append(entry)

    # 3) 大面积纯色死白洞检测：先将正常文字行距/段距膨胀合并成“视觉信息块”，再检测真正无任何元素的连续死白空洞
    small_occ = cv2.resize((diff_bg > 18.0).astype(np.uint8), (240, 135), interpolation=cv2.INTER_AREA)
    small_occ = (small_occ > 0).astype(np.uint8)
    # 膨胀约 4% 宽（10px）使正常段落、列表、表格文字合成连续视觉块，不把合理留白误报成空洞
    k_merge = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (19, 15))
    merged_occ = cv2.dilate(small_occ, k_merge, iterations=1)
    sh, sw = merged_occ.shape
    m_y, m_x = int(sh * 0.07), int(sw * 0.07)
    inner_empty = (1 - merged_occ[m_y:sh - m_y, m_x:sw - m_x]).astype(np.uint8)
    k_open = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (11, 11))
    big_holes = cv2.morphologyEx(inner_empty, cv2.MORPH_OPEN, k_open)
    n_hc, _, h_stats, h_cent = cv2.connectedComponentsWithStats(big_holes, connectivity=4)
    max_void_ratio = 0.0
    void_quad = ""
    if n_hc >= 2:
        areas = h_stats[1:, cv2.CC_STAT_AREA]
        best = int(np.argmax(areas)) + 1
        max_void_ratio = float(areas.max()) / float(inner_empty.size)
        cx, cy = h_cent[best]
        ih, iw = inner_empty.shape
        void_quad = ("上" if cy < ih / 2 else "下") + ("左" if cx < iw / 2 else "右")
        if max_void_ratio >= 0.42 and content_ratio >= 0.03:
            v_entry = {
                "code": "large_empty_void",
                "ratio": round(max_void_ratio, 3),
                "quadrant": void_quad,
                "detail": f"版心出现大块连续留白（最大单块占 {max_void_ratio:.1%}，位于{void_quad}区）"
                          + ("（已按 intentional_whitespace 豁免）" if intent.get("intentional_whitespace") else ""),
            }
            if intent.get("intentional_whitespace"):
                exemptions.append(v_entry)
            else:
                warnings.append(v_entry)

    # 4) 局部低对比度细节检测（如深绿底压暗红印：色相有差异但亮度差极低）
    lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB).astype(np.float32)
    L_ch = lab[..., 0]
    ab_grad = np.hypot(cv2.Sobel(lab[..., 1], cv2.CV_32F, 1, 0, ksize=3),
                       cv2.Sobel(lab[..., 1], cv2.CV_32F, 0, 1, ksize=3)) + \
              np.hypot(cv2.Sobel(lab[..., 2], cv2.CV_32F, 1, 0, ksize=3),
                       cv2.Sobel(lab[..., 2], cv2.CV_32F, 0, 1, ksize=3))
    L_grad = np.hypot(cv2.Sobel(L_ch, cv2.CV_32F, 1, 0, ksize=3),
                      cv2.Sobel(L_ch, cv2.CV_32F, 0, 1, ksize=3))
    # 存在明显色相边缘（如红压绿）却几乎无亮度反差（深压深）
    low_lum_chroma_edges = (ab_grad > 38.0) & (L_grad < 18.0) & (L_ch < 130.0)
    if manifest_slots:
        art_mask = np.zeros((work_h, work_w), dtype=bool)
        for s_k, s_v in manifest_slots.items():
            if not isinstance(s_v, dict) or str(s_k).lower().startswith("seal"):
                continue
            if s_v.get("kind") in ("image", "custom_shape") and s_v.get("file"):
                ib = s_v.get("ink_box") or s_v.get("box") or {}
                bw_in, bh_in = float(ib.get("w_in", 0)), float(ib.get("h_in", 0))
                if bw_in * bh_in > 0.08 * 13.333 * 7.5:
                    px0 = max(0, int(round(float(ib.get("x_in", 0)) / 13.333 * work_w)))
                    py0 = max(0, int(round(float(ib.get("y_in", 0)) / 7.5 * work_h)))
                    px1 = min(work_w, int(round((float(ib.get("x_in", 0)) + bw_in) / 13.333 * work_w)))
                    py1 = min(work_h, int(round((float(ib.get("y_in", 0)) + bh_in) / 7.5 * work_h)))
                    if px1 > px0 and py1 > py0:
                        art_mask[py0:py1, px0:px1] = True
        low_lum_chroma_edges = low_lum_chroma_edges & (~art_mask)

    low_contrast_ratio = float(low_lum_chroma_edges.mean())
    if low_contrast_ratio >= 0.0008:
        lc_entry = {
            "code": "low_contrast_dark_on_dark",
            "ratio": round(low_contrast_ratio, 5),
            "detail": f"检测到暗底暗色低亮度对比细节区（占比 {low_contrast_ratio:.3%}）"
                      + ("（已按 intentional_rich_artwork 豁免）" if intent.get("intentional_rich_artwork") else "，如深绿/深底压暗红印"),
        }
        if intent.get("intentional_rich_artwork"):
            exemptions.append(lc_entry)
        else:
            warnings.append(lc_entry)

    # 5) 可选与原图做布局覆盖率 & 色彩分布对比
    orig_compare: dict[str, Any] | None = None
    if orig_path is not None and orig_path.exists():
        with Image.open(orig_path) as oim:
            o_rgb = cv2.resize(np.asarray(oim.convert("RGB")), (work_w, work_h), interpolation=cv2.INTER_AREA)
        o_bg = _estimate_bg_color(o_rgb)
        o_mask = (np.linalg.norm(o_rgb.astype(np.float32) - o_bg[None, None, :], axis=2) > 22.0).astype(np.uint8)

        inter = int((content_mask & o_mask).sum())
        union = int((content_mask | o_mask).sum())
        layout_iou = inter / max(union, 1)

        # 四象限内容密度差
        hh, ww = work_h // 2, work_w // 2
        quad_diffs = []
        for r0, r1 in ((0, hh), (hh, work_h)):
            for c0, c1 in ((0, ww), (ww, work_w)):
                d_q = abs(float(content_mask[r0:r1, c0:c1].mean()) - float(o_mask[r0:r1, c0:c1].mean()))
                quad_diffs.append(round(d_q, 3))

        # HSV 色彩直方图相关性
        h1 = cv2.calcHist([cv2.cvtColor(rgb, cv2.COLOR_RGB2HSV)], [0, 1], None, [30, 32], [0, 180, 0, 256])
        h2 = cv2.calcHist([cv2.cvtColor(o_rgb, cv2.COLOR_RGB2HSV)], [0, 1], None, [30, 32], [0, 180, 0, 256])
        cv2.normalize(h1, h1)
        cv2.normalize(h2, h2)
        color_corr = float(cv2.compareHist(h1, h2, cv2.HISTCMP_CORREL))

        g1 = cv2.resize(cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY), (160, 90), interpolation=cv2.INTER_AREA)
        g2 = cv2.resize(cv2.cvtColor(o_rgb, cv2.COLOR_RGB2GRAY), (160, 90), interpolation=cv2.INTER_AREA)
        ssim_val = _approx_ssim(g1, g2)

        orig_compare = {
            "orig_file": orig_path.name,
            "layout_iou": round(layout_iou, 3),
            "quadrant_density_diff": quad_diffs,
            "max_quad_diff": max(quad_diffs),
            "color_hist_corr": round(color_corr, 3),
            "ssim_approx": round(ssim_val, 3),
        }
        if layout_iou < 0.25 and max(quad_diffs) > 0.35:
            warnings.append({
                "code": "layout_drift_vs_orig",
                "detail": f"与原稿版面覆盖率偏差较大（IoU={layout_iou:.2f}, 最大象限差={max(quad_diffs):.2f}）",
            })

    status = "ALERT" if alerts else ("WARN" if warnings else "PASS")
    return {
        "slide_id": slide_id,
        "file": img_path.name,
        "size_px": [full_w, full_h],
        "bg_hex": bg_hex,
        "mean_luma": round(float(rgb.mean()), 1),
        "content_ratio": round(content_ratio, 4),
        "max_void_ratio": round(max_void_ratio, 4),
        "void_quadrant": void_quad,
        "status": status,
        "alerts": alerts,
        "warnings": warnings,
        "exemptions": exemptions,
        "orig_compare": orig_compare,
    }


def render_contact_sheet(
    slide_paths: list[Path],
    records: list[dict[str, Any]],
    out_jpg: Path,
    font_path: Path,
    title: str = "幻灯片真机渲染视觉终审总览",
    cols: int = 4,
    thumb_w: int = 460,
) -> Path:
    """生成带真实中文字体状态标签的总览拼接图（零 □□□ 豆腐块）。"""
    n = len(slide_paths)
    cols = max(1, min(cols, n))
    rows = math.ceil(n / cols)
    thumb_h = int(round(thumb_w * 9 / 16))
    pad = 18
    label_h = 42
    header_h = 68

    W = pad + cols * (thumb_w + pad)
    H = header_h + pad + rows * (thumb_h + label_h + pad)
    canvas = Image.new("RGB", (W, H), (244, 243, 238))
    d = ImageDraw.Draw(canvas)

    f_title = ImageFont.truetype(str(font_path), 24, index=0)
    f_sub = ImageFont.truetype(str(font_path), 16, index=0)
    f_lab = ImageFont.truetype(str(font_path), 16, index=0)
    f_tag = ImageFont.truetype(str(font_path), 13, index=0)

    n_pass = sum(1 for r in records if r["status"] == "PASS")
    n_warn = sum(1 for r in records if r["status"] == "WARN")
    n_alert = sum(1 for r in records if r["status"] == "ALERT")

    # 顶栏
    d.rectangle([0, 0, W, header_h], fill=(34, 62, 44))
    d.text((pad, 14), f"{title}（共 {n} 页）", font=f_title, fill=(247, 244, 233))
    summary_txt = f"正常: {n_pass}   预警: {n_warn}   高危: {n_alert}   ｜ 请结合 visual_audit.md 逐页终审"
    d.text((pad, 44), summary_txt, font=f_sub, fill=(210, 224, 212))

    status_colors = {
        "PASS": ((34, 114, 66), "正常"),
        "WARN": ((186, 118, 22), "预警"),
        "ALERT": ((184, 42, 36), "高危"),
    }
    code_cn = {
        "blank_slide": "空白页",
        "edge_touch_warn": "贴边硬切",
        "large_empty_void": "大块空洞",
        "low_contrast_dark_on_dark": "暗底低对比",
        "layout_drift_vs_orig": "版面偏移",
    }

    for idx, (p, rec) in enumerate(zip(slide_paths, records)):
        r, c = idx // cols, idx % cols
        x0 = pad + c * (thumb_w + pad)
        y0 = header_h + pad + r * (thumb_h + label_h + pad)

        # 卡片底座
        d.rectangle([x0 - 2, y0 - 2, x0 + thumb_w + 2, y0 + thumb_h + label_h], fill=(255, 255, 255), outline=(212, 208, 198), width=1)
        with Image.open(p) as im0:
            th = im0.convert("RGB").resize((thumb_w, thumb_h), Image.LANCZOS)
        canvas.paste(th, (x0, y0))

        # 底部中文标签条
        ly = y0 + thumb_h + 8
        pill_col, pill_txt = status_colors[rec["status"]]
        d.rounded_rectangle([x0 + 6, ly, x0 + 54, ly + 24], radius=4, fill=pill_col)
        d.text((x0 + 16, ly + 3), pill_txt, font=f_tag, fill=(255, 255, 255))

        id_txt = f"第{idx + 1:02d}页 · {rec['slide_id']}"
        d.text((x0 + 64, ly + 2), id_txt, font=f_lab, fill=(38, 38, 36))

        issue_codes = [code_cn.get(it["code"], it["code"]) for it in (rec["alerts"] + rec["warnings"])]
        if issue_codes:
            tag_txt = " / ".join(dict.fromkeys(issue_codes))[:22]
            d.text((x0 + 195, ly + 4), tag_txt, font=f_tag, fill=pill_col)
        else:
            d.text((x0 + 195, ly + 4), f"内容 {rec['content_ratio']*100:.0f}% · 底 {rec['bg_hex']}", font=f_tag, fill=(118, 115, 108))

    out_jpg.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_jpg, quality=92)
    return out_jpg


def render_compare_sheet(
    pairs: list[tuple[Path, Path, dict[str, Any]]],
    out_jpg: Path,
    font_path: Path,
    thumb_w: int = 440,
) -> Path:
    """当提供 --orig-dir 时，输出左右对照拼图（原稿 vs 渲染终版）。"""
    thumb_h = int(round(thumb_w * 9 / 16))
    pad = 16
    row_h = thumb_h + 34
    header_h = 56
    W = pad * 3 + thumb_w * 2
    H = header_h + pad + len(pairs) * (row_h + pad)
    canvas = Image.new("RGB", (W, H), (244, 243, 238))
    d = ImageDraw.Draw(canvas)
    f_t = ImageFont.truetype(str(font_path), 20, index=0)
    f_l = ImageFont.truetype(str(font_path), 15, index=0)

    d.rectangle([0, 0, W, header_h], fill=(34, 62, 44))
    d.text((pad, 15), f"原稿 vs 终版逐页对照总览（共 {len(pairs)} 组）", font=f_t, fill=(247, 244, 233))

    for i, (op, sp, rec) in enumerate(pairs):
        y0 = header_h + pad + i * (row_h + pad)
        with Image.open(op) as im1:
            canvas.paste(im1.convert("RGB").resize((thumb_w, thumb_h), Image.LANCZOS), (pad, y0))
        with Image.open(sp) as im2:
            canvas.paste(im2.convert("RGB").resize((thumb_w, thumb_h), Image.LANCZOS), (pad * 2 + thumb_w, y0))
        cmp_info = rec.get("orig_compare") or {}
        d.text((pad, y0 + thumb_h + 6), f"原稿：{op.name}", font=f_l, fill=(60, 60, 58))
        d.text(
            (pad * 2 + thumb_w, y0 + thumb_h + 6),
            f"终版：{rec['slide_id']}（布局IoU={cmp_info.get('layout_iou', '-')}, 色彩相关={cmp_info.get('color_hist_corr', '-')}）",
            font=f_l,
            fill=(34, 80, 47),
        )

    out_jpg.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_jpg, quality=92)
    return out_jpg


def write_markdown_report(report: dict[str, Any], out_md: Path) -> Path:
    lines: list[str] = [
        "# 视觉终审自检报告（visual_audit）",
        "",
        f"- **渲染目录**：`{report['slides_dir']}`",
        f"- **总页数**：{report['total_slides']}（正常 `{report['summary']['pass']}` / 预警 `{report['summary']['warn']}` / 高危 `{report['summary']['alert']}`）",
        f"- **总览拼图**：`{report['contact_sheet']}`（标注字体：`{report['ui_font']}`）",
    ]
    if report.get("compare_sheet"):
        lines.append(f"- **原稿对照图**：`{report['compare_sheet']}`")
    lines += [
        "",
        "## 一、像素级自动体检汇总",
        "",
        "| 页码 | 文件 | 状态 | 底色 | 内容占比 | 最大空洞 | 自动预警项 |",
        "|---|---|---|---:|---:|---:|---|",
    ]
    for rec in report["slides"]:
        issues = [it["detail"] for it in (rec["alerts"] + rec["warnings"])]
        ex_list = [f"[设计豁免] {it['detail']}" for it in rec.get("exemptions", [])]
        issue_str = "；".join(issues + ex_list) if (issues or ex_list) else "无"
        lines.append(
            f"| {rec['slide_id']} | `{rec['file']}` | **{rec['status']}** | `{rec['bg_hex']}` | "
            f"{rec['content_ratio']*100:.1f}% | {rec['max_void_ratio']*100:.1f}%({rec['void_quadrant'] or '-'}) | {issue_str} |"
        )

    lines += [
        "",
        "## 二、独立上下文逐页视觉终审核查清单（交付前必勾）",
        "",
        "> 请使用**干净上下文**（或独立审片环节）直接打开 `contact_sheet.jpg` 与预警页原图，逐项核查后再交付：",
        "",
        "- [ ] **全局页序逻辑**：封面 → 目录 → 章节页 → 对应正文页 → 结语 → 封底顺序无倒置（严防出现章节页紧贴封底、结语跑在末章之前等机械照抄拼图事故）。",
        "- [ ] **坏图与缺字资产**：逐一核对每枚印章字形完整无缺字、边框闭合无右缘断口；书法艺术字无竖切/截断/撞字；无 `「」` 或生僻字意外回退细线框。",
        "- [ ] **抠图边缘与投影**：检查折扇/人物/插图边缘无棚拍灰影残留、无白边锯齿、无内部浅色纸面被抠穿；异形窗格/条幅裁切干净利落。",
        "- [ ] **文字排版与避头点**：横排正文无穿竖线/压图/出界/孤标点独占末行；竖排诗词列首绝无 `，。、；：！？` 孤标点；正立竖排英文未歪倒 90°。",
        "- [ ] **锚定与对比度**：印章未压住标题或正文着墨字；深色底块上的印章/文字对比度清晰（深底已切换白文印或浅色字）。",
        "- [ ] **同页字号层级**：同页多栏正文保持统一字号；表头字号不小于表格正文；无整页大块死白空洞。",
        "",
        "### 逐页复核勾选",
        "",
    ]
    for rec in report["slides"]:
        ex_list = [f"[设计豁免] {it['detail']}" for it in rec.get("exemptions", [])]
        all_notes = [it["detail"] for it in (rec["alerts"] + rec["warnings"])] + ex_list
        hint = "；".join(all_notes) or "像素自动体检通过，仍需肉眼复核审美与字形"
        lines.append(f"- [ ] **{rec['slide_id']}** (`{rec['file']}`, {rec['status']}) — {hint}")

    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out_md


def run_audit(
    slides_dir: Path,
    out_dir: Path | None = None,
    orig_dir: Path | None = None,
    manifest_path: Path | None = None,
    cols: int = 4,
    thumb_w: int = 460,
    title: str = "幻灯片真机渲染视觉终审总览",
) -> dict[str, Any]:
    slides_dir = slides_dir.resolve()
    out_dir = (out_dir or slides_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    slide_paths = discover_slides(slides_dir)
    if not slide_paths:
        raise FileNotFoundError(f"在 {slides_dir} 未发现任何幻灯片渲染图")

    orig_paths: list[Path] = discover_slides(orig_dir.resolve()) if orig_dir and orig_dir.exists() else []
    manifest_list = _load_manifest_entries(manifest_path)

    records: list[dict[str, Any]] = []
    compare_pairs: list[tuple[Path, Path, dict[str, Any]]] = []
    for idx, sp in enumerate(slide_paths):
        sid = manifest_list[idx][0] if idx < len(manifest_list) else f"P{idx + 1:02d}"
        m_slots = manifest_list[idx][1] if idx < len(manifest_list) else None
        d_intent = manifest_list[idx][2] if idx < len(manifest_list) else {}
        op = orig_paths[idx] if idx < len(orig_paths) else None
        rec = analyze_slide(sp, sid, orig_path=op, manifest_slots=m_slots, design_intent=d_intent)
        records.append(rec)
        if op is not None:
            compare_pairs.append((op, sp, rec))

    ui_font = locate_chinese_ui_font()
    contact_path = render_contact_sheet(
        slide_paths, records, out_dir / "contact_sheet.jpg", ui_font,
        title=title, cols=cols, thumb_w=thumb_w,
    )
    compare_path = None
    if compare_pairs:
        compare_path = render_compare_sheet(
            compare_pairs, out_dir / "contact_sheet_compare.jpg", ui_font, thumb_w=thumb_w
        )

    summary = {
        "pass": sum(1 for r in records if r["status"] == "PASS"),
        "warn": sum(1 for r in records if r["status"] == "WARN"),
        "alert": sum(1 for r in records if r["status"] == "ALERT"),
    }
    report: dict[str, Any] = {
        "slides_dir": str(slides_dir),
        "out_dir": str(out_dir),
        "total_slides": len(records),
        "ui_font": ui_font.name,
        "contact_sheet": str(contact_path),
        "compare_sheet": str(compare_path) if compare_path else None,
        "summary": summary,
        "slides": records,
    }

    json_path = out_dir / "visual_audit.json"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md_path = write_markdown_report(report, out_dir / "visual_audit.md")
    report["json_report"] = str(json_path)
    report["md_report"] = str(md_path)
    return report


def main(argv: Sequence[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="PPT 真机渲染图视觉自检与中文总览图生成器")
    p.add_argument("slides_dir", type=Path, help="render_verify 导出的 slide_*.png 所在目录")
    p.add_argument("--out-dir", type=Path, default=None, help="报告与总览图输出目录（默认同 slides_dir）")
    p.add_argument("--orig-dir", type=Path, default=None, help="可选：原稿切页图目录（用于版面与色彩对比）")
    p.add_argument("--manifest", type=Path, default=None, help="可选：*_manifest.json 路径")
    p.add_argument("--cols", type=int, default=4, help="总览拼图列数（默认 4）")
    p.add_argument("--thumb-w", type=int, default=460, help="单张缩略图宽（默认 460px）")
    p.add_argument("--title", default="幻灯片真机渲染视觉终审总览", help="总览图标题")
    args = p.parse_args(argv)

    rep = run_audit(
        slides_dir=args.slides_dir,
        out_dir=args.out_dir,
        orig_dir=args.orig_dir,
        manifest_path=args.manifest,
        cols=args.cols,
        thumb_w=args.thumb_w,
        title=args.title,
    )
    print(
        f"VISUAL_AUDIT_OK slides={rep['total_slides']} "
        f"pass={rep['summary']['pass']} warn={rep['summary']['warn']} alert={rep['summary']['alert']} "
        f"font={rep['ui_font']}"
    )
    print(f"  contact_sheet: {rep['contact_sheet']}")
    print(f"  json_report  : {rep['json_report']}")
    print(f"  md_report    : {rep['md_report']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
