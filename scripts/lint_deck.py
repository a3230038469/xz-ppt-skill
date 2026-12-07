#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""lint_deck.py —— 出片后几何 + 视觉 + 字体真机硬门禁（PPT 复刻质检）

读入已经生成的 .pptx（自动联动同目录 *_manifest.json 与 *_fit_report.json 及
references/font_index.json），在真机渲染前拦住绝大多数排版、遮挡、对比度、
坏图、缺字、避头点与暴缩问题。兼容 v1.0 / v2.0 / v2.1 蓝图产物。

核心检查项：
  [error]
    out_of_canvas       元素出画布/出血过多
    text_overflow       文字排进框里纵向或单行横向溢出（支持横排/竖排与 word_wrap=False）
    fit_overflow        fit_report 明确记录溢出（ok=False）
    fit_severe_shrink   fit_report 触发超出 shrink_tolerance 的暴缩
    image_stretch       图片无裁剪被拉伸变形 > 5%（显式声明 stretch 除外）
    font_floor          字号低于地板
    asset_from_source   素材直接取自原稿截图裁片（02_pages/_grid/raw_slides）
    seal_orphan         印章无宿主、离宿主着墨区太远，或 @page 印章压到他物
    seal_overlaps_host  印章反向覆盖宿主着墨文字/艺术字（>10% 且未声明 allow_overlap）
    kinsoku_start       中文避头点违规（行首/竖排列首出现 ，。、；：！？）》】」』”’·…）
    low_contrast        文字或印章与底层背景对比度 < 2.5:1（3.5:1 内为 warn）
    text_occluded       高层不透明色块/图片实像素压死低层文字
    text_crosses_line   文字着墨区穿越细长分隔线
    image_edge_clipped  透明艺术字/书法 PNG 疑似被直刀硬切（内部断头台竖切或 0px 贴边切字）
    seal_broken         印章内部出现大面积单侧缺字空缺
    missing_glyph       实际文案字符不在所用本机字体 cmap 中（真机必掉字/回退）
  [warn]
    text_overlap        两块文字着墨区互压
    empty_text          空文本框
    flat_patch          插画/照片中疑似残留大块纯色漏色补丁（已按 alpha 掩膜透明区）
    orphan_punct        段末折行出现孤标点独占一行
    line_cuts_image     细长装饰线横穿切割插画/照片实体像素
    seal_border_gap     印章朱文外框存在明显断口
    shadow_halo_warn    透明抠图底缘疑似残留棚拍深灰硬投影
    font_not_installed  PPTX 引用字体未安装在本机系统字体目录（gdi=False 或未收录）
    body_size_inconsistent 同页多段正文出现明显字号跳变
    hierarchy_inverted  同页表头/小标题字号反小于正文（层级倒挂）
  [info]
    text_over_image     文字压在小图/插画上（设计意图可忽略）

用法：
  python lint_deck.py <deck.pptx> [--manifest <m.json>] [--fit-report <f.json>]
                      [--json out.json] [--floor 8] [--strict]
退出码：0 = 无 error；1 = 有 error（--strict 时 warn 也算失败）。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
DEFAULT_FONT_INDEX = SKILL_ROOT / "references" / "font_index.json"

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

try:
    from scan_fonts import check_text_coverage
except Exception:  # pragma: no cover
    check_text_coverage = None

EMU_IN = 914400.0
LH_DEFAULT = 1.26          # PowerPoint 单倍行距估算系数
VERT_CHAR_STEP = 1.06      # 竖排单字纵步进系数
VERT_COL_STEP = 1.25       # 竖排列宽系数

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A_NS}

KINSOKU_START = set("，。、；：！？）》】」』”’·…")
ALL_PUNCT = KINSOKU_START | set(",.;:!?)]}\"'-—~")

STD_SYS_FONTS = {
    "calibri", "cambria", "arial", "times new roman", "georgia", "verdana",
    "tahoma", "segoe ui", "consolas", "courier new", "simsun", "simhei",
    "kaiti", "fangsong", "microsoft yahei", "dengxian", "宋体", "黑体",
    "楷体", "仿宋", "微软雅黑", "等线", "+mn-lt", "+mn-ea", "+mj-lt", "+mj-ea",
}

LEVEL = {
    "out_of_canvas": "error",
    "text_overflow": "error",
    "fit_overflow": "error",
    "fit_severe_shrink": "error",
    "image_stretch": "error",
    "font_floor": "error",
    "asset_from_source": "error",
    "seal_orphan": "error",
    "seal_overlaps_host": "error",
    "kinsoku_start": "error",
    "low_contrast": "error",
    "text_occluded": "error",
    "text_crosses_line": "error",
    "image_edge_clipped": "error",
    "seal_broken": "error",
    "missing_glyph": "error",
    "text_overlap": "warn",
    "empty_text": "warn",
    "flat_patch": "warn",
    "orphan_punct": "warn",
    "line_cuts_image": "warn",
    "seal_border_gap": "warn",
    "shadow_halo_warn": "warn",
    "font_not_installed": "warn",
    "body_size_inconsistent": "warn",
    "hierarchy_inverted": "warn",
    "text_over_image": "info",
}


# ---------------------------------------------------------------- 图像解码（Windows 中文路径安全）

def _imread_unicode(path: str | Path) -> np.ndarray | None:
    """Windows 中文路径安全读取图像，替代裸 cv2.imread。"""
    try:
        p = Path(path)
        if not p.is_file():
            return None
        buf = np.fromfile(str(p), dtype=np.uint8)
        if buf.size == 0:
            return None
        return cv2.imdecode(buf, cv2.IMREAD_UNCHANGED)
    except Exception:
        return None


def _imdecode_bytes(blob: bytes) -> np.ndarray | None:
    try:
        buf = np.frombuffer(blob, dtype=np.uint8)
        if buf.size == 0:
            return None
        return cv2.imdecode(buf, cv2.IMREAD_UNCHANGED)
    except Exception:
        return None


def _resolve_asset_path(src: str, deck_dir: Path) -> Path | None:
    if not src:
        return None
    p = Path(src)
    if p.is_absolute():
        return p if p.exists() else None
    cand1 = deck_dir / p
    if cand1.exists():
        return cand1
    if p.exists():
        return p
    return None


# ---------------------------------------------------------------- 几何与颜色基础

def _in(v) -> float:
    return float(v) / EMU_IN if v is not None else 0.0


def _rect(sh) -> tuple[float, float, float, float]:
    l, t = _in(sh.left), _in(sh.top)
    return (l, t, l + _in(sh.width), t + _in(sh.height))


def _area(a) -> float:
    return max(0.0, a[2] - a[0]) * max(0.0, a[3] - a[1])


def _inter(a, b) -> float:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return max(0.0, w) * max(0.0, h)


def _visible_ratio(r, W: float, H: float) -> float:
    w = max(0.0, min(r[2], W) - max(r[0], 0.0))
    h = max(0.0, min(r[3], H) - max(r[1], 0.0))
    return (w * h) / max(1e-6, _area(r))


def _hex_to_rgb(hx: str) -> tuple[float, float, float] | None:
    s = (hx or "").strip().lstrip("#")
    if len(s) != 6:
        return None
    try:
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    except Exception:
        return None


def _rel_luminance(rgb: tuple[float, float, float]) -> float:
    def _lin(c: float) -> float:
        x = max(0.0, min(255.0, c)) / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])


def _contrast_ratio(rgb1: tuple[float, float, float], rgb2: tuple[float, float, float]) -> float:
    l1, l2 = _rel_luminance(rgb1), _rel_luminance(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _blend_rgb(bg: tuple[float, float, float], fg: tuple[float, float, float], alpha: float) -> tuple[float, float, float]:
    a = max(0.0, min(1.0, alpha))
    return (bg[0] * (1 - a) + fg[0] * a, bg[1] * (1 - a) + fg[1] * a, bg[2] * (1 - a) + fg[2] * a)


def _shape_fill_rgba(sh) -> tuple[tuple[float, float, float], float] | None:
    spPr = sh._element.find("p:spPr", {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"})
    if spPr is None:
        return None
    sf = spPr.find("a:solidFill", NS)
    if sf is None:
        return None
    srgb = sf.find("a:srgbClr", NS)
    if srgb is None:
        return None
    rgb = _hex_to_rgb(srgb.attrib.get("val", ""))
    if rgb is None:
        return None
    alpha = 1.0
    al = srgb.find("a:alpha", NS)
    if al is not None and "val" in al.attrib:
        try:
            alpha = int(al.attrib["val"]) / 100000.0
        except Exception:
            pass
    return rgb, alpha


def _slide_bg_rgb(slide) -> tuple[float, float, float]:
    try:
        bg = slide._element.find(".//p:bg/p:bgPr/a:solidFill/a:srgbClr",
                                 {"p": "http://schemas.openxmlformats.org/presentationml/2006/main", "a": A_NS})
        if bg is not None:
            rgb = _hex_to_rgb(bg.attrib.get("val", ""))
            if rgb is not None:
                return rgb
    except Exception:
        pass
    return (255.0, 255.0, 255.0)


# ---------------------------------------------------------------- 图像体检算子

def _flat_patch(im: np.ndarray | None, min_ratio: float = 0.015) -> bool:
    """透明抠图/合成素材里是否存在疑似漏色/残片的大块纯色补丁（已按 alpha 掩膜透明区）。
    仅针对含透明背景的 RGBA 素材，避免把现代扁平插画整图误报为漏色补丁。
    """
    if im is None or im.ndim < 3 or im.shape[2] < 4:
        return False
    try:
        a0 = im[..., 3].astype(np.float32) / 255.0
        # 必须既非全空，又确实带有透明抠底区（全不透明整图扁平插画不适用此检测）
        if a0.mean() < 0.02 or (a0 < 0.08).mean() < 0.03:
            return False
        h, w = im.shape[:2]
        k = 640.0 / max(h, w)
        if k < 1.0:
            im = cv2.resize(im, (max(1, int(w * k)), max(1, int(h * k))), interpolation=cv2.INTER_AREA)
        bgr = im[..., :3]
        opaque = (im[..., 3] > 90) if im.shape[2] == 4 else np.ones(bgr.shape[:2], dtype=bool)
        if opaque.sum() < 200:
            return False

        hsv = cv2.cvtColor(bgr, cv2.COLOR_BGR2HSV)
        sat = hsv[..., 1].astype(np.float32) / 255.0
        val = hsv[..., 2].astype(np.float32) / 255.0
        g = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY).astype(np.float32)
        mu = cv2.blur(g, (9, 9))
        sd = np.sqrt(np.maximum(cv2.blur(g * g, (9, 9)) - mu * mu, 0.0))

        # 仅在不透明区域内部检查纯色斑块，排除透明底噪点
        inner_opaque = cv2.erode(opaque.astype(np.uint8), np.ones((5, 5), np.uint8)) > 0
        mask = (inner_opaque & (sat > 0.28) & (val < 0.82) & (sd < 7.0)).astype(np.uint8)
        mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
        n, _, stats, _ = cv2.connectedComponentsWithStats(mask, 8)
        denom = max(1, int(opaque.sum()))
        for i in range(1, n):
            if stats[i, cv2.CC_STAT_AREA] / denom > min_ratio:
                return True
        return False
    except Exception:
        return False


def _is_monochrome_ink_asset(im: np.ndarray) -> bool:
    """判断 RGBA 图片是否为单色/双色书法字、印章、纯色装饰（不应按照片做 flat_patch 误报）。"""
    if im.ndim < 3 or im.shape[2] < 4:
        return False
    opaque = im[..., 3] > 128
    if opaque.sum() < 20:
        return True
    pts = im[opaque][:, :3].astype(np.float32)
    # 抽样计算颜色标准差，单色印章/书法字色彩极集中
    if len(pts) > 4000:
        pts = pts[:: len(pts) // 4000]
    return float(pts.std(axis=0).mean()) < 22.0


def _check_art_edge_clipped(im: np.ndarray) -> str | None:
    """检测透明艺术字/书法 PNG 是否存在内部断头台竖切或 0px 贴边硬切。"""
    if im is None or im.ndim < 3 or im.shape[2] < 4:
        return None
    a = im[..., 3]
    h, w = a.shape
    if h < 40 or w < 40:
        return None
    mask = a > 128
    if not mask.any():
        return None

    # 1) 内部断头台竖切检测（如无掩膜 paste 把前字一刀垂直切半：跨 2px 容忍 1px 抗锯齿，检查同列多笔陡降）
    vdrop_r = (a[:, :-2] > 180) & (a[:, 2:] < 10)
    vdrop_l = (a[:, 2:] > 180) & (a[:, :-2] < 10)
    min_col_sum = max(55, int(h * 0.18))
    for side_lbl, mat in (("右缘竖切", vdrop_r), ("左缘竖切", vdrop_l)):
        col_sums = mat.sum(axis=0)
        cand_cols = np.where(col_sums >= min_col_sum)[0]
        for cx in cand_cols:
            col = mat[:, cx]
            padded = np.concatenate(([False], col, [False]))
            diff = np.diff(padded.astype(np.int8))
            starts = np.where(diff == 1)[0]
            ends = np.where(diff == -1)[0]
            if len(starts):
                seg_lens = ends - starts
                big_segs = seg_lens[seg_lens >= 15]
                max_len = int(seg_lens.max())
                total_cut = int(big_segs.sum())
                n_segs = int(len(big_segs))
                if (n_segs >= 2 and total_cut >= max(60, int(h * 0.20))) or (max_len >= max(64, int(h * 0.26))):
                    return f"疑似内部垂直刀切（x={int(cx)+1}px 处 {n_segs} 段笔划被齐刀截断，总长 {total_cut}px/{total_cut/h*100:.0f}%高 {side_lbl}）"

    # 2) 0px 画布四边高密度紧贴硬切检测（艺术字紧贴画布 0px 边且有连续长实墨切边）
    for edge_name, strip in (("左边缘", mask[:, 0]), ("右边缘", mask[:, -1]),
                             ("上边缘", mask[0, :]), ("下边缘", mask[-1, :])):
        ln = len(strip)
        if strip.sum() < max(16, int(ln * 0.12)):
            continue
        padded = np.concatenate(([False], strip, [False]))
        diff = np.diff(padded.astype(np.int8))
        starts = np.where(diff == 1)[0]
        ends = np.where(diff == -1)[0]
        if len(starts) and int((ends - starts).max()) >= max(16, int(ln * 0.10)):
            return f"墨迹高密度紧贴 0px {edge_name}（疑似画布裁切截断）"
    return None


def _check_seal_integrity(im: np.ndarray) -> tuple[str | None, str | None]:
    """检测印章 PNG 完整性：返回 (missing_char_detail, border_gap_detail)。"""
    if im is None or im.ndim < 3 or im.shape[2] < 4:
        return None, None
    a = im[..., 3]
    ys, xs = np.where(a > 128)
    if len(ys) < 50:
        return "印章几乎全透明/无有效像素", None
    y0, y1, x0, x1 = int(ys.min()), int(ys.max()) + 1, int(xs.min()), int(xs.max()) + 1
    crop = a[y0:y1, x0:x1] > 128
    h, w = crop.shape
    if h < 24 or w < 24:
        return None, None

    # 判断是朱文细框印还是实心白文印（实心白文印内部像素占比 > 48%，字是透明/白色）
    overall_ink = float(crop.mean())
    if overall_ink > 0.48:
        # 实心底印章：以像素亮度或透明区分字迹（暂不做空半误报）
        return None, None

    # 1) 核心字区缺字检测（去掉外围 16% 边框带）
    mh, mw = max(4, int(h * 0.16)), max(4, int(w * 0.16))
    inner = crop[mh:h - mh, mw:w - mw]
    ih, iw = inner.shape
    missing_detail = None
    if ih >= 16 and iw >= 16:
        if h >= w * 0.85:
            top_d = float(inner[: ih // 2].mean())
            bot_d = float(inner[ih // 2 :].mean())
            top3_d = float(inner[: max(1, ih // 3)].mean())
            bot3_d = float(inner[int(ih * 0.67) :].mean())
            if min(top_d, bot_d) < 0.015 and max(top_d, bot_d) >= 0.06:
                side = "上半部" if top_d < bot_d else "下半部"
                missing_detail = f"印章内部{side}完全空白（上下墨量 {top_d*100:.1f}% vs {bot_d*100:.1f}%，疑似缺字）"
            elif h > w * 1.25 and min(top3_d, bot3_d) < 0.010 and max(top_d, bot_d) >= 0.08:
                side = "上部 1/3" if top3_d < bot3_d else "下部 1/3"
                missing_detail = f"竖印内部{side}大面积空白（{min(top3_d, bot3_d)*100:.1f}%，疑似缺字或布局异常）"
        else:
            left_d = float(inner[:, : iw // 2].mean())
            right_d = float(inner[:, iw // 2 :].mean())
            if min(left_d, right_d) < 0.015 and max(left_d, right_d) >= 0.06:
                side = "左半部" if left_d < right_d else "右半部"
                missing_detail = f"横印内部{side}完全空白（左右墨量 {left_d*100:.1f}% vs {right_d*100:.1f}%，疑似缺字）"

    # 2) 朱文外框断口检测（检查上下左右外框中段连续缺失 > 10%）
    border_gap_detail = None
    sides = [
        ("右框", crop[int(h * 0.15):int(h * 0.85), int(w * 0.82):].any(axis=1)),
        ("左框", crop[int(h * 0.15):int(h * 0.85), :max(1, int(w * 0.18))].any(axis=1)),
        ("上框", crop[:max(1, int(h * 0.18)), int(w * 0.15):int(w * 0.85)].any(axis=0)),
        ("下框", crop[int(h * 0.82):, int(w * 0.15):int(w * 0.85)].any(axis=0)),
    ]
    # 仅在至少有 3 条边明显存在外框时判定（排除无边框纯字印章）
    framed_sides = sum(1 for _, arr in sides if len(arr) > 0 and arr.mean() > 0.55)
    if framed_sides >= 3:
        for sname, arr in sides:
            if len(arr) < 12 or arr.mean() < 0.35:
                continue
            padded = np.concatenate(([True], arr, [True]))
            diff = np.diff((~padded).astype(np.int8))
            starts = np.where(diff == 1)[0]
            ends = np.where(diff == -1)[0]
            if len(starts):
                max_gap = int((ends - starts).max())
                ratio = max_gap / len(arr)
                if ratio >= 0.10 and max_gap >= 12:
                    border_gap_detail = f"印章{sname}存在明显断口（连续缺口占中段 {ratio*100:.0f}%）"
                    break
    return missing_detail, border_gap_detail


def _check_shadow_halo(im: np.ndarray) -> str | None:
    """检测透明抠图底缘是否残留棚拍灰影（平滑中性/暖灰块紧贴暗色物体下方并毗邻透明外缘）。"""
    if im is None or im.ndim < 3 or im.shape[2] < 4:
        return None
    h, w = im.shape[:2]
    if h < 64 or w < 64:
        return None
    sc = 480.0 / max(h, w)
    if sc < 1.0:
        im = cv2.resize(im, (max(1, int(w * sc)), max(1, int(h * sc))), interpolation=cv2.INTER_AREA)
    bgr = im[..., :3].astype(np.float32)
    a = im[..., 3].astype(np.float32)
    vis = a >= 25
    vis_cnt = int(vis.sum())
    if vis_cnt < 500 or (a < 15).mean() < 0.08:
        return None
    b, g, r = bgr[..., 0], bgr[..., 1], bgr[..., 2]
    lum = 0.114 * b + 0.587 * g + 0.299 * r
    chroma = bgr.max(axis=2) - bgr.min(axis=2)
    dark = (a > 235) & (lum < 75)
    if dark.sum() / vis_cnt < 0.08:
        return None
    below_dark = np.zeros_like(dark)
    for dy in range(3, 27, 3):
        below_dark[dy:, :] |= dark[:-dy, :]
    near_ext = cv2.dilate((a < 15).astype(np.uint8), np.ones((27, 27), np.uint8)) > 0
    mu = cv2.blur(lum, (7, 7))
    sd = np.sqrt(np.maximum(cv2.blur(lum * lum, (7, 7)) - mu * mu, 0.0))
    shd = (
        below_dark & (~dark) & near_ext
        & (a >= 30) & (chroma <= 22)
        & (lum >= 115) & (lum <= 228)
        & (sd < 12.0) & (r >= b - 3.0)
    )
    n, _, st, _ = cv2.connectedComponentsWithStats(shd.astype(np.uint8), 8)
    big_cc = sum(int(st[i, cv2.CC_STAT_AREA]) for i in range(1, n) if st[i, cv2.CC_STAT_AREA] >= 60)
    if big_cc >= 350 and (big_cc / vis_cnt) >= 0.006:
        return f"暗色主体下方外缘残留平滑灰影（占可见区 {big_cc/vis_cnt*100:.1f}%，疑似棚拍投影未剥离）"
    return None


def _pic_region_opaque_and_rgb(
    im: np.ndarray | None,
    pic_rect: tuple[float, float, float, float],
    crop_lrtb: tuple[float, float, float, float],
    query_rect: tuple[float, float, float, float],
) -> tuple[float, tuple[float, float, float] | None]:
    """计算图片在 query_rect 区域内的实像素占比（0..1）与实像素平均 RGB。"""
    if im is None or im.ndim < 3:
        return 0.0, None
    ix0, iy0 = max(pic_rect[0], query_rect[0]), max(pic_rect[1], query_rect[1])
    ix1, iy1 = min(pic_rect[2], query_rect[2]), min(pic_rect[3], query_rect[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0, None
    pw, ph = max(1e-6, pic_rect[2] - pic_rect[0]), max(1e-6, pic_rect[3] - pic_rect[1])
    cl, cr, ct, cb = crop_lrtb
    vis_w = max(1e-4, 1.0 - cl - cr)
    vis_h = max(1e-4, 1.0 - ct - cb)

    u0 = cl + ((ix0 - pic_rect[0]) / pw) * vis_w
    u1 = cl + ((ix1 - pic_rect[0]) / pw) * vis_w
    v0 = ct + ((iy0 - pic_rect[1]) / ph) * vis_h
    v1 = ct + ((iy1 - pic_rect[1]) / ph) * vis_h

    ih, iw = im.shape[:2]
    px0 = max(0, min(iw - 1, int(u0 * iw)))
    px1 = max(px0 + 1, min(iw, int(u1 * iw)))
    py0 = max(0, min(ih - 1, int(v0 * ih)))
    py1 = max(py0 + 1, min(ih, int(v1 * ih)))
    patch = im[py0:py1, px0:px1]
    if patch.size == 0:
        return 0.0, None

    cover_frac = ((ix1 - ix0) * (iy1 - iy0)) / max(1e-6, _area(query_rect))
    if patch.shape[2] == 4:
        a = patch[..., 3].astype(np.float32) / 255.0
        opaque_ratio = float((a > 0.45).mean()) * cover_frac
        wsum = float(a.sum())
        if wsum < 1.0:
            return opaque_ratio, None
        bgr = patch[..., :3].astype(np.float32)
        mean_b = float((bgr[..., 0] * a).sum() / wsum)
        mean_g = float((bgr[..., 1] * a).sum() / wsum)
        mean_r = float((bgr[..., 2] * a).sum() / wsum)
        return opaque_ratio, (mean_r, mean_g, mean_b)

    bgr = patch[..., :3].astype(np.float32)
    return cover_frac, (float(bgr[..., 2].mean()), float(bgr[..., 1].mean()), float(bgr[..., 0].mean()))


def _seal_ink_rgb(im: np.ndarray | None) -> tuple[tuple[float, float, float] | None, float]:
    """返回印章实像素平均 RGB 与内部明暗差（用于区分高对比白文红印 vs 细线朱文印）。"""
    if im is None or im.ndim < 3:
        return None, 0.0
    if im.shape[2] == 4:
        mask = im[..., 3] > 128
    else:
        mask = np.ones(im.shape[:2], dtype=bool)
    if mask.sum() < 10:
        return None, 0.0
    pts = im[mask][:, :3].astype(np.float32)
    rgb = (float(pts[:, 2].mean()), float(pts[:, 1].mean()), float(pts[:, 0].mean()))
    lums = 0.299 * pts[:, 2] + 0.587 * pts[:, 1] + 0.114 * pts[:, 0]
    p95 = float(np.percentile(lums, 95))
    p10 = float(np.percentile(lums, 10))
    return rgb, (p95 - p10)


# ---------------------------------------------------------------- 文本解析与度量

def _body_props(sh) -> dict[str, Any]:
    bp = sh._element.find(".//a:bodyPr", NS)
    vert = bp.attrib.get("vert", "") if bp is not None else ""
    anchor = bp.attrib.get("anchor", "t") if bp is not None else "t"
    wrap = bp.attrib.get("wrap", "square") if bp is not None else "square"
    # python-pptx word_wrap=False 也写 wrap="none"
    word_wrap_false = (wrap == "none") or (sh.has_text_frame and sh.text_frame.word_wrap is False)
    return {"vert": vert, "anchor": anchor, "wrap_none": word_wrap_false}


def _primary_align(sh) -> str:
    for p in sh.text_frame.paragraphs:
        pPr = p._p.find("a:pPr", NS)
        if pPr is not None and "algn" in pPr.attrib:
            return pPr.attrib["algn"]
    return "l"


def _para_line_spacing(p, pt: float) -> float:
    pPr = p._p.find("a:pPr", NS)
    if pPr is not None:
        lnSpc = pPr.find("a:lnSpc", NS)
        if lnSpc is not None:
            pct = lnSpc.find("a:spcPct", NS)
            if pct is not None and "val" in pct.attrib:
                try:
                    return max(0.85, int(pct.attrib["val"]) / 100000.0)
                except Exception:
                    pass
            pts = lnSpc.find("a:spcPts", NS)
            if pts is not None and "val" in pts.attrib and pt > 0:
                try:
                    return max(0.85, (int(pts.attrib["val"]) / 100.0) / pt)
                except Exception:
                    pass
    return LH_DEFAULT


def _font_pt(sh) -> float:
    best = 0.0
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size is not None:
                best = max(best, r.font.size.pt)
        if p.font.size is not None:
            best = max(best, p.font.size.pt)
    return best


def _text_color_rgb(sh) -> tuple[float, float, float] | None:
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if not (r.text or "").strip():
                continue
            rPr = r._r.find("a:rPr", NS)
            if rPr is not None:
                srgb = rPr.find("a:solidFill/a:srgbClr", NS)
                if srgb is not None:
                    rgb = _hex_to_rgb(srgb.attrib.get("val", ""))
                    if rgb is not None:
                        return rgb
    return None


def _run_fonts_and_texts(sh) -> list[tuple[str, str]]:
    """提取每个 run 的 (实际字体名, 文本)。"""
    out: list[tuple[str, str]] = []
    for p in sh.text_frame.paragraphs:
        pPr = p._p.find("a:pPr", NS)
        def_ea = def_lat = ""
        if pPr is not None:
            defRPr = pPr.find("a:defRPr", NS)
            if defRPr is not None:
                el = defRPr.find("a:ea", NS)
                if el is not None:
                    def_ea = el.attrib.get("typeface", "")
                el2 = defRPr.find("a:latin", NS)
                if el2 is not None:
                    def_lat = el2.attrib.get("typeface", "")
        for r in p.runs:
            txt = r.text or ""
            if not txt.strip():
                continue
            rPr = r._r.find("a:rPr", NS)
            ea = lat = ""
            if rPr is not None:
                el = rPr.find("a:ea", NS)
                if el is not None:
                    ea = el.attrib.get("typeface", "")
                el2 = rPr.find("a:latin", NS)
                if el2 is not None:
                    lat = el2.attrib.get("typeface", "")
            has_cjk = any(ord(c) >= 0x2E80 for c in txt)
            fname = (ea or lat or def_ea or def_lat or (r.font.name or "")) if has_cjk else (lat or ea or def_lat or def_ea or (r.font.name or ""))
            if fname:
                out.append((fname, txt))
    return out


def _char_em(ch: str, cjk_em: float = 1.0, ascii_em: float = 0.56) -> float:
    cp = ord(ch)
    if ch == " ":
        return 0.30
    if cp < 0x2E80:
        return ascii_em
    return cjk_em


def _measure_text_box(
    sh,
    rect: tuple[float, float, float, float],
    meta: dict[str, Any] | None = None,
    cjk_em: float = 1.0,
    ascii_em: float = 0.56,
) -> dict[str, Any]:
    """同时支持横排、竖排（eaVert/wordArtVert）、align/valign 与 word_wrap=False。"""
    meta = meta or {}
    pt = _font_pt(sh) or 18.0
    bp = _body_props(sh)
    vert = bp["vert"] or (str(meta.get("vertical") or "") if meta.get("vertical") not in (False, None) else "")
    is_vert = bool(vert) and vert not in ("horz", "none", "False")
    wrap_none = bp["wrap_none"] or bool(meta.get("single_line"))
    algn = _primary_align(sh)
    valign = bp["anchor"]

    w = max(0.05, rect[2] - rect[0])
    h = max(0.05, rect[3] - rect[1])

    wrapped_lines_text: list[str] = []
    if is_vert:
        # 竖排：字自上而下，列从右到左（eaVert）或从左到右（mongolianVert）
        is_stacked = vert in ("wordArtVert", "stacked")
        cols = 0
        max_col_h = 0.0
        for p in sh.text_frame.paragraphs:
            text = "".join(r.text for r in p.runs) or p.text
            if not text:
                continue
            if wrap_none:
                col_h = sum(
                    (0.85 if (is_stacked and ord(ch) < 0x2E80) else _char_em(ch, cjk_em, ascii_em))
                    * pt / 72.0 * VERT_CHAR_STEP
                    for ch in text
                )
                cols += 1
                max_col_h = max(max_col_h, col_h)
                wrapped_lines_text.append(text)
            else:
                cur_h = 0.0
                cur_s = ""
                n_col = 1
                for ch in text:
                    step = (
                        (0.85 if (is_stacked and ord(ch) < 0x2E80) else _char_em(ch, cjk_em, ascii_em))
                        * pt / 72.0 * VERT_CHAR_STEP
                    )
                    if cur_h + step > h and cur_h > 0:
                        wrapped_lines_text.append(cur_s)
                        max_col_h = max(max_col_h, cur_h)
                        n_col += 1
                        cur_h = step
                        cur_s = ch
                    else:
                        cur_h += step
                        cur_s += ch
                if cur_s:
                    wrapped_lines_text.append(cur_s)
                max_col_h = max(max_col_h, cur_h)
                cols += n_col

        used_w = max(pt / 72.0, max(1, cols) * (pt / 72.0) * VERT_COL_STEP)
        used_h = max(pt / 72.0, max_col_h)
        vis_w = min(used_w, w)
        vis_h = min(used_h, h)

        # eaVert 列自右向左排；mongolianVert 自左向右
        if vert == "mongolianVert":
            ix0, ix1 = rect[0], rect[0] + vis_w
        else:
            ix1, ix0 = rect[2], max(rect[0], rect[2] - vis_w)

        if valign == "ctr":
            iy0 = rect[1] + max(0.0, (h - vis_h) / 2.0)
        elif valign == "b":
            iy0 = max(rect[1], rect[3] - vis_h)
        else:
            iy0 = rect[1]
        iy1 = min(rect[3], iy0 + vis_h)

        overflow_w = max(0.0, used_w - w)
        overflow_h = max(0.0, used_h - h) if wrap_none else 0.0
        return {
            "ink_rect": (ix0, iy0, ix1, iy1),
            "is_vert": True,
            "wrap_none": wrap_none,
            "pt": pt,
            "need_h": used_h,
            "need_w": used_w,
            "overflow_h": overflow_h,
            "overflow_w": overflow_w,
            "lines": wrapped_lines_text,
        }

    # 横排
    total_h = 0.0
    widest_clamped = 0.0
    widest_raw = 0.0
    for p in sh.text_frame.paragraphs:
        text = "".join(r.text for r in p.runs) or p.text
        if not text:
            continue
        lh = _para_line_spacing(p, pt)
        bw = sum(_char_em(ch, cjk_em, ascii_em) * pt / 72.0 for ch in text)
        widest_raw = max(widest_raw, bw)
        if wrap_none:
            n_lines = 1
            wrapped_lines_text.append(text)
            widest_clamped = max(widest_clamped, bw)
        else:
            cur = 0.0
            cur_s = ""
            n_lines = 1
            for ch in text:
                cw = _char_em(ch, cjk_em, ascii_em) * pt / 72.0
                if cur + cw > w and cur > 0:
                    wrapped_lines_text.append(cur_s)
                    n_lines += 1
                    cur = cw
                    cur_s = ch
                else:
                    cur += cw
                    cur_s += ch
            if cur_s:
                wrapped_lines_text.append(cur_s)
            widest_clamped = max(widest_clamped, min(bw, w))
        total_h += n_lines * (pt / 72.0) * lh

    used_h = max(pt / 72.0, total_h)
    used_w = max(min(w, 0.25), widest_clamped)
    vis_w = min(used_w, w)
    vis_h = min(used_h, h)

    if algn == "ctr":
        ix0 = rect[0] + max(0.0, (w - vis_w) / 2.0)
    elif algn == "r":
        ix0 = max(rect[0], rect[2] - vis_w)
    else:
        ix0 = rect[0]
    ix1 = min(rect[2], ix0 + vis_w) if not wrap_none else (ix0 + used_w)

    if valign == "ctr":
        iy0 = rect[1] + max(0.0, (h - vis_h) / 2.0)
    elif valign == "b":
        iy0 = max(rect[1], rect[3] - vis_h)
    else:
        iy0 = rect[1]
    iy1 = iy0 + min(used_h, h * 3.0)

    overflow_h = max(0.0, used_h - h)
    overflow_w = max(0.0, widest_raw - w) if wrap_none else 0.0
    return {
        "ink_rect": (ix0, iy0, ix1, iy1),
        "is_vert": False,
        "wrap_none": wrap_none,
        "pt": pt,
        "need_h": used_h,
        "need_w": widest_raw,
        "overflow_h": overflow_h,
        "overflow_w": overflow_w,
        "lines": wrapped_lines_text,
    }


# ---------------------------------------------------------------- 字体索引加载

def _load_font_lookup(index_path: Path | None) -> dict[str, dict[str, Any]]:
    p = index_path or DEFAULT_FONT_INDEX
    if not p.exists():
        return {}
    try:
        raw = json.loads(p.read_text(encoding="utf-8"))
        fonts = raw.get("fonts", raw if isinstance(raw, list) else [])
    except Exception:
        return {}
    lookup: dict[str, dict[str, Any]] = {}
    for f in fonts:
        for k in ("family", "family_en", "family_typographic"):
            val = (f.get(k) or "").strip().lower()
            if not val:
                continue
            cur = lookup.get(val)
            # 优先保留 gdi=True 且覆盖率高、常规字重条目
            if cur is None or (int(bool(f.get("gdi"))), f.get("cov", 0.0), -abs(int(f.get("weight", 400)) - 400)) > (
                int(bool(cur.get("gdi"))), cur.get("cov", 0.0), -abs(int(cur.get("weight", 400)) - 400)
            ):
                lookup[val] = f
    return lookup


# ---------------------------------------------------------------- Manifest 解析（兼容 v2.0 字典与 v2.1 列表）

def _extract_slide_manifests(manifest: Any, n_slides: int) -> list[tuple[str, dict[str, dict[str, Any]]]]:
    if not manifest:
        return [(f"P{i:02d}", {}) for i in range(1, n_slides + 1)]

    # v2.1 有序列表格式：{"slides": [{"index": 1, "slide_id": "...", "slots": {...}}, ...]}
    if isinstance(manifest, dict) and isinstance(manifest.get("slides"), list):
        out = []
        slides_list = manifest["slides"]
        for idx in range(1, n_slides + 1):
            if idx - 1 < len(slides_list) and isinstance(slides_list[idx - 1], dict):
                entry = slides_list[idx - 1]
                sid = str(entry.get("slide_id") or f"P{idx:02d}")
                slots = entry.get("slots") if isinstance(entry.get("slots"), dict) else {}
                out.append((sid, slots))
            else:
                out.append((f"P{idx:02d}", {}))
        return out

    # v2.0 字典格式：{"P01": {...}, ...} 或任意自定义 slide_id 顺序字典
    if isinstance(manifest, dict):
        slide_entries = [
            (k, v) for k, v in manifest.items()
            if isinstance(v, dict) and k not in ("meta", "summary", "tokens", "canvas")
        ]
        # 若恰好存在 P01..PNN，直接按索引取，否则按顺序匹配第 idx-1 个条目
        out = []
        for idx in range(1, n_slides + 1):
            p_key = f"P{idx:02d}"
            if p_key in manifest and isinstance(manifest[p_key], dict):
                out.append((p_key, manifest[p_key]))
            elif idx - 1 < len(slide_entries):
                out.append(slide_entries[idx - 1])
            else:
                out.append((p_key, {}))
        return out

    return [(f"P{i:02d}", {}) for i in range(1, n_slides + 1)]


def _extract_slide_intents(manifest: Any, n_slides: int) -> list[dict[str, Any]]:
    if isinstance(manifest, dict) and isinstance(manifest.get("slides"), list):
        out: list[dict[str, Any]] = []
        slides_list = manifest["slides"]
        for idx in range(1, n_slides + 1):
            if idx - 1 < len(slides_list) and isinstance(slides_list[idx - 1], dict):
                di = slides_list[idx - 1].get("design_intent")
                out.append(di if isinstance(di, dict) else {})
            else:
                out.append({})
        return out
    return [{} for _ in range(n_slides)]


def _lookup_slot_meta(page_manifest: dict[str, dict[str, Any]], shape_name: str) -> tuple[list[str], dict[str, Any]]:
    aliases: list[str] = [shape_name]
    meta: dict[str, Any] = {}
    if shape_name in page_manifest and isinstance(page_manifest[shape_name], dict):
        meta = page_manifest[shape_name]
    clean = shape_name.lstrip("!")
    if clean != shape_name and clean in page_manifest and isinstance(page_manifest[clean], dict):
        aliases.append(clean)
        if not meta:
            meta = page_manifest[clean]
    for sid_k, v in page_manifest.items():
        if isinstance(v, dict) and v.get("shape_name") == shape_name:
            if sid_k not in aliases:
                aliases.append(sid_k)
            if not meta:
                meta = v
    return aliases, meta


# ---------------------------------------------------------------- 细长线条识别

def _is_thin_line(sh, rect: tuple[float, float, float, float], name: str, meta: dict[str, Any]) -> tuple[bool, str]:
    """返回 (是否细长分隔线, 'h' | 'v' | '')。"""
    w, h = rect[2] - rect[0], rect[3] - rect[1]
    kind = meta.get("kind") or ""
    low = name.lower()
    if kind == "line" or sh.shape_type == MSO_SHAPE_TYPE.LINE:
        return (True, "h" if w >= h else "v")
    if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
        is_rule_name = any(low.startswith(p) for p in ("rule", "line", "sep", "div"))
        if is_rule_name or (min(w, h) <= 0.14 and max(w, h) / max(1e-6, min(w, h)) >= 14.0):
            return (True, "h" if w >= h else "v")
        return (False, "")
    if sh.has_text_frame and sh.text_frame.text.strip():
        return (False, "")
    # 细长纯色矩形分隔线
    if min(w, h) <= 0.08 and max(w, h) / max(1e-6, min(w, h)) >= 12.0:
        return (True, "h" if w >= h else "v")
    return (False, "")


# ---------------------------------------------------------------- 主体检逻辑

def lint(
    path: Path,
    manifest_path: Path | None,
    floor_pt: float = 8.0,
    tol_in: float = 0.06,
    fit_report_path: Path | None = None,
    font_index_path: Path | None = None,
) -> dict[str, Any]:
    prs = Presentation(str(path))
    W, H = _in(prs.slide_width), _in(prs.slide_height)
    canvas = W * H
    deck_dir = path.resolve().parent

    manifest = {}
    if manifest_path and manifest_path.exists():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            manifest = {}

    fit_rep = None
    fp_cand = fit_report_path if (fit_report_path and fit_report_path.exists()) else path.with_name(path.stem + "_fit_report.json")
    if fp_cand.exists():
        try:
            fit_rep = json.loads(fp_cand.read_text(encoding="utf-8"))
        except Exception:
            fit_rep = None

    font_lookup = _load_font_lookup(font_index_path)

    n_slides = len(prs.slides._sldIdLst)
    slide_manifests = _extract_slide_manifests(manifest, n_slides)
    slide_intents = _extract_slide_intents(manifest, n_slides)
    sid_to_idx = {sid: i + 1 for i, (sid, _) in enumerate(slide_manifests)}

    issues: list[dict[str, Any]] = []
    media_im_cache: dict[str, np.ndarray | None] = {}
    media_audit_cache: dict[str, dict[str, Any]] = {}
    flat_file_cache: dict[str, bool] = {}

    def _get_pic_im(sh) -> tuple[str, np.ndarray | None]:
        try:
            blob = sh.image.blob
        except Exception:
            return "", None
        key = hashlib.sha1(blob).hexdigest()[:16]
        if key not in media_im_cache:
            media_im_cache[key] = _imdecode_bytes(blob)
        return key, media_im_cache[key]

    # ---------- 0) 联动 fit_report.json 硬门禁 ----------
    if isinstance(fit_rep, dict):
        shrink_tol_pct = float(fit_rep.get("shrink_tolerance", 0.08)) * 100.0
        seen_ov: set[tuple[int, str]] = set()
        for entry in (fit_rep.get("overflow") or []):
            sid = str(entry.get("slide_id") or "")
            sidx = sid_to_idx.get(sid)
            if sidx is None:
                m = re.search(r"(\d+)", sid)
                sidx = int(m.group(1)) if m else 1
            slot_id = str(entry.get("slot_id") or "")
            if (sidx, slot_id) in seen_ov:
                continue
            seen_ov.add((sidx, slot_id))
            issues.append({
                "slide": sidx,
                "type": "fit_overflow",
                "shape": slot_id,
                "detail": (
                    f"fit_report 溢出（ok=False）：需高 {entry.get('need_h_in')}in > "
                    f"框高 {entry.get('box_h_in')}in（超 {entry.get('overflow_h')}in，已缩至 {entry.get('size_pt')}pt）"
                ),
            })
        for entry in (fit_rep.get("shrunk") or []):
            spct = float(entry.get("shrunk_pct", 0.0))
            if spct > shrink_tol_pct + 0.5:
                sid = str(entry.get("slide_id") or "")
                sidx = sid_to_idx.get(sid)
                if sidx is None:
                    m = re.search(r"(\d+)", sid)
                    sidx = int(m.group(1)) if m else 1
                slot_id = str(entry.get("slot_id") or "")
                issues.append({
                    "slide": sidx,
                    "type": "fit_severe_shrink",
                    "shape": slot_id,
                    "detail": (
                        f"fit_report 暴缩 -{spct:.1f}%（{entry.get('size_declared')}→{entry.get('size_pt')}pt，"
                        f"超容差 {shrink_tol_pct:.0f}%）"
                    ),
                })

    # ---------- 逐页体检 ----------
    for idx, slide in enumerate(prs.slides, start=1):
        sid, page_manifest = slide_manifests[idx - 1]
        page_intent = slide_intents[idx - 1] if idx - 1 < len(slide_intents) else {}
        declared_stretch = {
            k for k, v in page_manifest.items()
            if isinstance(v, dict)
            and v.get("fit") == "stretch"
            and v.get("kind") in ("art_title_png", "decor_asset", "image")
        }
        bg_rgb_base = _slide_bg_rgb(slide)

        # 按 z 序（底层 -> 顶层）收集全页元素
        z_layers: list[dict[str, Any]] = []
        texts: list[dict[str, Any]] = []
        pics: list[dict[str, Any]] = []
        lines: list[dict[str, Any]] = []
        rect_by_name: dict[str, tuple[float, float, float, float]] = {}

        for z_idx, sh in enumerate(slide.shapes):
            rect = _rect(sh)
            name = sh.name
            aliases, meta = _lookup_slot_meta(page_manifest, name)
            for ak in aliases:
                rect_by_name[ak] = rect

            # 1) 越界检查
            if not meta.get("morph_stage") and (rect[0] < -tol_in or rect[1] < -tol_in or rect[2] > W + tol_in or rect[3] > H + tol_in):
                bleed_ok = (bool(meta.get("allow_bleed")) or bool(page_intent.get("intentional_bleed"))) and _visible_ratio(rect, W, H) >= 0.20
                if not bleed_ok:
                    issues.append({
                        "slide": idx, "type": "out_of_canvas", "shape": name,
                        "detail": f"[{rect[0]:.2f},{rect[1]:.2f}]–[{rect[2]:.2f},{rect[3]:.2f}] 超出画布 {W:.2f}×{H:.2f}",
                    })

            is_line, line_dir = _is_thin_line(sh, rect, name, meta)

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                mkey, im = _get_pic_im(sh)
                crop_lrtb = (
                    float(getattr(sh, "crop_left", 0.0) or 0.0),
                    float(getattr(sh, "crop_right", 0.0) or 0.0),
                    float(getattr(sh, "crop_top", 0.0) or 0.0),
                    float(getattr(sh, "crop_bottom", 0.0) or 0.0),
                )
                pic_rec = {
                    "z": z_idx, "name": name, "aliases": aliases, "rect": rect, "sh": sh, "meta": meta,
                    "mkey": mkey, "im": im, "crop": crop_lrtb, "is_line": is_line,
                }
                pics.append(pic_rec)
                z_layers.append({"kind": "pic", **pic_rec})
                if is_line:
                    lines.append({"z": z_idx, "name": name, "rect": rect, "dir": line_dir, "sh": sh})

                # 原稿裁图拦截 + flat_patch（Windows 中文路径安全）
                src = (meta.get("file") or "").replace("\\", "/")
                if src and ("02_pages" in src or "_grid" in src or "/raw_slides" in src):
                    issues.append({
                        "slide": idx, "type": "asset_from_source", "shape": name,
                        "detail": f"素材取自原稿裁图：{Path(src).name}（应改用生图素材）",
                    })

                low_n = name.lower()
                is_seal = low_n.startswith("seal") or meta.get("role") == "seal"
                is_bg = low_n == "bg" or _area(rect) > canvas * 0.70
                is_art_or_deco = (
                    meta.get("kind") in ("art_title_png", "decor_asset")
                    or any(low_n.startswith(p) for p in ("t1", "title", "thanks", "toc_word", "epi", "num", "band", "ring", "rule", "swipe"))
                    or is_line
                )

                if not is_seal and not is_bg and not is_art_or_deco:
                    src_resolved = _resolve_asset_path(src, deck_dir)
                    check_key = str(src_resolved) if src_resolved else mkey
                    if check_key:
                        if check_key not in flat_file_cache:
                            im_for_fp = _imread_unicode(src_resolved) if src_resolved else im
                            if im_for_fp is not None and not _is_monochrome_ink_asset(im_for_fp):
                                flat_file_cache[check_key] = _flat_patch(im_for_fp)
                            else:
                                flat_file_cache[check_key] = False
                        if flat_file_cache[check_key]:
                            lbl = Path(src).name if src else name
                            issues.append({
                                "slide": idx, "type": "flat_patch", "shape": name,
                                "detail": f"{lbl} 内部存在大面积纯色补丁（疑似漏色/残片）",
                            })

                # 嵌入图片专项坏图检查（按媒体 hash 缓存，快且无重复计算）
                if mkey and im is not None and not is_bg and not is_line:
                    if mkey not in media_audit_cache:
                        audit: dict[str, Any] = {}
                        if is_seal:
                            audit["seal_missing"], audit["seal_gap"] = _check_seal_integrity(im)
                        elif _is_monochrome_ink_asset(im) and not low_n.startswith(("band", "ring", "rule", "swipe", "num")):
                            audit["edge_clip"] = _check_art_edge_clipped(im)
                        elif im.ndim == 3 and im.shape[2] == 4 and not _is_monochrome_ink_asset(im):
                            audit["shadow_halo"] = _check_shadow_halo(im)
                        media_audit_cache[mkey] = audit
                    aud = media_audit_cache[mkey]
                    if aud.get("seal_missing"):
                        issues.append({"slide": idx, "type": "seal_broken", "shape": name, "detail": aud["seal_missing"]})
                    if aud.get("seal_gap"):
                        issues.append({"slide": idx, "type": "seal_border_gap", "shape": name, "detail": aud["seal_gap"]})
                    if aud.get("edge_clip"):
                        issues.append({"slide": idx, "type": "image_edge_clipped", "shape": name, "detail": aud["edge_clip"]})
                    if aud.get("shadow_halo"):
                        issues.append({"slide": idx, "type": "shadow_halo_warn", "shape": name, "detail": aud["shadow_halo"]})

            elif sh.has_text_frame and sh.text_frame.text.strip():
                # CJK 全角字步进恒为 1.0em（aspect 是墨迹宽高比而非 advance width）
                rfts = _run_fonts_and_texts(sh)
                m = _measure_text_box(sh, rect, meta=meta, cjk_em=1.0)
                t_rec = {
                    "z": z_idx, "name": name, "aliases": aliases, "rect": rect, "sh": sh, "meta": meta,
                    "ink_rect": m["ink_rect"], "measure": m, "rfts": rfts,
                    "color": _text_color_rgb(sh), "fill": _shape_fill_rgba(sh),
                }
                texts.append(t_rec)
                z_layers.append({"kind": "text", **t_rec})
            elif sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                issues.append({"slide": idx, "type": "empty_text", "shape": name, "detail": "空文本框"})
            else:
                fill_info = _shape_fill_rgba(sh)
                if is_line:
                    lines.append({"z": z_idx, "name": name, "rect": rect, "dir": line_dir, "sh": sh})
                z_layers.append({
                    "kind": "shape", "z": z_idx, "name": name, "rect": rect,
                    "sh": sh, "meta": meta, "fill": fill_info, "is_line": is_line,
                })

        ink_by_name: dict[str, tuple[float, float, float, float]] = {}
        for t in texts:
            for ak in t.get("aliases", [t["name"]]):
                ink_by_name[ak] = t["ink_rect"]
        pic_by_name: dict[str, dict[str, Any]] = {}
        for p in pics:
            for ak in p.get("aliases", [p["name"]]):
                pic_by_name[ak] = p

        # 背景色采样器：模拟 z_target 下方所有可见层在 query_rect 上的合成背景色
        def _sample_bg_rgb(z_target: int, qrect: tuple[float, float, float, float]) -> tuple[float, float, float]:
            bg = bg_rgb_base
            q_area = max(1e-6, _area(qrect))
            for layer in z_layers:
                if layer["z"] >= z_target:
                    break
                if layer.get("is_line"):
                    continue
                lrect = layer["rect"]
                if _inter(lrect, qrect) / q_area < 0.45:
                    continue
                if layer["kind"] in ("shape", "text") and layer.get("fill") is not None:
                    rgb, alpha = layer["fill"]
                    bg = _blend_rgb(bg, rgb, alpha)
                elif layer["kind"] == "pic":
                    op_ratio, prgb = _pic_region_opaque_and_rgb(layer["im"], lrect, layer["crop"], qrect)
                    if prgb is not None and op_ratio >= 0.45:
                        bg = _blend_rgb(bg, prgb, min(1.0, op_ratio))
            return bg

        # ---------- 2) 印章绑定 + 防反向压字（seal_orphan & seal_overlaps_host） ----------
        for p_rec in pics:
            n = p_rec["name"]
            if not (n.lower().startswith("seal") or p_rec["meta"].get("role") == "seal"):
                continue
            r = p_rec["rect"]
            meta = p_rec["meta"]
            host = meta.get("host")
            allow_ov = bool(meta.get("allow_overlap"))
            if not host:
                issues.append({
                    "slide": idx, "type": "seal_orphan", "shape": n,
                    "detail": "印章没有绑定宿主槽（host），无法判断它该贴哪儿",
                })
            elif host == "@page":
                near_edge = min(r[0], r[1], W - r[2], H - r[3])
                clash = []
                for o, orc in rect_by_name.items():
                    if o == n or o.lower().startswith("seal") or o == "bg":
                        continue
                    # 文本按着墨区算，图片按实像素算
                    if o in ink_by_name:
                        if _inter(r, ink_by_name[o]) > _area(r) * 0.15:
                            clash.append(o)
                    elif o in pic_by_name:
                        op_r, _ = _pic_region_opaque_and_rgb(pic_by_name[o]["im"], orc, pic_by_name[o]["crop"], r)
                        if op_r > 0.25:
                            clash.append(o)
                    elif _inter(r, orc) > _area(r) * 0.18:
                        clash.append(o)
                if near_edge > 1.15:
                    issues.append({
                        "slide": idx, "type": "seal_orphan", "shape": n,
                        "detail": f"声明钤于版面，但离最近页边 {near_edge:.2f}in（应在 1.15in 内）",
                    })
                elif clash and not allow_ov:
                    # 特别：若压到艺术字/文本，直接提示压住
                    issues.append({
                        "slide": idx, "type": "seal_orphan", "shape": n,
                        "detail": f"声明钤于版面，却压住了 {clash[0]}",
                    })
            else:
                hr = rect_by_name.get(host)
                if hr is None:
                    issues.append({
                        "slide": idx, "type": "seal_orphan", "shape": n,
                        "detail": f"印章绑定的宿主 {host} 在本页不存在",
                    })
                else:
                    # 宿主是文本时用着墨矩形，防空框假通过或误导贴位
                    h_target = ink_by_name.get(host, hr)
                    grow = 0.42 if host in ink_by_name else 0.15
                    hbox = (h_target[0] - grow, h_target[1] - grow, h_target[2] + grow, h_target[3] + grow)
                    if _inter(r, hbox) <= 0:
                        issues.append({
                            "slide": idx, "type": "seal_orphan", "shape": n,
                            "detail": f"印章离宿主 {host} 着墨区太远（未贴住文字/标题）",
                        })
                    elif not allow_ov:
                        if host in ink_by_name:
                            ov_ratio = _inter(r, h_target) / max(1e-6, _area(r))
                            if ov_ratio > 0.10:
                                issues.append({
                                    "slide": idx, "type": "seal_overlaps_host", "shape": n,
                                    "detail": f"印章压住宿主 {host} 着墨文字（交叠 {ov_ratio*100:.0f}% > 10%）",
                                })
                        elif host in pic_by_name:
                            hp = pic_by_name[host]
                            op_r, _ = _pic_region_opaque_and_rgb(hp["im"], hp["rect"], hp["crop"], r)
                            if op_r > 0.10:
                                issues.append({
                                    "slide": idx, "type": "seal_overlaps_host", "shape": n,
                                    "detail": f"印章压住宿主图 {host} 实体墨迹（交叠 {op_r*100:.0f}% > 10%）",
                                })

            # 印章对比度检测（直接抓深绿/深赭底压暗红朱文印）
            seal_rgb, internal_span = _seal_ink_rgb(p_rec["im"])
            if seal_rgb is not None:
                sbg = _sample_bg_rgb(p_rec["z"], r)
                cr = _contrast_ratio(seal_rgb, sbg)
                # 实心朱底白文印内部明暗差很大（>95），白字本身在暗底高对比；朱文细线印内部单色则严格按 cr 判定
                if internal_span < 95.0:
                    if cr < 2.5:
                        issues.append({
                            "slide": idx, "type": "low_contrast", "shape": n, "level": "error",
                            "detail": f"印章与底层背景对比度过低（{cr:.2f}:1 < 2.5，深底朱文印疑似隐身）",
                        })
                    elif cr < 3.5:
                        issues.append({
                            "slide": idx, "type": "low_contrast", "shape": n, "level": "warn",
                            "detail": f"印章与底层背景对比度偏低（{cr:.2f}:1 < 3.5）",
                        })

        # ---------- 3) 文本溢出、字号地板、避头点/孤标点、对比度、字体真机字形 ----------
        body_sizes: list[tuple[str, float, float]] = []   # (name, pt, y_top)
        header_sizes: list[tuple[str, float, float]] = []

        for t_rec in texts:
            name = t_rec["name"]
            rect = t_rec["rect"]
            sh = t_rec["sh"]
            m = t_rec["measure"]
            pt = m["pt"]
            ink_r = t_rec["ink_rect"]
            full_text = "\n".join("".join(r.text for r in p.runs) or p.text for p in sh.text_frame.paragraphs)

            # 字号地板
            if pt < floor_pt:
                issues.append({
                    "slide": idx, "type": "font_floor", "shape": name,
                    "detail": f"{pt:.1f}pt < 地板 {floor_pt}pt",
                })

            # 纵向/横向溢出（横排、竖排、word_wrap=False 全覆盖）
            box_w, box_h = rect[2] - rect[0], rect[3] - rect[1]
            if m["is_vert"]:
                if m["wrap_none"] and m["need_h"] > box_h * 1.12:
                    issues.append({
                        "slide": idx, "type": "text_overflow", "shape": name,
                        "detail": f"竖排单列 {pt:.1f}pt 需高 {m['need_h']:.2f}in > 框高 {box_h:.2f}in",
                    })
                elif m["need_w"] > box_w * 1.25 and len(m["lines"]) > 1:
                    issues.append({
                        "slide": idx, "type": "text_overflow", "shape": name,
                        "detail": f"竖排 {pt:.1f}pt 折出 {len(m['lines'])} 列需宽 {m['need_w']:.2f}in > 框宽 {box_w:.2f}in",
                    })
            else:
                if m["wrap_none"] and m["overflow_w"] > box_w * 0.08:
                    issues.append({
                        "slide": idx, "type": "text_overflow", "shape": name,
                        "detail": f"单行不换行（word_wrap=False）{pt:.1f}pt 需宽 {m['need_w']:.2f}in > 框宽 {box_w:.2f}in（横向溢出 {m['overflow_w']:.2f}in）",
                    })
                if m["need_h"] > box_h * 1.14:
                    issues.append({
                        "slide": idx, "type": "text_overflow", "shape": name,
                        "detail": f"约 {pt:.1f}pt 排完需高 {m['need_h']:.2f}in，框高仅 {box_h:.2f}in（超 {m['need_h']/box_h*100-100:.0f}%）",
                    })

            # 中文避头点（行首/竖排列首出现禁则标点）& 段末折行孤标点
            kinsoku_hits = []
            for p in sh.text_frame.paragraphs:
                ptxt = ("".join(r.text for r in p.runs) or p.text).lstrip()
                if ptxt and ptxt[0] in KINSOKU_START:
                    kinsoku_hits.append(ptxt[:8])
            if kinsoku_hits:
                issues.append({
                    "slide": idx, "type": "kinsoku_start", "shape": name,
                    "detail": f"行首/竖排列首出现中文避头标点：「{kinsoku_hits[0]}…」",
                })
            elif not m["is_vert"] and len(m["lines"]) >= 2:
                last_ln = m["lines"][-1].strip()
                if len(last_ln) == 1 and last_ln in ALL_PUNCT:
                    issues.append({
                        "slide": idx, "type": "orphan_punct", "shape": name,
                        "detail": f"段末折行出现孤标点「{last_ln}」独占一行",
                    })

            # 文字对比度检测（极小装饰性页码/英文水印 <2.5 降为 warn，正文/标题 <2.5 严格 error）
            if t_rec["color"] is not None:
                tbg = _sample_bg_rgb(t_rec["z"], ink_r)
                cr = _contrast_ratio(t_rec["color"], tbg)
                low_tn = name.lower()
                is_subtle_deco = (
                    low_tn in ("pg", "page", "en", "en_sub", "lab", "lab1", "tag")
                    or bool(re.fullmatch(r"n\d+", low_tn))
                    or (pt <= 10.5 and len(full_text.strip()) <= 18)
                )
                if cr < 2.5:
                    issues.append({
                        "slide": idx, "type": "low_contrast", "shape": name,
                        "level": "warn" if is_subtle_deco else "error",
                        "detail": f"文字与背景对比度过低（{cr:.2f}:1 < 2.5）",
                    })
                elif cr < 3.5:
                    issues.append({
                        "slide": idx, "type": "low_contrast", "shape": name, "level": "warn",
                        "detail": f"文字与背景对比度偏低（{cr:.2f}:1 < 3.5）",
                    })

            # 字体安装状态 & 真实字形覆盖（基于 font_index.json + fontTools）
            if font_lookup:
                checked_fonts_on_shape: set[str] = set()
                for fname, txt in t_rec["rfts"]:
                    fl = fname.strip().lower()
                    if not fl or fl in STD_SYS_FONTS:
                        continue
                    finfo = font_lookup.get(fl)
                    if finfo is None:
                        if fl not in checked_fonts_on_shape:
                            checked_fonts_on_shape.add(fl)
                            issues.append({
                                "slide": idx, "type": "font_not_installed", "shape": name,
                                "detail": f"字体「{fname}」未在本机已安装字体索引中命中（真机可能静默回退）",
                            })
                        continue
                    if not finfo.get("gdi") and fl not in checked_fonts_on_shape:
                        checked_fonts_on_shape.add(fl)
                        issues.append({
                            "slide": idx, "type": "font_not_installed", "shape": name,
                            "detail": f"字体「{fname}」gdi=False（未装入系统字体目录，PowerPoint 无法直接调用）",
                        })
                    if check_text_coverage is not None and finfo.get("path") and Path(finfo["path"]).exists():
                        miss = check_text_coverage(finfo["path"], txt, finfo.get("idx"))
                        if miss:
                            issues.append({
                                "slide": idx, "type": "missing_glyph", "shape": name,
                                "detail": f"字体「{fname}」缺失字形：{''.join(miss[:12])}（共 {len(miss)} 字）",
                            })

            # 收集同页正文 / 表头层级统计（仅横排中文，排除页眉/标题/诗词引文与正文混比）
            cjk_cnt = sum(1 for c in full_text if ord(c) >= 0x2E80)
            low_n = name.lower()
            role = (t_rec["meta"].get("role") or "").lower()
            primary_font = t_rec["rfts"][0][0] if t_rec["rfts"] else ""
            if not m["is_vert"] and cjk_cnt >= 2:
                is_hdr = (
                    role in ("title", "subhead", "hero")
                    or low_n in ("h", "h1", "h2", "h3", "title", "cl", "cr")
                    or any(low_n.startswith(p) for p in ("th", "col_h", "head", "hdr", "sub_h"))
                    or (rect[1] < H * 0.14 and cjk_cnt <= 8 and not low_n.startswith(("cap", "en", "lab", "meta", "pg")))
                )
                is_body_cand = (
                    not is_hdr
                    and not low_n.startswith(("cap", "meta", "sub", "en", "lab", "band", "poem", "quote", "tag", "pg", "k"))
                    and not re.fullmatch(r"(h|l|p)\d*", low_n)
                    and 9.5 <= pt <= 24.0
                    and (cjk_cnt >= 16 or low_n.startswith(("b", "body", "cell")))
                )
                is_table_cell = (
                    not is_hdr
                    and bool(re.fullmatch(r"[lr]\d+", low_n))
                    and cjk_cnt >= 6
                    and 10.0 <= pt <= 24.0
                )
                if is_hdr:
                    header_sizes.append((name, pt, rect[1]))
                elif is_body_cand:
                    body_sizes.append((name, pt, rect[1], primary_font))
                elif is_table_cell:
                    body_sizes.append((name, pt, rect[1], primary_font))

        # 同页正文层级一致性（仅对比同字体族正文块，排除不同用途混比）& 表头倒挂检测
        if len(body_sizes) >= 2:
            by_font: dict[str, list[tuple[str, float, float, str]]] = {}
            for item in body_sizes:
                by_font.setdefault(item[3], []).append(item)
            for grp in by_font.values():
                if len(grp) < 2:
                    continue
                pts = [x[1] for x in grp]
                mn, mx = min(pts), max(pts)
                if (mx - mn) >= 2.0 and (mx / max(1e-6, mn)) >= 1.18:
                    mn_n = next(x[0] for x in grp if x[1] == mn)
                    mx_n = next(x[0] for x in grp if x[1] == mx)
                    issues.append({
                        "slide": idx, "type": "body_size_inconsistent", "shape": f"{mn_n} vs {mx_n}",
                        "detail": f"同页正文字号差异过大：{mn:.1f}pt vs {mx:.1f}pt（{mx/mn:.2f}×）",
                    })
                    break
        if header_sizes and body_sizes:
            body_med = float(np.median([x[1] for x in body_sizes]))
            for hname, hpt, hy in header_sizes:
                below_bodies = [bpt for _, bpt, by, _ in body_sizes if by > hy + 0.15]
                if below_bodies and hpt < min(below_bodies) - 1.5 and hpt < body_med - 1.5:
                    issues.append({
                        "slide": idx, "type": "hierarchy_inverted", "shape": hname,
                        "detail": f"表头/栏标题字号（{hpt:.1f}pt）小于下方正文（{body_med:.1f}pt），层级倒挂",
                    })
                    break

        # ---------- 4) Z 轴遮挡、文字互压、文字穿线、线条切图 ----------
        for t_rec in texts:
            tname, trect, tz = t_rec["name"], t_rec["ink_rect"], t_rec["z"]
            t_area = max(1e-6, _area(trect))
            allow_ov = bool(t_rec["meta"].get("allow_overlap"))
            if not allow_ov:
                for layer in z_layers:
                    if layer["z"] <= tz or layer.get("is_line"):
                        continue
                    lname = layer["name"]
                    if lname.lower().startswith("seal"):
                        continue  # 印章已由 seal_overlaps_host 精准检出
                    lrect = layer["rect"]
                    if _inter(trect, lrect) <= 0:
                        continue
                    if layer["kind"] == "shape" and layer.get("fill") is not None:
                        _, alpha = layer["fill"]
                        if alpha >= 0.65 and (_inter(trect, lrect) / t_area) > 0.25:
                            issues.append({
                                "slide": idx, "type": "text_occluded", "shape": f"{tname} ← {lname}",
                                "detail": f"高层不透明色块 {lname} 覆盖低层文字 {tname} 着墨区 {_inter(trect, lrect)/t_area*100:.0f}%",
                            })
                    elif layer["kind"] == "pic":
                        op_r, _ = _pic_region_opaque_and_rgb(layer["im"], lrect, layer["crop"], trect)
                        if op_r > 0.25 and not bool(layer.get("meta", {}).get("allow_overlap")):
                            issues.append({
                                "slide": idx, "type": "text_occluded", "shape": f"{tname} ← {lname}",
                                "detail": f"高层图片 {lname} 实像素覆盖低层文字 {tname} 着墨区 {op_r*100:.0f}%",
                            })

            # 文字穿越细长分隔线（如 P05 正文直穿竖线）
            for ln in lines:
                lr = ln["rect"]
                if ln["dir"] == "v":
                    lx = 0.5 * (lr[0] + lr[2])
                    y_ov = min(trect[3], lr[3]) - max(trect[1], lr[1])
                    if y_ov > 0.05 and (trect[0] + 0.05) < lx < (trect[2] - 0.05):
                        issues.append({
                            "slide": idx, "type": "text_crosses_line", "shape": f"{tname} × {ln['name']}",
                            "detail": f"文字着墨区（x={trect[0]:.2f}..{trect[2]:.2f}in）穿透竖线 {ln['name']}（x={lx:.2f}in）",
                        })
                elif ln["dir"] == "h":
                    ly = 0.5 * (lr[1] + lr[3])
                    x_ov = min(trect[2], lr[2]) - max(trect[0], lr[0])
                    if x_ov > 0.08 and (trect[1] + 0.04) < ly < (trect[3] - 0.04):
                        issues.append({
                            "slide": idx, "type": "text_crosses_line", "shape": f"{tname} × {ln['name']}",
                            "detail": f"文字着墨区（y={trect[1]:.2f}..{trect[3]:.2f}in）穿透横线 {ln['name']}（y={ly:.2f}in）",
                        })

        # 细长装饰线切割插画/照片实像素（如 P07 绿线横切首图山顶）
        for ln in lines:
            lr = ln["rect"]
            for p_rec in pics:
                pname, prect = p_rec["name"], p_rec["rect"]
                if p_rec["is_line"] or pname == ln["name"] or pname.lower() == "bg" or _area(prect) > canvas * 0.55:
                    continue
                if pname.lower().startswith("seal"):
                    continue
                if _inter(lr, prect) <= 0:
                    continue
                # 排除刚好紧贴图片外缘做装裱边线的情况（距图边 <= 0.05in）
                if ln["dir"] == "h":
                    ly = 0.5 * (lr[1] + lr[3])
                    if abs(ly - prect[1]) <= 0.05 or abs(ly - prect[3]) <= 0.05:
                        continue
                elif ln["dir"] == "v":
                    lx = 0.5 * (lr[0] + lr[2])
                    if abs(lx - prect[0]) <= 0.05 or abs(lx - prect[2]) <= 0.05:
                        continue
                # 仅在细线确实压到图片非透明实体像素时报错（宽展 0.04in 采样）
                probe_r = (lr[0], lr[1] - 0.02, lr[2], lr[3] + 0.02) if ln["dir"] == "h" else (lr[0] - 0.02, lr[1], lr[2] + 0.02, lr[3])
                op_r, _ = _pic_region_opaque_and_rgb(p_rec["im"], prect, p_rec["crop"], probe_r)
                if op_r >= 0.08:
                    issues.append({
                        "slide": idx, "type": "line_cuts_image", "shape": f"{ln['name']} × {pname}",
                        "detail": f"装饰线 {ln['name']} 横穿切割图片 {pname} 实像素（覆盖 {op_r*100:.0f}%）",
                    })

        # 文字互相压（按着墨区）
        if not page_intent.get("intentional_overlap"):
            for i in range(len(texts)):
                for j in range(i + 1, len(texts)):
                    a, b = texts[i]["ink_rect"], texts[j]["ink_rect"]
                    inter = _inter(a, b)
                    if inter <= 0:
                        continue
                    ratio = inter / max(1e-6, min(_area(a), _area(b)))
                    if ratio > 0.28:
                        issues.append({
                            "slide": idx, "type": "text_overlap",
                            "shape": f"{texts[i]['name']} × {texts[j]['name']}",
                            "detail": f"着墨区交叠 {ratio*100:.0f}%",
                        })

            # 文字压小图（info）
            for t_rec in texts:
                tname, trect = t_rec["name"], t_rec["ink_rect"]
                for p_rec in pics:
                    pname, prect = p_rec["name"], p_rec["rect"]
                    if p_rec["is_line"] or _area(prect) > canvas * 0.45 or pname.lower().startswith("seal"):
                        continue
                    if _inter(trect, prect) / max(1e-6, _area(trect)) > 0.35:
                        op_r, _ = _pic_region_opaque_and_rgb(p_rec["im"], prect, p_rec["crop"], trect)
                        if op_r > 0.25:
                            issues.append({
                                "slide": idx, "type": "text_over_image",
                                "shape": f"{tname} × {pname}", "level": "info",
                                "detail": "文字压在小图/插画上（设计意图可忽略）",
                            })

        # ---------- 5) 图片拉伸 ----------
        for p_rec in pics:
            name, rect, sh = p_rec["name"], p_rec["rect"], p_rec["sh"]
            if name in declared_stretch:
                continue
            try:
                iw, ih = sh.image.size
            except Exception:
                continue
            if not iw or not ih:
                continue
            cl, cr, ct, cb = p_rec["crop"]
            crop_sum = abs(cl) + abs(cr) + abs(ct) + abs(cb)
            eff_iw = iw * max(1e-4, 1.0 - cl - cr)
            eff_ih = ih * max(1e-4, 1.0 - ct - cb)
            dev = abs((eff_iw / eff_ih) / max(1e-6, (rect[2] - rect[0]) / max(1e-6, rect[3] - rect[1])) - 1.0)
            if crop_sum < 0.01 and dev > 0.05:
                issues.append({
                    "slide": idx, "type": "image_stretch", "shape": name,
                    "detail": f"长宽比偏差 {dev*100:.0f}%，无裁剪（该用 contain 或 cover）",
                })

    for it in issues:
        it.setdefault("level", LEVEL.get(it["type"], "warn"))
    counts = {"error": 0, "warn": 0, "info": 0}
    for it in issues:
        counts[it["level"]] += 1
    return {
        "deck": str(path),
        "canvas": [round(W, 3), round(H, 3)],
        "slides": n_slides,
        "levels": counts,
        "issues": issues,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="pptx 几何 + 视觉 + 字体硬门禁体检")
    ap.add_argument("deck")
    ap.add_argument("--manifest", default="")
    ap.add_argument("--fit-report", default="")
    ap.add_argument("--font-index", default="")
    ap.add_argument("--json", default="")
    ap.add_argument("--floor", type=float, default=8.0)
    ap.add_argument("--strict", action="store_true", help="warn 也算失败")
    a = ap.parse_args()

    deck = Path(a.deck)
    mf = Path(a.manifest) if a.manifest else deck.with_name(deck.stem + "_manifest.json")
    fr = Path(a.fit_report) if a.fit_report else None
    fi = Path(a.font_index) if a.font_index else None
    rep = lint(deck, mf, floor_pt=a.floor, fit_report_path=fr, font_index_path=fi)
    if a.json:
        out_p = Path(a.json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(rep, ensure_ascii=False, indent=1), encoding="utf-8")

    lv = rep["levels"]
    print(f"{deck.name}：{rep['slides']} 页 · error {lv['error']} / warn {lv['warn']} / info {lv['info']}")
    by: dict[tuple[str, str], list[dict]] = {}
    for it in rep["issues"]:
        by.setdefault((it["level"], it["type"]), []).append(it)
    lv_ord = {"error": 0, "warn": 1, "info": 2}
    for (lvl, t), rows in sorted(by.items(), key=lambda kv: (lv_ord.get(kv[0][0], 9), -len(kv[1]), kv[0][1])):
        print(f"  ▸ [{lvl}] {t}（{len(rows)}）")
        for r in rows[:6]:
            print(f"      p{r['slide']:02d} {r['shape']}: {r['detail']}")
        if len(rows) > 6:
            print(f"      … 其余 {len(rows)-6} 条见 JSON")
    ok = lv["error"] == 0 and (not a.strict or lv["warn"] == 0)
    print("  ✓ 通过" if ok else "  ✗ 未通过")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
