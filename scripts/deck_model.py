#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deck_model.py —— 蓝图 v2.1 解析与度量层（纯计算，不依赖 python-pptx）

核心能力：
1. tokens 合并：支持 type_scale / shrink_tolerance / font_policy.auto_shrink_pct / line_spacing / floor_pt。
2. archetypes + overrides 递归深合并（_deep_merge），支持 {_remove: true} 与 null 删键。
3. 相对锚定 anchor 解析：基于目标槽位的估算着墨矩形（ink_box）动态定位并钳制在画布内。
4. 文字拟合 fit_text：
   - 横排与竖排（eaVert / stacked）分离度量，竖排保留显式换行 \\n 且不误乘横排行距；
   - 严格遵守 shrink_tolerance 与 floor_pt，绝不无上限暴缩；
   - 若存在 references/font_index.json，读取字体真实 aspect 提升字宽估算精度；
   - 提供避头点切列工具 split_vertical_columns() 与 fontTools 字形覆盖检测 check_text_glyphs()。
5. 图片落位 image_placement：contain / cover / stretch + focal 焦点计算。
"""

from __future__ import annotations

import copy
import json
import math
from pathlib import Path
from typing import Any

DEFAULT_SCALE = {
    "hero": 180.0,
    "title": 30.0,
    "subhead": 18.0,
    "body": 12.0,
    "caption": 9.0,
    "numeral": 40.0,
}

DEFAULT_TOKENS: dict[str, Any] = {
    "version": "2.1",
    "type_scale": DEFAULT_SCALE,
    "shrink_tolerance": 0.08,          # 自动微缩上限（8%）
    "line_spacing": {"title": 1.15, "body": 1.45},
    "vertical_char_step": 1.06,        # 竖排单字纵向步进系数（相对字号）
    "vertical_col_spacing": 1.25,      # 竖排列间横向步进系数（相对字号）
    "image_fit_default": "cover",      # 照片类默认铺满裁切
    "floor_pt": 8.0,                   # 低于此字号视为错误
    "canvas_tolerance_in": 0.05,       # 越界容差
}

CJK_EM = 1.0        # 中文字宽基准 ≈ 1.0 em
ASCII_EM = 0.56     # 西文/数字平均字宽 ≈ 0.56 em

# 中文及西文避头标点（严禁出现在行首或竖排列首）
NO_START_PUNCT: frozenset[str] = frozenset(
    "，。、；：！？）》】」』”’·…,.!?;:)]}"
)

_FONT_INDEX_CACHE: dict[str, dict[str, dict[str, Any]]] = {}
_FONT_DATA_CACHE: dict[tuple[str, int], dict[str, Any] | None] = {}


# ---------------------------------------------------------------- 字体索引与字形缓存

def _default_font_index_path() -> Path:
    return Path(__file__).resolve().parent.parent / "references" / "font_index.json"


def load_font_metrics(index_path: Path | None = None) -> dict[str, dict[str, Any]]:
    """从 references/font_index.json 读取字体度量表（按小写的 family / family_en / family_typographic 索引）。"""
    path = Path(index_path) if index_path else _default_font_index_path()
    key = str(path.resolve()) if path.exists() else "__missing__"
    if key in _FONT_INDEX_CACHE:
        return _FONT_INDEX_CACHE[key]

    mapping: dict[str, dict[str, Any]] = {}
    if path.exists():
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
            rows = raw.get("fonts", raw) if isinstance(raw, dict) else raw
            if isinstance(rows, list):
                for r in rows:
                    if not isinstance(r, dict):
                        continue
                    info = {
                        "family": r.get("family") or "",
                        "aspect": float(r.get("aspect") or 0.0),
                        "ink": float(r.get("ink") or 0.0),
                        "cov": float(r.get("cov") or 0.0),
                        "gdi": bool(r.get("gdi", False)),
                        "path": r.get("path") or "",
                        "idx": r.get("idx"),
                    }
                    for name_key in ("family", "family_en", "family_typographic"):
                        nm = (r.get(name_key) or "").strip().lower()
                        if not nm:
                            continue
                        prev = mapping.get(nm)
                        if prev is None or (info["gdi"], info["cov"]) > (prev["gdi"], prev["cov"]):
                            mapping[nm] = info
        except Exception:  # noqa: BLE001
            mapping = {}
    _FONT_INDEX_CACHE[key] = mapping
    return mapping


def get_font_aspect(font_name: str | None, index_path: Path | None = None) -> float:
    """查询字体字宽缩放因子：优先取 fontTools 真实 hmtx 平均字宽比，否则按索引 aspect 保守估算。"""
    if not font_name:
        return 1.0
    fd = _load_font_data(font_name, index_path)
    if fd is not None and fd.get("cjk_adv"):
        return round(max(0.65, min(1.30, float(fd["cjk_adv"]))), 3)
    rec = load_font_metrics(index_path).get(font_name.strip().lower())
    if not rec:
        return 1.0
    asp = float(rec.get("aspect") or 0.0)
    if 0.45 <= asp <= 1.50:
        # 索引 aspect 为字形墨迹宽高比（非 hmtx 步进宽），无字体文件时仅作保守校正
        return round(max(0.90, min(1.15, 0.65 + 0.35 * asp)), 3)
    return 1.0


def _load_font_data_by_path(font_path: str, ttc_index: int = 0) -> dict[str, Any] | None:
    cache_key = (font_path, ttc_index)
    if cache_key in _FONT_DATA_CACHE:
        return _FONT_DATA_CACHE[cache_key]
    p = Path(font_path)
    if not p.exists():
        _FONT_DATA_CACHE[cache_key] = None
        return None
    try:
        import logging
        logging.getLogger("fontTools").setLevel(logging.ERROR)
        from fontTools.ttLib import TTCollection, TTFont

        def _extract(tt) -> dict[str, Any]:
            cmap = tt.getBestCmap() or {}
            upm = float(tt["head"].unitsPerEm) if "head" in tt and tt["head"].unitsPerEm else 1000.0
            hmtx = tt["hmtx"].metrics if "hmtx" in tt else {}
            probe_cjk = "的一是在国诗寒蝉凄切"
            cjk_vals = [
                hmtx[cmap[ord(c)]][0] / upm
                for c in probe_cjk
                if ord(c) in cmap and cmap[ord(c)] in hmtx and hmtx[cmap[ord(c)]][0] > 0
            ]
            cjk_adv = (sum(cjk_vals) / len(cjk_vals)) if cjk_vals else 1.0
            return {
                "cmap": cmap,
                "hmtx": hmtx,
                "upm": upm,
                "cjk_adv": cjk_adv,
            }

        if p.suffix.lower() in (".ttc", ".otc"):
            ttc = TTCollection(str(p), lazy=True)
            idx = ttc_index if 0 <= ttc_index < len(ttc.fonts) else 0
            try:
                data = _extract(ttc.fonts[idx])
            finally:
                for f in ttc.fonts:
                    try:
                        f.close()
                    except Exception:  # noqa: BLE001
                        pass
        else:
            tt = TTFont(str(p), lazy=True)
            try:
                data = _extract(tt)
            finally:
                try:
                    tt.close()
                except Exception:  # noqa: BLE001
                    pass
        _FONT_DATA_CACHE[cache_key] = data
        return data
    except Exception:  # noqa: BLE001
        _FONT_DATA_CACHE[cache_key] = None
        return None


def _load_font_data(font_name: str | None, index_path: Path | None = None) -> dict[str, Any] | None:
    if not font_name:
        return None
    rec = load_font_metrics(index_path).get(font_name.strip().lower())
    if not rec or not rec.get("path"):
        return None
    idx = int(rec["idx"]) if rec.get("idx") is not None else 0
    return _load_font_data_by_path(str(rec["path"]), idx)


def check_text_glyphs(
    font_name: str | None,
    text: str,
    index_path: Path | None = None,
) -> tuple[list[str], bool]:
    """用 fontTools 检查 text 中每个非空白字符是否在指定字体 cmap 中存在。

    返回 (missing_chars, font_found)。若字体未在索引中或文件不存在，返回 ([], False)。
    """
    if not font_name or not text:
        return [], False
    fd = _load_font_data(font_name, index_path)
    if fd is None:
        return [], False
    cmap = fd["cmap"]

    missing: list[str] = []
    seen: set[str] = set()
    for ch in str(text):
        if ch.isspace() or ord(ch) < 0x20 or ch in ("\u200b", "\ufeff"):
            continue
        if ord(ch) not in cmap and ch not in seen:
            seen.add(ch)
            missing.append(ch)
    return missing, True


# ---------------------------------------------------------------- 读写与合并

def load_blueprint(path: Path) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def tokens_of(bp: dict[str, Any]) -> dict[str, Any]:
    """合并蓝图 tokens，兼容 font_policy.auto_shrink_pct（当 tokens 未显式覆盖 shrink_tolerance 时生效）。"""
    t = copy.deepcopy(DEFAULT_TOKENS)
    raw_tokens = bp.get("tokens") or {}
    fp = bp.get("font_policy") or {}

    if "shrink_tolerance" not in raw_tokens and fp.get("auto_shrink_pct") is not None:
        try:
            pct = float(fp["auto_shrink_pct"])
            tol = pct / 100.0 if pct > 0.3 else pct
            t["shrink_tolerance"] = max(0.0, min(0.30, tol))
        except (TypeError, ValueError):
            pass

    for k, v in raw_tokens.items():
        if k == "type_scale":
            t["type_scale"].update(v or {})
        elif k == "line_spacing" and isinstance(v, dict):
            t["line_spacing"].update(v)
        else:
            t[k] = v

    # 透传 font_policy 供 fit_text 查询默认字体真实 aspect
    t["_font_policy"] = {
        "heading_font": fp.get("heading_font") or "",
        "body_font": fp.get("body_font") or "",
    }
    return t


def _deep_merge(base: dict, patch: dict) -> dict:
    """递归深合并：patch 覆盖 base；值为 None 表示删除该键。"""
    out = copy.deepcopy(base)
    for k, v in patch.items():
        if v is None:
            out.pop(k, None)
        elif isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


# ---------------------------------------------------------------- 竖排避头点与模式工具

def vertical_mode(ts: dict[str, Any] | None) -> str | None:
    """规范化竖排模式：True/'eaVert' -> 'eaVert'，'stacked'/'wordArtVert' -> 'stacked'，其余 -> None。"""
    if not ts:
        return None
    v = ts.get("vertical")
    if v is True:
        return "eaVert"
    if isinstance(v, str):
        low = v.strip().lower()
        if low in ("eavert", "ea_vert", "vertical", "true", "1"):
            return "eaVert"
        if low in ("stacked", "wordartvert", "word_art_vert", "upright"):
            return "stacked"
    return None


def has_leading_punct(line: str) -> bool:
    s = str(line).lstrip()
    return bool(s) and s[0] in NO_START_PUNCT


def split_vertical_columns(text: str, max_chars: int) -> list[str]:
    """将文本按竖排每列最大字数切列，严格禁止任何列首出现中文/西文避头标点。

    规则：
    - 保留显式换行符 `\\n` 作为强制换列边界；
    - 若切分点后紧跟避头标点（`NO_START_PUNCT`），优先将前一非标点字符顺延至下一列列首，
      确保标点紧随其前字而不落于列首；若列宽过窄无法顺延则采用挂尾压缩，绝不死循环。
    """
    raw_text = str(text or "")
    if max_chars <= 0:
        return raw_text.split("\n")

    columns: list[str] = []
    for para in raw_text.split("\n"):
        if not para:
            columns.append("")
            continue
        i = 0
        n = len(para)
        while i < n:
            end = min(n, i + max_chars)
            if end < n and para[end] in NO_START_PUNCT:
                p_end = end
                while p_end < n and para[p_end] in NO_START_PUNCT:
                    p_end += 1
                # 回退寻找可作为下一列列首的非标点字
                cut = end - 1
                while cut > i and para[cut] in NO_START_PUNCT:
                    cut -= 1
                if cut > i and (p_end - cut) <= max_chars:
                    end = cut
                else:
                    # 无法回退（例如 max_chars 极短或整段为标点），允许标点挂尾于当前列
                    end = p_end
            columns.append(para[i:end])
            i = end
    return columns


# ---------------------------------------------------------------- 文字度量与着墨区估算

def _char_w(
    ch: str,
    size_pt: float,
    cjk_aspect: float = 1.0,
    font_data: dict[str, Any] | None = None,
) -> float:
    em = size_pt / 72.0
    if font_data is not None:
        gname = font_data["cmap"].get(ord(ch))
        if gname is not None:
            m = font_data["hmtx"].get(gname)
            if m and m[0] > 0:
                adv = m[0] / font_data["upm"]
                if 0.15 <= adv <= 1.60:
                    return em * adv
    if ord(ch) > 127:
        return em * CJK_EM * cjk_aspect
    return em * ASCII_EM * (0.5 + 0.5 * cjk_aspect)


def text_width_in(
    text: str,
    size_pt: float,
    cjk_aspect: float = 1.0,
    font_data: dict[str, Any] | None = None,
) -> float:
    return sum(_char_w(c, size_pt, cjk_aspect, font_data) for c in text)


def wrap_lines(
    text: str,
    w_in: float,
    size_pt: float,
    cjk_aspect: float = 1.0,
    font_data: dict[str, Any] | None = None,
) -> list[str]:
    """贪心按字符宽度折行，模拟 PowerPoint 的中文折行（兼顾简易避头点回退）。"""
    out: list[str] = []
    limit = max(w_in * 0.98, 1e-4)
    for raw in str(text).split("\n"):
        if not raw:
            out.append("")
            continue
        cur, cur_w = "", 0.0
        for ch in raw:
            cw = _char_w(ch, size_pt, cjk_aspect, font_data)
            if cur and cur_w + cw > limit:
                if ch in NO_START_PUNCT and len(cur) > 1 and cur[-1] not in NO_START_PUNCT:
                    moved = cur[-1]
                    out.append(cur[:-1])
                    cur = moved + ch
                    cur_w = _char_w(moved, size_pt, cjk_aspect, font_data) + cw
                else:
                    out.append(cur)
                    cur, cur_w = ch, cw
            else:
                cur += ch
                cur_w += cw
        out.append(cur)
    return out


def _effective_font_name(ts: dict[str, Any], tokens: dict[str, Any], font_name: str | None = None) -> str:
    if font_name:
        return font_name
    if ts.get("font_name"):
        return str(ts["font_name"])
    fp = tokens.get("_font_policy") or {}
    if ts.get("font_role") == "heading":
        return str(fp.get("heading_font") or "")
    return str(fp.get("body_font") or "")


def _vertical_char_step(ch: str, sz: float, vmode: str, step_ratio: float) -> float:
    em = sz / 72.0
    if vmode == "stacked":
        return em * step_ratio * (0.5 if ch == " " else 1.0)
    # eaVert：中文正立占 ~1.06em，ASCII 顺时针旋 90° 占 ~ASCII_EM * 1.06em
    return em * step_ratio * (1.0 if ord(ch) > 127 else ASCII_EM)


def _measure_vertical_cols(
    text: str,
    h_in: float,
    sz: float,
    vmode: str,
    wrap: bool,
    step_ratio: float,
    col_spacing: float,
) -> tuple[list[str], float, float]:
    """按竖排规则切列并计算所需列高与总列宽。

    - 始终保留显式 `\\n` 作为换列符；
    - 不把横排行距乘入竖排单字步进（改用 step_ratio ≈ 1.06）；
    - col_spacing 仅作用于多列之间的横向间距。
    """
    cols: list[str] = []
    col_heights: list[float] = []
    limit_h = max(h_in * 1.02, 1e-4)

    for para in str(text).split("\n"):
        if not para:
            cols.append("")
            col_heights.append(sz / 72.0 * step_ratio)
            continue
        if not wrap:
            ch_sum = sum(_vertical_char_step(c, sz, vmode, step_ratio) for c in para)
            cols.append(para)
            col_heights.append(ch_sum)
            continue
        cur = ""
        cur_h = 0.0
        for ch in para:
            sh = _vertical_char_step(ch, sz, vmode, step_ratio)
            if cur and cur_h + sh > limit_h:
                if ch in NO_START_PUNCT and len(cur) > 1 and cur[-1] not in NO_START_PUNCT:
                    moved = cur[-1]
                    mh = _vertical_char_step(moved, sz, vmode, step_ratio)
                    cols.append(cur[:-1])
                    col_heights.append(cur_h - mh)
                    cur = moved + ch
                    cur_h = mh + sh
                else:
                    cols.append(cur)
                    col_heights.append(cur_h)
                    cur, cur_h = ch, sh
            else:
                cur += ch
                cur_h += sh
        cols.append(cur)
        col_heights.append(cur_h)

    ncol = max(1, len(cols))
    need_h = max(col_heights, default=0.0)
    col_w = sz / 72.0 * 1.10
    need_w = col_w if ncol == 1 else (ncol - 1) * (sz / 72.0 * col_spacing) + col_w
    return cols, need_h, need_w


def estimate_ink_box(
    box: dict[str, Any],
    ts: dict[str, Any],
    need_w: float,
    need_h: float,
    vmode: str | None = None,
) -> dict[str, float]:
    """根据对齐方式与竖排方向，估算文字在画布上的实际着墨矩形（英寸）。"""
    bx = float(box.get("x_in", 0.0))
    by = float(box.get("y_in", 0.0))
    bw = float(box.get("w_in", 1.0))
    bh = float(box.get("h_in", 1.0))

    align = str(ts.get("align", "left")).lower()
    valign = str(ts.get("valign", "top")).lower()

    if vmode:
        # 竖排：align 决定列内上下对齐，valign(anchor) 决定多列在框内右/中/左排布（eaVert 默认靠右起列）
        used_w = min(need_w, bw * 1.5)
        used_h = min(need_h, bh * 1.5)
        if valign == "middle":
            ix = bx + (bw - used_w) / 2.0
        elif valign == "bottom":
            ix = bx
        else:  # top -> eaVert 列自右向左靠右起排
            ix = bx + max(0.0, bw - used_w)
        if align == "center":
            iy = by + (bh - used_h) / 2.0
        elif align == "right":
            iy = by + max(0.0, bh - used_h)
        else:
            iy = by
    else:
        used_w = min(need_w, bw * 1.5)
        used_h = min(need_h, bh * 1.5)
        if align == "center":
            ix = bx + (bw - used_w) / 2.0
        elif align == "right":
            ix = bx + max(0.0, bw - used_w)
        else:
            ix = bx
        if valign == "middle":
            iy = by + (bh - used_h) / 2.0
        elif valign == "bottom":
            iy = by + max(0.0, bh - used_h)
        else:
            iy = by

    return {
        "x_in": round(ix, 3),
        "y_in": round(iy, 3),
        "w_in": round(max(0.01, used_w), 3),
        "h_in": round(max(0.01, used_h), 3),
    }


def fit_text(
    slot: dict[str, Any],
    tokens: dict[str, Any],
    font_name: str | None = None,
    font_index_path: Path | None = None,
) -> dict[str, Any]:
    """算这个文字槽实际该用多大字号，返回完整度量结果（不修改 slot）。"""
    ts = slot.get("text_spec") or {}
    box = slot.get("box") or {}
    text = str(ts.get("content") or "")
    w = float(box.get("w_in", 1.0))
    h = float(box.get("h_in", 1.0))

    role = ts.get("role") or ("title" if ts.get("font_role") == "heading" else "body")
    size = float(ts.get("font_size_pt") or tokens["type_scale"].get(role, 12.0))
    vmode = vertical_mode(ts)

    if vmode:
        spacing = float(ts.get("line_spacing") or tokens.get("vertical_col_spacing", 1.25))
    else:
        spacing = float(
            ts.get("line_spacing")
            or tokens["line_spacing"]["title" if role in ("hero", "title", "subhead") else "body"]
        )
    step_ratio = float(tokens.get("vertical_char_step", 1.06))

    # 统一 single_line 与 max_lines 口径
    if "single_line" in ts and ts["single_line"] is not None:
        single_line = bool(ts["single_line"])
    else:
        max_lines_decl = int(ts.get("max_lines") or 1)
        single_line = max_lines_decl == 1
    wrap = not single_line

    tol = float(tokens.get("shrink_tolerance", 0.08))
    floor_pt = float(tokens.get("floor_pt", 8.0))
    # 严守微缩容差与字号地板（若原声明字号本就低于 floor_pt，则不反向放大）
    min_allowed = min(size, max(floor_pt, size * (1.0 - tol)))

    eff_font = _effective_font_name(ts, tokens, font_name)
    font_data = _load_font_data(eff_font, font_index_path)
    cjk_aspect = get_font_aspect(eff_font, font_index_path)

    def measure(sz: float) -> tuple[list[str], float, float]:
        if vmode:
            return _measure_vertical_cols(text, h, sz, vmode, wrap, step_ratio, spacing)
        lines_ = wrap_lines(text, w, sz, cjk_aspect, font_data) if wrap else text.split("\n")
        need_h_ = max(1, len(lines_)) * sz / 72.0 * spacing
        widest_ = max((text_width_in(ln, sz, cjk_aspect, font_data) for ln in lines_), default=0.0)
        return lines_, need_h_, widest_

    def fits_within(need_h_: float, widest_: float) -> bool:
        return need_h_ <= h * 1.02 and widest_ <= w * 1.03

    lines, need_h, widest = measure(size)
    fitted = size

    if not fits_within(need_h, widest) and min_allowed < size - 1e-6:
        lo_i = int(math.ceil(min_allowed * 10.0 - 1e-9))
        hi_i = int(round(size * 10.0))
        if lo_i > hi_i:
            lo_i = hi_i
        # 先测下限，下限仍装不下就停在精确下限并如实报溢出（绝不击穿容差/地板）
        low_sz = round(lo_i / 10.0, 1)
        lines_l, nh_l, wd_l = measure(low_sz)
        if not fits_within(nh_l, wd_l):
            fitted, lines, need_h, widest = low_sz, lines_l, nh_l, wd_l
        else:
            best_i = lo_i
            best_m = (lines_l, nh_l, wd_l)
            l_cur, r_cur = lo_i, hi_i - 1
            while l_cur <= r_cur:
                mid = (l_cur + r_cur) // 2
                cand = round(mid / 10.0, 1)
                m_res = measure(cand)
                if fits_within(m_res[1], m_res[2]):
                    best_i = mid
                    best_m = m_res
                    l_cur = mid + 1
                else:
                    r_cur = mid - 1
            fitted = round(best_i / 10.0, 1)
            lines, need_h, widest = best_m

    overflow_h = max(0.0, need_h / max(h, 1e-6) - 1.0)
    overflow_w = max(0.0, widest / max(w, 1e-6) - 1.0)
    max_chars = ts.get("max_chars")
    chars = len(text.replace("\n", ""))
    ink_box = estimate_ink_box(box, ts, widest, need_h, vmode=vmode)

    return {
        "slot_id": slot.get("slot_id"),
        "size_pt": round(fitted, 1),
        "size_declared": round(size, 1),
        "shrunk_pct": round((size - fitted) / size * 100.0, 1) if size else 0.0,
        "lines": len(lines),
        "line_texts": lines,
        "line_spacing": round(spacing, 3),
        "single_line": single_line,
        "vertical": vmode,
        "font_name": eff_font,
        "cjk_aspect": round(cjk_aspect, 3),
        "need_h_in": round(need_h, 3),
        "widest_in": round(widest, 3),
        "box_w_in": w,
        "box_h_in": h,
        "ink_box": ink_box,
        "overflow_h": round(overflow_h, 3),
        "overflow_w": round(overflow_w, 3),
        "chars": chars,
        "max_chars": max_chars,
        "over_chars": chars - int(max_chars) if max_chars else 0,
        "ok": overflow_h <= 0.03 and overflow_w <= 0.03,
    }


# ---------------------------------------------------------------- 图片适配

def image_placement(
    box: dict[str, Any],
    iw: int,
    ih: int,
    fit: str = "contain",
    focal: tuple[float, float] = (0.5, 0.5),
) -> dict[str, Any]:
    """返回 add_picture 的位置尺寸 + 需要施加的裁切比例。

    contain：整图缩放进框，居中（可能留白，但绝不裁切/变形）
    cover  ：铺满框，按 focal 决定保留哪一侧（裁切，不变形）
    stretch：直接铺满框（旧行为，会把图拉变形，只在装饰件上用）
    """
    bx, by = float(box.get("x_in", 0.0)), float(box.get("y_in", 0.0))
    bw, bh = float(box.get("w_in", 1.0)), float(box.get("h_in", 1.0))
    if iw <= 0 or ih <= 0:
        return {"x": bx, "y": by, "w": bw, "h": bh, "crop": (0.0, 0.0, 0.0, 0.0), "fit": "stretch"}

    ar_i = iw / ih
    ar_b = bw / bh if bh else ar_i
    fx, fy = focal

    if fit == "stretch":
        return {"x": bx, "y": by, "w": bw, "h": bh, "crop": (0.0, 0.0, 0.0, 0.0), "fit": "stretch"}

    if fit == "cover":
        if ar_i >= ar_b:                     # 图更宽 → 左右裁
            keep = ar_b / ar_i
            total = 1.0 - keep
            crop = (total * fx, total * (1.0 - fx), 0.0, 0.0)
        else:                                # 图更高 → 上下裁
            keep = ar_i / ar_b
            total = 1.0 - keep
            crop = (0.0, 0.0, total * fy, total * (1.0 - fy))
        return {
            "x": bx,
            "y": by,
            "w": bw,
            "h": bh,
            "crop": tuple(round(c, 5) for c in crop),
            "fit": "cover",
        }

    # contain
    if ar_i >= ar_b:
        w, h = bw, bw / ar_i
    else:
        h, w = bh, bh * ar_i
    x = bx + (bw - w) / 2.0
    y = by + (bh - h) / 2.0
    return {"x": x, "y": y, "w": w, "h": h, "crop": (0.0, 0.0, 0.0, 0.0), "fit": "contain"}


def image_size(path: Path) -> tuple[int, int]:
    try:
        from PIL import Image

        with Image.open(path) as im:
            return im.size
    except Exception:  # noqa: BLE001
        return 0, 0


# ---------------------------------------------------------------- 页型展开与相对锚定解析

def _slot_visual_box(slot: dict[str, Any], tokens: dict[str, Any], base_dir: Path | None) -> dict[str, float]:
    """获取任意槽位的有效着墨/落位矩形，用于相对锚定计算。"""
    box = slot.get("box") or {}
    kind = slot.get("kind")
    if kind == "text":
        fit = fit_text(slot, tokens)
        return fit["ink_box"]
    if kind in ("image", "art_title_png", "decor_asset") and base_dir is not None:
        spec = slot.get("image_spec") or {}
        fpth = spec.get("file_path")
        if fpth:
            p = Path(fpth)
            if not p.is_absolute():
                p = base_dir / p
            if p.exists():
                iw, ih = image_size(p)
                fit_mode = spec.get("fit") or (
                    "stretch" if kind in ("art_title_png", "decor_asset")
                    else tokens.get("image_fit_default", "cover")
                )
                focal = tuple(spec.get("focal") or (0.5, 0.5))
                pl = image_placement(box, iw, ih, fit=fit_mode, focal=focal)
                return {
                    "x_in": round(pl["x"], 3),
                    "y_in": round(pl["y"], 3),
                    "w_in": round(pl["w"], 3),
                    "h_in": round(pl["h"], 3),
                }
    return {
        "x_in": float(box.get("x_in", 0.0)),
        "y_in": float(box.get("y_in", 0.0)),
        "w_in": float(box.get("w_in", 1.0)),
        "h_in": float(box.get("h_in", 1.0)),
    }


def _resolve_anchors(
    slots: list[dict[str, Any]],
    tokens: dict[str, Any],
    canvas_w: float,
    canvas_h: float,
    base_dir: Path | None = None,
) -> None:
    """在单页内按拓扑依赖解析所有带 anchor 的槽位坐标，并钳制在画布范围内。"""
    by_id: dict[str, dict[str, Any]] = {
        s["slot_id"]: s for s in slots if isinstance(s, dict) and s.get("slot_id")
    }
    pending = [s for s in slots if isinstance(s.get("anchor"), dict) and s["anchor"].get("target")]
    if not pending:
        return

    resolved: set[str] = {
        sid for sid, sl in by_id.items() if not (isinstance(sl.get("anchor"), dict) and sl["anchor"].get("target"))
    }
    visual_cache: dict[str, dict[str, float]] = {}

    for _ in range(len(pending) + 1):
        progressed = False
        next_pending: list[dict[str, Any]] = []
        for sl in pending:
            anc = sl["anchor"]
            raw_t = anc["target"]
            targets = [str(t) for t in raw_t] if isinstance(raw_t, list) else [str(raw_t)]
            if not targets or any(tid not in by_id for tid in targets):
                continue
            if any(tid not in resolved for tid in targets):
                next_pending.append(sl)
                continue

            for tid in targets:
                if tid not in visual_cache:
                    visual_cache[tid] = _slot_visual_box(by_id[tid], tokens, base_dir)
            if len(targets) == 1:
                tbox = visual_cache[targets[0]]
                tx, ty, tw, th = tbox["x_in"], tbox["y_in"], tbox["w_in"], tbox["h_in"]
            else:
                boxes = [visual_cache[tid] for tid in targets]
                tx0 = min(b["x_in"] for b in boxes)
                ty0 = min(b["y_in"] for b in boxes)
                tx1 = max(b["x_in"] + b["w_in"] for b in boxes)
                ty1 = max(b["y_in"] + b["h_in"] for b in boxes)
                tx, ty, tw, th = tx0, ty0, max(0.01, tx1 - tx0), max(0.01, ty1 - ty0)

            box = sl.setdefault("box", {})
            sw = float(box.get("w_in", 0.5))
            sh = float(box.get("h_in", 0.5))

            mh = anc.get("match_height")
            if mh is not None and mh is not False:
                factor_h = 1.0 if mh is True else float(mh)
                sh = th * factor_h
                if anc.get("min_h_in") is not None:
                    sh = max(float(anc["min_h_in"]), sh)
                if anc.get("max_h_in") is not None:
                    sh = min(float(anc["max_h_in"]), sh)

            mw = anc.get("match_width")
            if mw is not None and mw is not False:
                factor_w = 1.0 if mw is True else float(mw)
                sw = tw * factor_w
                if anc.get("min_w_in") is not None:
                    sw = max(float(anc["min_w_in"]), sw)
                if anc.get("max_w_in") is not None:
                    sw = min(float(anc["max_w_in"]), sw)

            side = str(anc.get("side", "right")).lower()
            align = str(anc.get("align", "center" if side in ("left", "right", "overlay", "center_on") else "left")).lower()
            gap = float(anc.get("gap_in", 0.12))
            dx = float(anc.get("dx_in", 0.0))
            dy = float(anc.get("dy_in", 0.0))

            if side in ("overlay", "center_on"):
                if align == "left":
                    nx = tx + dx
                elif align == "right":
                    nx = tx + tw - sw + dx
                else:
                    nx = tx + (tw - sw) / 2.0 + dx
                if align == "top":
                    ny = ty + dy
                elif align == "bottom":
                    ny = ty + th - sh + dy
                else:
                    ny = ty + (th - sh) / 2.0 + dy
            elif side == "right":
                nx = tx + tw + gap + dx
                if align == "top":
                    ny = ty + dy
                elif align == "bottom":
                    ny = ty + th - sh + dy
                else:
                    ny = ty + (th - sh) / 2.0 + dy
            elif side == "left":
                nx = tx - sw - gap + dx
                if align == "top":
                    ny = ty + dy
                elif align == "bottom":
                    ny = ty + th - sh + dy
                else:
                    ny = ty + (th - sh) / 2.0 + dy
            elif side == "top":
                ny = ty - sh - gap + dy
                if align == "right":
                    nx = tx + tw - sw + dx
                elif align in ("center", "middle"):
                    nx = tx + (tw - sw) / 2.0 + dx
                else:
                    nx = tx + dx
            else:  # bottom
                ny = ty + th + gap + dy
                if align == "right":
                    nx = tx + tw - sw + dx
                elif align in ("center", "middle"):
                    nx = tx + (tw - sw) / 2.0 + dx
                else:
                    nx = tx + dx

            clamp = anc.get("clamp", True) and not bool(sl.get("allow_bleed"))
            clamped = False
            if clamp:
                cx = max(0.0, min(max(0.0, canvas_w - sw), nx))
                cy = max(0.0, min(max(0.0, canvas_h - sh), ny))
                clamped = (abs(cx - nx) > 1e-4) or (abs(cy - ny) > 1e-4)
                nx, ny = cx, cy

            box["x_in"] = round(nx, 3)
            box["y_in"] = round(ny, 3)
            box["w_in"] = round(sw, 3)
            box["h_in"] = round(sh, 3)

            if sl.get("kind") == "line":
                orient = str(sl.get("orientation") or "").lower()
                if orient == "diag_down":
                    sl["x1_in"], sl["y1_in"], sl["x2_in"], sl["y2_in"] = box["x_in"], box["y_in"], round(nx + sw, 3), round(ny + sh, 3)
                elif orient == "diag_up":
                    sl["x1_in"], sl["y1_in"], sl["x2_in"], sl["y2_in"] = box["x_in"], round(ny + sh, 3), round(nx + sw, 3), box["y_in"]
                elif orient == "vertical" or (orient != "horizontal" and sh > sw):
                    cx_l = round(nx + sw / 2.0, 3)
                    sl["x1_in"], sl["y1_in"], sl["x2_in"], sl["y2_in"] = cx_l, box["y_in"], cx_l, round(ny + sh, 3)
                else:
                    cy_l = round(ny + sh / 2.0, 3)
                    sl["x1_in"], sl["y1_in"], sl["x2_in"], sl["y2_in"] = box["x_in"], cy_l, round(nx + sw, 3), cy_l

            if clamped:
                sl["_anchor_clamped"] = True
            # 若印章使用 anchor 且未显式写 host，自动补齐 host 便于 lint 校验
            if str(sl.get("slot_id", "")).lower().startswith("seal") and not sl.get("host"):
                sl["host"] = targets[0]

            sid = sl.get("slot_id")
            if sid:
                resolved.add(sid)
                visual_cache[sid] = _slot_visual_box(sl, tokens, base_dir)
            progressed = True

        pending = next_pending
        if not pending or not progressed:
            break


def resolve_slides(bp: dict[str, Any], base_dir: Path | None = None) -> list[dict[str, Any]]:
    """把 archetypes + overrides 展开为每页完整的槽位列表，并解析相对锚定 anchor。"""
    arch = bp.get("archetypes") or {}
    tokens = tokens_of(bp)
    cv = bp.get("canvas") or {}
    canvas_w = float(cv.get("width_in", 13.333))
    canvas_h = float(cv.get("height_in", 7.5))

    pages: list[dict[str, Any]] = []
    for idx, pg in enumerate(bp.get("slides", []), start=1):
        a = arch.get(pg.get("archetype")) or {}
        base_slots = {s["slot_id"]: s for s in (a.get("slots") or []) if isinstance(s, dict) and "slot_id" in s}
        overrides = pg.get("overrides") or {}
        slots: list[dict[str, Any]] = []

        for sid, base in base_slots.items():
            ov = overrides.get(sid)
            if isinstance(ov, dict) and ov.get("_remove"):
                continue
            slots.append(_deep_merge(base, ov if isinstance(ov, dict) else {}))

        for sid, ov in overrides.items():
            if sid in base_slots or not isinstance(ov, dict) or ov.get("_remove"):
                continue
            new_slot = copy.deepcopy(ov)
            new_slot.setdefault("slot_id", sid)
            slots.append(new_slot)

        for extra in pg.get("slots") or []:
            slots.append(copy.deepcopy(extra))

        for sl in slots:
            if sl.get("kind") == "polygon" and isinstance(sl.get("points_in"), list) and len(sl["points_in"]) >= 3:
                pts = sl["points_in"]
                xs_p = [float(p[0]) for p in pts]
                ys_p = [float(p[1]) for p in pts]
                bx = sl.setdefault("box", {})
                if "x_in" not in bx or "w_in" not in bx:
                    x0_p, x1_p = min(xs_p), max(xs_p)
                    y0_p, y1_p = min(ys_p), max(ys_p)
                    bx["x_in"] = round(x0_p, 3)
                    bx["y_in"] = round(y0_p, 3)
                    bx["w_in"] = round(max(0.01, x1_p - x0_p), 3)
                    bx["h_in"] = round(max(0.01, y1_p - y0_p), 3)

        _resolve_anchors(slots, tokens, canvas_w, canvas_h, base_dir=base_dir)

        arch_intent = a.get("design_intent") or {}
        pg_intent = pg.get("design_intent") or {}
        merged_intent = _deep_merge(arch_intent, pg_intent) if (arch_intent or pg_intent) else {}

        pages.append({
            "slide_id": pg.get("slide_id") or pg.get("page") or f"P{idx:02d}",
            "role": pg.get("role") or a.get("role"),
            "archetype": pg.get("archetype"),
            "design_intent": merged_intent,
            "transition": pg.get("transition") or a.get("transition"),
            "slots": slots,
        })
    return pages


# 向后兼容旧接口名
resolve_pages = resolve_slides
