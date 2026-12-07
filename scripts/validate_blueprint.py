#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""validate_blueprint.py —— PPT Template Cloner 蓝图 v1.0 / v2.0 / v2.1 全量护栏校验器

先经 deck_model.resolve_slides() 展开 archetypes + overrides + 相对锚定 anchor，
再在编译 .pptx 前拦住 7 大类翻车风险：
  1. Morph 绑定对断链（支持 --auto-fix-morph 自动降级为 fade）。
  2. 逻辑页序异常（如章节封面紧挨封底/致谢页、或位于全册末页无正文承接）。
  3. 槽位结构、字数红线、fit_text 真实溢出、字号地板、竖排/行首避头点与字形缺失。
  4. 图片存在性、严禁引用 02_pages / 03_slides 原截图裁片、素材分辨率门禁（源宽 <400px 或落位 <72 DPI）。
  5. 静态几何风险：画布越界、文本互压、文本穿线、印章覆盖宿主着墨区。
  6. 同页 body 字号混乱与全局架空 tokens.type_scale 预警。
  7. 未填图模板槽位的构图护栏（subject_zone / copy_space_zone / prompt_template）检查。

用法：
    python validate_blueprint.py <blueprint.json> [--auto-fix-morph] [--json out.json]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))
import deck_model as dm  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

VALID_KINDS = {"text", "image", "decor_asset", "art_title_png", "rect", "round_rect", "oval", "line", "polygon", "custom_shape"}
FORBIDDEN_SRC_TOKENS = ("02_pages/", "/02_pages", "03_slides/", "/03_slides", "_grid/", "/_grid", "/raw_slides")
CHAPTER_KEYWORDS = ("chapter", "divider", "section", "part_cover")
CLOSING_KEYWORDS = ("closing", "thanks", "ending", "back_cover", "outro")


def _rect_from_box(b: dict[str, Any]) -> tuple[float, float, float, float]:
    x = float(b.get("x_in", 0.0))
    y = float(b.get("y_in", 0.0))
    w = float(b.get("w_in", 0.0))
    h = float(b.get("h_in", 0.0))
    return (x, y, x + w, y + h)


def _area(r: tuple[float, float, float, float]) -> float:
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def _inter_rect(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> tuple[float, float]:
    iw = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    ih = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    return iw, ih


def _inter_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    iw, ih = _inter_rect(a, b)
    return iw * ih


def _visible_ratio(r: tuple[float, float, float, float], cw: float, ch: float) -> float:
    a = _area(r)
    if a <= 1e-6:
        return 1.0
    vis = _inter_area(r, (0.0, 0.0, cw, ch))
    return vis / a


def _classify_slide(page: dict[str, Any]) -> str:
    tag = " ".join([
        str(page.get("role") or ""),
        str(page.get("archetype") or ""),
    ]).lower()
    if any(k in tag for k in CLOSING_KEYWORDS):
        return "closing"
    if any(k in tag for k in CHAPTER_KEYWORDS):
        return "chapter"
    return "content"


def _is_thin_line_slot(slot: dict[str, Any]) -> tuple[bool, str]:
    kind = slot.get("kind")
    b = slot.get("box") or {}
    w = abs(float(b.get("w_in", 0.0)))
    h = abs(float(b.get("h_in", 0.0)))
    if kind == "line":
        orient = str(slot.get("orientation") or "").lower()
        if orient == "vertical" or (orient != "horizontal" and h > w):
            return True, "v"
        return True, "h"
    if kind == "rect":
        short, long_ = min(w, h), max(w, h)
        if short <= 0.08 and long_ >= 0.6 and (long_ / max(short, 1e-4) >= 8.0):
            return True, ("h" if w >= h else "v")
    if kind in ("image", "decor_asset"):
        short, long_ = min(w, h), max(w, h)
        if short <= 0.16 and long_ >= 1.2 and (long_ / max(short, 1e-4) >= 8.0):
            return True, ("h" if w >= h else "v")
    return False, ""


def _text_crosses_line(
    trect: tuple[float, float, float, float],
    lrect: tuple[float, float, float, float],
    orient: str,
) -> bool:
    """判断细线是否真实穿过文字着墨区内部（而非恰好贴在文字外缘）。"""
    iw, ih = _inter_rect(trect, lrect)
    if iw <= 0.0 or ih <= 0.0:
        return False
    if orient == "h":
        ly = (lrect[1] + lrect[3]) / 2.0
        # 水平线需落在文字上下边界内部（距顶底各至少 0.03in）且横向重合 > 0.08in
        return iw >= 0.08 and (trect[1] + 0.03 < ly < trect[3] - 0.03)
    lx = (lrect[0] + lrect[2]) / 2.0
    return ih >= 0.08 and (trect[0] + 0.03 < lx < trect[2] - 0.03)


def validate_blueprint(
    data: dict[str, Any],
    auto_fix_morph: bool = False,
    base_dir: Path | None = None,
) -> tuple[list[str], list[str], bool]:
    errors: list[str] = []
    warnings: list[str] = []
    mutated = False

    raw_slides = data.get("slides", [])
    if not raw_slides:
        return ["Blueprint has no slides."], warnings, False

    archetypes = data.get("archetypes") or {}
    for idx, rs in enumerate(raw_slides, start=1):
        arch_name = rs.get("archetype")
        if arch_name and arch_name not in archetypes:
            sid = rs.get("slide_id", f"P{idx:02d}")
            errors.append(f"[{sid}] 引用了未定义的页型 archetype='{arch_name}'。")

    tokens = dm.tokens_of(data)
    floor_pt = float(tokens.get("floor_pt", 8.0))
    shrink_tol = float(tokens.get("shrink_tolerance", 0.08))
    tol_in = float(tokens.get("canvas_tolerance_in", 0.05))

    canvas = data.get("canvas") or {}
    cw = float(canvas.get("width_in", 13.333))
    ch = float(canvas.get("height_in", 7.5))

    # 统一按 v2.1 展开页型 + overrides + 相对锚定 anchor
    pages = dm.resolve_slides(data, base_dir=base_dir)
    slide_kinds = [_classify_slide(pg) for pg in pages]

    # ---- 全局逻辑页序校验（拦截章节封面紧挨封底/置末）
    for idx, (pg, sk) in enumerate(zip(pages, slide_kinds)):
        sid = pg["slide_id"]
        if sk == "chapter":
            if idx == len(pages) - 1:
                errors.append(f"[{sid}] 逻辑页序错误：章节封面页位于全册末页，其后无正文页。")
            elif slide_kinds[idx + 1] == "closing":
                next_sid = pages[idx + 1]["slide_id"]
                errors.append(
                    f"[{sid}→{next_sid}] 逻辑页序错误：章节封面页 '{sid}' 紧挨封底/致谢页 '{next_sid}'，"
                    "中间缺少正文页（疑似与前页倒序）。"
                )
            elif slide_kinds[idx + 1] == "chapter":
                next_sid = pages[idx + 1]["slide_id"]
                warnings.append(f"[{sid}→{next_sid}] 连续两页章节封面，中间缺少正文内容页。")

    all_text_roles: list[str] = []
    all_text_pts: list[float] = []
    missing_copy_space_count = 0
    missing_max_chars_count = 0
    prev_slide_id: str | None = None

    for idx, pg in enumerate(pages, start=1):
        sid = pg["slide_id"]
        trans = pg.get("transition") or {}
        page_intent = pg.get("design_intent") or {}
        raw_slide = raw_slides[idx - 1]

        # ---- 1. Morph 相邻绑定对检查
        if trans.get("type") == "morph":
            expected_prev = trans.get("morph_paired_prev_id")
            if idx == 1:
                msg = f"[{sid}] 第 1 页不能设为 Morph（无前置相邻页）。"
                if auto_fix_morph:
                    raw_tr = raw_slide.setdefault("transition", dict(trans))
                    raw_tr["type"] = "fade"
                    mutated = True
                    warnings.append(msg + " 已自动降级为 fade。")
                else:
                    errors.append(msg)
            elif expected_prev and expected_prev != prev_slide_id:
                msg = (
                    f"[{sid}] Morph 绑定对断链：原依赖前置页 '{expected_prev}'，"
                    f"当前实际前置页为 '{prev_slide_id}'。"
                )
                if auto_fix_morph:
                    raw_tr = raw_slide.setdefault("transition", dict(trans))
                    raw_tr["type"] = "fade"
                    raw_tr["morph_paired_prev_id"] = None
                    mutated = True
                    warnings.append(msg + f" 已自动降级为 {trans.get('fallback_on_break', 'silky_rise')} / fade。")
                else:
                    errors.append(msg + " 请加 --auto-fix-morph 自动降级，或恢复原相邻页。")

        seen_slots: set[str] = set()
        slot_ids_on_page = {s.get("slot_id") for s in pg["slots"] if isinstance(s, dict)}
        text_ink_boxes: list[tuple[str, tuple[float, float, float, float], dict[str, Any]]] = []
        thin_lines: list[tuple[str, tuple[float, float, float, float], str]] = []
        visual_rects: dict[str, tuple[float, float, float, float]] = {}
        body_pts_on_page: list[float] = []

        for slot in pg["slots"]:
            slot_id = str(slot.get("slot_id", "unknown"))
            if slot_id in seen_slots:
                errors.append(f"[{sid}/{slot_id}] 槽位 ID 重复。")
            seen_slots.add(slot_id)

            kind = slot.get("kind")
            if kind not in VALID_KINDS:
                warnings.append(f"[{sid}/{slot_id}] 未知槽位类型 kind='{kind}'。")

            anc = slot.get("anchor")
            if isinstance(anc, dict) and anc.get("target"):
                raw_t = anc["target"]
                tids = [str(t) for t in raw_t] if isinstance(raw_t, list) else [str(raw_t)]
                missing_tids = [t for t in tids if t not in slot_ids_on_page]
                if missing_tids:
                    errors.append(f"[{sid}/{slot_id}] 相对锚定 anchor.target='{missing_tids[0]}' 在本页不存在。")
                elif slot.get("_anchor_clamped"):
                    warnings.append(f"[{sid}/{slot_id}] 相对锚定计算超出画布，已钳制回边界（请检查是否与宿主重合）。")

            box = slot.get("box") or {}
            x = float(box.get("x_in", 0.0))
            y = float(box.get("y_in", 0.0))
            w = float(box.get("w_in", 0.0))
            h = float(box.get("h_in", 0.0))
            rect = (x, y, x + w, y + h)
            visual_rects[slot_id] = rect

            if kind == "line":
                if max(abs(w), abs(h)) <= 0.0:
                    errors.append(f"[{sid}/{slot_id}] 矢量直线长度必须大于 0。")
            elif kind == "polygon":
                pts = slot.get("points_in")
                if not isinstance(pts, list) or len(pts) < 3:
                    errors.append(f"[{sid}/{slot_id}] 原生多边形 polygon 必须提供至少 3 个 points_in 顶点。")
            elif w <= 0.0 or h <= 0.0:
                errors.append(f"[{sid}/{slot_id}] 槽位宽高必须大于 0（当前 {w}×{h}）。")

            # 静态画布越界检查
            if not slot.get("morph_anchor") and not slot.get("morph_stage"):
                out_edge = (x < -tol_in or y < -tol_in or x + w > cw + tol_in or y + h > ch + tol_in)
                if out_edge:
                    bleed_ok = (bool(slot.get("allow_bleed")) or bool(page_intent.get("intentional_bleed"))) and _visible_ratio(rect, cw, ch) >= 0.20
                    if not bleed_ok:
                        severe = (x < -0.5 or y < -0.5 or x + w > cw + 0.5 or y + h > ch + 0.5)
                        msg = (
                            f"[{sid}/{slot_id}] 槽位超出画布边界 "
                            f"[{x:.2f},{y:.2f}]–[{x+w:.2f},{y+h:.2f}] (画布 {cw:.2f}×{ch:.2f})。"
                        )
                        if severe:
                            errors.append(msg)
                        else:
                            warnings.append(msg)

            is_line, orient = _is_thin_line_slot(slot)
            if is_line:
                thin_lines.append((slot_id, rect, orient))

            # ---- 2. 文本槽校验
            if kind == "text":
                ts = slot.get("text_spec") or {}
                content = str(ts.get("content") or "")
                max_c = ts.get("max_chars")
                fit = dm.fit_text(slot, tokens)
                ink_r = _rect_from_box(fit["ink_box"])
                visual_rects[slot_id] = ink_r

                if content.strip():
                    text_ink_boxes.append((slot_id, ink_r, slot))
                    eff_role = str(ts.get("role") or ("title" if ts.get("font_role") == "heading" else "body"))
                    all_text_roles.append(eff_role)
                    all_text_pts.append(float(fit["size_declared"]))
                    if eff_role == "body":
                        body_pts_on_page.append(float(fit["size_declared"]))

                if not max_c:
                    missing_max_chars_count += 1
                elif content:
                    n_chars = fit["chars"]
                    hard_cap = int(max_c * (1.0 + shrink_tol + 0.02))
                    if n_chars > hard_cap:
                        errors.append(
                            f"[{sid}/{slot_id}] 文案严重超长：{n_chars} 字 > 红线 {max_c} 字（超出微缩容差）。"
                        )
                    elif n_chars > max_c:
                        warnings.append(
                            f"[{sid}/{slot_id}] 文案略超红线：{n_chars} 字 > {max_c} 字（将触发框内字号微缩）。"
                        )

                if content.strip():
                    if fit["size_pt"] < floor_pt:
                        errors.append(
                            f"[{sid}/{slot_id}] 字号 {fit['size_pt']}pt 低于地板 {floor_pt}pt。"
                        )
                    if not fit["ok"]:
                        errors.append(
                            f"[{sid}/{slot_id}] 文本拟合溢出（{fit['size_declared']}→{fit['size_pt']}pt，"
                            f"高超 {fit['overflow_h']*100:.0f}% / 宽超 {fit['overflow_w']*100:.0f}%）。"
                        )
                    elif fit["shrunk_pct"] > shrink_tol * 100.0 + 0.5:
                        errors.append(
                            f"[{sid}/{slot_id}] 自动微缩 {fit['shrunk_pct']:.1f}% 超出容差 {shrink_tol*100:.0f}%。"
                        )

                    # 避头点检查（针对显式换行的每列/每行及竖排内容）
                    for ln in content.split("\n"):
                        if dm.has_leading_punct(ln):
                            errors.append(
                                f"[{sid}/{slot_id}] 行首/竖排列首出现避头标点：'{ln[:8]}…'（请用 split_vertical_columns 重切）。"
                            )
                            break

                    # 字形覆盖检查（fontTools）
                    missing_g, _ = dm.check_text_glyphs(fit.get("font_name"), content)
                    if missing_g:
                        errors.append(
                            f"[{sid}/{slot_id}] 字体 '{fit.get('font_name')}' 缺失字形：{''.join(missing_g[:8])}。"
                        )

            # ---- 3. 图片/装饰素材校验（存在性 + 禁原图裁片 + 分辨率门禁 + 构图护栏）
            if kind in ("image", "art_title_png", "decor_asset") or (
                kind == "custom_shape" and (slot.get("image_spec") or {}).get("file_path")
            ):
                ims = slot.get("image_spec") or {}
                fpth = ims.get("file_path")
                if fpth:
                    norm = str(fpth).replace("\\", "/")
                    if any(tok in norm for tok in FORBIDDEN_SRC_TOKENS):
                        errors.append(
                            f"[{sid}/{slot_id}] 严禁直接引用原稿截图/拼图裁片：'{fpth}'（应改用生图或标准资产）。"
                        )
                    p = Path(fpth)
                    if not p.is_absolute() and base_dir is not None:
                        p = base_dir / p
                    if p.is_absolute() or base_dir is not None:
                        if not p.exists():
                            errors.append(f"[{sid}/{slot_id}] 图片文件不存在：{p}")
                        else:
                            iw, ih = dm.image_size(p)
                            if iw <= 0 or ih <= 0:
                                errors.append(f"[{sid}/{slot_id}] 图片无法读取或已损坏：{p}")
                            else:
                                fit_mode = ims.get("fit") or (
                                    "stretch" if kind in ("art_title_png", "decor_asset")
                                    else tokens.get("image_fit_default", "cover")
                                )
                                focal = tuple(ims.get("focal") or (0.5, 0.5))
                                pl = dm.image_placement(box, iw, ih, fit=fit_mode, focal=focal)
                                visual_rects[slot_id] = (pl["x"], pl["y"], pl["x"] + pl["w"], pl["y"] + pl["h"])
                                cl, cr, ct, cb = pl["crop"]
                                vis_w = iw * max(0.05, 1.0 - cl - cr)
                                vis_h = ih * max(0.05, 1.0 - ct - cb)
                                eff_dpi = min(vis_w / max(pl["w"], 1e-3), vis_h / max(pl["h"], 1e-3))

                                if eff_dpi < 72.0:
                                    msg = (
                                        f"[{sid}/{slot_id}] 素材分辨率门禁未通过：{p.name} ({iw}×{ih}) "
                                        f"落位 {pl['w']:.2f}×{pl['h']:.2f}in 等效仅 {eff_dpi:.0f} DPI (<72 DPI)。"
                                    )
                                    if kind == "image":
                                        errors.append(msg)
                                    else:
                                        warnings.append(msg)

                                if kind == "image" and iw < 400:
                                    if pl["w"] >= 1.5:
                                        errors.append(
                                            f"[{sid}/{slot_id}] 素材源图过糊：{p.name} 宽仅 {iw}px (<400px)，"
                                            "应改用高清生图素材而非裁图硬拉。"
                                        )
                                    elif eff_dpi < 90.0:
                                        warnings.append(
                                            f"[{sid}/{slot_id}] 小图源宽 {iw}px (<400px，{eff_dpi:.0f} DPI)。"
                                        )

                                if fit_mode == "stretch" and kind == "image" and w > 0 and h > 0:
                                    ar_dev = abs((iw / ih) / (w / h) - 1.0) * 100.0
                                    if ar_dev > 15.0:
                                        warnings.append(
                                            f"[{sid}/{slot_id}] fit=stretch 比例畸变 {ar_dev:.0f}%"
                                            "（若是装饰线请改用 kind='line' 原生矢量，否则改用 cover/contain）。"
                                        )
                else:
                    if kind == "image":
                        if not ims.get("copy_space_zone") or not ims.get("subject_zone"):
                            errors.append(
                                f"[{sid}/{slot_id}] 未填图槽位缺少构图护栏（subject_zone / copy_space_zone），换图易糊底。"
                            )
                        if not ims.get("prompt_template"):
                            warnings.append(f"[{sid}/{slot_id}] 图片槽位未填写 prompt_template 生图约束词。")
                if fpth and kind == "image" and (not ims.get("copy_space_zone") or not ims.get("subject_zone")):
                    missing_copy_space_count += 1
                if kind == "image" and _classify_slide(pg) == "chapter" and not ims.get("flow_direction"):
                    if slot_id.lower() not in ("bg", "page_bg") and ims.get("subject_zone") and (w * h >= cw * ch * 0.35):
                        warnings.append(f"[{sid}/{slot_id}] 大幅主视觉建议填写 image_spec.flow_direction 锁定构图动势。")

        # ---- 4. 静态几何交叉预警：文本互压 / 文本穿线 / 印章覆盖宿主
        if not page_intent.get("intentional_overlap"):
            for i in range(len(text_ink_boxes)):
                n1, r1, s1 = text_ink_boxes[i]
                for j in range(i + 1, len(text_ink_boxes)):
                    n2, r2, s2 = text_ink_boxes[j]
                    if s1.get("allow_overlap") or s2.get("allow_overlap"):
                        continue
                    ia = _inter_area(r1, r2)
                    if ia <= 0.0:
                        continue
                    ratio = ia / max(1e-6, min(_area(r1), _area(r2)))
                    if ratio > 0.25:
                        warnings.append(f"[{sid}] 文本着墨区互压：{n1} × {n2}（交叠 {ratio*100:.0f}%）。")

            for tname, trect, tslot in text_ink_boxes:
                if tslot.get("allow_overlap"):
                    continue
                for lname, lrect, orient in thin_lines:
                    if _text_crosses_line(trect, lrect, orient):
                        warnings.append(f"[{sid}] 文本穿线：{tname} 着墨区穿越装饰线 {lname}。")

            slot_by_id = {str(s.get("slot_id", "")): s for s in pg["slots"]}
            for slot in pg["slots"]:
                sn = str(slot.get("slot_id", ""))
                if not sn.lower().startswith("seal") or slot.get("allow_overlap"):
                    continue
                host = slot.get("host")
                if host and host != "@page" and host in visual_rects and sn in visual_rects:
                    host_kind = (slot_by_id.get(str(host)) or {}).get("kind")
                    if host_kind not in ("text", "art_title_png"):
                        continue
                    sr = visual_rects[sn]
                    hr = visual_rects[host]
                    ratio = _inter_area(sr, hr) / max(1e-6, _area(sr))
                    if ratio > 0.10:
                        warnings.append(
                            f"[{sid}/{sn}] 印章覆盖宿主文字 '{host}' 着墨区 {ratio*100:.0f}%（建议改用 anchor 相对锚定）。"
                        )

        # ---- 5. 同页 body 字号混乱预警
        if len(body_pts_on_page) >= 2:
            buckets = sorted({round(p * 2.0) / 2.0 for p in body_pts_on_page})
            lo_p, hi_p = min(body_pts_on_page), max(body_pts_on_page)
            if len(buckets) >= 4 or (hi_p / max(lo_p, 1.0) >= 1.8):
                warnings.append(
                    f"[{sid}] 同页 body 字号混乱：共 {len(buckets)} 档（{lo_p:.1f}pt–{hi_p:.1f}pt），"
                    "请区分 title/subhead/body/caption 角色。"
                )

        prev_slide_id = sid

    # ---- 6. 全局 type_scale 绕过与规范缺失摘要预警
    if len(all_text_roles) >= 6:
        body_cnt = sum(1 for r in all_text_roles if r == "body")
        lo_all, hi_all = min(all_text_pts), max(all_text_pts)
        if body_cnt / len(all_text_roles) >= 0.90 and (hi_all / max(lo_all, 1.0) >= 1.8):
            warnings.append(
                f"[全局] 疑似架空 tokens.type_scale：{body_cnt}/{len(all_text_roles)} 个文本槽均标为 body "
                f"但字号跨度 {lo_all:.1f}–{hi_all:.1f}pt，建议改用语义 role 接入字号阶。"
            )
    if missing_max_chars_count > 0:
        warnings.append(f"[全局] {missing_max_chars_count} 个文本槽未填写 max_chars 字数红线（已由 fit_text 框拟合兜底）。")
    if missing_copy_space_count > 0:
        warnings.append(f"[全局] {missing_copy_space_count} 个已填图槽位未声明 subject_zone/copy_space_zone 构图护栏。")

    return errors, warnings, mutated


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate a locked-slot PPT template blueprint JSON (v1.0/v2.0/v2.1).")
    parser.add_argument("blueprint", type=Path, help="Path to blueprint.json")
    parser.add_argument(
        "--auto-fix-morph",
        action="store_true",
        help="Automatically degrade broken Morph pairs to fade/silky_rise and save in-place.",
    )
    parser.add_argument("--json", type=Path, default=None, help="Optional JSON report output path.")
    args = parser.parse_args()

    if not args.blueprint.exists():
        print(f"[ERROR] File not found: {args.blueprint}", file=sys.stderr)
        return 1

    data = json.loads(args.blueprint.read_text(encoding="utf-8"))
    errors, warnings, mutated = validate_blueprint(
        data, auto_fix_morph=args.auto_fix_morph, base_dir=args.blueprint.parent
    )

    if mutated:
        args.blueprint.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(
            json.dumps(
                {"blueprint": str(args.blueprint), "ok": len(errors) == 0,
                 "errors": errors, "warnings": warnings},
                ensure_ascii=False, indent=2,
            ),
            encoding="utf-8",
        )

    for w in warnings:
        print(f"[WARN]  {w}")
    for e in errors:
        print(f"[ERROR] {e}")

    if errors:
        print(f"\nValidation FAILED: {len(errors)} error(s), {len(warnings)} warning(s).")
        return 2

    print(f"Validation PASSED: 0 errors, {len(warnings)} warning(s).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
