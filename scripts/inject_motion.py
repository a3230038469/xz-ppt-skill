#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用 PPTX 动效与页间过渡注入器
==============================
读取 v1.0 或 v2.0 蓝图（经 deck_model 展开页型与覆盖），将槽位级动效与页间过渡
写入已有 .pptx 的 OOXML 节点中。

用法：
    python inject_motion.py <blueprint.json> <in.pptx> [out.pptx]
    python inject_motion.py <blueprint.json> <in.pptx> [out.pptx] --auto
    python inject_motion.py <blueprint.json> <in.pptx> --in-place

说明：
    - 兼容 v1.0（slides[].slots[]）与 v2.0（archetypes + overrides + slots）蓝图。
    - 按 shape.name == slot_id 精确匹配；对旧版未命名 shape 的 PPTX 自动回退到几何框匹配。
    - 优雅探测 pptx_motion_engine.py（同目录 → PPT_ENGINE_DIR → 技能默认目录）；
      未安装引擎时给出清晰提示并正常退出，不崩溃。
"""
from __future__ import annotations

import argparse
import copy
import importlib
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import deck_model as dm  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

EMU_PER_INCH = 914400.0


def _locate_engine(explicit_dir: str | None = None) -> Path | None:
    """依次探测 pptx_motion_engine.py 所在目录。"""
    if explicit_dir:
        p = Path(explicit_dir).expanduser()
        cand = p.parent if p.is_file() else p
        try:
            rc = cand.resolve()
            if (rc / "pptx_motion_engine.py").is_file():
                return rc
        except Exception:  # noqa: BLE001
            pass
        return None

    cands: list[Path] = [HERE]
    env = os.environ.get("PPT_ENGINE_DIR")
    if env:
        for raw in env.split(os.pathsep):
            raw = raw.strip()
            if not raw:
                continue
            p = Path(raw).expanduser()
            cands.append(p.parent if p.is_file() else p)
    for anc in list(HERE.parents)[:4]:
        cands.append(anc / ".workbuddy" / "skills" / "ppt-template-cloner" / "scripts")
    cands.append(Path.home() / ".workbuddy" / "skills" / "ppt-template-cloner" / "scripts")

    seen: set[Path] = set()
    for c in cands:
        try:
            rc = c.resolve()
            if rc in seen:
                continue
            seen.add(rc)
            if (rc / "pptx_motion_engine.py").is_file():
                return rc
        except Exception:  # noqa: BLE001
            continue
    return None


def _load_engine(explicit_dir: str | None = None):
    """返回 pptx_motion_engine 模块；未找到返回 None。"""
    eng_dir = _locate_engine(explicit_dir)
    if eng_dir is None:
        return None
    if str(eng_dir) not in sys.path:
        sys.path.insert(0, str(eng_dir))
    try:
        return importlib.import_module("pptx_motion_engine")
    except Exception:  # noqa: BLE001
        return None


def _resolve_pages(bp: dict[str, Any]) -> list[dict[str, Any]]:
    fn = getattr(dm, "resolve_pages", None) or getattr(dm, "resolve_slides", None)
    if fn is None:
        raise RuntimeError("deck_model 缺少 resolve_pages / resolve_slides 接口")
    return fn(bp)


def _motion_spec(preset: str, dur: float, delay: int, decel: float = 0.85) -> dict[str, Any]:
    spec: dict[str, Any] = {"preset": preset, "duration_s": dur, "delay_ms": delay}
    if preset in ("silky_rise", "silky_glide", "scale_in", "wipe"):
        spec["decel"] = decel
    return spec


def assign_semantic_motion(pages: list[dict[str, Any]], force: bool = False) -> int:
    """按通用语义给未声明 motion 的槽位配安静克制的错峰动效，返回新增/更新数。"""
    assigned = 0
    for page in pages:
        img_i = 0
        cap_i = 0
        node_i = 0
        ring_i = 0
        body_i = 0

        for sl in sorted(page.get("slots") or [], key=lambda s: s.get("z_index", 0)):
            if not force and sl.get("motion"):
                continue
            if sl.get("static") is True:
                continue
            kind = str(sl.get("kind") or "")
            sid = str(sl.get("slot_id") or "")
            low = sid.lower()

            # 背景、纯色遮罩与细装饰线保持静止
            if low in ("bg", "background", "bg_img", "bg_paper") or low.startswith("bg_"):
                continue
            if kind in ("rect", "line"):
                continue

            ts = sl.get("text_spec") or {}
            role = str(ts.get("role") or ts.get("font_role") or "").lower()

            if kind == "art_title_png" or role in ("hero", "title", "heading") or low in ("art", "art2", "title", "t1"):
                delay = 0 if low in ("art", "t1") or role == "hero" else 130
                dur = 0.65 if delay == 0 else 0.55
                sl["motion"] = _motion_spec("silky_rise", dur, delay)
                assigned += 1
            elif re.match(r"^(rg|ring)\d*$", low):
                sl["motion"] = _motion_spec("scale_in", 0.50, 260 + ring_i * 100, 0.80)
                ring_i += 1
                assigned += 1
            elif re.match(r"^(nd|node_|node_l|node_r)\d*$", low):
                sl["motion"] = _motion_spec("fade_in", 0.40, 300 + node_i * 100)
                node_i += 1
                assigned += 1
            elif kind in ("round_rect", "oval"):
                rad = float(sl.get("radius") if sl.get("radius") is not None else 0.1)
                if rad >= 0.4 or kind == "oval":
                    sl["motion"] = _motion_spec("silky_rise", 0.45, 260 + cap_i * 70)
                    cap_i += 1
                else:
                    sl["motion"] = _motion_spec("silky_rise", 0.55, 220)
                assigned += 1
            elif kind in ("image", "decor_asset"):
                sl["motion"] = _motion_spec("silky_rise", 0.50, 280 + img_i * 90)
                img_i += 1
                assigned += 1
            elif kind == "text":
                sl["motion"] = _motion_spec("fade_in", 0.45, 380 + min(body_i, 6) * 55)
                body_i += 1
                assigned += 1

        if force or not page.get("transition"):
            page["transition"] = {"type": "fade", "duration_s": 0.5}
    return assigned


def _shape_category(shp) -> str:
    st = getattr(shp, "shape_type", None)
    if st == MSO_SHAPE_TYPE.PICTURE:
        return "image"
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        return "text"
    if st == MSO_SHAPE_TYPE.LINE:
        return "line"
    return "shape"


def _slot_category(kind: str) -> str:
    if kind in ("image", "art_title_png", "decor_asset"):
        return "image"
    if kind == "text":
        return "text"
    if kind == "line":
        return "line"
    return "shape"


def _box_iou(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax1 + aw, bx1 + bw), min(ay1 + ah, by1 + bh)
    iw, ih = max(0.0, ix2 - ix1), max(0.0, iy2 - iy1)
    inter = iw * ih
    union = aw * ah + bw * bh - inter
    return inter / union if union > 1e-9 else 0.0


def _match_shapes(slide, slots: list[dict[str, Any]]) -> dict[str, Any]:
    """将蓝图槽位匹配到幻灯片 shape（优先名称精确匹配，回退到几何框匹配）。"""
    shapes = list(slide.shapes)
    matched: dict[str, Any] = {}
    used_ids: set[int] = set()

    # Pass 1: exact name match (supports build_deck / updated build_pptx / !!morph_anchor)
    by_name: dict[str, list[Any]] = {}
    for shp in shapes:
        by_name.setdefault(shp.name or "", []).append(shp)

    unmatched_slots: list[dict[str, Any]] = []
    for sl in sorted(slots, key=lambda s: s.get("z_index", 0)):
        sid = str(sl.get("slot_id") or "")
        anchor = sl.get("morph_anchor")
        cand_names = [sid]
        if anchor:
            an = str(anchor)
            cand_names.append(an if an.startswith("!!") else f"!!{an}")
        found = None
        for cname in cand_names:
            for shp in by_name.get(cname, ()):
                if shp.shape_id not in used_ids:
                    found = shp
                    break
            if found is not None:
                break
        if found is not None:
            matched[sid] = found
            used_ids.add(found.shape_id)
        else:
            unmatched_slots.append(sl)

    if not unmatched_slots:
        return matched

    # Pass 2: geometric fallback for legacy v1.0 decks whose shapes have generic names
    rem_shapes = [shp for shp in shapes if shp.shape_id not in used_ids]
    for sl in unmatched_slots:
        bx = sl.get("box") or {}
        if not bx:
            continue
        sbox = (
            float(bx.get("x_in", 0.0)),
            float(bx.get("y_in", 0.0)),
            float(bx.get("w_in", 0.0)),
            float(bx.get("h_in", 0.0)),
        )
        scat = _slot_category(str(sl.get("kind") or ""))
        best_shp = None
        best_score = -1.0

        for shp in rem_shapes:
            if shp.shape_id in used_ids:
                continue
            pbox = (
                shp.left / EMU_PER_INCH,
                shp.top / EMU_PER_INCH,
                shp.width / EMU_PER_INCH,
                shp.height / EMU_PER_INCH,
            )
            cat_match = _shape_category(shp) == scat
            max_diff = max(abs(sbox[k] - pbox[k]) for k in range(4))
            iou = _box_iou(sbox, pbox)
            if max_diff <= 0.25 or (cat_match and iou >= 0.45):
                score = iou + (0.5 if cat_match else 0.0) - max_diff * 0.2
                if score > best_score:
                    best_score = score
                    best_shp = shp

        if best_shp is not None:
            matched[str(sl.get("slot_id") or "")] = best_shp
            used_ids.add(best_shp.shape_id)

    return matched


def _apply_motion_cue(ch, shp, mo: dict[str, Any]) -> bool:
    preset = str(mo.get("preset") or "none").strip()
    if not preset or preset == "none":
        return False

    dur = float(mo.get("duration_s", 0.5))
    dly = int(mo.get("delay_ms", 0))
    dec = float(mo.get("decel", 0.85))
    acc = float(mo.get("accel", 0.0))
    trig = str(mo.get("trigger", "with_previous"))

    if preset == "silky_rise":
        ch.silky_rise(shp, dy_pct=float(mo.get("dy_pct", 0.05)),
                      duration_s=dur, delay_ms=dly, decel=dec, accel=acc, trigger=trig)
    elif preset == "silky_glide":
        ch.silky_glide(shp, dx_pct=float(mo.get("dx_pct", 0.05)),
                       dy_pct=float(mo.get("dy_pct", 0.0)),
                       duration_s=dur, delay_ms=dly, decel=dec, accel=acc, trigger=trig)
    elif preset == "fade_in":
        ch.fade_in(shp, duration_s=dur, delay_ms=dly, trigger=trig)
    elif preset == "scale_in":
        ch.scale_in(shp, start_ratio=float(mo.get("start_ratio", 0.85)),
                    duration_s=dur, delay_ms=dly, decel=dec,
                    with_fade=bool(mo.get("with_fade", True)), trigger=trig)
    elif preset == "pop_in":
        ch.pop_in(shp, duration_s=dur, delay_ms=dly,
                  bounce=float(mo.get("bounce", 0.35)), trigger=trig)
    elif preset == "wipe":
        ch.wipe(shp, direction=str(mo.get("direction", "from_left")),
                duration_s=dur, delay_ms=dly, decel=float(mo.get("decel", 0.70)), trigger=trig)
    elif preset == "spin":
        ch.spin(shp, degrees=float(mo.get("degrees", 360.0)),
                duration_s=dur, delay_ms=dly, accel=acc, decel=float(mo.get("decel", 0.0)),
                repeat_indefinite=bool(mo.get("repeat_indefinite", False)), trigger=trig)
    elif preset == "grow_shrink":
        ch.grow_shrink(shp, scale=float(mo.get("scale", 1.08)),
                       duration_s=dur, delay_ms=dly,
                       auto_reverse=bool(mo.get("auto_reverse", True)),
                       decel=float(mo.get("decel", 0.60)), trigger=trig)
    elif preset == "exit_fade":
        ch.exit_fade(shp, duration_s=dur, delay_ms=dly, trigger=trig)
    else:
        return False
    return True


def inject(
    bp_path: Path,
    in_pptx: Path,
    out_pptx: Path,
    *,
    auto: bool = False,
    force_auto: bool = False,
    engine_dir: str | None = None,
    save_blueprint: Path | None = None,
) -> dict[str, Any]:
    bp = dm.load_blueprint(bp_path)
    pages = _resolve_pages(bp)

    auto_assigned = 0
    if auto or force_auto:
        auto_assigned = assign_semantic_motion(pages, force=force_auto)

    if save_blueprint is not None:
        out_bp = copy.deepcopy(bp)
        out_bp["slides"] = pages
        out_bp.pop("archetypes", None)
        save_blueprint.parent.mkdir(parents=True, exist_ok=True)
        save_blueprint.write_text(json.dumps(out_bp, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"✓ 已导出展开后的动效蓝图 -> {save_blueprint}")

    eng = _load_engine(engine_dir)
    if eng is None:
        print("提示：未找到 pptx_motion_engine.py，无法向 PPTX 注入 OOXML 动效与页间过渡（已优雅跳过）。")
        print("  启用方法（任选其一）：")
        print("  1) 设置环境变量 PPT_ENGINE_DIR=<包含 pptx_motion_engine.py 的目录>")
        print("  2) 运行时附加 --engine-dir <目录>")
        print("  3) 将 pptx_motion_engine.py 放至本脚本同目录，或安装原版 ppt-template-cloner 技能。")
        return {
            "engine_found": False,
            "slides_processed": 0,
            "motions_injected": 0,
            "transitions_injected": 0,
            "auto_assigned": auto_assigned,
            "out_pptx": None,
        }

    prs = Presentation(str(in_pptx))
    n_bp = len(pages)
    n_prs = len(prs.slides)
    if n_bp != n_prs:
        print(f"  ⚠ 页数不一致：蓝图 {n_bp} 页 vs PPTX {n_prs} 页，按前 {min(n_bp, n_prs)} 页对应注入")

    total_motions = 0
    total_transitions = 0
    unmatched_motion_slots: list[str] = []
    warnings: list[str] = []

    for idx in range(min(n_bp, n_prs)):
        page = pages[idx]
        slide = prs.slides[idx]
        sid = str(page.get("slide_id") or f"P{idx + 1:02d}")
        slots = page.get("slots") or []
        shape_map = _match_shapes(slide, slots)

        # Morph anchor naming (PowerPoint Smooth Morph matches shapes sharing !!prefix)
        for sl in slots:
            anchor = sl.get("morph_anchor")
            if anchor:
                shp = shape_map.get(str(sl.get("slot_id") or ""))
                if shp is not None:
                    an = str(anchor)
                    shp.name = an if an.startswith("!!") else f"!!{an}"

        # Element choreography
        ch = eng.SlideChoreographer(slide)
        slide_cues = 0
        for sl in sorted(slots, key=lambda s: s.get("z_index", 0)):
            mo = sl.get("motion")
            if not mo or str(mo.get("preset") or "none") == "none":
                continue
            slot_id = str(sl.get("slot_id") or "")
            shp = shape_map.get(slot_id)
            if shp is None:
                unmatched_motion_slots.append(f"{sid}:{slot_id}")
                continue
            try:
                if _apply_motion_cue(ch, shp, mo):
                    slide_cues += 1
            except Exception as e:  # noqa: BLE001
                warnings.append(f"{sid}:{slot_id} 动效失败({type(e).__name__}: {e})")

        if slide_cues:
            try:
                ch.apply()
                total_motions += slide_cues
            except Exception as e:  # noqa: BLE001
                warnings.append(f"{sid} timing 写入失败({type(e).__name__}: {e})")

        # Slide transition
        tr = page.get("transition") or {}
        tr_type = str(tr.get("type") or "none")
        if tr_type != "none":
            try:
                adv = tr.get("advance_after_s")
                adv_f = float(adv) if adv is not None else None
                if tr_type == "morph":
                    eng.enable_morph(
                        slide,
                        duration_s=float(tr.get("duration_s", 0.85)),
                        option=str(tr.get("option", "byObject")),
                        advance_after_s=adv_f,
                    )
                else:
                    eng.set_transition(
                        slide,
                        kind=tr_type,
                        duration_s=float(tr.get("duration_s", 0.5)),
                        direction=str(tr.get("direction", "r")),
                        advance_after_s=adv_f,
                    )
                total_transitions += 1
            except Exception as e:  # noqa: BLE001
                warnings.append(f"{sid} 过渡失败({type(e).__name__}: {e})")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    print(f"✓ 动效注入完成 -> {out_pptx}")
    print(f"  处理页数: {min(n_bp, n_prs)} | 元素动效: {total_motions} | 页间过渡: {total_transitions}")
    if total_motions == 0 and total_transitions == 0 and not auto:
        print("  提示：蓝图中未声明任何 motion / transition；如需按语义自动配动效，请加 --auto。")
    if unmatched_motion_slots:
        sample = "，".join(unmatched_motion_slots[:8])
        more = f" 等 {len(unmatched_motion_slots)} 处" if len(unmatched_motion_slots) > 8 else ""
        print(f"  ⚠ 未在 PPTX 中匹配到对应图形的槽位：{sample}{more}")
    for w in warnings[:10]:
        print(f"  ⚠ {w}")

    return {
        "engine_found": True,
        "slides_processed": min(n_bp, n_prs),
        "motions_injected": total_motions,
        "transitions_injected": total_transitions,
        "auto_assigned": auto_assigned,
        "unmatched": unmatched_motion_slots,
        "warnings": warnings,
        "out_pptx": str(out_pptx),
    }


def main() -> int:
    ap = argparse.ArgumentParser(
        description="通用 PPTX 动效与页间过渡注入器（兼容蓝图 v1.0 / v2.0）"
    )
    ap.add_argument("blueprint", help="蓝图 JSON 路径（支持 v1.0 与 v2.0）")
    ap.add_argument("in_pptx", help="输入 .pptx 路径")
    ap.add_argument("out_pptx", nargs="?", default=None,
                    help="输出 .pptx 路径（省略时默认写出 <in>_motion.pptx，或加 --in-place 覆盖）")
    ap.add_argument("--in-place", action="store_true", help="直接覆盖输入 .pptx")
    ap.add_argument("--auto", action="store_true",
                    help="对蓝图中未声明 motion 的槽位按语义自动分配动效")
    ap.add_argument("--force-auto", action="store_true",
                    help="忽略蓝图已有 motion，全部按语义重新分配动效")
    ap.add_argument("--engine-dir", default=None,
                    help="显式指定 pptx_motion_engine.py 所在目录（覆盖自动探测）")
    ap.add_argument("--save-blueprint", default=None,
                    help="可选：将展开/自动配好动效后的蓝图另存为 JSON")
    args = ap.parse_args()

    bp_path = Path(args.blueprint)
    in_path = Path(args.in_pptx)
    if not bp_path.is_file():
        print(f"✗ 找不到蓝图文件: {bp_path}")
        return 2
    if not in_path.is_file():
        print(f"✗ 找不到输入 PPTX: {in_path}")
        return 2

    if args.out_pptx:
        out_path = Path(args.out_pptx)
    elif args.in_place:
        out_path = in_path
    else:
        out_path = in_path.with_name(f"{in_path.stem}_motion{in_path.suffix}")

    save_bp = Path(args.save_blueprint) if args.save_blueprint else None
    inject(
        bp_path,
        in_path,
        out_path,
        auto=args.auto,
        force_auto=args.force_auto,
        engine_dir=args.engine_dir,
        save_blueprint=save_bp,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
