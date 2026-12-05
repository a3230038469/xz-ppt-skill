#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_deck.py —— 蓝图 2.0 → 原生 pptx 编译器

与 1.0 的差别：
- 支持 tokens（role 决定字号，不必逐槽写字号）
- 支持 archetypes + overrides（同类页只写一份坐标，单页只写差异）
- 图片按 fit=contain/cover/stretch 处理，照片不再被拉变形；cover 支持 focal 焦点
- 文字按框自动微缩（≤ tokens.shrink_tolerance），并把每次微缩写进 fit_report.json

用法：
    python build_deck.py <blueprint.json> <输出.pptx> [--report fit_report.json]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deck_model as dm  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}

try:                                    # 动效是可选增强：轻量包（如开源包）里没有此模块
    import pptx_motion_engine  # noqa: F401
    HAS_MOTION = True
except Exception:                       # noqa: BLE001
    HAS_MOTION = False


def rgb(h: str) -> RGBColor:
    h = (h or "000000").lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def add_text(slide, slot, tokens, head_font, body_font):
    ts = slot.get("text_spec") or {}
    content = ts.get("content", "")
    if content == "":
        return None
    box = slot.get("box") or {}
    fit = dm.fit_text(slot, tokens)
    tb = slide.shapes.add_textbox(Inches(float(box.get("x_in", 0))), Inches(float(box.get("y_in", 0))),
                                 Inches(float(box.get("w_in", 1))), Inches(float(box.get("h_in", 1))))
    tf = tb.text_frame
    tf.word_wrap = int(ts.get("max_lines", 1) or 1) > 1
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    tf.vertical_anchor = ANCHOR.get(ts.get("valign", "top"), MSO_ANCHOR.TOP)

    name = ts.get("font_name") or (head_font if ts.get("font_role") == "heading" else body_font)
    for i, line in enumerate(str(content).split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = ALIGN.get(ts.get("align", "left"), PP_ALIGN.LEFT)
        run = para.add_run()
        run.text = line
        f = run.font
        f.size = Pt(fit["size_pt"])
        f.name = name
        f.color.rgb = rgb(ts.get("color_hex", "#333333"))
        if ts.get("bold"):
            f.bold = True
        if ts.get("italic"):
            f.italic = True
        try:
            from pptx.oxml.ns import qn
            rpr = run._r.get_or_add_rPr()
            ea = rpr.find(qn("a:ea"))
            if ea is None:
                ea = rpr.makeelement(qn("a:ea"), {})
                rpr.append(ea)
            ea.set("typeface", name)
        except Exception:  # noqa: BLE001
            pass
    return tb, fit


def add_picture(slide, slot, base_dir: Path, tokens, warnings):
    spec = slot.get("image_spec") or {}
    fpth = spec.get("file_path")
    if not fpth:
        return None
    p = Path(fpth)
    if not p.is_absolute():
        p = base_dir / p
    if not p.exists():
        warnings.append({"slot_id": slot.get("slot_id"), "type": "missing_file", "detail": str(p)})
        return None
    box = slot.get("box") or {}
    kind = slot.get("kind")
    fit = spec.get("fit")
    if not fit:
        # 装饰件/艺术字是"按设计意图拉伸"；照片类默认铺满（cover）——
        # 框是从参考稿描出来的，AR 不会正好等于图片，contain 会留白边，比裁掉一点更难看。
        fit = "stretch" if kind in ("art_title_png", "decor_asset") else "cover"
        tokens_fit = tokens.get("image_fit_default")
        if tokens_fit and kind not in ("art_title_png", "decor_asset"):
            fit = tokens_fit if tokens_fit in ("contain", "cover", "stretch") else fit
    focal = tuple(spec.get("focal") or (0.5, 0.5))
    iw, ih = dm.image_size(p)
    pl = dm.image_placement(box, iw, ih, fit=fit, focal=focal)
    pic = slide.shapes.add_picture(str(p), Inches(pl["x"]), Inches(pl["y"]),
                                   Inches(pl["w"]), Inches(pl["h"]))
    cl, cr, ct, cb = pl["crop"]
    if any((cl, cr, ct, cb)):
        pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom = cl, cr, ct, cb
    if fit == "stretch" and iw and ih and kind not in ("art_title_png", "decor_asset"):
        ar_i, ar_b = iw / ih, float(box.get("w_in", 1)) / float(box.get("h_in", 1))
        if abs(ar_i / ar_b - 1) > 0.05:
            warnings.append({"slot_id": slot.get("slot_id"), "type": "stretch",
                             "detail": f"图被拉伸 {abs(ar_i/ar_b-1)*100:.0f}%（fit=stretch）"})
    return pic


def build(bp_path: Path, out_path: Path, report_path: Path | None = None) -> dict:
    bp = dm.load_blueprint(bp_path)
    base_dir = bp_path.parent
    tokens = dm.tokens_of(bp)
    pages = dm.resolve_pages(bp)

    cv = bp.get("canvas") or {}
    W = float(cv.get("width_in", 13.333))
    H = float(cv.get("height_in", 7.5))
    fp = bp.get("font_policy") or {}
    head_font = fp.get("heading_font", "Georgia")
    body_font = fp.get("body_font", "Arial")

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    fits: list[dict] = []
    warnings: list[dict] = []
    manifest: dict[str, dict] = {}

    for page in pages:
        slide = prs.slides.add_slide(blank)
        shape_map: dict[str, object] = {}
        manifest[page["slide_id"]] = {}

        for slot in sorted(page["slots"], key=lambda s: s.get("z_index", 0)):
            kind = slot.get("kind")
            bx = slot.get("box") or {}
            x, y = Inches(float(bx.get("x_in", 0))), Inches(float(bx.get("y_in", 0)))
            w, h = Inches(float(bx.get("w_in", 1))), Inches(float(bx.get("h_in", 1)))
            shp = None

            if kind in ("image", "art_title_png", "decor_asset"):
                shp = add_picture(slide, slot, base_dir, tokens, warnings)

            elif kind == "rect":
                shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
                shp.fill.solid()
                shp.fill.fore_color.rgb = rgb(slot.get("fill_hex", "#FFFFFF"))
                shp.line.fill.background()
                try:
                    shp.shadow.inherit = False
                except Exception:  # noqa: BLE001
                    pass

            elif kind == "round_rect":
                shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
                try:
                    shp.adjustments[0] = float(slot.get("radius") or 0.5)
                except Exception:  # noqa: BLE001
                    pass
                if slot.get("fill_hex"):
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = rgb(slot["fill_hex"])
                else:
                    shp.fill.background()
                if slot.get("line_hex"):
                    shp.line.color.rgb = rgb(slot["line_hex"])
                    shp.line.width = Pt(float(slot.get("line_pt", 1.0)))
                else:
                    shp.line.fill.background()
                try:
                    shp.shadow.inherit = False
                except Exception:  # noqa: BLE001
                    pass

            elif kind == "text":
                r = add_text(slide, slot, tokens, head_font, body_font)
                if r:
                    shp, fit = r
                    fit["slide_id"] = page["slide_id"]
                    fits.append(fit)

            if shp is not None:
                shape_map[slot["slot_id"]] = shp
                try:
                    shp.name = slot["slot_id"]        # 用槽位名命名，linter/后期动效都能对上
                except Exception:  # noqa: BLE001
                    pass
                manifest[page["slide_id"]][slot["slot_id"]] = {
                    "kind": kind,
                    "fit": (slot.get("image_spec") or {}).get("fit") or
                           ("stretch" if kind in ("art_title_png", "decor_asset")
                            else tokens.get("image_fit_default", "contain")),
                    "role": (slot.get("text_spec") or {}).get("role"),
                    "content": (slot.get("text_spec") or {}).get("content", "")[:60],
                }

        # 动效
        choreo = [(sl, shape_map.get(sl["slot_id"])) for sl in page["slots"]
                  if sl.get("motion") and shape_map.get(sl["slot_id"]) is not None]
        if choreo and not HAS_MOTION:
            warnings.append({"type": "motion_module_missing", "detail": "无 pptx_motion_engine，动效跳过"})
            choreo = []
        if choreo:
            try:
                from pptx_motion_engine import SlideChoreographer
                ch = SlideChoreographer(slide)
                for sl, sp in choreo:
                    mo = sl["motion"]
                    preset = mo.get("preset", "none")
                    dur, dly = float(mo.get("duration_s", 0.5)), int(mo.get("delay_ms", 0))
                    dec = float(mo.get("decel", 0.85))
                    if preset == "silky_rise":
                        ch.silky_rise(sp, duration_s=dur, delay_ms=dly, decel=dec)
                    elif preset == "fade_in":
                        ch.fade_in(sp, duration_s=dur, delay_ms=dly)
                    elif preset == "scale_in":
                        ch.scale_in(sp, duration_s=dur, delay_ms=dly, decel=dec)
                ch.apply()
            except Exception as e:  # noqa: BLE001
                warnings.append({"slide_id": page["slide_id"], "type": "motion",
                                 "detail": f"{type(e).__name__}: {e}"})

        tr = page.get("transition") or {}
        if tr.get("type", "fade") != "none" and HAS_MOTION:
            try:
                from pptx_motion_engine import set_transition
                set_transition(slide, kind=tr.get("type", "fade"),
                               duration_s=float(tr.get("duration_s", 0.5)))
            except Exception as e:  # noqa: BLE001
                warnings.append({"slide_id": page["slide_id"], "type": "transition",
                                 "detail": type(e).__name__})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    Path(str(out_path.with_suffix("")) + "_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8")

    shrunk = [f for f in fits if f["shrunk_pct"] > 0.05]
    bad = [f for f in fits if not f["ok"]]
    report = {"deck": str(out_path), "slides": len(pages), "text_slots": len(fits),
              "shrunk": shrunk, "overflow": bad, "warnings": warnings,
              "fits": fits}
    if report_path:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"✓ {out_path}  共 {len(pages)} 页 / {len(fits)} 个文字槽")
    if shrunk:
        print(f"  自动微缩 {len(shrunk)} 处：" + "，".join(
            f'{s["slide_id"]}:{s["slot_id"]} {s["size_declared"]}→{s["size_pt"]}pt' for s in shrunk[:8]))
    if bad:
        print(f"  ⚠ 缩到下限仍溢出 {len(bad)} 处：" + "，".join(
            f'{s["slide_id"]}:{s["slot_id"]}(高 {s["overflow_h"]*100:.0f}%)' for s in bad[:8]))
    if warnings:
        kinds: dict[str, int] = {}
        for w_ in warnings:
            kinds[w_["type"]] = kinds.get(w_["type"], 0) + 1
        print("  ⚠ 编译告警：" + "，".join(f"{k}×{v}" for k, v in kinds.items()))
    return report


def main() -> int:
    ap = argparse.ArgumentParser(description="蓝图 2.0 → pptx")
    ap.add_argument("blueprint")
    ap.add_argument("output")
    ap.add_argument("--report", default="")
    a = ap.parse_args()
    bp, out = Path(a.blueprint), Path(a.output)
    rep = Path(a.report) if a.report else out.with_name(out.stem + "_fit_report.json")
    build(bp, out, rep)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
