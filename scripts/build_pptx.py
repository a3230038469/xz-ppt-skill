#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
蓝图 → 原生 pptx 编译器
=======================
读取 locked-slot blueprint.json，用 python-pptx 生成 100% 原生可编辑 pptx。

支持的 slot.kind：
    image         图片（file_path 必填）
    art_title_png 艺术字透明 PNG（同 image）
    text          真文本框（font_role / font_size_pt / color_hex / align）
    rect          纯色矩形（扩展类型，用于覆盖原图文字区，靠 fill_hex 指定颜色）

用法：
    python build_pptx.py <blueprint.json> <输出.pptx>
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

def _locate_engine() -> Path | None:
    """依次查找 pptx_motion_engine.py 所在目录：同目录 → 环境变量 → 上级目录/用户目录技能路径。"""
    here = Path(__file__).resolve().parent
    cands: list[Path] = [here]
    env = os.environ.get("PPT_ENGINE_DIR")
    if env:
        for raw in env.split(os.pathsep):
            raw = raw.strip()
            if not raw:
                continue
            p = Path(raw)
            cands.append(p.parent if p.is_file() else p)
    for anc in list(here.parents)[:4]:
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


_ENGINE_DIR = _locate_engine()
if _ENGINE_DIR and str(_ENGINE_DIR) not in sys.path:
    sys.path.insert(0, str(_ENGINE_DIR))

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
_MISSING_ENGINE_WARNED = [False]


def rgb(h: str) -> RGBColor:
    h = (h or "000000").lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def build(bp_path: Path, out_path: Path) -> None:
    bp = json.loads(bp_path.read_text(encoding="utf-8"))
    base_dir = bp_path.parent

    cv = bp.get("canvas") or {}
    W = float(cv.get("width_in", 13.333))
    H = float(cv.get("height_in", 7.5))

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    fp = bp.get("font_policy") or {}
    head_font = fp.get("heading_font", "Georgia")
    body_font = fp.get("body_font", "Arial")

    for s in bp.get("slides", []):
        slide = prs.slides.add_slide(blank)
        shape_map: dict[str, object] = {}
        for slot in sorted(s.get("slots", []), key=lambda x: x.get("z_index", 0)):
            kind = slot.get("kind")
            bx = slot.get("box") or {}
            x = Inches(float(bx.get("x_in", 0)))
            y = Inches(float(bx.get("y_in", 0)))
            w = Inches(float(bx.get("w_in", 1)))
            h = Inches(float(bx.get("h_in", 1)))
            shp = None

            if kind in ("image", "art_title_png", "decor_asset"):
                spec = slot.get("image_spec") or {}
                fpth = spec.get("file_path")
                if not fpth:
                    continue
                p = Path(fpth)
                if not p.is_absolute():
                    p = base_dir / p
                if not p.exists():
                    print(f"  ⚠ 缺图: {p}")
                    continue
                shp = slide.shapes.add_picture(str(p), x, y, w, h)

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
                adj = slot.get("radius") if slot.get("radius") is not None else 0.5
                try:
                    shp.adjustments[0] = float(adj)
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
                ts = slot.get("text_spec") or {}
                content = ts.get("content", "")
                if content == "":
                    continue
                box = slide.shapes.add_textbox(x, y, w, h)
                shp = box
                tf = box.text_frame
                # 单行文本关闭自动换行，避免被挤断；多行文本才允许换行
                tf.word_wrap = int(ts.get("max_lines", 1) or 1) > 1
                tf.margin_left = 0
                tf.margin_right = 0
                tf.margin_top = 0
                tf.margin_bottom = 0
                tf.vertical_anchor = ANCHOR.get(ts.get("valign", "top"), MSO_ANCHOR.TOP)

                lines = str(content).split("\n")
                for i, line in enumerate(lines):
                    para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    para.alignment = ALIGN.get(ts.get("align", "left"), PP_ALIGN.LEFT)
                    run = para.add_run()
                    run.text = line
                    f = run.font
                    f.size = Pt(float(ts.get("font_size_pt", 18)))
                    f.name = ts.get("font_name") or (
                        head_font if ts.get("font_role") == "heading" else body_font)
                    f.color.rgb = rgb(ts.get("color_hex", "#333333"))
                    if ts.get("bold"):
                        f.bold = True
                    if ts.get("italic"):
                        f.italic = True
                    try:
                        # 中英双节点，避免换机器回退成宋体/微软雅黑
                        from pptx.oxml.ns import qn
                        rpr = run._r.get_or_add_rPr()
                        for tag in ("a:latin", "a:ea", "a:cs"):
                            el = rpr.find(qn(tag))
                            if el is None:
                                el = rpr.makeelement(qn(tag), {})
                                rpr.append(el)
                            el.set("typeface", f.name)
                    except Exception:  # noqa: BLE001
                        pass

            if shp is not None:
                shape_map[slot["slot_id"]] = shp
                try:
                    shp.name = str(slot["slot_id"])
                except Exception:  # noqa: BLE001
                    pass

        # ---- 元素动效
        choreo = [(sl, shape_map.get(sl["slot_id"])) for sl in s.get("slots", [])
                  if sl.get("motion") and shape_map.get(sl["slot_id"]) is not None]
        if choreo:
            try:
                from pptx_motion_engine import SlideChoreographer
                ch = SlideChoreographer(slide)
                for sl, sp in choreo:
                    mo = sl["motion"]
                    preset = mo.get("preset", "none")
                    dur = float(mo.get("duration_s", 0.5))
                    dly = int(mo.get("delay_ms", 0))
                    dec = float(mo.get("decel", 0.85))
                    trig = str(mo.get("trigger", "with_previous"))
                    if preset == "silky_rise":
                        ch.silky_rise(sp, dy_pct=float(mo.get("dy_pct", 0.05)),
                                      duration_s=dur, delay_ms=dly, decel=dec, trigger=trig)
                    elif preset == "silky_glide":
                        ch.silky_glide(sp, dx_pct=float(mo.get("dx_pct", 0.05)),
                                       dy_pct=float(mo.get("dy_pct", 0.0)),
                                       duration_s=dur, delay_ms=dly, decel=dec, trigger=trig)
                    elif preset == "fade_in":
                        ch.fade_in(sp, duration_s=dur, delay_ms=dly, trigger=trig)
                    elif preset == "scale_in":
                        ch.scale_in(sp, start_ratio=float(mo.get("start_ratio", 0.85)),
                                    duration_s=dur, delay_ms=dly, decel=dec, trigger=trig)
                    elif preset == "wipe":
                        ch.wipe(sp, direction=str(mo.get("direction", "from_left")),
                                duration_s=dur, delay_ms=dly, decel=dec, trigger=trig)
                    elif preset == "pop_in":
                        ch.pop_in(sp, duration_s=dur, delay_ms=dly,
                                  bounce=float(mo.get("bounce", 0.35)), trigger=trig)
                ch.apply()
            except ImportError:
                if not _MISSING_ENGINE_WARNED[0]:
                    print("  提示：未找到 pptx_motion_engine.py，动效已跳过（设置 PPT_ENGINE_DIR 可启用）")
                    _MISSING_ENGINE_WARNED[0] = True
            except Exception as e:  # noqa: BLE001
                print(f"  ⚠ 动效失败 {s.get('slide_id')}: {type(e).__name__}: {e}")

        # ---- 页间过渡
        tr = s.get("transition") or {}
        tr_type = tr.get("type", "fade")
        if tr_type != "none":
            try:
                if tr_type == "morph":
                    from pptx_motion_engine import enable_morph
                    enable_morph(slide, duration_s=float(tr.get("duration_s", 0.85)),
                                 option=str(tr.get("option", "byObject")))
                else:
                    from pptx_motion_engine import set_transition
                    set_transition(slide, kind=tr_type,
                                   duration_s=float(tr.get("duration_s", 0.5)),
                                   direction=str(tr.get("direction", "r")))
            except ImportError:
                if not _MISSING_ENGINE_WARNED[0]:
                    print("  提示：未找到 pptx_motion_engine.py，动效/过渡已跳过（设置 PPT_ENGINE_DIR 可启用）")
                    _MISSING_ENGINE_WARNED[0] = True
            except Exception as e:  # noqa: BLE001
                print(f"  ⚠ 过渡失败 {s.get('slide_id')}: {type(e).__name__}: {e}")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"✓ 已生成 {out_path}  共 {len(bp.get('slides', []))} 页")


def main() -> int:
    if len(sys.argv) < 3:
        print("用法: python build_pptx.py <blueprint.json> <输出.pptx>")
        return 2
    build(Path(sys.argv[1]), Path(sys.argv[2]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
