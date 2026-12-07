#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_deck.py —— 蓝图 v2.1 → 原生可编辑 pptx 编译器

能力一览：
- tokens（type_scale / shrink_tolerance / font_policy.auto_shrink_pct / line_spacing / floor_pt）
- archetypes + overrides 递归深合并 + 相对锚定 anchor（基于目标着墨区动态计算坐标）
- 原生矢量原语：rect / round_rect（支持描边与无填充、修复 radius=0）/ oval / line / fill_opacity / rotation / shadow
- 图片适配：contain / cover / stretch + focal 焦点 + 合法 OOXML 透明度（a:alphaModFix）+ 250 DPI 智能降采样
- 文字渲染：同步 para.line_spacing、写全 a:latin + a:ea + a:cs + defRPr、支持 eaVert 与 stacked 竖排、统一 single_line
- 动效与过渡：自动探测 pptx_motion_engine，支持 6 种入场/强调预设与 Morph（enable_morph + morph_anchor）
- 契约输出：v2.1 兼容 *_manifest.json（含 slides 有序列表与全量元数据）与 *_fit_report.json（含 summary 与字形覆盖检测）

用法：
    python build_deck.py <blueprint.json> <输出.pptx> [--report fit_report.json]
"""

from __future__ import annotations

import argparse
import io
import json
import os
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))
import deck_model as dm  # noqa: E402


def _locate_engine() -> Path | None:
    """依次查找 pptx_motion_engine.py：同目录 → 环境变量 PPT_ENGINE_DIR → 技能默认目录。"""
    cands: list[Path] = [_HERE]
    env = os.environ.get("PPT_ENGINE_DIR")
    if env:
        cands.append(Path(env))
    try:
        cands.append(_HERE.parents[2] / ".workbuddy" / "skills" / "ppt-template-cloner" / "scripts")
    except IndexError:
        pass
    cands.append(Path.cwd() / ".workbuddy" / "skills" / "ppt-template-cloner" / "scripts")
    for c in cands:
        try:
            if (c / "pptx_motion_engine.py").exists():
                return c
        except Exception:  # noqa: BLE001
            continue
    return None


_ENGINE_DIR = _locate_engine()
if _ENGINE_DIR and str(_ENGINE_DIR) not in sys.path:
    sys.path.insert(0, str(_ENGINE_DIR))

try:
    import pptx_motion_engine  # noqa: F401
    HAS_MOTION = True
except Exception:  # noqa: BLE001
    HAS_MOTION = False

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}

DASH_STYLE_MAP = {
    "solid": MSO_LINE_DASH_STYLE.SOLID,
    "dash": MSO_LINE_DASH_STYLE.DASH,
    "dot": MSO_LINE_DASH_STYLE.SQUARE_DOT,
    "sys_dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
    "dash_dot": MSO_LINE_DASH_STYLE.DASH_DOT,
    "long_dash": MSO_LINE_DASH_STYLE.LONG_DASH,
    "sys_dash": MSO_LINE_DASH_STYLE.DASH,
}


def rgb(h: str) -> RGBColor:
    h = (h or "000000").lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# ---------------------------------------------------------------- OOXML 样式辅助

def _set_srgb_alpha(parent_el, opacity: float) -> None:
    """在 <a:solidFill>/<a:srgbClr> 下写入合法的 <a:alpha val="..."/>（0..100000）。"""
    if parent_el is None:
        return
    sf = parent_el.find(qn("a:solidFill"))
    if sf is None:
        return
    srgb = sf.find(qn("a:srgbClr"))
    if srgb is None:
        return
    for old in list(srgb):
        if old.tag == qn("a:alpha"):
            srgb.remove(old)
    val = str(int(round(max(0.0, min(1.0, float(opacity))) * 100000)))
    alpha = srgb.makeelement(qn("a:alpha"), {"val": val})
    srgb.append(alpha)


def _apply_shadow(shp, shadow_spec: Any) -> None:
    """默认关闭继承阴影；当显式传入 shadow 时注入合法 OOXML outerShdw。"""
    try:
        shp.shadow.inherit = False
    except Exception:  # noqa: BLE001
        pass
    if not shadow_spec:
        return
    cfg = shadow_spec if isinstance(shadow_spec, dict) else {}
    blur_pt = float(cfg.get("blur_pt", 6.0))
    dist_pt = float(cfg.get("dist_pt", 2.5))
    dir_deg = float(cfg.get("dir_deg", 45.0))
    color_hex = str(cfg.get("color_hex", "#000000")).lstrip("#")
    if len(color_hex) == 3:
        color_hex = "".join(c * 2 for c in color_hex)
    opacity = float(cfg.get("opacity", 0.22))

    spPr = shp._element.find(qn("p:spPr"))
    if spPr is None:
        return
    for old in list(spPr):
        if old.tag == qn("a:effectLst"):
            spPr.remove(old)

    eff = spPr.makeelement(qn("a:effectLst"), {})
    shdw = eff.makeelement(
        qn("a:outerShdw"),
        {
            "blurRad": str(int(round(max(0.0, blur_pt) * 12700))),
            "dist": str(int(round(max(0.0, dist_pt) * 12700))),
            "dir": str(int(round((dir_deg % 360.0) * 60000))),
            "algn": "tl",
            "rotWithShape": "0",
        },
    )
    clr = shdw.makeelement(qn("a:srgbClr"), {"val": color_hex.upper()})
    clr.append(clr.makeelement(qn("a:alpha"), {"val": str(int(round(max(0.0, min(1.0, opacity)) * 100000)))}))
    shdw.append(clr)
    eff.append(shdw)

    # 按 CT_ShapeProperties 顺序插入到 scene3d / sp3d / extLst 之前
    insert_before = {qn("a:scene3d"), qn("a:sp3d"), qn("a:extLst")}
    pos = len(spPr)
    for idx, child in enumerate(spPr):
        if child.tag in insert_before:
            pos = idx
            break
    spPr.insert(pos, eff)


def _apply_rotation(shp, slot: dict[str, Any]) -> None:
    rot = slot.get("rotation")
    if rot is not None:
        try:
            shp.rotation = float(rot)
        except Exception:  # noqa: BLE001
            pass


def _apply_line_style(shp, slot: dict[str, Any], default_hex: str | None = None) -> None:
    line_hex = slot.get("line_hex") or default_hex
    if line_hex:
        shp.line.color.rgb = rgb(str(line_hex))
        shp.line.width = Pt(float(slot.get("line_pt", 1.0)))
        dash = slot.get("line_dash")
        if dash:
            ds = DASH_STYLE_MAP.get(str(dash).lower())
            if ds is not None:
                try:
                    shp.line.dash_style = ds
                except Exception:  # noqa: BLE001
                    pass
        line_op = slot.get("line_opacity")
        if line_op is not None and 0.0 <= float(line_op) < 1.0:
            spPr = shp._element.find(qn("p:spPr"))
            ln = spPr.find(qn("a:ln")) if spPr is not None else None
            _set_srgb_alpha(ln, float(line_op))
    else:
        shp.line.fill.background()


def _apply_shape_style(shp, slot: dict[str, Any], default_fill_if_omitted: str | None = None) -> None:
    has_fill_key = "fill_hex" in slot
    fill_val = slot.get("fill_hex")
    if fill_val:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(str(fill_val))
        fop = slot.get("fill_opacity")
        if fop is not None and 0.0 <= float(fop) < 1.0:
            spPr = shp._element.find(qn("p:spPr"))
            _set_srgb_alpha(spPr, float(fop))
    elif has_fill_key and fill_val is None:
        shp.fill.background()
    elif default_fill_if_omitted and not slot.get("line_hex"):
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(default_fill_if_omitted)
    else:
        shp.fill.background()

    _apply_line_style(shp, slot)
    _apply_rotation(shp, slot)
    _apply_shadow(shp, slot.get("shadow"))


def _set_font_all_scripts(font_obj, name: str, size_pt: float, color_hex: str, bold: bool, italic: bool) -> None:
    """在 rPr 或 defRPr 上完整设置字体（a:latin + a:ea + a:cs），并保持严格的 OOXML 节点顺序。"""
    font_obj.name = name
    font_obj.size = Pt(size_pt)
    font_obj.color.rgb = rgb(color_hex)
    if bold:
        font_obj.bold = True
    if italic:
        font_obj.italic = True

    el = font_obj._element
    # python-pptx 设置 font_obj.name 后已确保存在 a:latin，紧跟其后按顺序写入 a:ea 与 a:cs
    latin = el.find(qn("a:latin"))
    if latin is None:
        latin = el.makeelement(qn("a:latin"), {"typeface": name})
        el.append(latin)
    else:
        latin.set("typeface", name)

    for tag, anchor_tag in (("a:ea", "a:latin"), ("a:cs", "a:ea")):
        node = el.find(qn(tag))
        if node is None:
            node = el.makeelement(qn(tag), {"typeface": name})
            anc = el.find(qn(anchor_tag))
            if anc is not None:
                el.insert(list(el).index(anc) + 1, node)
            else:
                el.append(node)
        else:
            node.set("typeface", name)


# ---------------------------------------------------------------- 文本 / 图片 / 矢量槽位构建

def add_text(slide, slot: dict[str, Any], tokens: dict[str, Any], head_font: str, body_font: str):
    ts = slot.get("text_spec") or {}
    content = ts.get("content", "")
    if content == "":
        return None
    box = slot.get("box") or {}
    name = ts.get("font_name") or (head_font if ts.get("font_role") == "heading" else body_font)
    fit = dm.fit_text(slot, tokens, font_name=name)

    tb = slide.shapes.add_textbox(
        Inches(float(box.get("x_in", 0.0))),
        Inches(float(box.get("y_in", 0.0))),
        Inches(float(box.get("w_in", 1.0))),
        Inches(float(box.get("h_in", 1.0))),
    )
    tf = tb.text_frame
    tf.word_wrap = not fit["single_line"]
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    tf.vertical_anchor = ANCHOR.get(ts.get("valign", "top"), MSO_ANCHOR.TOP)

    vmode = fit["vertical"]
    if vmode:
        try:
            bodyPr = tf._txBody.find(qn("a:bodyPr"))
            if bodyPr is not None:
                bodyPr.set("vert", "wordArtVert" if vmode == "stacked" else "eaVert")
                # 保留前面 tf.vertical_anchor 写入的 anchor，不再粗暴覆盖为 "t"
        except Exception:  # noqa: BLE001
            pass

    color_hex = str(ts.get("color_hex", "#333333"))
    is_bold = bool(ts.get("bold"))
    is_italic = bool(ts.get("italic"))
    align_val = ALIGN.get(ts.get("align", "left"), PP_ALIGN.LEFT)
    line_sp = float(fit["line_spacing"])

    for i, line in enumerate(str(content).split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align_val
        # 同步 para.line_spacing 与 deck_model 口径（横排控制行距，竖排控制多列列距）
        para.line_spacing = line_sp
        _set_font_all_scripts(para.font, name, fit["size_pt"], color_hex, is_bold, is_italic)

        run = para.add_run()
        run.text = line
        _set_font_all_scripts(run.font, name, fit["size_pt"], color_hex, is_bold, is_italic)

    _apply_rotation(tb, slot)
    if slot.get("shadow"):
        _apply_shadow(tb, slot.get("shadow"))

    # 用 fontTools 检查实际文案字形覆盖
    missing_chars, font_found = dm.check_text_glyphs(name, str(content))
    fit["missing_glyphs"] = missing_chars
    fit["font_found"] = font_found
    return tb, fit


def _prepare_image_stream(
    p: Path,
    pl: dict[str, Any],
    iw: int,
    ih: int,
    target_dpi: float,
    ds_cache: dict[tuple[str, int, int], bytes],
) -> tuple[Any, bool]:
    """若源图显著大于目标槽位在 target_dpi 下的像素需求（>1.6x 且文件 >200KB），内存中无损通道降采样。"""
    try:
        orig_bytes = p.stat().st_size
    except OSError:
        return str(p), False

    if orig_bytes <= 200 * 1024 or iw <= 0 or ih <= 0:
        return str(p), False

    cl, cr, ct, cb = pl["crop"]
    vis_w = max(0.05, 1.0 - cl - cr)
    vis_h = max(0.05, 1.0 - ct - cb)
    need_w = max(1, int(round(max(pl["w"], 0.1) * target_dpi / vis_w)))
    need_h = max(1, int(round(max(pl["h"], 0.1) * target_dpi / vis_h)))

    if iw <= need_w * 1.6 and ih <= need_h * 1.6:
        return str(p), False

    scale = max(need_w / iw, need_h / ih)
    if scale >= 0.92:
        return str(p), False

    nw = max(1, int(round(iw * scale)))
    nh = max(1, int(round(ih * scale)))
    cache_key = (str(p.resolve()), nw, nh)
    if cache_key in ds_cache:
        return io.BytesIO(ds_cache[cache_key]), True

    try:
        from PIL import Image

        with Image.open(p) as im:
            has_alpha = (
                im.mode in ("RGBA", "LA", "PA")
                or (im.mode == "P" and "transparency" in im.info)
            )
            work = im.convert("RGBA") if has_alpha else im.convert("RGB")
            resized = work.resize((nw, nh), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            if has_alpha or p.suffix.lower() == ".png":
                resized.save(buf, format="PNG", optimize=True)
            else:
                resized.save(buf, format="JPEG", quality=90, optimize=True)
            data = buf.getvalue()
            if len(data) < orig_bytes:
                ds_cache[cache_key] = data
                return io.BytesIO(data), True
    except Exception:  # noqa: BLE001
        pass
    return str(p), False


def add_picture(
    slide,
    slot: dict[str, Any],
    base_dir: Path,
    tokens: dict[str, Any],
    warnings: list[dict[str, Any]],
    ds_cache: dict[tuple[str, int, int], bytes],
):
    spec = slot.get("image_spec") or {}
    fpth = spec.get("file_path")
    if not fpth:
        return None, None
    p = Path(fpth)
    if not p.is_absolute():
        p = base_dir / p
    if not p.exists():
        warnings.append({"slot_id": slot.get("slot_id"), "type": "missing_file", "detail": str(p)})
        return None, None

    box = slot.get("box") or {}
    kind = slot.get("kind")
    fit = spec.get("fit")
    if not fit:
        fit = "stretch" if kind in ("art_title_png", "decor_asset") else "cover"
        tokens_fit = tokens.get("image_fit_default")
        if tokens_fit and kind not in ("art_title_png", "decor_asset"):
            fit = tokens_fit if tokens_fit in ("contain", "cover", "stretch") else fit

    focal = tuple(spec.get("focal") or (0.5, 0.5))
    iw, ih = dm.image_size(p)
    pl = dm.image_placement(box, iw, ih, fit=fit, focal=focal)

    target_dpi = float(spec.get("downsample_dpi") or tokens.get("downsample_dpi") or 250.0)
    img_src, downsampled = _prepare_image_stream(p, pl, iw, ih, target_dpi, ds_cache)

    pic = slide.shapes.add_picture(
        img_src,
        Inches(pl["x"]),
        Inches(pl["y"]),
        Inches(pl["w"]),
        Inches(pl["h"]),
    )
    cl, cr, ct, cb = pl["crop"]
    if any((cl, cr, ct, cb)):
        pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom = cl, cr, ct, cb

    # 修复 OOXML 图片透明度：使用合法的 <a:alphaModFix amt="..."/>（而非非法的 <a:alpha>）
    op = spec.get("opacity")
    if op is not None and 0.0 <= float(op) < 1.0:
        try:
            blip = pic._element.blipFill.find(qn("a:blip"))
            if blip is not None:
                for old in list(blip):
                    if old.tag in (qn("a:alphaModFix"), qn("a:alpha")):
                        blip.remove(old)
                amt = str(int(round(max(0.0, min(1.0, float(op))) * 100000)))
                amf = blip.makeelement(qn("a:alphaModFix"), {"amt": amt})
                ext = blip.find(qn("a:extLst"))
                if ext is not None:
                    blip.insert(list(blip).index(ext), amf)
                else:
                    blip.append(amf)
        except Exception:  # noqa: BLE001
            pass

    _apply_rotation(pic, slot)
    if slot.get("shadow"):
        _apply_shadow(pic, slot.get("shadow"))

    stretch_pct = 0.0
    if fit == "stretch" and iw and ih:
        ar_i = iw / ih
        ar_b = float(box.get("w_in", 1.0)) / max(float(box.get("h_in", 1.0)), 1e-6)
        stretch_pct = round(abs(ar_i / ar_b - 1.0) * 100.0, 1)
        if kind not in ("art_title_png", "decor_asset") and stretch_pct > 5.0:
            warnings.append({
                "slot_id": slot.get("slot_id"),
                "type": "stretch",
                "detail": f"图被拉伸 {stretch_pct:.0f}%（fit=stretch）",
            })

    meta = {
        "fit": fit,
        "source_px": [iw, ih] if iw and ih else None,
        "stretch_pct": stretch_pct,
        "downsampled": downsampled,
        "ink_box": {
            "x_in": round(pl["x"], 3),
            "y_in": round(pl["y"], 3),
            "w_in": round(pl["w"], 3),
            "h_in": round(pl["h"], 3),
        },
    }
    return pic, meta


def add_line(slide, slot: dict[str, Any]):
    """创建原生矢量直线分隔符（MSO_CONNECTOR.STRAIGHT）。"""
    bx = slot.get("box") or {}
    x = float(bx.get("x_in", 0.0))
    y = float(bx.get("y_in", 0.0))
    w = float(bx.get("w_in", 1.0))
    h = float(bx.get("h_in", 0.0))

    orient = str(slot.get("orientation") or "").lower()
    if "x1_in" in slot and "y1_in" in slot and "x2_in" in slot and "y2_in" in slot:
        x1, y1 = float(slot["x1_in"]), float(slot["y1_in"])
        x2, y2 = float(slot["x2_in"]), float(slot["y2_in"])
    elif orient == "diag_down":
        x1, y1, x2, y2 = x, y, x + w, y + h
    elif orient == "diag_up":
        x1, y1, x2, y2 = x, y + h, x + w, y
    elif orient == "vertical" or (orient != "horizontal" and h > w):
        cx = x + w / 2.0
        x1, y1, x2, y2 = cx, y, cx, y + h
    else:
        cy = y + h / 2.0
        x1, y1, x2, y2 = x, cy, x + w, cy

    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1), Inches(y1), Inches(x2), Inches(y2),
    )
    default_hex = slot.get("line_hex") or slot.get("fill_hex") or "#333333"
    _apply_line_style(conn, slot, default_hex=str(default_hex))
    _apply_rotation(conn, slot)
    _apply_shadow(conn, slot.get("shadow"))
    return conn


def add_polygon(slide, slot: dict[str, Any]):
    """创建原生自由多边形矢量形状（MSO_SHAPE / FreeformBuilder），支持实色/透明填充、描边与 Morph。"""
    pts = slot.get("points_in") or []
    if len(pts) < 3:
        return None
    fb = slide.shapes.build_freeform(Inches(float(pts[0][0])), Inches(float(pts[0][1])))
    fb.add_line_segments([(Inches(float(p[0])), Inches(float(p[1]))) for p in pts[1:]], close=True)
    shp = fb.convert_to_shape()
    _apply_shape_style(shp, slot, default_fill_if_omitted="#FFFFFF")
    return shp


def _build_custgeom_xml(preset: str) -> str:
    """返回归一化 0..100000 坐标系的 OOXML <a:custGeom> 节点 XML 字符串。"""
    p = (preset or "quatrefoil").lower()
    if p == "octagon":
        cmds = (
            '<a:moveTo><a:pt x="22000" y="0"/></a:moveTo>'
            '<a:lnTo><a:pt x="78000" y="0"/></a:lnTo>'
            '<a:lnTo><a:pt x="100000" y="22000"/></a:lnTo>'
            '<a:lnTo><a:pt x="100000" y="78000"/></a:lnTo>'
            '<a:lnTo><a:pt x="78000" y="100000"/></a:lnTo>'
            '<a:lnTo><a:pt x="22000" y="100000"/></a:lnTo>'
            '<a:lnTo><a:pt x="0" y="78000"/></a:lnTo>'
            '<a:lnTo><a:pt x="0" y="22000"/></a:lnTo>'
            '<a:close/>'
        )
    elif p == "diamond":
        cmds = (
            '<a:moveTo><a:pt x="50000" y="0"/></a:moveTo>'
            '<a:lnTo><a:pt x="100000" y="50000"/></a:lnTo>'
            '<a:lnTo><a:pt x="50000" y="100000"/></a:lnTo>'
            '<a:lnTo><a:pt x="0" y="50000"/></a:lnTo>'
            '<a:close/>'
        )
    elif p == "arch":
        cmds = (
            '<a:moveTo><a:pt x="0" y="45000"/></a:moveTo>'
            '<a:cubicBezTo><a:pt x="0" y="16000"/><a:pt x="22000" y="0"/><a:pt x="50000" y="0"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="78000" y="0"/><a:pt x="100000" y="16000"/><a:pt x="100000" y="45000"/></a:cubicBezTo>'
            '<a:lnTo><a:pt x="100000" y="100000"/></a:lnTo>'
            '<a:lnTo><a:pt x="0" y="100000"/></a:lnTo>'
            '<a:close/>'
        )
    elif p == "pill":
        cmds = (
            '<a:moveTo><a:pt x="25000" y="0"/></a:moveTo>'
            '<a:lnTo><a:pt x="75000" y="0"/></a:lnTo>'
            '<a:cubicBezTo><a:pt x="92000" y="0"/><a:pt x="100000" y="20000"/><a:pt x="100000" y="50000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="100000" y="80000"/><a:pt x="92000" y="100000"/><a:pt x="75000" y="100000"/></a:cubicBezTo>'
            '<a:lnTo><a:pt x="25000" y="100000"/></a:lnTo>'
            '<a:cubicBezTo><a:pt x="8000" y="100000"/><a:pt x="0" y="80000"/><a:pt x="0" y="50000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="0" y="20000"/><a:pt x="8000" y="0"/><a:pt x="25000" y="0"/></a:cubicBezTo>'
            '<a:close/>'
        )
    elif p == "cloud_top":
        cmds = (
            '<a:moveTo><a:pt x="0" y="100000"/></a:moveTo>'
            '<a:lnTo><a:pt x="0" y="34000"/></a:lnTo>'
            '<a:cubicBezTo><a:pt x="8000" y="8000"/><a:pt x="26000" y="8000"/><a:pt x="34000" y="30000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="42000" y="2000"/><a:pt x="58000" y="2000"/><a:pt x="66000" y="30000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="74000" y="8000"/><a:pt x="92000" y="8000"/><a:pt x="100000" y="34000"/></a:cubicBezTo>'
            '<a:lnTo><a:pt x="100000" y="100000"/></a:lnTo>'
            '<a:close/>'
        )
    else:  # quatrefoil (四瓣海棠花窗)
        cmds = (
            '<a:moveTo><a:pt x="22000" y="22000"/></a:moveTo>'
            '<a:cubicBezTo><a:pt x="28000" y="0"/><a:pt x="72000" y="0"/><a:pt x="78000" y="22000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="100000" y="28000"/><a:pt x="100000" y="72000"/><a:pt x="78000" y="78000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="72000" y="100000"/><a:pt x="28000" y="100000"/><a:pt x="22000" y="78000"/></a:cubicBezTo>'
            '<a:cubicBezTo><a:pt x="0" y="72000"/><a:pt x="0" y="28000"/><a:pt x="22000" y="22000"/></a:cubicBezTo>'
            '<a:close/>'
        )
    return (
        '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        '<a:rect l="0" t="0" r="100000" b="100000"/>'
        f'<a:pathLst><a:path w="100000" h="100000">{cmds}</a:path></a:pathLst>'
        '</a:custGeom>'
    )


def add_custom_shape(
    slide,
    slot: dict[str, Any],
    base_dir: Path,
    tokens: dict[str, Any],
    warnings: list[dict[str, Any]],
    ds_cache: dict[tuple[str, int, int], bytes],
):
    """创建原生矢量异形母题（支持纯色填充 OR 图片 blipFill + 原生 Morph 变形）。"""
    from lxml import etree as LET

    box = slot.get("box") or {}
    x_in, y_in = float(box.get("x_in", 0.0)), float(box.get("y_in", 0.0))
    w_in, h_in = float(box.get("w_in", 1.0)), float(box.get("h_in", 1.0))

    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in)
    )
    spPr = shp._element.find(qn("p:spPr"))
    if spPr is not None:
        prst = spPr.find(qn("a:prstGeom"))
        cust = LET.fromstring(_build_custgeom_xml(str(slot.get("shape_preset", "quatrefoil"))))
        if prst is not None:
            spPr.replace(prst, cust)
        else:
            xfrm = spPr.find(qn("a:xfrm"))
            pos = list(spPr).index(xfrm) + 1 if xfrm is not None else 0
            spPr.insert(pos, cust)

    spec = slot.get("image_spec") or {}
    fpth = spec.get("file_path")
    pic_meta: dict[str, Any] | None = None

    if fpth and spPr is not None:
        p = Path(fpth)
        if not p.is_absolute():
            p = base_dir / p
        if not p.exists():
            warnings.append({"slot_id": slot.get("slot_id"), "type": "missing_file", "detail": str(p)})
            _apply_shape_style(shp, slot, default_fill_if_omitted=None)
        else:
            iw, ih = dm.image_size(p)
            focal = tuple(spec.get("focal") or (0.5, 0.5))
            fit_mode = spec.get("fit") or "cover"
            pl = dm.image_placement(box, iw, ih, fit=fit_mode, focal=focal)
            target_dpi = float(spec.get("downsample_dpi") or tokens.get("downsample_dpi") or 250.0)
            img_src, downsampled = _prepare_image_stream(p, pl, iw, ih, target_dpi, ds_cache)
            _, rId = slide.part.get_or_add_image_part(img_src)

            for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
                old = spPr.find(qn(tag))
                if old is not None:
                    spPr.remove(old)

            bf = spPr.makeelement(qn("a:blipFill"), {"rotWithShape": "1"})
            blip = bf.makeelement(qn("a:blip"), {qn("r:embed"): rId})
            op = spec.get("opacity")
            if op is not None and 0.0 <= float(op) < 1.0:
                amt = str(int(round(max(0.0, min(1.0, float(op))) * 100000)))
                blip.append(blip.makeelement(qn("a:alphaModFix"), {"amt": amt}))
            bf.append(blip)

            cl, cr, ct, cb = pl["crop"]
            if any((cl, cr, ct, cb)):
                sr_attrs = {
                    "l": str(int(round(cl * 100000))),
                    "r": str(int(round(cr * 100000))),
                    "t": str(int(round(ct * 100000))),
                    "b": str(int(round(cb * 100000))),
                }
                bf.append(bf.makeelement(qn("a:srcRect"), sr_attrs))

            stretch = bf.makeelement(qn("a:stretch"), {})
            stretch.append(stretch.makeelement(qn("a:fillRect"), {}))
            bf.append(stretch)

            insert_before = {qn("a:ln"), qn("a:effectLst"), qn("a:effectDag"), qn("a:scene3d"), qn("a:sp3d"), qn("a:extLst")}
            pos = len(spPr)
            for idx_c, child in enumerate(spPr):
                if child.tag in insert_before:
                    pos = idx_c
                    break
            spPr.insert(pos, bf)

            _apply_line_style(shp, slot)
            _apply_rotation(shp, slot)
            _apply_shadow(shp, slot.get("shadow"))

            pic_meta = {
                "fit": fit_mode,
                "source_px": [iw, ih] if iw and ih else None,
                "stretch_pct": 0.0,
                "downsampled": downsampled,
                "ink_box": {
                    "x_in": round(x_in, 3), "y_in": round(y_in, 3),
                    "w_in": round(w_in, 3), "h_in": round(h_in, 3),
                },
            }
    else:
        _apply_shape_style(shp, slot, default_fill_if_omitted=None)

    return shp, pic_meta


# ---------------------------------------------------------------- 主编译流程

def build(bp_path: Path, out_path: Path, report_path: Path | None = None) -> dict[str, Any]:
    bp = dm.load_blueprint(bp_path)
    base_dir = bp_path.parent
    tokens = dm.tokens_of(bp)
    pages = dm.resolve_slides(bp, base_dir=base_dir)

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

    fits: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    ds_cache: dict[tuple[str, int, int], bytes] = {}
    manifest: dict[str, Any] = {"version": "2.1", "slides": []}

    for idx, page in enumerate(pages, start=1):
        slide = prs.slides.add_slide(blank)
        shape_map: dict[str, Any] = {}
        slide_slots_manifest: dict[str, dict[str, Any]] = {}

        for slot in sorted(page["slots"], key=lambda s: s.get("z_index", 0)):
            kind = slot.get("kind")
            bx = slot.get("box") or {}
            x_in, y_in = float(bx.get("x_in", 0.0)), float(bx.get("y_in", 0.0))
            w_in, h_in = float(bx.get("w_in", 1.0)), float(bx.get("h_in", 1.0))
            x, y, w, h = Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in)

            shp = None
            pic_meta: dict[str, Any] | None = None
            text_fit: dict[str, Any] | None = None

            if kind in ("image", "art_title_png", "decor_asset"):
                shp, pic_meta = add_picture(slide, slot, base_dir, tokens, warnings, ds_cache)

            elif kind == "rect":
                shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
                _apply_shape_style(shp, slot, default_fill_if_omitted="#FFFFFF")

            elif kind == "round_rect":
                shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
                raw_rad = slot.get("radius")
                rad = 0.5 if raw_rad is None else float(raw_rad)
                try:
                    shp.adjustments[0] = max(0.0, min(1.0, rad))
                except Exception:  # noqa: BLE001
                    pass
                _apply_shape_style(shp, slot, default_fill_if_omitted=None)

            elif kind == "oval":
                shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, w, h)
                _apply_shape_style(shp, slot, default_fill_if_omitted=None)

            elif kind == "line":
                shp = add_line(slide, slot)

            elif kind == "polygon":
                shp = add_polygon(slide, slot)

            elif kind == "custom_shape":
                shp, pic_meta = add_custom_shape(slide, slot, base_dir, tokens, warnings, ds_cache)

            elif kind == "text":
                r = add_text(slide, slot, tokens, head_font, body_font)
                if r:
                    shp, text_fit = r
                    fit_rec = {k: v for k, v in text_fit.items() if k != "line_texts"}
                    fit_rec["slide_id"] = page["slide_id"]
                    fits.append(fit_rec)

            if shp is not None:
                sid_slot = slot["slot_id"]
                shape_map[sid_slot] = shp
                ma = slot.get("morph_anchor")
                if ma:
                    shp_name = ma if str(ma).startswith("!!") else f"!!{ma}"
                else:
                    shp_name = sid_slot
                try:
                    shp.name = shp_name
                except Exception:  # noqa: BLE001
                    pass

                ts = slot.get("text_spec") or {}
                ims = slot.get("image_spec") or {}
                ink_box = (
                    text_fit["ink_box"] if text_fit
                    else (pic_meta["ink_box"] if pic_meta else {
                        "x_in": round(x_in, 3), "y_in": round(y_in, 3),
                        "w_in": round(w_in, 3), "h_in": round(h_in, 3),
                    })
                )
                entry = {
                    "kind": kind,
                    "shape_name": shp_name,
                    "z_index": slot.get("z_index", 0),
                    "box": {
                        "x_in": round(x_in, 3), "y_in": round(y_in, 3),
                        "w_in": round(w_in, 3), "h_in": round(h_in, 3),
                    },
                    "ink_box": ink_box,
                    "fit": (
                        pic_meta["fit"] if pic_meta else (
                            ims.get("fit") or (
                                "stretch" if kind in ("art_title_png", "decor_asset")
                                else tokens.get("image_fit_default", "cover")
                            )
                        )
                    ),
                    "role": ts.get("role"),
                    "content": str(ts.get("content", ""))[:60],
                    "font_name": text_fit["font_name"] if text_fit else None,
                    "size_pt": text_fit["size_pt"] if text_fit else None,
                    "vertical": text_fit["vertical"] if text_fit else dm.vertical_mode(ts),
                    "single_line": text_fit["single_line"] if text_fit else None,
                    "allow_bleed": bool(slot.get("allow_bleed")),
                    "morph_stage": bool(slot.get("morph_stage")),
                    "host": slot.get("host"),
                    "allow_overlap": bool(slot.get("allow_overlap")),
                    "file": ims.get("file_path"),
                    "source_px": pic_meta["source_px"] if pic_meta else None,
                    "stretch_pct": pic_meta["stretch_pct"] if pic_meta else 0.0,
                    "line_hex": slot.get("line_hex"),
                    "fill_hex": slot.get("fill_hex"),
                }
                slide_slots_manifest[sid_slot] = entry
                if shp_name != sid_slot:
                    slide_slots_manifest[shp_name] = entry

        manifest["slides"].append({
            "index": idx,
            "slide_id": page["slide_id"],
            "role": page.get("role"),
            "archetype": page.get("archetype"),
            "design_intent": page.get("design_intent") or {},
            "slots": slide_slots_manifest,
        })
        # 向后兼容按 slide_id 直接索引的旧版 lint_deck
        manifest[page["slide_id"]] = slide_slots_manifest

        # ---- 元素动效编排
        choreo = [
            (sl, shape_map.get(sl["slot_id"]))
            for sl in page["slots"]
            if sl.get("motion") and (sl["motion"].get("preset", "none") != "none")
            and shape_map.get(sl["slot_id"]) is not None
        ]
        if choreo and not HAS_MOTION:
            warnings.append({"slide_id": page["slide_id"], "type": "motion_module_missing",
                             "detail": "无 pptx_motion_engine，动效跳过"})
            choreo = []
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
                    if preset == "silky_rise":
                        ch.silky_rise(sp, dy_pct=float(mo.get("dy_pct", 0.05)),
                                      duration_s=dur, delay_ms=dly, decel=dec)
                    elif preset == "silky_glide":
                        ch.silky_glide(sp, dx_pct=float(mo.get("dx_pct", 0.05)),
                                       dy_pct=float(mo.get("dy_pct", 0.0)),
                                       duration_s=dur, delay_ms=dly, decel=dec)
                    elif preset == "fade_in":
                        ch.fade_in(sp, duration_s=dur, delay_ms=dly)
                    elif preset == "scale_in":
                        ch.scale_in(sp, start_ratio=float(mo.get("start_ratio", 0.85)),
                                    duration_s=dur, delay_ms=dly, decel=dec)
                    elif preset == "wipe":
                        ch.wipe(sp, direction=str(mo.get("direction", "from_left")),
                                duration_s=dur, delay_ms=dly, decel=dec)
                    elif preset == "pop_in":
                        ch.pop_in(sp, duration_s=dur, delay_ms=dly,
                                  bounce=float(mo.get("bounce", 0.35)))
                ch.apply()
            except Exception as e:  # noqa: BLE001
                warnings.append({"slide_id": page["slide_id"], "type": "motion",
                                 "detail": f"{type(e).__name__}: {e}"})

        # ---- 页间过渡（含 Morph）
        tr = page.get("transition") or {}
        tr_type = str(tr.get("type", "fade")).lower()
        if tr_type != "none" and HAS_MOTION:
            try:
                from pptx_motion_engine import enable_morph, set_transition

                dur = float(tr.get("duration_s", 0.5))
                if tr_type == "morph":
                    enable_morph(slide, duration_s=dur,
                                 option=str(tr.get("morph_option", "byObject")))
                else:
                    set_transition(slide, kind=tr_type, duration_s=dur,
                                   direction=str(tr.get("direction", "r")))
            except Exception as e:  # noqa: BLE001
                warnings.append({"slide_id": page["slide_id"], "type": "transition",
                                 "detail": f"{type(e).__name__}: {e}"})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    Path(str(out_path.with_suffix("")) + "_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8"
    )

    tol_pct = float(tokens.get("shrink_tolerance", 0.08)) * 100.0
    shrunk = [f for f in fits if f["shrunk_pct"] > 0.05]
    severe_shrunk = [f for f in fits if f["shrunk_pct"] > tol_pct + 0.5]
    bad = [f for f in fits if not f["ok"]]
    missing_glyph_slots = [
        {"slide_id": f["slide_id"], "slot_id": f["slot_id"],
         "font_name": f.get("font_name"), "missing": f["missing_glyphs"]}
        for f in fits if f.get("missing_glyphs")
    ]
    missing_glyph_count = sum(len(x["missing"]) for x in missing_glyph_slots)
    stretch_warn_count = sum(1 for w_ in warnings if w_.get("type") == "stretch")

    summary = {
        "ok": (len(bad) == 0 and len(severe_shrunk) == 0 and missing_glyph_count == 0),
        "overflow_count": len(bad),
        "severe_shrink_count": len(severe_shrunk),
        "stretch_warn_count": stretch_warn_count,
        "missing_glyph_count": missing_glyph_count,
    }
    report = {
        "deck": str(out_path),
        "slides": len(pages),
        "text_slots": len(fits),
        "shrink_tolerance": tokens.get("shrink_tolerance", 0.08),
        "summary": summary,
        "shrunk": shrunk,
        "overflow": bad,
        "missing_glyphs": missing_glyph_slots,
        "warnings": warnings,
        "fits": fits,
    }
    if report_path:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"✓ {out_path}  共 {len(pages)} 页 / {len(fits)} 个文字槽")
    if shrunk:
        print("  自动微缩 " + f"{len(shrunk)} 处：" + "，".join(
            f'{s["slide_id"]}:{s["slot_id"]} {s["size_declared"]}→{s["size_pt"]}pt' for s in shrunk[:8]
        ))
    if bad:
        print("  ⚠ 缩到下限仍溢出 " + f"{len(bad)} 处：" + "，".join(
            f'{s["slide_id"]}:{s["slot_id"]}(高 {s["overflow_h"]*100:.0f}% / 宽 {s["overflow_w"]*100:.0f}%)'
            for s in bad[:8]
        ))
    if missing_glyph_slots:
        print("  ⚠ 字体缺字 " + f"{len(missing_glyph_slots)} 处（共 {missing_glyph_count} 字符）：" + "，".join(
            f'{m["slide_id"]}:{m["slot_id"]}({"".join(m["missing"][:4])})' for m in missing_glyph_slots[:6]
        ))
    if warnings:
        kinds: dict[str, int] = {}
        for w_ in warnings:
            kinds[w_["type"]] = kinds.get(w_["type"], 0) + 1
        print("  ⚠ 编译告警：" + "，".join(f"{k}×{v}" for k, v in kinds.items()))
    return report


def main() -> int:
    ap = argparse.ArgumentParser(description="蓝图 v2.1 → pptx 编译器")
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
