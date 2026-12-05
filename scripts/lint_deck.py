#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""lint_deck.py —— 出片后按几何算，不靠眼睛看

和 AIPPT 那套一样的思路：模板一旦能自由摆坐标，就必须有一道机器检查兜底。
本脚本读的是**已经生成好的 pptx**（不是蓝图），所以 1.0 老稿也能体检。

检查项
  error  out_of_canvas   元素出画布/出血过多
  error  text_overflow   文字排进框里会溢出（按真实字号、框宽、实际折行估算）
  error  image_stretch   图片被拉伸变形（无裁剪且长宽比偏差 > 5%；设计上刻意的装饰拉伸除外）
  error  font_floor      字号低于地板
  warn   text_overlap    两块文字的**着墨区域**相压（按实际行数算，不按文本框外框，避免空框误报）
  warn   empty_text      空的文本框（形状/色块不算）
  info   text_over_image 文字压在小图/插画上（标题压图常常是故意的，只提示）

用法
  python lint_deck.py <deck.pptx> [--manifest <deck_manifest.json>] [--json out.json]
                      [--floor 8] [--strict]
退出码 0 = 无 error；1 = 有 error（--strict 时 warn 也算）。
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_IN = 914400.0
LH = 1.26          # 行高系数（CJK 单倍行距实测≈1.25~1.3）

LEVEL = {"out_of_canvas": "error", "text_overflow": "error", "image_stretch": "error",
         "font_floor": "error", "text_overlap": "warn", "empty_text": "warn",
         "text_over_image": "info"}


def _in(v) -> float:
    return float(v) / EMU_IN if v is not None else 0.0


def _rect(sh):
    l, t = _in(sh.left), _in(sh.top)
    return (l, t, l + _in(sh.width), t + _in(sh.height))


def _inter(a, b) -> float:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return max(0.0, w) * max(0.0, h)


def _area(a) -> float:
    return max(0.0, a[2] - a[0]) * max(0.0, a[3] - a[1])


def _font_pt(sh) -> float:
    best = 0.0
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size is not None:
                best = max(best, r.font.size.pt)
        if p.font.size is not None:
            best = max(best, p.font.size.pt)
    return best


def _inked_rect(sh, rect, cjk_em: float = 1.0, ascii_em: float = 0.56):
    """文字真正占的地方：按框宽折行 + 真实字号，算出用了多高多宽。"""
    pt = _font_pt(sh) or 18.0
    w, h = rect[2] - rect[0], rect[3] - rect[1]
    lines = 0
    widest = 0.0
    for p in sh.text_frame.paragraphs:
        text = "".join(r.text for r in p.runs) or p.text
        if not text:
            continue
        bw = 0.0
        for ch in text:
            bw += (ascii_em if ord(ch) < 0x2E80 else cjk_em) * pt / 72.0
        cur, n = 0.0, 1
        for ch in text:
            cw = (ascii_em if ord(ch) < 0x2E80 else cjk_em) * pt / 72.0
            if cur + cw > w and cur > 0:
                n += 1
                cur = cw
            else:
                cur += cw
        lines += n
        widest = max(widest, min(bw, w))
    used_h = max(1, lines) * pt / 72.0 * LH
    return (rect[0], rect[1], rect[0] + max(0.3, widest), rect[1] + min(used_h, h * 3))


def lint(path: Path, manifest_path: Path | None, floor_pt: float = 8.0, tol_in: float = 0.06) -> dict:
    prs = Presentation(str(path))
    W, H = _in(prs.slide_width), _in(prs.slide_height)
    canvas = W * H
    manifest = {}
    if manifest_path and manifest_path.exists():
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))

    issues: list[dict] = []
    for idx, slide in enumerate(prs.slides, start=1):
        sid = f"P{idx:02d}"
        page_manifest = manifest.get(sid, {})
        declared_stretch = {k for k, v in page_manifest.items()
                            if v.get("fit") == "stretch" and v.get("kind") in ("art_title_png", "decor_asset", "image")}
        texts, pics = [], []

        for sh in slide.shapes:
            rect = _rect(sh)
            name = sh.name
            kind = (page_manifest.get(name) or {}).get("kind")

            if rect[0] < -tol_in or rect[1] < -tol_in or rect[2] > W + tol_in or rect[3] > H + tol_in:
                issues.append({"slide": idx, "type": "out_of_canvas", "shape": name,
                               "detail": f"[{rect[0]:.2f},{rect[1]:.2f}]–[{rect[2]:.2f},{rect[3]:.2f}] 超出画布 {W:.2f}×{H:.2f}"})

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics.append((name, rect, sh))
            elif sh.has_text_frame and sh.text_frame.text.strip():
                texts.append((name, rect, sh))
            elif sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                issues.append({"slide": idx, "type": "empty_text", "shape": name, "detail": "空文本框"})

        # 文字溢出 / 字号地板
        for name, rect, sh in texts:
            pt = _font_pt(sh) or 18.0
            if pt < floor_pt:
                issues.append({"slide": idx, "type": "font_floor", "shape": name,
                               "detail": f"{pt:.1f}pt < 地板 {floor_pt}pt"})
            inked = _inked_rect(sh, rect)
            need = inked[3] - rect[1]
            have = rect[3] - rect[1]
            if need > have * 1.12:
                issues.append({"slide": idx, "type": "text_overflow", "shape": name,
                               "detail": f"约 {pt:.0f}pt 排完需 {need:.2f}in，框高只有 {have:.2f}in（超 {need/have*100-100:.0f}%）"})

        # 文字互相压（按着墨区）
        inked = [(n, _inked_rect(s, r), s) for n, r, s in texts]
        for i in range(len(inked)):
            for j in range(i + 1, len(inked)):
                a, b = inked[i][1], inked[j][1]
                inter = _inter(a, b)
                if inter <= 0:
                    continue
                ratio = inter / max(1e-6, min(_area(a), _area(b)))
                if ratio > 0.28:
                    issues.append({"slide": idx, "type": "text_overlap",
                                   "shape": f"{inked[i][0]} × {inked[j][0]}",
                                   "detail": f"着墨区交叠 {ratio*100:.0f}%"})

        # 文字压小图（整页底图/纸纹不算）
        for tname, trect, _ in inked:
            for pname, prect, _ in pics:
                if _area(prect) > canvas * 0.45:
                    continue
                if _inter(trect, prect) / max(1e-6, _area(trect)) > 0.35:
                    issues.append({"slide": idx, "type": "text_over_image",
                                   "shape": f"{tname} × {pname}", "level": "info",
                                   "detail": "文字压在小图/插画上（设计意图可忽略）"})

        # 图片拉伸
        for name, rect, sh in pics:
            if name in declared_stretch:
                continue
            try:
                iw, ih = sh.image.size
            except Exception:
                continue
            if not iw or not ih:
                continue
            crop = abs(sh.crop_left) + abs(sh.crop_right) + abs(sh.crop_top) + abs(sh.crop_bottom)
            dev = abs((iw / ih) / max(1e-6, (rect[2] - rect[0]) / max(1e-6, rect[3] - rect[1])) - 1)
            if crop < 0.01 and dev > 0.05:
                issues.append({"slide": idx, "type": "image_stretch", "shape": name,
                               "detail": f"长宽比偏差 {dev*100:.0f}%，无裁剪（该用 contain 或 cover）"})

    for i in issues:
        i.setdefault("level", LEVEL.get(i["type"], "warn"))
    counts = {"error": 0, "warn": 0, "info": 0}
    for i in issues:
        counts[i["level"]] += 1
    return {"deck": str(path), "canvas": [round(W, 3), round(H, 3)],
            "slides": len(prs.slides._sldIdLst), "levels": counts, "issues": issues}


def main() -> int:
    ap = argparse.ArgumentParser(description="pptx 几何体检")
    ap.add_argument("deck")
    ap.add_argument("--manifest", default="")
    ap.add_argument("--json", default="")
    ap.add_argument("--floor", type=float, default=8.0)
    ap.add_argument("--strict", action="store_true", help="warn 也算失败")
    a = ap.parse_args()

    deck = Path(a.deck)
    mf = Path(a.manifest) if a.manifest else deck.with_name(deck.stem + "_manifest.json")
    rep = lint(deck, mf, floor_pt=a.floor)
    if a.json:
        Path(a.json).write_text(json.dumps(rep, ensure_ascii=False, indent=1), encoding="utf-8")

    lv = rep["levels"]
    print(f"{deck.name}：{rep['slides']} 页 · error {lv['error']} / warn {lv['warn']} / info {lv['info']}")
    by: dict[str, list[dict]] = {}
    for i in rep["issues"]:
        by.setdefault(i["type"], []).append(i)
    for t, rows in sorted(by.items(), key=lambda kv: (kv[1][0]["level"] != "error", -len(kv[1]))):
        print(f"  ▸ [{rows[0]['level']}] {t}（{len(rows)}）")
        for r in rows[:5]:
            print(f"      p{r['slide']:02d} {r['shape']}: {r['detail']}")
        if len(rows) > 5:
            print(f"      … 其余 {len(rows)-5} 条见 JSON")
    ok = lv["error"] == 0 and (not a.strict or lv["warn"] == 0)
    print("  ✓ 通过" if ok else "  ✗ 未通过")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
