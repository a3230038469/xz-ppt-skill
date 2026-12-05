#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pick_font.py —— 从本机字体索引里选字体（复刻用，不做"凭感觉猜"）

索引由 scan_fonts.py --build-index 生成。本脚本只读索引，快。

用法：
  # 按用途 + 气质挑
  python pick_font.py --role title --style 行草 --heavy --top 5
  python pick_font.py --role body  --style 明代雕版 --top 5

  # 给一句话需求（关键词会被映射成风格标签）
  python pick_font.py --brief "国风 诗仙李白 封面 要浓墨大字"

  # 同时出"标题 × 正文"搭配方案，并渲样张
  python pick_font.py --role title --style 行草 --pair --specimen "诗仙李白"

判断口径（与 PPT 复刻一致）：
- ink（单字墨量）决定"字够不够重"：榜书/书法主标 ≥0.30，正文 0.10–0.25；
- cov（中文覆盖率）必须 1.0 才能保证任意文案不掉字；
- gdi=True 才能被本机 PowerPoint 直接渲染，否则要先安装。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_INDEX = SKILL_ROOT / "references" / "font_index.json"

BRIEF_MAP = {
    "行草": "行草飞白", "草书": "行草飞白", "书法": "行草飞白", "毛笔": "行草飞白",
    "墨": "行草飞白", "题字": "行草飞白",
    "榜书": "榜单大字", "大字": "榜单大字", "粗黑": "榜单大字", "浓墨": "榜单大字",
    "宋": "现代宋体", "宋体": "现代宋体", "衬线": "现代宋体",
    "仿宋": "明代雕版", "刻本": "明代雕版", "雕版": "明代雕版",
    "黑体": "工业黑体", "无衬线": "工业黑体", "极简": "工业黑体",
    "隶": "汉隶简牍", "篆": "印篆", "印章": "印篆",
    "圆": "圆体亲和", "可爱": "圆体亲和",
    "手写": "手写随笔", "手札": "手写随笔",
}


def load(index: Path) -> list[dict]:
    if not index.exists():
        sys.exit(f"索引不存在：{index}\n先跑：python scripts/scan_fonts.py --build-index")
    data = json.loads(index.read_text(encoding="utf-8"))
    rows = data.get("fonts", data if isinstance(data, list) else [])
    for r in rows:
        r.setdefault("tags", [])
    return rows


def match(rows, role: str, style: str, heavy: bool, light: bool, cov: float, active: bool,
          brief_tags: list[str] | None = None):
    brief_tags = brief_tags or []
    role_want = {"title": "hero_title", "body": "body_text", "any": ""}[role]
    out = []
    for r in rows:
        if role_want and r["best_for"] not in (role_want, "both"):
            continue
        if brief_tags:
            if not any(t in r["tags"] for t in brief_tags):
                continue
        elif style and not any(style in t for t in r["tags"]):
            continue
        if r["cov"] < cov:
            continue
        if active and not r.get("gdi"):
            continue
        if heavy and r["ink"] < 0.30:
            continue
        if light and r["ink"] > 0.25:
            continue
        out.append(r)
    if brief_tags:
        def _key(r):
            prio = min(i for i, t in enumerate(brief_tags) if t in r["tags"])
            extra = sum(1 for t in r["tags"] if t not in brief_tags)   # 杂标签越多说明是"混合体"，排后
            return (prio, extra, not r.get("gdi", False), -r["cov"], -r["ink"])
        out.sort(key=_key)
    else:
        out.sort(key=lambda r: (r.get("gdi", False), r["cov"], r["ink"]), reverse=True)
    return out


def show(rows, n: int, title: str) -> None:
    print(f"\n{title}")
    if not rows:
        print("  （无命中，放宽条件试试：去掉 --heavy / 降 --min-cov）")
        return
    for r in rows[:n]:
        flag = "✅" if r.get("gdi") else "⏳"
        print(f'  {flag} {r["family"]:<18} ink={r["ink"]:.2f} 宽高比={r["aspect"]:.2f} '
              f'覆盖={r["cov"]*100:.0f}%  [{" / ".join(r["tags"][:3])}]')


def pairings(rows, title_rows, n: int = 3) -> list[tuple[dict, dict]]:
    """标题字体 × 正文字体：刻意选不同风格标签，避免"一个字体用到底"的 AI 味。"""
    body_pool = [r for r in rows if r["best_for"] in ("body_text", "both")
                 and r["cov"] >= 1.0 and 0.08 <= r["ink"] <= 0.30]
    body_pool.sort(key=lambda r: (r.get("gdi", False), -abs(r["ink"] - 0.16)), reverse=True)
    out, used = [], set()
    for t in title_rows:
        ttags = set(t["tags"])
        for b in body_pool:
            if b["family"] == t["family"] or b["family"] in used:
                continue
            if set(b["tags"]) & ttags:      # 同风格不搭（都是书法会打架）
                continue
            out.append((t, b))
            used.add(b["family"])
            break
        if len(out) >= n:
            break
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="从本机字体索引挑字体")
    ap.add_argument("--index", type=Path, default=DEFAULT_INDEX)
    ap.add_argument("--role", default="title", choices=["title", "body", "any"])
    ap.add_argument("--style", default="", help="风格标签关键词，如 行草 / 明代雕版 / 榜单大字")
    ap.add_argument("--brief", default="", help="一句话需求，自动映射到风格标签")
    ap.add_argument("--heavy", action="store_true", help="只要重墨（ink≥0.30）")
    ap.add_argument("--light", action="store_true", help="只要细笔画（ink≤0.25）")
    ap.add_argument("--min-cov", type=float, default=1.0)
    ap.add_argument("--active-only", action="store_true")
    ap.add_argument("--top", type=int, default=5)
    ap.add_argument("--pair", action="store_true", help="同时给出标题×正文搭配")
    ap.add_argument("--specimen", default="", help="渲样张用的文字")
    ap.add_argument("--specimen-out", type=Path, default=SKILL_ROOT / "references" / "_font_specimen.jpg")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    rows = load(args.index)
    style = args.style
    brief_tags: list[str] = []
    if args.brief:
        for kw, tag in BRIEF_MAP.items():
            if kw in args.brief and tag not in brief_tags:
                brief_tags.append(tag)
        if not style and brief_tags:
            style = brief_tags[0]
    hits = match(rows, args.role, style, args.heavy, args.light, args.min_cov, args.active_only, brief_tags)

    if args.json:
        print(json.dumps(hits[: args.top], ensure_ascii=False, indent=1))
        return 0

    label = " + ".join(brief_tags) if brief_tags else (style or ("整体最优" if args.role == "any" else ""))
    show(hits, args.top, f"候选（{args.role} / {label or '不限风格'}）：")

    if args.pair:
        title_rows = hits if args.role != "body" else match(rows, "title", style, True, False, 1.0, False, brief_tags)
        print("\n推荐搭配（标题 × 正文，刻意避开同风格）：")
        for t, b in pairings(rows, title_rows):
            print(f'  「{t["family"]}」(ink {t["ink"]:.2f})  ×  「{b["family"]}」(ink {b["ink"]:.2f})')

    if args.specimen and hits:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from scan_fonts import render_specimen
        print(f'\n样张：{render_specimen(hits[:6], args.specimen, args.specimen_out)}')
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
