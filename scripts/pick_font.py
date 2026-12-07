#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pick_font.py —— 从本机字体索引里选字体（复刻用，不做"凭感觉猜"）

索引由 scan_fonts.py --build-index 生成。本脚本只读索引，快。

用法：
  # 按用途 + 气质挑（并用 --text 验证 100% 字形覆盖，防掉字/隐形回退）
  python pick_font.py --role title --style 行草 --heavy --text "雨霖铃·寒蝉凄切" --top 5
  python pick_font.py --role body  --style 明代雕版 --embed-ok --top 5
  python pick_font.py --role latin --style 花体手写 --text "Dusk Voyage" --top 5

  # 给一句话需求（多关键词命中叠加权重）
  python pick_font.py --brief "国风 诗仙李白 封面 浓墨 书法" --text "诗仙李白"

  # 同时出"标题 × 正文"搭配方案，并渲样张
  python pick_font.py --role title --style 行草 --pair --specimen "诗仙李白"

判断口径（与 PPT 复刻一致）：
- ink（单字墨量）决定"字够不够重"：榜书/书法主标偏重墨（≥0.30），正文优先适中墨量（~0.16–0.26）而非盲偏高墨；
- --text 用 fontTools 查真实 cmap，保证文案 100% 不掉字；
- gdi=True 表示位于本机已安装字体目录，PowerPoint 可直接渲染。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
DEFAULT_INDEX = SKILL_ROOT / "references" / "font_index.json"

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from scan_fonts import check_text_coverage, render_specimen  # noqa: E402

BRIEF_MAP: dict[str, str] = {
    "行草": "行草飞白", "草书": "行草飞白", "书法": "行草飞白", "毛笔": "行草飞白",
    "飞白": "行草飞白", "墨": "行草飞白", "题字": "行草飞白", "行书": "行草飞白",
    "榜书": "榜单大字", "大字": "榜单大字", "粗黑": "榜单大字", "浓墨": "榜单大字", "特粗": "榜单大字",
    "宋": "现代宋体", "宋体": "现代宋体",
    "仿宋": "明代雕版", "刻本": "明代雕版", "雕版": "明代雕版", "明朝": "明代雕版",
    "黑体": "工业黑体", "极简": "工业黑体", "现代": "工业黑体",
    "楷": "楷书碑帖", "魏碑": "楷书碑帖",
    "隶": "汉隶简牍", "简牍": "汉隶简牍",
    "篆": "印篆", "印章": "印篆",
    "圆": "圆体亲和", "可爱": "圆体亲和",
    "手写": "手写随笔", "手札": "手写随笔",
    "创意": "美术创意", "艺术": "美术创意",
    # 西文标签映射
    "西文": "西文", "英文": "西文", "latin": "西文",
    "花体": "花体手写", "铜版": "花体手写", "script": "花体手写", "calligraphy": "花体手写",
    "衬线": "衬线", "serif": "衬线",
    "无衬线": "无衬线", "sans": "无衬线",
    "展示": "展示", "display": "展示", "poster": "展示",
    "等宽": "等宽", "mono": "等宽",
}

LATIN_ONLY_TAGS = {"西文", "衬线", "无衬线", "花体手写", "展示", "等宽"}


def load(index: Path) -> list[dict[str, Any]]:
    if not index.exists():
        sys.exit(f"索引不存在：{index}\n先跑：python scripts/scan_fonts.py --build-index")
    data = json.loads(index.read_text(encoding="utf-8"))
    rows = data.get("fonts", data if isinstance(data, list) else [])
    for r in rows:
        r.setdefault("tags", [])
        r.setdefault("weight", 400)
        r.setdefault("cov_ascii", 0.0)
    return rows


def _extract_brief_tags(brief: str) -> list[str]:
    low = brief.lower()
    tags: list[str] = []
    for kw, tag in BRIEF_MAP.items():
        if kw in low and tag not in tags:
            tags.append(tag)
    return tags


def _score_candidate(
    r: dict[str, Any],
    *,
    role: str,
    want_tags: list[str],
    style: str,
    heavy: bool,
    light: bool,
) -> tuple:
    rtags = r.get("tags", [])
    # 多词命中叠加权重（精确命中 +1.0，子串命中 +0.6）
    hit_score = 0.0
    first_idx = 999
    for idx, wt in enumerate(want_tags):
        if wt in rtags:
            hit_score += 1.0
            first_idx = min(first_idx, idx)
        elif any(wt in t for t in rtags):
            hit_score += 0.6
            first_idx = min(first_idx, idx)
    if style and not want_tags:
        if style in rtags:
            hit_score += 1.0
        elif any(style in t for t in rtags):
            hit_score += 0.6

    extra_tags = sum(1 for t in rtags if t not in want_tags and t != "西文")
    gdi = 1 if r.get("gdi") else 0
    cov = r.get("cov_ascii", 0.0) if role == "latin" else r.get("cov", 0.0)
    ink = float(r.get("ink", 0.0))
    weight = int(r.get("weight", 400))

    # 不同角色的墨量/字重打分：正文绝不再盲偏高墨量
    if role == "body" or light:
        target_ink = 0.21 if not light else 0.16
        ink_score = -abs(ink - target_ink)
        weight_score = 0.15 if 300 <= weight <= 500 else (-0.15 if weight >= 700 else 0.0)
        role_bonus = 0.2 if r.get("best_for") == "body_text" else (0.1 if r.get("best_for") == "both" else -0.2)
    elif role == "title" or heavy:
        # 标题喜欢有存在感的墨量，但不迷信极端涂满黑块（>0.75）
        ink_score = -abs(ink - (0.42 if heavy else 0.34)) if ink > 0.65 else min(ink, 0.55)
        weight_score = 0.1 if weight >= 500 else 0.0
        role_bonus = 0.2 if r.get("best_for") == "hero_title" else 0.0
    elif role == "latin":
        target_ink = 0.34 if heavy else (0.15 if light else 0.22)
        ink_score = -abs(ink - target_ink)
        weight_score = 0.0
        role_bonus = 0.1 if r.get("best_for") == "latin" else 0.0
    else:
        ink_score = -abs(ink - 0.25)
        weight_score = 0.0
        role_bonus = 0.0

    # 越高越靠前
    return (
        gdi,
        round(hit_score, 2),
        round(role_bonus, 2),
        -first_idx,
        -extra_tags * 0.15,
        round(cov, 3),
        round(ink_score + weight_score, 3),
    )


def match(
    rows: list[dict[str, Any]],
    role: str,
    style: str,
    heavy: bool,
    light: bool,
    cov: float,
    active: bool,
    brief_tags: list[str] | None = None,
    *,
    embed_ok: bool = False,
    text: str = "",
    max_verify: int = 40,
) -> list[dict[str, Any]]:
    brief_tags = brief_tags or []
    want_tags = list(brief_tags)
    if style and style not in want_tags:
        want_tags.insert(0, style)

    role_want = {"title": "hero_title", "body": "body_text", "latin": "latin", "any": ""}[role]
    cands = []
    for r in rows:
        bf = r.get("best_for", "")
        if role_want == "latin":
            if bf != "latin":
                continue
        elif role_want:
            if bf not in (role_want, "both"):
                continue

        rtags = r.get("tags", [])
        if want_tags:
            # 只要命中任意期望标签（精确或子串）即可进入候选，再由叠加权重排序
            if not any((wt in rtags) or any(wt in t for t in rtags) for wt in want_tags):
                continue

        eff_cov = r.get("cov_ascii", 0.0) if role == "latin" else r.get("cov", 0.0)
        if eff_cov < cov:
            continue
        if active and not r.get("gdi"):
            continue
        if embed_ok and not r.get("embed_ok"):
            continue
        if heavy and r.get("ink", 0.0) < 0.30:
            continue
        if light and r.get("ink", 0.0) > 0.25:
            continue
        cands.append(r)

    cands.sort(
        key=lambda r: _score_candidate(
            r, role=role, want_tags=want_tags, style=style, heavy=heavy, light=light
        ),
        reverse=True,
    )
    # 同字族按得分去重，避免候选列表出现多条同名不同 style 刷屏
    seen_fam: set[str] = set()
    uniq_cands: list[dict[str, Any]] = []
    for r in cands:
        fk = r["family"].strip().lower()
        if fk not in seen_fam:
            seen_fam.add(fk)
            uniq_cands.append(r)
    cands = uniq_cands

    if not text:
        return cands

    # 按排序先后做真实 cmap 100% 字形覆盖验证
    verified: list[dict[str, Any]] = []
    checked = 0
    for r in cands:
        fp = r.get("path", "")
        if not fp or not Path(fp).exists():
            continue
        missing = check_text_coverage(fp, text, r.get("idx"))
        checked += 1
        if not missing:
            item = dict(r)
            item["text_verified"] = True
            verified.append(item)
            if len(verified) >= max_verify:
                break
        if checked >= max(max_verify * 8, 240) and verified:
            break
    return verified


def show(rows: list[dict[str, Any]], n: int, title: str, *, role: str = "title", text: str = "") -> None:
    print(f"\n{title}")
    if not rows:
        hint = "去掉 --heavy / 降 --min-cov"
        if text:
            hint += " 或检查 --text 中是否含生僻字/繁简混用"
        print(f"  （无命中，放宽条件试试：{hint}）")
        return
    for r in rows[:n]:
        flag = "✅" if r.get("gdi") else "⏳"
        cov_val = r.get("cov_ascii", 0.0) if (role == "latin" or r.get("best_for") == "latin") else r.get("cov", 0.0)
        emb = "可嵌" if r.get("embed_ok") else "受限"
        ver = " · 100%字形通过" if r.get("text_verified") else ""
        print(
            f'  {flag} {r["family"]:<20} w={r.get("weight", 400):<3} ink={r["ink"]:.2f} '
            f'宽高比={r["aspect"]:.2f} 覆盖={cov_val*100:.0f}% {emb}{ver}  [{" / ".join(r["tags"][:3])}]'
        )


def pairings(rows: list[dict[str, Any]], title_rows: list[dict[str, Any]], n: int = 3,
             *, embed_ok: bool = False, active: bool = False, text: str = "") -> list[tuple[dict, dict]]:
    """标题字体 × 正文字体：刻意选不同风格标签，避免"一个字体用到底"的 AI 味。"""
    body_pool = [
        r for r in rows
        if r.get("best_for") in ("body_text", "both")
        and r.get("cov", 0.0) >= 0.98
        and 0.10 <= r.get("ink", 0.0) <= 0.30
        and (not embed_ok or r.get("embed_ok"))
        and (not active or r.get("gdi"))
    ]
    body_pool.sort(
        key=lambda r: (
            bool(r.get("gdi")),
            r.get("best_for") == "body_text",
            300 <= int(r.get("weight", 400)) <= 500,
            -abs(r.get("ink", 0.0) - 0.20),
        ),
        reverse=True,
    )
    out, used = [], set()
    for t in title_rows:
        ttags = set(t.get("tags", []))
        for b in body_pool:
            if b["family"] == t["family"] or b["family"] in used:
                continue
            if set(b.get("tags", [])) & ttags:
                continue
            if text:
                fp = b.get("path", "")
                if not fp or not Path(fp).exists() or check_text_coverage(fp, text, b.get("idx")):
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
    ap.add_argument("--role", default="title", choices=["title", "body", "latin", "any"])
    ap.add_argument("--style", default="", help="风格标签关键词，如 行草 / 明代雕版 / 榜单大字 / 花体手写 / 衬线")
    ap.add_argument("--brief", default="", help="一句话需求，多关键词自动映射并叠加打分")
    ap.add_argument("--text", default="", help="实际文案：按真实字体 cmap 过滤，确保 100%% 字形覆盖不掉字")
    ap.add_argument("--heavy", action="store_true", help="只要重墨（ink≥0.30）")
    ap.add_argument("--light", action="store_true", help="只要细笔画（ink≤0.25）")
    ap.add_argument("--min-cov", type=float, default=None)
    ap.add_argument("--active-only", action="store_true")
    ap.add_argument("--embed-ok", action="store_true", help="只要允许嵌入 PPTX 的字体（embed_ok=True）")
    ap.add_argument("--top", type=int, default=5)
    ap.add_argument("--pair", action="store_true", help="同时给出标题×正文搭配")
    ap.add_argument("--specimen", default="", help="渲样张用的文字（留空但指定了 --text 时默认复用 --text）")
    ap.add_argument("--specimen-out", type=Path, default=SKILL_ROOT / "references" / "_font_specimen.jpg")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    rows = load(args.index)
    style = args.style
    role = args.role
    brief_tags = _extract_brief_tags(args.brief) if args.brief else []

    # 若未显式传 --role（或传 any）且 brief/style 明确指向西文标签，自动切 latin 角色
    explicit_role = any(a == "--role" or a.startswith("--role=") for a in sys.argv[1:])
    if not explicit_role and (
        (brief_tags and all(t in LATIN_ONLY_TAGS for t in brief_tags))
        or (style and style in LATIN_ONLY_TAGS)
    ):
        role = "latin"

    min_cov = args.min_cov if args.min_cov is not None else (0.95 if role == "latin" else 0.98)

    hits = match(
        rows,
        role,
        style,
        args.heavy,
        args.light,
        min_cov,
        args.active_only,
        brief_tags,
        embed_ok=args.embed_ok,
        text=args.text,
        max_verify=max(args.top * 3, 20),
    )

    if args.json:
        print(json.dumps(hits[: args.top], ensure_ascii=False, indent=1))
        return 0

    label = " + ".join(brief_tags) if brief_tags else (style or ("整体最优" if role == "any" else ""))
    extra_lbl = f" · 已验文案({len(args.text)}字)" if args.text else ""
    show(hits, args.top, f"候选（{role} / {label or '不限风格'}{extra_lbl}）：", role=role, text=args.text)

    if args.pair and role != "latin":
        title_rows = (
            hits
            if role != "body"
            else match(rows, "title", style, True, False, 0.98, args.active_only, brief_tags,
                       embed_ok=args.embed_ok, text=args.text)
        )
        print("\n推荐搭配（标题 × 正文，刻意避开同风格）：")
        for t, b in pairings(rows, title_rows, embed_ok=args.embed_ok, active=args.active_only, text=args.text):
            print(f'  「{t["family"]}」(ink {t["ink"]:.2f})  ×  「{b["family"]}」(ink {b["ink"]:.2f})')

    spec_text = args.specimen or (args.text if any(a == "--specimen-out" or a.startswith("--specimen-out=") for a in sys.argv[1:]) else "")
    if spec_text and hits:
        print(f"\n样张：{render_specimen(hits[:6], spec_text, args.specimen_out)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
