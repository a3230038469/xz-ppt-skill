#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""scan_fonts.py —— 本机字体目录自动扫描与索引构建（PPT 复刻专用）

把本机字体变成一张可查询的索引表：字体名 / 风格标签 / 墨量 / 字面比例 /
用途（大标 or 正文）/ 中文覆盖率 / PowerPoint 能否直接调用 / 可嵌入标记。

用法：
  # 1) 建索引（首次 ~1-2 分钟，之后按 mtime+size 增量，几秒）
  python scan_fonts.py --build-index

  # 2) 查询
  python scan_fonts.py --tag 行草 --role hero_title --active-only --detail
  python scan_fonts.py --search 金沙 --detail

  # 3) 出样张（判断"像不像"最快的方式）
  python scan_fonts.py --tag 行草 --role hero_title --limit 6 \
      --specimen "诗仙李白" --specimen-out out/_title_fonts.jpg

设计要点：
- 只记录字体**文件名与路径**，不复制字体文件（版权随机器，不随技能分发）。
- ink_ratio / aspect_ratio 是真实渲染测量的：ink 用单字「诗」的墨/框比，
  比看名字判断"够不够重"可靠；aspect 用「国」的宽高比判断字形宽窄。
- 若本机存在 AIPPT 的 system_font_index.json，按字族名自动继承其人工标签（--curated 可指定）。
- 索引只收中文字体（覆盖率≥0.35）与可用西文字体，其余丢弃，避免几 MB 的垃圾表。
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import Any

try:
    from fontTools.ttLib import TTCollection, TTFont
except Exception:  # pragma: no cover
    print("需要 fontTools：pip install fonttools", file=sys.stderr)
    raise SystemExit(1)

try:
    from PIL import Image, ImageDraw, ImageFont
    import numpy as np
except Exception:  # pragma: no cover
    Image = None

CJK_PROBE = (
    "的一是在不了有和人这中大为上个国我以要他时来用们生到作地于出就分对成会可主发年动同工"
    "也能下过子说产种面而方后多定行学法所民得经十三之进着等部度家电力里如水化高自二理起小"
    "物现实加量都两体制机当使点从业本去把性好应开它合还因由其些然前外天政四日那社义事平形"
    "相全表间样与关各重新线内数正心反你明看原又么利比或但质气第向道命此变条只没结解问意建"
)
EXTRA_PROBE = "策划汇报答辩视觉动态审美构图节奏留白层级字体质感诗仙李白印章传承天地玄黄"
ASCII_PROBE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"

TAG_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("行草飞白", ("行草", "草书", "狂草", "黄草", "金沙", "毛筆", "毛笔", "brush", "calli", "senty", "行书")),
    ("榜单大字", ("榜书", "大黑", "特粗", "超粗", "heavy", "black", "impact")),
    ("楷书碑帖", ("楷", "魏碑", "颜体", "柳体", "欧体", "kaiti", "kai", "碑")),
    ("汉隶简牍", ("隶", "简牍", "lishu")),
    ("印篆", ("篆", "seal", "印篆", "chongxi")),
    ("明代雕版", ("仿宋", "明朝", "刻本", "ming", "fangsong", "mincho")),
    ("现代宋体", ("宋", "song", "serif", "思源宋", "times", "georgia")),
    ("工业黑体", ("黑", "hei", "sans", "gothic", "雅黑", "等线", "苹方", "noto sans", "inter")),
    ("圆体亲和", ("圆", "娃娃", "幼圆", "可爱", "cartoon", "comic", "yuan", "rounded")),
    ("手写随笔", ("手写", "手札", "钢笔", "涂鸦", "hand", "script", "marker", "kalam")),
    ("美术创意", ("创意", "美术", "艺术", "display", "deco", "poster", "pop")),
]
FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}


# ---------------------------------------------------------------- 元信息

def _name_of(rec: Any) -> str:
    try:
        return rec.toUnicode().strip()
    except Exception:
        try:
            return rec.string.decode("utf-16-be", errors="ignore").strip()
        except Exception:
            return ""


def read_names(tt: TTFont) -> dict[str, str]:
    nt = tt.get("name")
    zh = en = any_ = sub = ps = ""
    if nt is not None:
        for r in nt.names:
            v = _name_of(r)
            if not v:
                continue
            if r.nameID == 1:
                if r.platformID == 3 and r.langID in (0x0804, 0x0404, 0x0C04):
                    zh = zh or v
                elif r.platformID == 3 and r.langID == 0x0409:
                    en = en or v
                else:
                    any_ = any_ or v
            elif r.nameID == 2:
                sub = sub or v
            elif r.nameID == 6:
                ps = ps or v
    return {"family_zh": zh, "family_en": en or any_, "subfamily": sub, "ps_name": ps}


def measure_charset(tt: TTFont) -> tuple[float, float]:
    cmap = tt.getBestCmap() or {}
    probe = list(dict.fromkeys(CJK_PROBE + EXTRA_PROBE))
    sc = sum(1 for ch in probe if ord(ch) in cmap) / max(1, len(probe))
    ascii_ = sum(1 for ch in ASCII_PROBE if ord(ch) in cmap) / len(ASCII_PROBE)
    return round(sc, 3), round(ascii_, 3)


def measure_ink(font_path: str, ttc_index: int | None) -> tuple[float, float]:
    """单字墨量 + 单字宽高比。失败返回 (0,0)。"""
    if Image is None:
        return 0.0, 0.0
    idx = 0 if ttc_index is None else ttc_index
    try:
        f = ImageFont.truetype(font_path, 240, index=idx)
    except Exception:
        return 0.0, 0.0
    try:
        c = Image.new("L", (600, 600), 255)
        d = ImageDraw.Draw(c)
        d.text((40, 40), "诗", font=f, fill=0)
        a = np.asarray(c).astype(np.uint8)
        ys, xs = np.where(a < 200)          # 注意：不能对白底图用 getbbox()，那会返回整幅
        if len(xs) == 0:
            return 0.0, 0.0
        box = (int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1)
        crop = np.asarray(c.crop(box)).astype(np.float32) / 255.0
        ink = float(1.0 - crop.mean())
        c2 = Image.new("L", (600, 600), 255)
        ImageDraw.Draw(c2).text((40, 40), "国", font=f, fill=0)
        a2 = np.asarray(c2).astype(np.uint8)
        ys2, xs2 = np.where(a2 < 200)
        aspect = 0.0
        if len(xs2):
            w = int(xs2.max() - xs2.min() + 1)
            h = int(ys2.max() - ys2.min() + 1)
            aspect = round(w / h, 3) if h else 0.0
        return round(ink, 3), aspect
    except Exception:
        return 0.0, 0.0


def style_tags(names: dict[str, str], ink: float, sc: float) -> list[str]:
    blob = " ".join([names.get("family_zh", ""), names.get("family_en", ""),
                     names.get("ps_name", ""), names.get("subfamily", "")]).lower()
    tags = [t for t, keys in TAG_RULES if any(k in blob for k in keys)]
    if sc >= 0.35:
        if ink >= 0.32 and "榜单大字" not in tags:
            tags.append("榜单大字")
        if 0 < ink <= 0.12:
            tags.append("细笔画")
    else:
        tags = [t for t in tags if t in ("现代宋体", "工业黑体", "手写随笔", "美术创意")]
        tags.append("西文")
    return list(dict.fromkeys(tags)) or ["未分类"]


def best_for(tags: list[str], sc: float) -> str:
    if sc < 0.35:
        return "latin"
    if any(t in tags for t in ("行草飞白", "榜单大字", "印篆", "美术创意")):
        return "hero_title"
    if any(t in tags for t in ("现代宋体", "明代雕版", "工业黑体", "楷书碑帖", "汉隶简牍")):
        return "both"
    return "body_text"


# ---------------------------------------------------------------- 单文件（子进程执行）

def inspect_file(path_str: str) -> list[dict[str, Any]]:
    path = Path(path_str)
    out: list[dict[str, Any]] = []
    is_ttc = path.suffix.lower() in (".ttc", ".otc")
    try:
        fonts = ([(i, f) for i, f in enumerate(TTCollection(str(path), lazy=True).fonts)]
                 if is_ttc else [(None, TTFont(str(path), lazy=True))])
    except Exception:
        return out
    try:
        size_kb = round(path.stat().st_size / 1024, 1)
    except Exception:
        size_kb = 0
    for idx, tt in fonts:
        try:
            names = read_names(tt)
            fam = names["family_zh"] or names["family_en"] or names["ps_name"]
            if not fam:
                continue
            sc, ascii_cov = measure_charset(tt)
            if sc < 0.35 and ascii_cov < 0.9:
                continue                      # 既无中文也不覆盖西文的垃圾/图标字体
            ink, aspect = measure_ink(str(path), idx)
            tags = style_tags(names, ink, sc)
            try:
                weight = int(tt["OS/2"].usWeightClass)
            except Exception:
                weight = 400
            try:
                fs_type = int(tt["OS/2"].fsType)
            except Exception:
                fs_type = -1
            out.append({
                "family": fam,
                "family_en": names["family_en"],
                "style": names["subfamily"],
                "weight": weight,
                "tags": tags,
                "best_for": best_for(tags, sc),
                "ink": ink,
                "aspect": aspect,
                "cov": sc,
                "cov_ascii": ascii_cov,
                "embed_ok": fs_type in (0, 8, -1),
                "file": path.name,
                "path": str(path),
                "idx": idx,
                "kb": size_kb,
            })
        except Exception:
            continue
        finally:
            try:
                tt.close()
            except Exception:
                pass
    return out


# ---------------------------------------------------------------- 扫描主流程

def gdi_active() -> set[str]:
    ps = ("[Console]::OutputEncoding=[System.Text.Encoding]::UTF8;"
          "Add-Type -AssemblyName System.Drawing;"
          "(New-Object System.Drawing.Text.InstalledFontCollection).Families"
          "|ForEach-Object{$_.Name}")
    for exe in ("powershell", "pwsh"):
        try:
            r = subprocess.run([exe, "-NoProfile", "-Command", ps], capture_output=True,
                               text=True, encoding="utf-8", errors="replace", timeout=120)
            if r.returncode == 0 and r.stdout.strip():
                return {ln.strip().lower() for ln in r.stdout.splitlines() if ln.strip()}
        except Exception:
            continue
    return set()


def font_dirs(extra: list[Path]) -> list[Path]:
    dirs = [
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts",
        Path("/usr/share/fonts"),
        Path.home() / "Library" / "Fonts",
    ]
    dirs.extend(extra)
    return [d for d in dirs if d and d.exists()]


def load_curated(path: Path | None) -> dict[str, dict[str, Any]]:
    if not path or not path.exists():
        return {}
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    recs = raw if isinstance(raw, list) else raw.get("fonts", raw.get("items", []))
    out: dict[str, dict[str, Any]] = {}
    for r in recs:
        fam = (r.get("family_name") or r.get("family") or r.get("name") or "").strip()
        if not fam:
            continue
        tags = r.get("style_tags") or r.get("tags") or []
        if isinstance(tags, str):
            tags = [t.strip() for t in tags.replace("、", ",").split(",") if t.strip()]
        rec = {"tags": tags, "best_for": r.get("best_for") or ""}
        out[fam] = rec
        out[fam.lower()] = rec
    return out


def build(extra: list[Path], curated_path: Path | None, cache: dict[str, Any],
          jobs: int, verbose: bool) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    curated = load_curated(curated_path)
    files: list[Path] = []
    for d in font_dirs(extra):
        for p in sorted(d.rglob("*")):
            if p.is_file() and p.suffix.lower() in FONT_EXTS and not p.name.startswith("."):
                files.append(p)

    todo, reused = [], 0
    for p in files:
        try:
            st = p.stat()
        except Exception:
            continue
        key = f"{p}|{st.st_size}|{int(st.st_mtime)}"
        if key in cache:
            reused += 1
        else:
            todo.append((key, str(p)))

    t0 = time.time()
    results: list[dict[str, Any]] = []
    if todo:
        # 坏字体会让子进程硬崩（freetype/fontTools 段错误），按块跑，崩了就这块退回单进程
        CHUNK = 300
        done = 0
        for start in range(0, len(todo), CHUNK):
            block = todo[start:start + CHUNK]
            paths = [p for _, p in block]
            try:
                with ProcessPoolExecutor(max_workers=jobs) as ex:
                    outs = list(ex.map(inspect_file, paths, chunksize=4))
            except Exception as exc:  # BrokenProcessPool 等
                print(f"  并发中断（{type(exc).__name__}），本块退回单进程", file=sys.stderr)
                outs = []
                for p in paths:
                    try:
                        outs.append(inspect_file(p))
                    except Exception:
                        outs.append([])
            for (key, _), items in zip(block, outs):
                cache[key] = items
            done += len(block)
            if verbose:
                print(f"  ... {done}/{len(todo)} 新文件（{time.time()-t0:.0f}s）", file=sys.stderr)
    for p in files:
        try:
            st = p.stat()
        except Exception:
            continue
        key = f"{p}|{st.st_size}|{int(st.st_mtime)}"
        if key in cache:
            results.extend(cache[key])

    if verbose:
        print(f"扫描 {len(files)} 个字体文件（新解析 {len(todo)}，复用缓存 {reused}），"
              f"中文字体条目 {len(results)}，用时 {time.time()-t0:.0f}s", file=sys.stderr)

    # 丢掉渲染不出「诗」的字体（日文假名子集、图标字库）与非中文子集
    results = [e for e in results if e["ink"] > 0.001 and e["cov"] >= 0.60]

    gdi = gdi_active()
    sys_dirs = [str(d).rstrip("\\/") + "\\" for d in font_dirs(extra)]
    # 同字族同字重去重，保留覆盖率高、墨量大的那条
    best: dict[tuple[str, str], dict[str, Any]] = {}
    for e in results:
        k = (e["family"], e["style"])
        cur = best.get(k)
        if cur is None or (e["cov"], e["ink"]) > (cur["cov"], cur["ink"]):
            best[k] = e
    entries = list(best.values())

    for e in entries:
        c = curated.get(e["family"]) or curated.get(e["family"].lower()) or {}
        if c.get("tags"):
            e["tags"] = list(dict.fromkeys(list(c["tags"]) + e["tags"]))
        if c.get("best_for"):
            e["best_for"] = c["best_for"]
        fams = {e["family"].lower(), e["family_en"].lower()}
        # 系统字体目录里的字体本身就是"已安装"，PowerPoint 一定能看到；
        # GDI 名册只作旁证（繁体/简体字族名常对不上，不能只靠它）。
        e["gdi"] = bool((fams & gdi) or any(str(e["path"]).startswith(str(d)) for d in sys_dirs))

    entries.sort(key=lambda e: ({"hero_title": 0, "both": 1, "body_text": 2, "latin": 3}[e["best_for"]],
                                e["family"]))
    for n, e in enumerate(entries, 1):
        e["id"] = f"F{n:04d}"
    return entries, cache


def write_markdown(entries: list[dict[str, Any]], path: Path, cur_src: str) -> None:
    lines = [
        "# 本机字体索引（PPT 复刻用）",
        "",
        f"- 生成时间：{time.strftime('%Y-%m-%d %H:%M')}",
        f"- 条目：**{len(entries)}**（已装字体，PowerPoint 可直接调用 "
        f"{sum(1 for e in entries if e['gdi'])} 条）",
        f"- 人工标签来源：{cur_src or '（纯自动打标）'}",
        "",
        "> 机器可读清单：同目录 `font_index.json`。查字体请用 "
        "`python scripts/scan_fonts.py --tag 行草 --role hero_title --detail`，"
        "不要凭记忆猜字体名。",
        "",
    ]
    for role, title in (("hero_title", "大标题 / 书法主标"), ("both", "标题正文通用"),
                        ("body_text", "正文 / 小字"), ("latin", "西文 / 数字")):
        rows = [e for e in entries if e["best_for"] == role and e["cov"] >= 0.95 and e["ink"] > 0.05]
        rows.sort(key=lambda e: -e["ink"])
        if not rows:
            continue
        lines.append(f"## {title}（{len(rows)}）")
        lines.append("")
        lines.append("| 调用名 | 标签 | 墨量 | 宽高比 | 中文覆盖 | 状态 | 文件 |")
        lines.append("|---|---|---:|---:|---:|---|---|")
        for e in rows[:40]:
            st = "✅" if e["gdi"] else "⏳"
            lines.append(f'| `{e["family"]}` | {" / ".join(e["tags"][:3])} | {e["ink"]:.2f} | '
                         f'{e["aspect"]:.2f} | {e["cov"]*100:.0f}% | {st} | {e["file"]} |')
        if len(rows) > 40:
            lines.append(f"| … | 其余 {len(rows)-40} 条见 JSON | | | | | |")
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------- 查询与样张

def query(entries: list[dict[str, Any]], *, tag="", role="", search="", min_cov=0.0,
          active_only=False, min_ink=0.0, max_ink=1.0, limit=20) -> list[dict[str, Any]]:
    rows = entries
    if search:
        kw = search.lower()
        rows = [e for e in rows if kw in e["family"].lower() or kw in e["family_en"].lower()
                or kw in e["file"].lower() or any(kw in t for t in e["tags"])]
    if tag:
        rows = [e for e in rows if any(tag in t for t in e["tags"])]
    if role:
        rows = [e for e in rows if e["best_for"] in (role, "both")]
    if min_cov:
        rows = [e for e in rows if e["cov"] >= min_cov]
    if active_only:
        rows = [e for e in rows if e["gdi"]]
    rows = [e for e in rows if min_ink <= e["ink"] <= max_ink]
    rows = sorted(rows, key=lambda e: (e["gdi"], e["cov"], e["ink"]), reverse=True)
    return rows[:limit]


def render_specimen(rows: list[dict[str, Any]], text: str, out: Path,
                    width: int = 1500, row_h: int = 230) -> Path:
    if Image is None:
        raise SystemExit("需要 pillow 才能渲样张")
    img = Image.new("RGB", (width, row_h * len(rows) + 20), (252, 250, 246))
    d = ImageDraw.Draw(img)
    for i, e in enumerate(rows):
        y = 10 + i * row_h
        d.line([(0, y + row_h - 2), (width, y + row_h - 2)], fill=(228, 222, 210))
        try:
            f = ImageFont.truetype(e["path"], 130, index=0 if e["idx"] is None else e["idx"])
            d.text((28, y + 32), text, font=f, fill=(24, 20, 16))
        except Exception:
            d.text((28, y + 60), "(无法渲染)", fill=(160, 160, 160))
        d.text((820, y + 44), f'{e["family"]} · {"/".join(e["tags"][:3])}', fill=(70, 64, 54))
        d.text((820, y + 84),
               f'ink={e["ink"]:.2f}  aspect={e["aspect"]:.2f}  cov={e["cov"]*100:.0f}%  '
               f'{"已激活" if e["gdi"] else "未激活"}',
               fill=(120, 114, 102))
        d.text((820, y + 124), e["file"][:52], fill=(150, 144, 132))
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, quality=92)
    return out


# ---------------------------------------------------------------- CLI

def main() -> int:
    ap = argparse.ArgumentParser(description="本机字体扫描 → 索引（PPT 复刻用）")
    ap.add_argument("--build-index", action="store_true")
    ap.add_argument("--index", type=Path, default=None)
    ap.add_argument("--extra-dir", type=Path, action="append", default=[])
    ap.add_argument("--curated", type=Path, default=None)
    ap.add_argument("--jobs", type=int, default=max(2, min(8, (os.cpu_count() or 4))))
    ap.add_argument("--tag", default="")
    ap.add_argument("--role", default="", choices=["", "hero_title", "body_text", "both", "latin"])
    ap.add_argument("--search", default="")
    ap.add_argument("--min-cov", type=float, default=0.0)
    ap.add_argument("--min-ink", type=float, default=0.0)
    ap.add_argument("--max-ink", type=float, default=1.0)
    ap.add_argument("--active-only", action="store_true")
    ap.add_argument("--limit", type=int, default=20)
    ap.add_argument("--specimen", default="")
    ap.add_argument("--specimen-out", type=Path, default=None)
    ap.add_argument("--detail", action="store_true")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    index_path = args.index or (skill_root / "references" / "font_index.json")
    cache_path = index_path.with_name("font_scan_cache.json")

    curated = args.curated
    if curated is None:
        guess = Path(r"D:\projects\shared_font_assets\system_font_index.json")
        curated = guess if guess.exists() else None

    cache = {}
    if cache_path.exists():
        try:
            cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except Exception:
            cache = {}

    # 首次使用自动建索引（别人 clone 下来直接跑就能用）
    if not args.build_index and not index_path.exists() and not args.json:
        print("未发现本机字体索引，先自动扫描建索引（首次 1-3 分钟）……", file=sys.stderr)
        args.build_index = True

    t0 = time.time()
    entries, cache = build(args.extra_dir, curated, cache, args.jobs, verbose=not args.json)
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    if args.build_index:
        index_path.parent.mkdir(parents=True, exist_ok=True)
        slim = [{k: e[k] for k in ("id", "family", "family_en", "style", "weight", "tags",
                                  "best_for", "ink", "aspect", "cov", "cov_ascii",
                                  "embed_ok", "gdi", "file", "path", "idx")} for e in entries]
        index_path.write_text(json.dumps({
            "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "host": os.environ.get("COMPUTERNAME", ""),
            "curated_source": str(curated) if curated else "",
            "count": len(slim),
            "fonts": slim,
        }, ensure_ascii=False, indent=1), encoding="utf-8")
        write_markdown(entries, index_path.with_suffix(".md"),
                       str(curated) if curated else "")
        print(f"索引：{index_path}（{len(slim)} 条，{index_path.stat().st_size/1024:.0f} KB）"
              f" + {index_path.with_suffix('.md').name}　用时 {time.time()-t0:.0f}s")

    rows = query(entries, tag=args.tag, role=args.role, search=args.search,
                 min_cov=args.min_cov, active_only=args.active_only,
                 min_ink=args.min_ink, max_ink=args.max_ink, limit=args.limit)
    if args.json:
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        return 0
    print(f"命中 {len(rows)} 条：")
    for e in rows:
        flag = "✅" if e["gdi"] else "⏳"
        extra = (f' ink={e["ink"]:.2f} ratio={e["aspect"]:.2f} cov={e["cov"]*100:.0f}%'
                 if args.detail else "")
        print(f'  {flag} {e["family"]}  [{" / ".join(e["tags"])}]  {e["best_for"]}{extra}')
    if args.specimen and rows:
        out = args.specimen_out or (index_path.parent / "_font_specimen.jpg")
        print(f"样张：{render_specimen(rows[:8], args.specimen, out)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
