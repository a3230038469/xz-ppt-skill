#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""scan_fonts.py —— 本机字体目录自动扫描与索引构建（PPT 复刻专用）

把本机字体变成一张可查询的索引表：字体名 / Typographic 字族 / 字重 / 风格标签 /
墨量 / 字面比例 / 用途（大标、正文、通用、西文）/ 中文与西文覆盖率 / PowerPoint
真机已安装状态（gdi）/ 可嵌入标记。

用法：
  # 1) 建索引（首次 ~30-60 秒，之后按 mtime+size+schema_ver 增量，数秒内完成）
  python scan_fonts.py --build-index

  # 2) 查询（直接读索引，不再重扫全盘）
  python scan_fonts.py --tag 行草 --role hero_title --active-only --detail
  python scan_fonts.py --role latin --tag 花体手写 --detail
  python scan_fonts.py --search 金沙 --detail

  # 3) 出样张（判断"像不像"最快的方式）
  python scan_fonts.py --tag 行草 --role hero_title --limit 6 \
      --specimen "诗仙李白" --specimen-out out/_title_fonts.jpg

设计要点：
- 只记录字体**文件名与路径**，不复制字体文件（版权随机器，不随技能分发）。
- ink_ratio / aspect_ratio 是真实渲染测量的：中文字体从 cmap 中选已存在的字（优先「诗/詩」与「国/國」），
  西文字体用「H/M」与「O/H」，彻底杜绝 .notdef 豆腐块污染墨量。
- 保留纯西文字体（cov_ascii >= 0.90 且 cov < 0.10）归入 role="latin" 并打 衬线/无衬线/花体手写/展示 标签。
- gdi 仅当字体文件真实位于系统/用户已安装字体目录时为 True，--extra-dir 未安装字体恒为 False。
"""

from __future__ import annotations

import argparse
import json
import os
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

CACHE_SCHEMA_VER = 2

CJK_PROBE = (
    "的一是在不了有和人这中大为上个国我以要他时来用们生到作地于出就分对成会可主发年动同工"
    "也能下过子说产种面而方后多定行学法所民得经十三之进着等部度家电力里如水化高自二理起小"
    "物现实加量都两体制机当使点从业本去把性好应开它合还因由其些然前外天政四日那社义事平形"
    "相全表间样与关各重新线内数正心反你明看原又么利比或但质气第向道命此变条只没结解问意建"
)
# 包含常见古诗词、文学与演示高频字
EXTRA_PROBE = (
    "策划汇报答辩视觉动态审美构图节奏留白层级字体质感诗仙李白印章传承天地玄黄"
    "骤凄霭阑珊蝉帐帷箫榭棹汀渚驿袅渺瀚潇湘蓑笠荻枫鸿雁鹧鸪琵琶黛翠锦绣琼瑶"
    "潋滟朦胧迢递徘徊惆怅寥落苍茫氤氲峥嵘潺湲婉约豪放格律词牌阙仄韵脚长亭骤雨"
)
ASCII_PROBE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"

CJK_TAG_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("行草飞白", ("行草", "草书", "狂草", "黄草", "金沙", "毛筆", "毛笔", "brush", "calli", "senty", "行书", "手书")),
    ("榜单大字", ("榜书", "大黑", "特粗", "超粗", "粗黑", "巨黑", "heavy", "black", "extrabold", "ultrabold", "impact")),
    ("楷书碑帖", ("楷", "魏碑", "颜体", "柳体", "欧体", "kaiti", "kai", "碑")),
    ("汉隶简牍", ("隶", "简牍", "lishu")),
    ("印篆", ("篆", "seal", "印篆", "chongxi")),
    ("明代雕版", ("仿宋", "明朝", "刻本", "ming", "fangsong", "mincho", "明体")),
    ("现代宋体", ("宋", "song", "serif", "思源宋", "times", "georgia")),
    ("工业黑体", ("黑", "hei", "sans", "gothic", "雅黑", "等线", "苹方", "noto sans", "inter", "思源黑")),
    ("圆体亲和", ("圆", "娃娃", "幼圆", "可爱", "cartoon", "comic", "yuan", "rounded")),
    ("手写随笔", ("手写", "手札", "钢笔", "涂鸦", "hand", "script", "marker", "kalam")),
    ("美术创意", ("创意", "美术", "艺术", "display", "deco", "poster", "pop", "标题")),
]

LATIN_TAG_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("花体手写", (
        "script", "calli", "cursive", "hand", "brush", "bickham", "sloop", "snell",
        "zapfino", "edwardian", "kunstler", "vivaldi", "vladimir", "corsiva",
        "pristina", "mistral", "freestyle", "parchment", "palace", "french script",
        "great vibes", "dancing", "pacifico", "sacramento", "satisfy", "kaushan",
        "allura", "alex brush", "signature", "italic script", "swash", "chancery",
    )),
    ("展示", (
        "display", "poster", "black", "heavy", "ultra", "impact", "stencil", "deco",
        "copperplate", "engraver", "broadway", "showcard", "playbill", "bebas",
        "oswald", "anton", "abril", "cinzel", "chiller", "jokerman", "bauhaus",
        "magneto", "algerian", "onyx", "wide latin", "title", "headline", "compressed",
    )),
    ("衬线", (
        "serif", "times", "georgia", "garamond", "bodoni", "didot", "baskerville",
        "palatino", "caslon", "cambria", "century", "playfair", "merriweather",
        "lora", "bookman", "book antiqua", "constantia", "rockwell", "clarendon",
        "minion", "sabon", "charter", "eb garamond", "crimson",
        "libre baskerville", "cormorant", "roman", "antiqua", "slab",
    )),
    ("无衬线", (
        "sans", "arial", "helvetica", "calibri", "segoe ui", "inter", "roboto",
        "montserrat", "futura", "gill", "avant", "gotham", "proxima", "lato",
        "open sans", "bahnschrift", "candara", "corbel", "tahoma", "verdana",
        "trebuchet", "franklin", "century gothic", "aptos", "dm sans", "poppins",
        "nunito", "work sans", "grotesk", "grotesque", "gothic", "neo", "ui",
    )),
    ("等宽", ("mono", "consolas", "courier", "code", "menlo", "jetbrains", "fira code", "inconsolata")),
]

FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}

_CMAP_CACHE: dict[tuple[str, int], set[int]] = {}


def check_text_coverage(font_path: str | Path, text: str, idx: int | None = None) -> list[str]:
    """检查指定字体文件是否覆盖给定文本的全部可见字符，返回缺失字符列表（保序去重）。"""
    p = str(Path(font_path))
    fi = 0 if idx is None else int(idx)
    key = (p, fi)
    cmap_keys = _CMAP_CACHE.get(key)
    if cmap_keys is None:
        is_ttc = p.lower().endswith((".ttc", ".otc"))
        tt = None
        try:
            if is_ttc:
                col = TTCollection(p, lazy=True)
                tt = col.fonts[fi if 0 <= fi < len(col.fonts) else 0]
            else:
                tt = TTFont(p, lazy=True)
            cmap = tt.getBestCmap() or {}
            cmap_keys = set(cmap.keys())
        except Exception:
            cmap_keys = set()
        finally:
            try:
                if tt is not None:
                    tt.close()
            except Exception:
                pass
        _CMAP_CACHE[key] = cmap_keys

    missing: list[str] = []
    seen: set[str] = set()
    for ch in text:
        cp = ord(ch)
        if ch.isspace() or cp < 0x20 or cp in (0x200B, 0x200C, 0x200D, 0xFEFF, 0x00A0):
            continue
        if cp not in cmap_keys and ch not in seen:
            seen.add(ch)
            missing.append(ch)
    return missing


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
    typo_zh = typo_en = typo_any = ""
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
            elif r.nameID == 16:
                if r.platformID == 3 and r.langID in (0x0804, 0x0404, 0x0C04):
                    typo_zh = typo_zh or v
                elif r.platformID == 3 and r.langID == 0x0409:
                    typo_en = typo_en or v
                else:
                    typo_any = typo_any or v
    return {
        "family_zh": zh,
        "family_en": en or any_,
        "family_typographic": typo_zh or typo_en or typo_any,
        "subfamily": sub,
        "ps_name": ps,
    }


def measure_charset(tt: TTFont) -> tuple[float, float, set[int]]:
    cmap = tt.getBestCmap() or {}
    cmap_keys = set(cmap.keys())
    probe = list(dict.fromkeys(CJK_PROBE + EXTRA_PROBE))
    sc = sum(1 for ch in probe if ord(ch) in cmap_keys) / max(1, len(probe))
    ascii_ = sum(1 for ch in ASCII_PROBE if ord(ch) in cmap_keys) / len(ASCII_PROBE)
    return round(sc, 3), round(ascii_, 3), cmap_keys


def measure_ink(font_path: str, ttc_index: int | None, cmap_keys: set[int], is_cjk: bool) -> tuple[float, float]:
    """真实渲染测量单字墨量与宽高比。仅挑 cmap 中真实存在的字，杜绝 .notdef 豆腐块。"""
    if Image is None:
        return 0.0, 0.0
    if is_cjk:
        ink_ch = next((c for c in ("诗", "詩", "永", "明", "中") if ord(c) in cmap_keys), "")
        asp_ch = next((c for c in ("国", "國", "回", "日", "中") if ord(c) in cmap_keys), ink_ch)
    else:
        ink_ch = next((c for c in ("H", "M", "A", "E") if ord(c) in cmap_keys), "")
        asp_ch = next((c for c in ("O", "H", "M", "A") if ord(c) in cmap_keys), ink_ch)
    if not ink_ch:
        return 0.0, 0.0

    idx = 0 if ttc_index is None else ttc_index
    try:
        f = ImageFont.truetype(font_path, 180, index=idx)
    except Exception:
        return 0.0, 0.0
    try:
        c = Image.new("L", (420, 420), 255)
        ImageDraw.Draw(c).text((40, 40), ink_ch, font=f, fill=0)
        a = np.asarray(c, dtype=np.uint8)
        ys, xs = np.where(a < 200)
        if len(xs) == 0:
            return 0.0, 0.0
        box = (int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1)
        crop = np.asarray(c.crop(box), dtype=np.float32) / 255.0
        ink = float(1.0 - crop.mean())

        aspect = 0.0
        if asp_ch == ink_ch:
            w = box[2] - box[0]
            h = box[3] - box[1]
            aspect = round(w / h, 3) if h else 0.0
        elif asp_ch:
            c2 = Image.new("L", (420, 420), 255)
            ImageDraw.Draw(c2).text((40, 40), asp_ch, font=f, fill=0)
            a2 = np.asarray(c2, dtype=np.uint8)
            ys2, xs2 = np.where(a2 < 200)
            if len(xs2):
                w = int(xs2.max() - xs2.min() + 1)
                h = int(ys2.max() - ys2.min() + 1)
                aspect = round(w / h, 3) if h else 0.0
        return round(ink, 3), aspect
    except Exception:
        return 0.0, 0.0


def style_tags(names: dict[str, str], ink: float, sc: float, weight: int = 400) -> list[str]:
    blob = " ".join([
        names.get("family_zh", ""),
        names.get("family_en", ""),
        names.get("family_typographic", ""),
        names.get("ps_name", ""),
        names.get("subfamily", ""),
    ]).lower()

    if sc >= 0.35:
        tags = [t for t, keys in CJK_TAG_RULES if any(k in blob for k in keys)]
        # 校准榜单大字：不再把常规体（如思源黑体 Regular / 微软雅黑 Regular）因 ink>=0.32 全打成榜单大字
        is_heavy_ink = (
            (weight >= 700 and ink >= 0.44)
            or (weight >= 600 and ink >= 0.48)
            or (0.52 <= ink <= 0.85)
        )
        if is_heavy_ink and "榜单大字" not in tags:
            tags.append("榜单大字")
        if (0 < ink <= 0.16) or (weight <= 250):
            tags.append("细笔画")
        return list(dict.fromkeys(tags)) or ["未分类"]

    # 西文字体打标：衬线 / 无衬线 / 花体手写 / 展示 / 等宽
    tags = [t for t, keys in LATIN_TAG_RULES if any(k in blob for k in keys)]
    if weight >= 750 and "展示" not in tags and "花体手写" not in tags:
        tags.append("展示")
    if 0 < ink <= 0.16 or weight <= 250:
        tags.append("细笔画")
    if not tags:
        tags.append("无衬线" if weight >= 400 else "衬线")
    tags.append("西文")
    return list(dict.fromkeys(tags))


def best_for(tags: list[str], sc: float, weight: int = 400, ink: float = 0.0) -> str:
    if sc < 0.35:
        return "latin"
    if any(t in tags for t in ("行草飞白", "榜单大字", "印篆", "美术创意")):
        return "hero_title"
    if any(t in tags for t in ("现代宋体", "明代雕版", "工业黑体", "楷书碑帖", "汉隶简牍")):
        if weight <= 400 and 0.0 < ink <= 0.24 and not any(t in tags for t in ("楷书碑帖", "汉隶简牍")):
            return "body_text"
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
        size_kb = 0.0
    for idx, tt in fonts:
        try:
            names = read_names(tt)
            fam = names["family_zh"] or names["family_en"] or names["ps_name"]
            if not fam:
                continue
            sc, ascii_cov, cmap_keys = measure_charset(tt)
            is_cjk = sc >= 0.35
            is_latin = (sc < 0.10) and (ascii_cov >= 0.90)
            if not is_cjk and not is_latin:
                continue
            ink, aspect = measure_ink(str(path), idx, cmap_keys, is_cjk=is_cjk)
            try:
                weight = int(tt["OS/2"].usWeightClass)
            except Exception:
                weight = 400
            try:
                fs_type = int(tt["OS/2"].fsType)
            except Exception:
                fs_type = -1
            tags = style_tags(names, ink, sc, weight=weight)
            out.append({
                "schema_ver": CACHE_SCHEMA_VER,
                "family": fam,
                "family_en": names["family_en"],
                "family_typographic": names["family_typographic"],
                "ps_name": names["ps_name"],
                "style": names["subfamily"],
                "weight": weight,
                "tags": tags,
                "best_for": best_for(tags, sc, weight=weight, ink=ink),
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

def installed_font_dirs() -> list[Path]:
    """仅返回真实已安装的操作系统/用户字体目录（不含 --extra-dir）。"""
    dirs = [
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts",
        Path("/usr/share/fonts"),
        Path.home() / "Library" / "Fonts",
    ]
    return [d for d in dirs if d and d.exists()]


def font_dirs(extra: list[Path]) -> list[Path]:
    dirs = installed_font_dirs()
    for d in extra:
        if d and d.exists():
            dirs.append(d)
    # 去重保序
    seen: set[str] = set()
    uniq: list[Path] = []
    for d in dirs:
        norm = os.path.normcase(str(d.resolve()))
        if norm not in seen:
            seen.add(norm)
            uniq.append(d)
    return uniq


def _is_in_installed_dir(font_path: str, sys_prefixes: list[str]) -> bool:
    try:
        norm = os.path.normcase(str(Path(font_path).resolve()))
    except Exception:
        norm = os.path.normcase(str(font_path))
    return any(norm.startswith(pref) for pref in sys_prefixes)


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


def _cache_entry_valid(items: Any) -> bool:
    if not isinstance(items, list):
        return False
    if not items:
        return True  # 空列表表示该文件上次扫描过（跳过/坏字体），带版本标记才有效
    return all(isinstance(x, dict) and x.get("schema_ver") == CACHE_SCHEMA_VER for x in items)


def build(extra: list[Path], curated_path: Path | None, cache: dict[str, Any],
          jobs: int, verbose: bool) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    curated = load_curated(curated_path)
    if cache.get("__schema_ver__") != CACHE_SCHEMA_VER:
        cache = {"__schema_ver__": CACHE_SCHEMA_VER}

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
        if key in cache and _cache_entry_valid(cache[key]):
            reused += 1
        else:
            todo.append((key, str(p)))

    t0 = time.time()
    results: list[dict[str, Any]] = []
    if todo:
        CHUNK = 300
        done = 0
        for start in range(0, len(todo), CHUNK):
            block = todo[start:start + CHUNK]
            paths = [p for _, p in block]
            try:
                with ProcessPoolExecutor(max_workers=jobs) as ex:
                    outs = list(ex.map(inspect_file, paths, chunksize=4))
            except Exception as exc:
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
        if key in cache and isinstance(cache[key], list):
            results.extend(cache[key])

    # 保留合格的中文字体（cov >= 0.60）与纯西文字体（cov_ascii >= 0.90 且 cov < 0.10）
    filtered: list[dict[str, Any]] = []
    for e in results:
        if e.get("ink", 0.0) <= 0.001:
            continue
        cov = e.get("cov", 0.0)
        asc = e.get("cov_ascii", 0.0)
        if cov >= 0.60 or (asc >= 0.90 and cov < 0.10):
            filtered.append(dict(e))

    if verbose:
        n_cjk = sum(1 for e in filtered if e["cov"] >= 0.60)
        n_lat = sum(1 for e in filtered if e["cov"] < 0.10)
        print(f"扫描 {len(files)} 个字体文件（新解析 {len(todo)}，复用缓存 {reused}），"
              f"有效条目 {len(filtered)}（中文 {n_cjk} / 西文 {n_lat}），用时 {time.time()-t0:.0f}s",
              file=sys.stderr)

    sys_prefixes = [
        os.path.normcase(str(d.resolve())).rstrip("\\/") + os.sep
        for d in installed_font_dirs()
    ]

    # 动态刷新 tags / best_for / gdi（使规则调整无需重扫）
    for e in filtered:
        names = {
            "family_zh": e.get("family", ""),
            "family_en": e.get("family_en", ""),
            "family_typographic": e.get("family_typographic", ""),
            "ps_name": e.get("ps_name", ""),
            "subfamily": e.get("style", ""),
        }
        w = int(e.get("weight", 400))
        tags = style_tags(names, e["ink"], e["cov"], weight=w)
        e["tags"] = tags
        e["best_for"] = best_for(tags, e["cov"], weight=w, ink=e["ink"])
        # gdi 严格判定：仅位于真实已安装系统/用户字体目录内才为 True
        e["gdi"] = _is_in_installed_dir(e["path"], sys_prefixes)

    # 同字族同字重去重：优先保留已安装（gdi=True）、覆盖率高、墨量有效的那条
    best_map: dict[tuple[str, str], dict[str, Any]] = {}
    for e in filtered:
        k = (e["family"], e["style"])
        cur = best_map.get(k)
        score = (int(e["gdi"]), e["cov"], e["cov_ascii"], e["ink"])
        if cur is None or score > (int(cur["gdi"]), cur["cov"], cur["cov_ascii"], cur["ink"]):
            best_map[k] = e
    entries = list(best_map.values())

    for e in entries:
        c = curated.get(e["family"]) or curated.get(e["family"].lower()) or {}
        if c.get("tags"):
            e["tags"] = list(dict.fromkeys(list(c["tags"]) + e["tags"]))
        if c.get("best_for"):
            e["best_for"] = c["best_for"]

    entries.sort(key=lambda e: (
        {"hero_title": 0, "both": 1, "body_text": 2, "latin": 3}.get(e["best_for"], 9),
        e["family"],
    ))
    for n, e in enumerate(entries, 1):
        e["id"] = f"F{n:04d}"
    return entries, cache


def write_markdown(entries: list[dict[str, Any]], path: Path, cur_src: str) -> None:
    n_cjk = sum(1 for e in entries if e["best_for"] != "latin")
    n_lat = sum(1 for e in entries if e["best_for"] == "latin")
    lines = [
        "# 本机字体索引（PPT 复刻用）",
        "",
        f"- 生成时间：{time.strftime('%Y-%m-%d %H:%M')}",
        f"- 条目：**{len(entries)}**（中文 {n_cjk} / 西文 {n_lat}；已装字体 PowerPoint 可直接调用 "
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
        if role == "latin":
            rows = [e for e in entries if e["best_for"] == "latin" and e["cov_ascii"] >= 0.95 and e["ink"] > 0.02]
            rows.sort(key=lambda e: (e["gdi"], e["ink"]), reverse=True)
        else:
            rows = [e for e in entries if e["best_for"] == role and e["cov"] >= 0.95 and e["ink"] > 0.05]
            rows.sort(key=lambda e: (e["gdi"], e["ink"]), reverse=True)
        if not rows:
            continue
        lines.append(f"## {title}（{len(rows)}）")
        lines.append("")
        cov_col = "西文覆盖" if role == "latin" else "中文覆盖"
        lines.append(f"| 调用名 | 标签 | 字重 | 墨量 | 宽高比 | {cov_col} | 状态 | 文件 |")
        lines.append("|---|---|---:|---:|---:|---:|---|---|")
        for e in rows[:40]:
            st = "✅" if e["gdi"] else "⏳"
            cov_val = e["cov_ascii"] if role == "latin" else e["cov"]
            lines.append(
                f'| `{e["family"]}` | {" / ".join(e["tags"][:3])} | {e.get("weight", 400)} | '
                f'{e["ink"]:.2f} | {e["aspect"]:.2f} | {cov_val*100:.0f}% | {st} | {e["file"]} |'
            )
        if len(rows) > 40:
            lines.append(f"| … | 其余 {len(rows)-40} 条见 JSON | | | | | | |")
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------- 查询与样张

def load_index(index_path: Path) -> list[dict[str, Any]]:
    data = json.loads(index_path.read_text(encoding="utf-8"))
    return data.get("fonts", data if isinstance(data, list) else [])


def query(entries: list[dict[str, Any]], *, tag="", role="", search="", min_cov=0.0,
          active_only=False, min_ink=0.0, max_ink=1.0, limit=20) -> list[dict[str, Any]]:
    rows = entries
    if search:
        kw = search.lower()
        rows = [
            e for e in rows
            if kw in e["family"].lower()
            or kw in e.get("family_en", "").lower()
            or kw in e.get("family_typographic", "").lower()
            or kw in e["file"].lower()
            or any(kw in t.lower() for t in e.get("tags", []))
        ]
    if tag:
        rows = [e for e in rows if any(tag in t for t in e.get("tags", []))]
    if role:
        if role == "latin":
            rows = [e for e in rows if e["best_for"] == "latin"]
        else:
            rows = [e for e in rows if e["best_for"] in (role, "both")]
    if min_cov:
        if role == "latin":
            rows = [e for e in rows if e.get("cov_ascii", 0.0) >= min_cov]
        else:
            rows = [e for e in rows if e["cov"] >= min_cov]
    if active_only:
        rows = [e for e in rows if e["gdi"]]
    rows = [e for e in rows if min_ink <= e["ink"] <= max_ink]
    cov_field = "cov_ascii" if role == "latin" else "cov"
    rows = sorted(rows, key=lambda e: (e["gdi"], e.get(cov_field, 0.0), e["ink"]), reverse=True)
    return rows[:limit]


def _pick_ui_font(size: int) -> Any:
    if Image is None:
        return None
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for cand in ("msyh.ttc", "msyh.ttf", "simhei.ttf", "simsun.ttc", "Deng.ttf", "arial.ttf"):
        fp = win / cand
        if fp.exists():
            try:
                return ImageFont.truetype(str(fp), size)
            except Exception:
                continue
    return ImageFont.load_default()


def render_specimen(rows: list[dict[str, Any]], text: str, out: Path,
                    width: int = 1500, row_h: int = 230) -> Path:
    if Image is None:
        raise SystemExit("需要 pillow 才能渲样张")
    img = Image.new("RGB", (width, row_h * len(rows) + 20), (252, 250, 246))
    d = ImageDraw.Draw(img)
    ui_title = _pick_ui_font(24)
    ui_meta = _pick_ui_font(18)
    for i, e in enumerate(rows):
        y = 10 + i * row_h
        d.line([(0, y + row_h - 2), (width, y + row_h - 2)], fill=(228, 222, 210))
        try:
            f = ImageFont.truetype(e["path"], 120, index=0 if e.get("idx") is None else e["idx"])
            d.text((28, y + 36), text, font=f, fill=(24, 20, 16))
        except Exception:
            d.text((28, y + 60), "(无法渲染)", font=ui_title, fill=(160, 160, 160))
        d.text((820, y + 38), f'{e["family"]} · {"/".join(e.get("tags", [])[:3])}', font=ui_title, fill=(50, 44, 36))
        cov_pct = (e.get("cov_ascii", 0.0) if e.get("best_for") == "latin" else e.get("cov", 0.0)) * 100
        d.text(
            (820, y + 86),
            f'role={e.get("best_for")}  w={e.get("weight", 400)}  ink={e["ink"]:.2f}  '
            f'aspect={e["aspect"]:.2f}  cov={cov_pct:.0f}%  {"已激活" if e["gdi"] else "未激活"}',
            font=ui_meta,
            fill=(105, 98, 86),
        )
        d.text((820, y + 126), str(e.get("file", ""))[:60], font=ui_meta, fill=(140, 134, 122))
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "wb") as fp:
        img.save(fp, format="JPEG", quality=92)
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

    curated = args.curated if (args.curated and args.curated.exists()) else None

    # 仅在显式 --build-index 或索引缺失时才全盘扫描；纯查询直接读索引（毫秒级）
    need_build = bool(args.build_index or not index_path.exists())
    if not args.build_index and not index_path.exists() and not args.json:
        print("未发现本机字体索引，先自动扫描建索引（首次约 30-90 秒）……", file=sys.stderr)

    if need_build:
        cache: dict[str, Any] = {}
        if cache_path.exists():
            try:
                cache = json.loads(cache_path.read_text(encoding="utf-8"))
            except Exception:
                cache = {}
        t0 = time.time()
        entries, cache = build(args.extra_dir, curated, cache, args.jobs, verbose=not args.json)
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

        index_path.parent.mkdir(parents=True, exist_ok=True)
        slim = [{
            k: e.get(k) for k in (
                "id", "family", "family_en", "family_typographic", "style", "weight",
                "tags", "best_for", "ink", "aspect", "cov", "cov_ascii",
                "embed_ok", "gdi", "file", "path", "idx",
            )
        } for e in entries]
        index_path.write_text(json.dumps({
            "schema_ver": CACHE_SCHEMA_VER,
            "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "host": os.environ.get("COMPUTERNAME", ""),
            "curated_source": str(curated) if curated else "",
            "count": len(slim),
            "counts_by_role": {
                r: sum(1 for x in slim if x["best_for"] == r)
                for r in ("hero_title", "both", "body_text", "latin")
            },
            "fonts": slim,
        }, ensure_ascii=False, indent=1), encoding="utf-8")
        write_markdown(entries, index_path.with_suffix(".md"),
                       str(curated) if curated else "")
        if not args.json:
            print(f"索引：{index_path}（{len(slim)} 条，{index_path.stat().st_size/1024:.0f} KB）"
                  f" + {index_path.with_suffix('.md').name}　用时 {time.time()-t0:.0f}s")
    else:
        entries = load_index(index_path)

    rows = query(entries, tag=args.tag, role=args.role, search=args.search,
                 min_cov=args.min_cov, active_only=args.active_only,
                 min_ink=args.min_ink, max_ink=args.max_ink, limit=args.limit)
    if args.json:
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        return 0
    print(f"命中 {len(rows)} 条：")
    for e in rows:
        flag = "✅" if e["gdi"] else "⏳"
        cov_val = e.get("cov_ascii", 0.0) if e.get("best_for") == "latin" else e["cov"]
        extra = (f' w={e.get("weight", 400)} ink={e["ink"]:.2f} ratio={e["aspect"]:.2f} cov={cov_val*100:.0f}%'
                 if args.detail else "")
        print(f'  {flag} {e["family"]}  [{" / ".join(e["tags"])}]  {e["best_for"]}{extra}')
    if args.specimen and rows:
        out = args.specimen_out or (index_path.parent / "_font_specimen.jpg")
        print(f"样张：{render_specimen(rows[:8], args.specimen, out)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
