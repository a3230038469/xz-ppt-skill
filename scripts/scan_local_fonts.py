#!/usr/bin/env python3
"""Scan local Windows and project font directories into a searchable catalog."""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
from typing import Any

from fontTools.ttLib import TTCollection, TTFont

SC_PROBE = (
    "的一是在不了有和人这中大为上个国我以要他时来用们生到作地于出就分对成会可主发年动同工也能下过子说产种面而方后多定行学法所民得经十三之进着等部度家电力里如水化高自二理起小物现实加量都两体制机当使点从业本去把性好应开它合还因由其些然前外天政四日那社义事平形相全表间样与关各重新线内数正心反你明看原又么利比或但质气第向道命此变条只没结解问意建月公无系军很情者最立代想已通并提直题党程展五果料象员革位入常文总次品式活设及管特件长求老头基资边流路级少图山统接知较将组见计别她手角期根论运农指几九区强放决西被干做必战先回则任取据处队南给色光门即保治北造百规热领七海口东导器压志世金增争济阶油思术极交受联什认六共权收证改清己美再采转更单风切打白教速花带安场身车例真务具万每目至达走积示议声报斗完类八离华名确才科张信马节话米整空元况今集温传土许步群广石记需段研界拉林律叫且究观越织装影算低持音众书布复容儿须际商非验连断深难近矿千周委素技备半办青省列习响约支般史感劳便团往酸历市克何除消构府称太准精值号率族维划选标写存候毛亲快效斯院查江型眼王按格养易置派层片始却专状育厂京识适属圆包火住调满县局照参红细引听该铁价严"
)
EXTENDED_PPT_CHARS = "策划汇报答辩视觉动态审美构图节奏留白层级字体质感鲸落桃花"
ASCII_PROBE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"


def _decode_name_record(record: Any) -> str:
    try:
        return record.toUnicode().strip()
    except Exception:
        try:
            return record.string.decode("utf-16-be", errors="ignore").strip()
        except Exception:
            return ""


def _extract_names(tt: TTFont) -> dict[str, str]:
    name_table = tt.get("name")
    if name_table is None:
        return {}
    family_zh = ""
    family_en = ""
    family_any = ""
    subfamily = ""
    ps_name = ""

    for rec in name_table.names:
        val = _decode_name_record(rec)
        if not val:
            continue
        if rec.nameID == 1:
            if rec.platformID == 3 and rec.langID in (0x0804, 0x0404, 0x0C04):
                if not family_zh:
                    family_zh = val
            elif rec.platformID == 3 and rec.langID == 0x0409:
                if not family_en:
                    family_en = val
            elif not family_any:
                family_any = val
        elif rec.nameID == 2 and not subfamily:
            subfamily = val
        elif rec.nameID == 6 and not ps_name:
            ps_name = val

    return {
        "family_zh": family_zh,
        "family_en": family_en or family_any,
        "subfamily": subfamily,
        "ps_name": ps_name,
        "recommended_font_name": family_zh or family_en or family_any or ps_name,
    }


def _classify_style(names: dict[str, str], sc_ratio: float) -> str:
    blob = " ".join(
        [
            names.get("family_zh", ""),
            names.get("family_en", ""),
            names.get("ps_name", ""),
        ]
    ).lower()
    if sc_ratio < 0.35:
        if any(k in blob for k in ("serif", "didone", "garamond", "times", "georgia", "bodoni", "display")):
            return "西文衬线/优雅展示"
        if any(k in blob for k in ("script", "hand", "brush", "italic", "cursive", "signature")):
            return "西文手写/花体"
        return "西文无衬线/数字"
    if any(k in blob for k in ("行书", "草书", "毛笔", "书法", "楷", "八大", "钟齐", "白雨", "凤仪", "马善政", "颜", "碑", "隶", "篆", "brush", "calli", "kaiti", "kai")):
        return "中文书法/楷行"
    if any(k in blob for k in ("宋", "明朝", "song", "mincho", "serif", "思源宋体", "烟波宋", "仿宋", "fangsong")):
        return "中文宋体/衬线"
    if any(k in blob for k in ("圆", "娃娃", "丫丫", "胖", "稚艺", "可爱", "手写", "手札", "卡通", "pop", "comic", "yuan")):
        return "中文创意/圆体/手写"
    if any(k in blob for k in ("黑", "hei", "sans", "gothic", "微软雅黑", "思源黑体", "得意黑", "方正大黑", "pingfang", "noto sans")):
        return "中文现代黑体/无衬线"
    return "中文综合字体"


def _inspect_font_file(path: Path) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    try:
        if path.suffix.lower() == ".ttc":
            ttc = TTCollection(str(path), lazy=True)
            fonts = [(idx, f) for idx, f in enumerate(ttc.fonts)]
        else:
            fonts = [(0, TTFont(str(path), lazy=True))]
    except Exception:
        return results

    probe_chars = list(dict.fromkeys(SC_PROBE + EXTENDED_PPT_CHARS))
    for idx, tt in fonts:
        try:
            names = _extract_names(tt)
            if not names.get("recommended_font_name"):
                continue
            cmap = tt.getBestCmap() or {}
            sc_hit = sum(1 for ch in probe_chars if ord(ch) in cmap)
            sc_ratio = round(sc_hit / len(probe_chars), 3)
            ascii_hit = sum(1 for ch in ASCII_PROBE if ord(ch) in cmap)
            ascii_ratio = round(ascii_hit / len(ASCII_PROBE), 3)
            missing_sample = "".join(ch for ch in EXTENDED_PPT_CHARS if ord(ch) not in cmap)[:12]
            results.append(
                {
                    "path": str(path),
                    "ttc_index": idx if path.suffix.lower() == ".ttc" else None,
                    "family_zh": names["family_zh"],
                    "family_en": names["family_en"],
                    "recommended_font_name": names["recommended_font_name"],
                    "subfamily": names["subfamily"],
                    "style_category": _classify_style(names, sc_ratio),
                    "sc_coverage": sc_ratio,
                    "ascii_coverage": ascii_ratio,
                    "missing_ppt_sample": missing_sample,
                    "size_kb": round(path.stat().st_size / 1024, 1),
                }
            )
        except Exception:
            continue
        finally:
            try:
                tt.close()
            except Exception:
                pass
    return results


def _get_gdi_active_families() -> set[str]:
    """Query font family names currently active in Windows GDI+ (visible to PowerPoint)."""
    import subprocess

    ps = (
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        "Add-Type -AssemblyName System.Drawing; "
        "(New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }"
    )
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
        )
        if res.returncode == 0:
            return {line.strip().lower() for line in res.stdout.splitlines() if line.strip()}
    except Exception:
        pass
    return set()


def scan_fonts(extra_dirs: list[Path]) -> list[dict[str, Any]]:
    font_dirs = [
        Path(r"C:\Windows\Fonts"),
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts",
        *extra_dirs,
    ]
    gdi_active = _get_gdi_active_families()
    seen_paths: set[Path] = set()
    entries: list[dict[str, Any]] = []
    exts = {".ttf", ".otf", ".ttc"}

    for d in font_dirs:
        if not d or not d.exists():
            continue
        for p in sorted(d.rglob("*")):
            if p.is_file() and p.suffix.lower() in exts:
                rp = p.resolve()
                if rp in seen_paths:
                    continue
                seen_paths.add(rp)
                for item in _inspect_font_file(p):
                    candidates = {
                        item["family_zh"].lower(),
                        item["family_en"].lower(),
                        item["recommended_font_name"].lower(),
                    }
                    item["gdi_active"] = bool(gdi_active and (candidates & gdi_active))
                    entries.append(item)
    return entries


def main() -> int:
    parser = argparse.ArgumentParser(description="Scan local fonts for PowerPoint authoring.")
    parser.add_argument("--out-json", type=Path, help="Path to save full JSON catalog.")
    parser.add_argument("--out-md", type=Path, help="Path to save Markdown summary.")
    parser.add_argument("--search", type=str, default="", help="Filter by keyword in name/category.")
    parser.add_argument("--category", type=str, default="", help="Filter by style category.")
    parser.add_argument("--min-sc", type=float, default=0.0, help="Minimum SC coverage ratio (0-1).")
    parser.add_argument("--active-only", action="store_true", help="Only show PowerPoint GDI+ active fonts.")
    parser.add_argument("--extra-dir", type=Path, action="append", default=[], help="Extra font folders.")
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    workspace_fonts = skill_root.parents[2] / "assets" / "fonts"
    skill_fonts = skill_root / "assets" / "fonts"
    extra = [d for d in [skill_fonts, workspace_fonts, *args.extra_dir] if d.exists()]

    entries = scan_fonts(extra)

    if args.out_json:
        args.out_json.parent.mkdir(parents=True, exist_ok=True)
        args.out_json.write_text(json.dumps(entries, ensure_ascii=False, indent=2), encoding="utf-8")

    # Deduplicate display by (recommended_font_name, subfamily)
    by_cat: dict[str, list[dict[str, Any]]] = {}
    for e in entries:
        by_cat.setdefault(e["style_category"], []).append(e)

    if args.out_md:
        args.out_md.parent.mkdir(parents=True, exist_ok=True)
        lines = [
            "# 本机可用字体自动体检目录",
            "",
            f"- 总计扫描字体条目：**{len(entries)}**（含系统字体、用户安装字体及项目内置字体）",
            f"- **PowerPoint 当前立即可用（GDI+ 已激活）条目：** **{sum(1 for e in entries if e.get('gdi_active'))}**",
            f"- 简体中文全覆盖（≥95%）条目：**{sum(1 for e in entries if e['sc_coverage'] >= 0.95)}**",
            "",
            "> 完整机器可读清单见同目录下 `local_fonts_catalog.json`；检索特定风格请运行 `scan_local_fonts.py --search <关键词>`。仅标记 `✅ 已激活` 的字族可直接被本机 PowerPoint 渲染；`⏳ 磁盘未激活` 需先安装到 Windows。",
            "",
        ]
        for cat in [
            "中文书法/楷行",
            "中文宋体/衬线",
            "中文现代黑体/无衬线",
            "中文创意/圆体/手写",
            "中文综合字体",
            "西文衬线/优雅展示",
            "西文手写/花体",
            "西文无衬线/数字",
        ]:
            items = by_cat.get(cat, [])
            if not items:
                continue
            # Unique families per category, preferring gdi_active then highest sc_coverage
            uniq: dict[str, dict[str, Any]] = {}
            for it in items:
                key = it["recommended_font_name"]
                cur = uniq.get(key)
                if cur is None or (it.get("gdi_active", False), it["sc_coverage"]) > (
                    cur.get("gdi_active", False),
                    cur["sc_coverage"],
                ):
                    uniq[key] = it
            lines.append(f"## {cat}（{len(uniq)} 个字族）")
            lines.append("")
            lines.append("| PowerPoint 调用名 (`font.name`) | 状态 | 英文名 | 简体覆盖率 | 字重/样式样本 |")
            lines.append("|---|---|---|---:|---|")
            sorted_keys = sorted(
                uniq.keys(),
                key=lambda k: (not uniq[k].get("gdi_active", False), k),
            )
            for k in sorted_keys[:40]:
                it = uniq[k]
                st = "✅ 已激活" if it.get("gdi_active") else "⏳ 磁盘未激活"
                lines.append(
                    f"| `{it['recommended_font_name']}` | {st} | `{it['family_en']}` | {it['sc_coverage']*100:.0f}% | {it['subfamily']} |"
                )
            if len(uniq) > 40:
                lines.append(f"| ... | | 其余 {len(uniq)-40} 个字族见 JSON 清单 | | |")
            lines.append("")
        args.out_md.write_text("\n".join(lines), encoding="utf-8")

    # Filtered console output
    filtered = entries
    if args.search:
        kw = args.search.lower()
        filtered = [
            e
            for e in filtered
            if kw in e["recommended_font_name"].lower()
            or kw in e["family_en"].lower()
            or kw in e["style_category"].lower()
            or kw in Path(e["path"]).name.lower()
        ]
    if args.category:
        filtered = [e for e in filtered if args.category.lower() in e["style_category"].lower()]
    if args.min_sc > 0:
        filtered = [e for e in filtered if e["sc_coverage"] >= args.min_sc]
    if args.active_only:
        filtered = [e for e in filtered if e.get("gdi_active")]

    print(f"Total scanned: {len(entries)} | Matched: {len(filtered)}")
    seen_print: set[tuple[str, str]] = set()
    for e in filtered:
        key = (e["recommended_font_name"], e["subfamily"])
        if key in seen_print:
            continue
        seen_print.add(key)
        st = "ACTIVE" if e.get("gdi_active") else "DISK_ONLY"
        print(
            f"  [{st}] [{e['style_category']}] {e['recommended_font_name']} ({e['subfamily']}) "
            f"| EN={e['family_en']} | SC={e['sc_coverage']*100:.0f}% | {Path(e['path']).name}"
        )
        if len(seen_print) >= 60:
            print("  ... (truncated at 60 unique entries)")
            break
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
