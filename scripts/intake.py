#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
链接摄入器 v1.0
================
抖音 / 小红书 链接 → 无水印视频 / 图集 → 自动落盘
直连 PPT 复刻技能（ppt-template-cloner）的 cases/ 目录结构。

    python intake.py "<链接>"                  # 下到 downloads/
    python intake.py "<链接>" --case "我的案例"  # 下到 cases/我的案例/
    python intake.py "<链接>" --info            # 只看信息不下载

平台能力：
    抖音   零配置、无需登录、1080p（走 douyin-fix 补丁版 yt-dlp）
    小红书 需先跑一次 xhs_login.py 扫码登录（游客看不到笔记内容）
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
WORKSPACE = HERE.parent
DL_ROOT = HERE / "downloads"
CASES_ROOT = WORKSPACE / "cases"
PROFILE = HERE / ".edge_profile"

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

PATCH_YTDLP = "git+https://github.com/viking1304/yt-dlp@douyin-fix"

PLATFORM_HOSTS = {
    "douyin": ("douyin.com", "iesdouyin.com", "amemv.com"),
    "xiaohongshu": ("xiaohongshu.com", "xhslink.com", "xhslink.cn"),
}
SHORT_HOSTS = ("v.douyin.com", "xhslink.com", "xhslink.cn")


def say(msg: str = "") -> None:
    print(msg, flush=True)


def detect_platform(url: str) -> str | None:
    low = url.lower()
    for name, hosts in PLATFORM_HOSTS.items():
        if any(h in low for h in hosts):
            return name
    return None


def resolve_short_url(url: str, timeout: int = 20) -> str:
    if not any(h in url.lower() for h in SHORT_HOSTS):
        return url
    try:
        req = urllib.request.Request(url, headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            final = r.geturl() or url
        say(f"  ↳ 短链解析: {final[:110]}")
        return final
    except Exception as e:  # noqa: BLE001
        say(f"  ⚠ 短链解析失败（{type(e).__name__}），按原样尝试")
        return url


def safe_slug(text: str, limit: int = 60) -> str:
    text = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", text).strip(" ._")
    return (text or "untitled")[:limit]


# ------------------------------------------------------------------ 抖音
def run_douyin(url: str, outdir: Path, info_only: bool) -> tuple[bool, dict]:
    outdir.mkdir(parents=True, exist_ok=True)
    outtmpl = str(outdir / "%(id)s_%(title).50s.%(ext)s")
    cmd = [
        "uvx", "--from", PATCH_YTDLP, "yt-dlp",
        "-o", outtmpl,
        "--no-playlist",
        "--write-info-json",
        "--print", "after_move:filepath",
        "--no-simulate",
    ]
    if info_only:
        cmd += ["--skip-download"]
    cmd.append(url)

    say("[抖音] 调用补丁版 yt-dlp（免 Cookie）…")
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    try:
        r = subprocess.run(cmd, capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=600, env=env)
    except subprocess.TimeoutExpired:
        return False, {"error": "下载超时（>10 分钟）"}
    except FileNotFoundError:
        return False, {"error": "找不到 uvx，请先安装 uv"}

    if r.returncode != 0:
        tail = (r.stderr or r.stdout or "").strip().splitlines()
        return False, {"error": tail[-1][:250] if tail else f"exit={r.returncode}"}

    media_exts = (".mp4", ".webm", ".mkv", ".m4a", ".jpg", ".png")
    paths = [ln.strip().strip('"') for ln in (r.stdout or "").splitlines()
             if ln.strip().strip('"').lower().endswith(media_exts)]
    if not info_only:
        existing = [p for p in paths if Path(p).exists()]
        if not existing:
            existing = [str(p) for p in sorted(outdir.iterdir())
                        if p.is_file() and p.suffix.lower() in media_exts]
        paths = existing
    meta_file = next(iter(outdir.glob("*.info.json")), None)
    meta = {}
    if meta_file:
        try:
            meta = json.loads(meta_file.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            pass
    return True, {"files": paths, "meta": meta}


# ------------------------------------------------------------------ 小红书
def check_xhs_login() -> bool:
    if not PROFILE.exists():
        return False
    marker = PROFILE / ".logged_in"
    return marker.exists()


def run_xhs(url: str, outdir: Path, info_only: bool) -> tuple[bool, dict]:
    if not check_xhs_login():
        return False, {"error": "小红书需要先登录：运行 python xhs_login.py 扫码一次即可"}

    from playwright.sync_api import sync_playwright

    outdir.mkdir(parents=True, exist_ok=True)
    notes: dict = {}
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE.resolve()), channel="msedge", headless=True,
            args=["--disable-blink-features=AutomationControlled"],
            locale="zh-CN", user_agent=UA)

        pg = ctx.new_page()

        def on_resp(r):
            if "/api/sns/web/v1/feed" in r.url or "/api/sns/web/v1/note/" in r.url:
                try:
                    data = json.loads(r.text())
                    if isinstance(data, dict):
                        notes.update(data)
                except Exception:  # noqa: BLE001
                    pass

        pg.on("response", on_resp)
        try:
            pg.goto(url, wait_until="domcontentloaded", timeout=60000)
            pg.wait_for_timeout(6000)
            final_url = pg.url
            title = pg.title()
        except Exception as e:  # noqa: BLE001
            ctx.close()
            return False, {"error": f"打开页面失败: {type(e).__name__}"}

        if "/login" in final_url or "登录" in title:
            ctx.close()
            return False, {"error": "被重定向到登录页，登录态无效，请重跑 xhs_login.py"}

        if "页面不见了" in title:
            ctx.close()
            return False, {"error": "笔记不存在或已删除"}

        # DOM 抓图：优先笔记主体轮播，再退到 notes_pre_post
        dom_imgs: list[str] = []
        try:
            for _ in range(14):                  # 翻页触发懒加载
                pg.keyboard.press("ArrowRight")
                pg.wait_for_timeout(500)
        except Exception:  # noqa: BLE001
            pass

        for sel in (".swiper-slide img, .note-slider img, .media-container img",
                    "img[src*='notes_pre_post']"):
            try:
                got = pg.eval_on_selector_all(
                    sel, "els => [...new Set(els.map(e => e.currentSrc || e.src).filter(Boolean))]")
            except Exception:  # noqa: BLE001
                got = []
            if got and len(got) > len(dom_imgs):
                dom_imgs = got
            if len(dom_imgs) >= 1:
                break

        # 从接口数据里挖 note
        note = None
        for key in ("data", "items"):
            v = notes.get(key)
            if isinstance(v, list):
                for it in v:
                    if isinstance(it, dict) and (it.get("noteCard") or it.get("note_list")):
                        note = it
                        break
            elif isinstance(v, dict):
                nl = v.get("note_list") or v.get("items")
                if nl:
                    note = nl[0]
                    break
        if note is None:
            for it in notes.get("items") or []:
                if isinstance(it, dict):
                    note = it
                    break

        ctx.close()

    # ---- 图片 URL 收集：接口优先，DOM 兜底
    urls: list[str] = []
    card: dict = {}
    if note:
        card = note.get("noteCard") or note
        for key in ("imageList", "image_list", "images"):
            v = card.get(key)
            if isinstance(v, list) and v:
                for img in v:
                    if isinstance(img, dict):
                        u = img.get("urlDefault") or img.get("url") or img.get("url_default")
                        if u:
                            urls.append(u)
                break

    if not urls and dom_imgs:
        urls = [u for u in dom_imgs if "sns-" in u]

    # 去重（按去掉 ! 处理参数后的基址判重，但保留原 URL 用于下载）
    seen, uniq = set(), []
    for u in urls:
        base = u.split("!")[0]
        if base not in seen:
            seen.add(base)
            uniq.append(u)

    if not uniq:
        return False, {"error": "页面上没有找到图片（可能是纯视频笔记，或登录态失效）"}

    if info_only:
        return True, {"meta": {"title": card.get("title") or card.get("displayTitle"),
                               "images": len(uniq)}}

    saved: list[Path] = []
    for i, u in enumerate(uniq, 1):
        for attempt in (u, u.split("!")[0], u.replace("sns-webpic", "sns-img")):
            try:
                data = urllib.request.urlopen(
                    urllib.request.Request(attempt, headers={
                        "User-Agent": UA, "Referer": "https://www.xiaohongshu.com/"}),
                    timeout=45).read()
                if len(data) < 3000:
                    continue
                p2 = outdir / f"{i:02d}.jpg"
                p2.write_bytes(data)
                saved.append(p2)
                break
            except Exception:  # noqa: BLE001
                continue

    if not saved:
        return False, {"error": f"识别到 {len(uniq)} 个图片地址但全部下载失败"}

    return True, {"files": [str(x) for x in saved],
                  "meta": {"title": card.get("title") or card.get("displayTitle"),
                           "count": len(saved)}}


# ------------------------------------------------------------------ 主流程
def main() -> int:
    ap = argparse.ArgumentParser(description="抖音/小红书 链接摄入器")
    ap.add_argument("url")
    ap.add_argument("--case", help="落到 cases/<名称>/（供 PPT 复刻技能直接使用）")
    ap.add_argument("--info", action="store_true", help="只看信息，不下载")
    args = ap.parse_args()

    raw = args.url.strip()
    if not raw.startswith(("http://", "https://")):
        say("✗ 请粘贴完整分享链接（以 http 开头）。")
        return 2

    platform = detect_platform(raw)
    if not platform:
        say("✗ 只支持抖音 / 小红书链接。")
        return 2
    say(f"[平台] {platform}")

    # 小红书必须用带登录态的浏览器跟随跳转；裸 HTTP 会被重定向到登录页
    url = resolve_short_url(raw) if platform == "douyin" else raw
    outdir = (CASES_ROOT / safe_slug(args.case)) if args.case else (DL_ROOT / f"{platform}_{int(time.time())}")

    runner = run_douyin if platform == "douyin" else run_xhs
    ok, res = runner(url, outdir, args.info)

    if not ok:
        say(f"\n✗ 失败：{res.get('error')}")
        return 1

    files = [Path(f) for f in res.get("files", [])]
    meta = res.get("meta") or {}

    if args.info:
        say("\n=== 信息 ===")
        say(f"标题 : {meta.get('title') or '(未取到)'}")
        say(f"时长 : {meta.get('duration')}")
        say(f"尺寸 : {meta.get('width')}x{meta.get('height')}")
        say(f"图片 : {res.get('meta', {}).get('images')}")
        return 0

    # PPT 技能目录整形
    if args.case:
        outdir.mkdir(parents=True, exist_ok=True)
        if platform == "douyin":
            for f in files:
                if f.exists() and f.suffix.lower() == ".mp4":
                    target = outdir / "source_video.mp4"
                    if f.resolve() != target.resolve():
                        shutil.copy2(f, target)
                    say(f"  → {target}")
                    break
        else:
            pagedir = outdir / "02_pages"
            pagedir.mkdir(parents=True, exist_ok=True)
            copied = 0
            for i, f in enumerate(sorted(files), 1):
                if not f.exists():
                    continue
                target = pagedir / f"{i:02d}{f.suffix.lower()}"
                if f.resolve() != target.resolve():
                    shutil.copy2(f, target)
                copied += 1
            if copied:
                say(f"  → {copied} 张图 → {pagedir}")

    say("\n" + "=" * 50)
    say(f"平台   : {platform}")
    say(f"标题   : {(meta.get('title') or '(未取到)')[:56]}")
    if meta.get("duration"):
        say(f"时长   : {meta['duration']:.1f}s  {meta.get('width')}x{meta.get('height')}")
    say(f"文件数 : {len(files)}")
    for f in files[:8]:
        sz = f.stat().st_size / 1024 / 1024 if f.exists() else 0
        say(f"  · {f.name}  ({sz:.1f} MB)")
    say(f"目录   : {outdir}")
    say("=" * 50)

    (outdir / "intake_summary.json").write_text(json.dumps(
        {"platform": platform, "url": url, "meta": meta,
         "files": [str(f) for f in files]}, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
