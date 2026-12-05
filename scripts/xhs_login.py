#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
小红书登录工具（一次性）
=========================
弹出一个浏览器窗口，你在里面扫码登录小红书。
登录态存在 tools/link-intake/.edge_profile/，之后 intake.py 自动复用。

    python xhs_login.py

检测方式：监听小红书页面自身发出的 /user/me 接口，guest=false 才算登录成功。
（不能只看 web_session 是否存在——游客也有这个 cookie）
"""
from __future__ import annotations

import json
import sys
import time
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
PROFILE = HERE / ".edge_profile"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")


def main() -> int:
    from playwright.sync_api import sync_playwright

    PROFILE.mkdir(parents=True, exist_ok=True)
    print("=" * 60)
    print("即将打开浏览器窗口，请在小红书页面里扫码登录。")
    print("登录成功后窗口会提示并自动关闭。")
    print("=" * 60, flush=True)

    state = {"logged": False, "nick": ""}

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE.resolve()),
            channel="msedge",
            headless=False,
            locale="zh-CN",
            user_agent=UA,
            args=["--disable-blink-features=AutomationControlled",
                  "--start-maximized"],
        )
        pg = ctx.pages[0] if ctx.pages else ctx.new_page()

        def on_resp(r):
            u = r.url
            if "/api/sns/web/" in u and u.rstrip("/").endswith("/me"):
                try:
                    d = json.loads(r.text())
                    data = d.get("data") or {}
                    if data.get("guest") is False:
                        state["logged"] = True
                        state["nick"] = data.get("nickname") or data.get("user_id") or ""
                except Exception:  # noqa: BLE001
                    pass

        pg.on("response", on_resp)

        try:
            pg.goto("https://www.xiaohongshu.com/explore",
                    wait_until="domcontentloaded", timeout=60000)
        except Exception as e:  # noqa: BLE001
            print(f"打开小红书失败: {type(e).__name__}: {e}")

        try:
            init_ws = {c["name"]: c["value"] for c in ctx.cookies()}.get("web_session", "")
        except Exception:  # noqa: BLE001
            init_ws = ""

        deadline = time.time() + 600          # 最多等 10 分钟
        last_nudge = time.time()
        while time.time() < deadline:
            if state["logged"]:
                break
            try:
                if pg.is_closed():
                    break
            except Exception:  # noqa: BLE001
                break

            if time.time() - last_nudge > 45:
                try:
                    cur_ws = {c["name"]: c["value"] for c in ctx.cookies()}.get("web_session", "")
                    if cur_ws and cur_ws != init_ws:
                        pg.reload(wait_until="domcontentloaded", timeout=30000)
                        pg.wait_for_timeout(3000)
                    last_nudge = time.time()
                except Exception:  # noqa: BLE001
                    pass
            pg.wait_for_timeout(3000)

        if state["logged"]:
            (PROFILE / ".logged_in").write_text("ok", encoding="utf-8")
            print(f"\n✓ 登录成功！账号：{state['nick'] or '(已登录)'}")
            print(f"  登录态位置：{PROFILE}")
            try:
                pg.wait_for_timeout(1200)
            except Exception:  # noqa: BLE001
                pass
            ctx.close()
            return 0

        print("\n✗ 超时没检测到登录（10 分钟）。")
        print("  可能没扫码，或窗口被关掉了。重新运行本脚本即可。")
        try:
            ctx.close()
        except Exception:  # noqa: BLE001
            pass
        return 1


if __name__ == "__main__":
    sys.exit(main())
