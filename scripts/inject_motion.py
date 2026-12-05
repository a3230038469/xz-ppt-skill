#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
动效注入器：给 blueprint 的 slot 按语义自动配上 motion 与页间过渡。
规则来自「安静文艺」调性：慢、轻、错峰，绝不跳脱。
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

SRC = Path("cases/蓝天小镇/bp_all18.json")
DST = Path("cases/蓝天小镇/bp_motion.json")

bp = json.loads(SRC.read_text(encoding="utf-8"))


def m(preset, dur, delay, decel=0.85):
    return {"preset": preset, "duration_s": dur, "delay_ms": delay, "decel": decel}


for s in bp["slides"]:
    sid = s["slide_id"]
    img_i = 0
    cap_i = 0
    node_i = 0
    ring_i = 0

    for sl in s["slots"]:
        k = sl.get("kind")
        i = sl["slot_id"]

        # 背景与细装饰线永远静止
        if i == "bg" or k == "rect":
            continue

        # P08 过渡页：超大花体用缩放登场，全册唯一
        if sid == "P08" and i == "art":
            sl["motion"] = m("scale_in", 0.9, 0, 0.75)
            continue

        # 花体大标题
        if i in ("art", "art2"):
            delay = 0 if i == "art" else 200
            sl["motion"] = m("silky_rise", 0.65, delay)
            continue

        # 衬线大标
        if i == "title":
            sl["motion"] = m("silky_rise", 0.55, 130)
            continue

        # 技能圆环：依次亮起
        if i.startswith("rg"):
            sl["motion"] = m("scale_in", 0.5, 260 + ring_i * 110, 0.8)
            ring_i += 1
            continue

        # 时间轴节点：顺时间方向长出来
        if re.match(r"^(nd|node_|node_l|node_r)\d*$", i):
            sl["motion"] = m("fade_in", 0.4, 300 + node_i * 110)
            node_i += 1
            continue

        # 卡片
        if k == "round_rect":
            rad = float(sl.get("radius", 0.1))
            if rad >= 0.4:                      # 胶囊按钮/圆环
                sl["motion"] = m("silky_rise", 0.45, 300 + cap_i * 70)
                cap_i += 1
            else:
                sl["motion"] = m("silky_rise", 0.55, 240)
            continue

        # 图片
        if k in ("image", "art_title_png", "decor_asset"):
            sl["motion"] = m("silky_rise", 0.5, 320 + img_i * 90)
            img_i += 1
            continue

        # 正文文字：最后亮，让人先看结构
        if k == "text":
            sl["motion"] = m("fade_in", 0.45, 430)

# 页间过渡：全部淡入，安静
for s in bp["slides"]:
    if s["slide_id"] == "P08":
        s["transition"] = {"type": "fade", "duration_s": 0.7}
    else:
        s["transition"] = {"type": "fade", "duration_s": 0.5}

DST.write_text(json.dumps(bp, ensure_ascii=False, indent=1), encoding="utf-8")

n = sum(1 for s in bp["slides"] for sl in s["slots"] if sl.get("motion"))
print(f"✓ 已为 {n} 个元素注入动效 -> {DST}")
for s in bp["slides"][:4]:
    cnt = sum(1 for sl in s["slots"] if sl.get("motion"))
    print(f"  {s['slide_id']}: {cnt} 个动效元素")
