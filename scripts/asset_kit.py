#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""asset_kit.py —— 标准化视觉资产算子库与清晰度门禁（MIT）

替代每案几十个一次性 Pillow/NumPy/OpenCV 临时脚本，所有生成算子内置硬断言：
  1. check-res   : 输入图/裁切框清晰度门禁（<400px 或 <90 DPI 直接判 MUST_REGENERATE）
  2. seal        : 手刻印章（均匀弧长闭合超椭圆零断口 + fontTools cmap 缺字硬报错 + 深浅底自适应朱/白文 + 自检断言）
  3. calligraphy : 书法大字组（row/stagger/grid2x2/col + 强制透明通道叠加杜绝竖切 + 缺字/裁切/撞字断言）
  4. cutout      : 智能抠图与中式异形蒙版（边缘连通去底保护内部浅色纸面 + 棚拍灰影剥离 + GrabCut 可选 + 海棠花窗/八角/拱形/圆形蒙版）
  5. brush       : 干笔飞白笔刷横带 / 水墨云头数字徽章 / 淡彩宣纸底纹

全程兼容 Windows 中文路径（禁止裸用 cv2.imread/cv2.imwrite），仅依赖 stdlib + PIL/cv2/numpy/fontTools。
"""

from __future__ import annotations

import argparse
import functools
import json
import math
import os
import sys
from pathlib import Path
from typing import Any, Sequence

import cv2
import numpy as np
from fontTools.ttLib import TTFont
from PIL import Image, ImageDraw, ImageFilter, ImageFont

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
SKILL_ROOT = HERE.parent
FONT_INDEX_PATH = SKILL_ROOT / "references" / "font_index.json"

FONT_DIRS = [
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
    Path(os.environ.get("LOCALAPPDATA", os.path.expanduser(r"~\AppData\Local")))
    / "Microsoft" / "Windows" / "Fonts",
]

# 常见古风/诗词/印章/演示高频繁简映射表
TRAD2SIMP: dict[str, str] = {
    "詞": "词", "鈴": "铃", "蟬": "蝉", "傳": "传", "謫": "谪", "長": "长", "風": "风",
    "雲": "云", "詩": "诗", "劍": "剑", "蓮": "莲", "樓": "楼", "萬": "万", "國": "国",
    "韻": "韵", "調": "调", "樂": "乐", "夢": "梦", "離": "离", "別": "别", "畫": "画",
    "書": "书", "藝": "艺", "術": "术", "漢": "汉", "華": "华", "龍": "龙", "鳳": "凤",
    "飛": "飞", "鳴": "鸣", "聽": "听", "聞": "闻", "語": "语", "說": "说", "論": "论",
    "記": "记", "錄": "录", "經": "经", "統": "统", "脈": "脉", "緒": "绪", "結": "结",
    "終": "终", "謝": "谢", "觀": "观", "賞": "赏", "覽": "览", "閱": "阅", "讀": "读",
    "寫": "写", "賦": "赋", "詠": "咏", "聲": "声", "響": "响", "靜": "静", "遠": "远",
    "邊": "边", "際": "际", "歸": "归", "來": "来", "過": "过", "還": "还", "傷": "伤",
    "嘆": "叹", "淚": "泪", "曉": "晓", "殘": "残", "煙": "烟", "霧": "雾", "靄": "霭",
    "闊": "阔", "蘭": "兰", "蘆": "芦", "葉": "叶", "紅": "红", "綠": "绿", "藍": "蓝",
    "黃": "黄", "蒼": "苍", "錦": "锦", "繡": "绣", "寶": "宝", "簾": "帘", "燈": "灯",
    "燭": "烛", "橋": "桥", "關": "关", "棧": "栈", "門": "门", "閣": "阁", "臺": "台",
    "軒": "轩", "齋": "斋", "館": "馆", "園": "园", "陰": "阴", "陽": "阳", "歲": "岁",
    "時": "时", "節": "节", "歷": "历", "雙": "双", "並": "并", "變": "变", "體": "体",
    "譜": "谱", "選": "选", "評": "评", "註": "注", "釋": "释", "題": "题", "額": "额",
    "銘": "铭", "璽": "玺", "興": "兴", "懷": "怀", "憶": "忆", "戀": "恋", "憐": "怜",
    "憂": "忧", "問": "问", "間": "间", "獨": "独", "涼": "凉", "淒": "凄", "慘": "惨",
    "蕭": "萧", "條": "条", "驟": "骤", "塵": "尘", "俠": "侠", "遊": "游", "驛": "驿",
    "騎": "骑", "馬": "马", "鶴": "鹤", "鷗": "鸥", "鷺": "鹭", "鶯": "莺", "魚": "鱼",
    "鳥": "鸟", "獸": "兽", "樹": "树", "楓": "枫", "楊": "杨", "葦": "苇", "蘋": "苹",
    "藥": "药", "蘇": "苏", "處": "处", "斷": "断", "絕": "绝", "續": "续", "繼": "继",
    "榮": "荣", "麗": "丽", "壯": "壮", "氣": "气", "勢": "势", "態": "态", "儀": "仪",
    "禮": "礼", "義": "义", "賢": "贤", "聖": "圣", "禪": "禅", "隱": "隐", "閒": "闲",
    "適": "适", "寧": "宁", "動": "动", "躍": "跃", "騰": "腾", "淵": "渊", "澗": "涧",
    "灣": "湾", "濱": "滨", "嶼": "屿", "島": "岛", "嶺": "岭", "嶽": "岳", "巖": "岩",
    "嵐": "岚", "峽": "峡", "險": "险", "奧": "奥", "靈": "灵", "輝": "辉", "暉": "晖",
    "晝": "昼", "鐘": "钟", "箏": "筝", "簫": "箫", "絃": "弦", "篳": "筚", "鑾": "銮",
    "駕": "驾", "吳": "吴", "貳": "贰", "參": "参", "陸": "陆", "慶": "庆", "賀": "贺",
    "壽": "寿", "祿": "禄", "運": "运", "財": "财", "銀": "银", "鐵": "铁", "銅": "铜",
    "錫": "锡", "鋼": "钢", "鋒": "锋", "銳": "锐", "鎮": "镇", "鎖": "锁", "鏡": "镜",
    "鑑": "鉴", "鑒": "鉴", "覺": "觉", "誠": "诚", "謙": "谦", "謹": "谨", "寬": "宽",
    "廣": "广", "達": "达", "順": "顺", "暢": "畅", "揚": "扬", "頌": "颂", "讚": "赞",
    "譽": "誉", "燦": "灿", "爛": "烂", "紋": "纹", "織": "织", "繪": "绘", "裝": "装",
    "飾": "饰", "創": "创", "製": "制", "築": "筑", "構": "构", "設": "设", "計": "计",
    "劃": "划", "業": "业", "務": "务", "產": "产", "濟": "济", "貿": "贸", "廠": "厂",
    "網": "网", "絡": "络", "訊": "讯", "數": "数", "據": "据", "機": "机", "電": "电",
    "腦": "脑", "軟": "软", "資": "资", "學": "学", "習": "习", "師": "师", "講": "讲",
    "報": "报", "總": "总", "匯": "汇", "誌": "志", "紀": "纪", "議": "议", "證": "证",
    "實": "实", "驗": "验", "檢": "检", "測": "测", "審": "审", "準": "准", "確": "确",
    "嚴": "严", "細": "细", "緻": "致", "東": "东", "車": "车", "無": "无", "開": "开",
    "見": "见", "貝": "贝", "頁": "页", "飛": "飞", "頭": "头", "點": "点", "齊": "齐",
    "齋": "斋", "舊": "旧", "與": "与", "為": "为", "從": "从", "眾": "众", "會": "会",
    "發": "发", "當": "当", "後": "后", "裏": "里", "裡": "里", "復": "复", "複": "复",
    "對": "对", "將": "将", "專": "专", "尋": "寻", "導": "导", "層": "层", "屬": "属",
    "歲": "岁", "嶺": "岭", "歸": "归", "應": "应", "張": "张", "強": "强", "彈": "弹",
    "當": "当", "錄": "录", "歸": "归", "愛": "爱", "戰": "战", "戲": "戏", "執": "执",
    "揚": "扬", "換": "换", "損": "损", "攜": "携", "擺": "摆", "敵": "敌", "數": "数",
    "斬": "斩", "斷": "断", "無": "无", "時": "时", "晝": "昼", "暫": "暂", "暢": "畅",
    "會": "会", "條": "条", "來": "来", "極": "极", "構": "构", "標": "标", "樣": "样",
    "權": "权", "歡": "欢", "歲": "岁", "歷": "历", "歸": "归", "氣": "气", "決": "决",
    "沒": "没", "濟": "济", "滿": "满", "漢": "汉", "濃": "浓", "澤": "泽", "溫": "温",
    "滅": "灭", "準": "准", "滯": "滞", "演": "演", "漫": "漫", "潑": "泼", "潔": "洁",
    "潤": "润", "濤": "涛", "濱": "滨", "無": "无", "煙": "烟", "煥": "焕", "熱": "热",
    "燈": "灯", "燭": "烛", "營": "营", "爍": "烁", "愛": "爱", "爭": "争", "爲": "为",
    "爾": "尔", "狀": "状", "獨": "独", "獻": "献", "環": "环", "現": "现", "瑣": "琐",
    "瑤": "瑶", "產": "产", "異": "异", "畫": "画", "當": "当", "發": "发", "蓋": "盖",
    "盡": "尽", "監": "监", "盤": "盘", "盧": "卢", "眾": "众", "睜": "睁", "矚": "瞩",
    "矯": "矫", "研": "研", "硯": "砚", "碑": "碑", "確": "确", "碼": "码", "礎": "础",
    "禮": "礼", "禪": "禅", "稱": "称", "積": "积", "穩": "稳", "窮": "穷", "窺": "窥",
    "競": "竞", "筆": "笔", "築": "筑", "簡": "简", "簫": "箫", "簽": "签", "簾": "帘",
    "類": "类", "純": "纯", "紙": "纸", "級": "级", "紛": "纷", "素": "素", "細": "细",
    "終": "终", "組": "组", "結": "结", "絕": "绝", "絡": "络", "給": "给", "統": "统",
    "絲": "丝", "經": "经", "綜": "综", "綠": "绿", "維": "维", "綱": "纲", "網": "网",
    "綿": "绵", "緊": "紧", "緒": "绪", "線": "线", "締": "缔", "編": "编", "緩": "缓",
    "緯": "纬", "練": "练", "緣": "缘", "縈": "萦", "縛": "缚", "縣": "县", "縱": "纵",
    "繁": "繁", "織": "织", "繞": "绕", "繡": "绣", "繪": "绘", "繩": "绳", "繼": "继",
    "續": "续", "纏": "缠", "纖": "纤", "羅": "罗", "羈": "羁", "義": "义", "習": "习",
    "翠": "翠", "翻": "翻", "翼": "翼", "耀": "耀", "肅": "肃", "勝": "胜", "脈": "脉",
    "脫": "脱", "臨": "临", "臺": "台", "與": "与", "興": "兴", "舉": "举", "舊": "旧",
    "艙": "舱", "艦": "舰", "藝": "艺", "節": "节", "範": "范", "華": "华", "萬": "万",
    "葉": "叶", "著": "着", "蒼": "苍", "蓋": "盖", "蓮": "莲", "夢": "梦", "蕭": "萧",
    "薩": "萨", "藍": "蓝", "藏": "藏", "蘇": "苏", "蘭": "兰", "處": "处", "號": "号",
    "虧": "亏", "蟬": "蝉", "蟲": "虫", "融": "融", "衛": "卫", "衝": "冲", "補": "补",
    "裝": "装", "裏": "里", "製": "制", "複": "复", "襲": "袭", "見": "见", "規": "规",
    "視": "视", "覽": "览", "覺": "觉", "觀": "观", "觸": "触", "解": "解", "計": "计",
    "訂": "订", "訊": "讯", "記": "记", "訪": "访", "設": "设", "許": "许", "訴": "诉",
    "評": "评", "詞": "词", "詠": "咏", "試": "试", "詩": "诗", "話": "话", "詳": "详",
    "該": "该", "誇": "夸", "認": "认", "誓": "誓", "誕": "诞", "語": "语", "誠": "诚",
    "誤": "误", "說": "说", "誰": "谁", "課": "课", "誼": "谊", "調": "调", "談": "谈",
    "請": "请", "論": "论", "諸": "诸", "諺": "谚", "諾": "诺", "謀": "谋", "謁": "谒",
    "謂": "谓", "謎": "谜", "謝": "谢", "謠": "谣", "謹": "谨", "證": "证", "識": "识",
    "譜": "谱", "警": "警", "譯": "译", "議": "议", "護": "护", "譽": "誉", "讀": "读",
    "變": "变", "讓": "让", "讚": "赞", "貞": "贞", "負": "负", "財": "财", "貢": "贡",
    "貧": "贫", "貨": "货", "販": "贩", "貪": "贪", "貫": "贯", "責": "责", "貴": "贵",
    "買": "买", "貸": "贷", "費": "费", "貼": "贴", "貽": "贻", "貿": "贸", "賀": "贺",
    "資": "资", "賈": "贾", "賦": "赋", "質": "质", "賞": "赏", "賢": "贤", "賣": "卖",
    "賴": "赖", "贈": "赠", "贊": "赞", "贏": "赢", "趕": "赶", "趙": "赵", "趨": "趋",
    "跡": "迹", "踐": "践", "踴": "踊", "躍": "跃", "蹤": "踪", "軌": "轨", "軍": "军",
    "軒": "轩", "軟": "软", "較": "较", "載": "载", "輔": "辅", "輕": "轻", "輝": "辉",
    "輩": "辈", "輪": "轮", "輯": "辑", "輸": "输", "轉": "转", "轍": "辙", "辭": "辞",
    "辯": "辩", "農": "农", "迎": "迎", "這": "这", "通": "通", "連": "连", "進": "进",
    "遊": "游", "運": "运", "過": "过", "達": "达", "違": "违", "遙": "遥", "遠": "远",
    "適": "适", "遲": "迟", "遷": "迁", "選": "选", "遺": "遗", "邁": "迈", "還": "还",
    "邊": "边", "邏": "逻", "郵": "邮", "鄭": "郑", "鄰": "邻", "醉": "醉", "醒": "醒",
    "釋": "释", "釐": "厘", "重": "重", "野": "野", "金": "金", "釘": "钉", "針": "针",
    "釣": "钓", "鈴": "铃", "銀": "银", "銅": "铜", "銘": "铭", "銳": "锐", "銷": "销",
    "鋒": "锋", "鋼": "钢", "錄": "录", "錦": "锦", "錫": "锡", "錯": "错", "錢": "钱",
    "鍊": "炼", "鎮": "镇", "鏡": "镜", "鐘": "钟", "鐵": "铁", "鑄": "铸", "鑑": "鉴",
    "長": "长", "門": "门", "閃": "闪", "閉": "闭", "開": "开", "閏": "闰", "閒": "闲",
    "間": "间", "閔": "闵", "閘": "闸", "閣": "阁", "閱": "阅", "闊": "阔", "關": "关",
    "闡": "阐", "陸": "陆", "陽": "阳", "陰": "阴", "陳": "陈", "陶": "陶", "陷": "陷",
    "隊": "队", "階": "阶", "際": "际", "隨": "随", "險": "险", "隱": "隐", "隻": "只",
    "雄": "雄", "雅": "雅", "集": "集", "雙": "双", "雜": "杂", "雞": "鸡", "離": "离",
    "難": "难", "雲": "云", "電": "电", "靈": "灵", "靜": "静", "響": "响", "頁": "页",
    "頂": "顶", "項": "项", "順": "顺", "須": "须", "頌": "颂", "預": "预", "領": "领",
    "頭": "头", "頻": "频", "顆": "颗", "題": "题", "額": "额", "顏": "颜", "願": "愿",
    "顛": "颠", "類": "类", "顧": "顾", "顯": "显", "風": "风", "颯": "飒", "飄": "飘",
    "飛": "飞", "飯": "饭", "飲": "饮", "飾": "饰", "養": "养", "餘": "余", "館": "馆",
    "馬": "马", "馭": "驭", "馳": "驰", "驅": "驱", "駐": "驻", "駕": "驾", "駿": "骏",
    "騎": "骑", "騙": "骗", "騷": "骚", "驟": "骤", "驗": "验", "驚": "惊", "驛": "驿",
    "體": "体", "髮": "发", "鬱": "郁", "魅": "魅", "魂": "魂", "魚": "鱼", "魯": "鲁",
    "鮮": "鲜", "鯉": "鲤", "鯨": "鲸", "鳥": "鸟", "鳳": "凤", "鳴": "鸣", "鴉": "鸦",
    "鴨": "鸭", "鴻": "鸿", "鵝": "鹅", "鵬": "鹏", "鶴": "鹤", "鶯": "莺", "鷗": "鸥",
    "鷺": "鹭", "麗": "丽", "麥": "麦", "麵": "面", "黃": "黄", "點": "点", "黨": "党",
    "齊": "齐", "齋": "斋", "齒": "齿", "齡": "龄", "龍": "龙", "龜": "龟",
}
SIMP2TRAD: dict[str, str] = {}
for _t, _s in TRAD2SIMP.items():
    if _s not in SIMP2TRAD and _s != _t:
        SIMP2TRAD[_s] = _t


# ============================================================================
# 基础 I/O、颜色与字体 cmap 工具
# ============================================================================

def imread_unicode(path: str | Path, flags: int = cv2.IMREAD_UNCHANGED) -> np.ndarray:
    """Windows 中文路径安全读图（绝不裸调 cv2.imread）。"""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"图像不存在: {p}")
    buf = np.fromfile(str(p), dtype=np.uint8)
    img = cv2.imdecode(buf, flags)
    if img is None:
        raise ValueError(f"无法解码图像: {p}")
    return img


def imwrite_unicode(path: str | Path, img: np.ndarray) -> Path:
    """Windows 中文路径安全写图（绝不裸调 cv2.imwrite）。"""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    ext = p.suffix.lower() or ".png"
    ok, encoded = cv2.imencode(ext, img)
    if not ok:
        raise RuntimeError(f"编码图像失败: {p}")
    p.write_bytes(encoded.tobytes())
    return p


def parse_hex(hex_str: str) -> tuple[int, int, int]:
    h = (hex_str or "#000000").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        raise ValueError(f"无效颜色 HEX: {hex_str}")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def relative_luminance(rgb: tuple[int, int, int]) -> float:
    def _lin(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
    l1, l2 = relative_luminance(c1), relative_luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


@functools.lru_cache(maxsize=128)
def get_font_cmap(font_path: str, font_number: int = 0) -> frozenset[int]:
    p = Path(font_path)
    kw: dict[str, Any] = {"lazy": True}
    if p.suffix.lower() in (".ttc", ".otc"):
        kw["fontNumber"] = font_number
    with TTFont(str(p), **kw) as tt:
        cmap = tt.getBestCmap() or {}
        return frozenset(cmap.keys())


def check_text_coverage(font_path: str | Path, text: str, font_number: int = 0) -> list[str]:
    cmap = get_font_cmap(str(Path(font_path)), font_number)
    missing: list[str] = []
    seen: set[str] = set()
    for ch in text:
        if ch.isspace() or ch in seen:
            continue
        if ord(ch) not in cmap:
            missing.append(ch)
            seen.add(ch)
    return missing


@functools.lru_cache(maxsize=1)
def _scan_system_font_names() -> list[tuple[Path, str]]:
    entries: list[tuple[Path, str]] = []
    # 1) 优先从 font_index.json 读（速度快、覆盖全）
    if FONT_INDEX_PATH.exists():
        try:
            data = json.loads(FONT_INDEX_PATH.read_text(encoding="utf-8"))
            items = data.get("fonts") if isinstance(data, dict) else data
            if isinstance(items, list):
                for item in items:
                    fp = item.get("path") or item.get("file")
                    if fp and Path(fp).exists():
                        names = " ".join(
                            str(item.get(k) or "")
                            for k in ("family", "family_typographic", "name", "filename")
                        )
                        entries.append((Path(fp), names.lower()))
        except Exception:
            pass
    # 2) 系统字体目录兜底
    seen = {e[0].resolve() for e in entries}
    for d in FONT_DIRS:
        if not d.exists():
            continue
        for ext in ("*.ttf", "*.otf", "*.ttc", "*.TTF", "*.OTF", "*.TTC"):
            for p in d.glob(ext):
                rp = p.resolve()
                if rp in seen:
                    continue
                seen.add(rp)
                label = p.stem.lower()
                try:
                    kw: dict[str, Any] = {"lazy": True}
                    if p.suffix.lower() in (".ttc", ".otc"):
                        kw["fontNumber"] = 0
                    with TTFont(str(p), **kw) as tt:
                        parts = [label]
                        for rec in tt["name"].names:
                            if rec.nameID in (1, 4, 16):
                                try:
                                    parts.append(rec.toUnicode().lower())
                                except Exception:
                                    pass
                        label = " ".join(dict.fromkeys(parts))
                except Exception:
                    pass
                entries.append((p, label))
    return entries


def resolve_font(spec: str | Path | None = None, fallbacks: Sequence[str] = ()) -> Path:
    """按路径、文件名或字族关键字解析本机字体，解决 Windows 中文文件名编码坑。"""
    queries: list[str] = []
    if spec is not None and str(spec).strip():
        p = Path(str(spec))
        if p.exists():
            return p
        queries.append(str(spec).strip())
    queries.extend(fallbacks)

    entries = None
    for q in queries:
        # 1) 若像文件名，先在系统字体目录精确查
        if any(q.lower().endswith(ext) for ext in (".ttf", ".otf", ".ttc")):
            for d in FONT_DIRS:
                cand = d / q
                if cand.exists():
                    return cand
        # 2) 按字体索引与字族关键字在已扫描库中按优先级匹配
        if entries is None:
            entries = _scan_system_font_names()
        ql = q.lower()
        for p, _ in entries:
            if p.name.lower() == ql or p.stem.lower() == ql:
                return p
        for p, label in entries:
            if ql in label:
                return p
    raise FileNotFoundError(f"未在本机找到匹配字体: spec={spec!r}, fallbacks={list(fallbacks)}")


def _pick_seal_text(text: str, font_path: Path, prefer_trad: bool = False) -> tuple[str, list[str]]:
    """逐字校验 cmap；优先保留原字或按繁简自动转换，若仍缺失则直接 raise ValueError。"""
    cmap = get_font_cmap(str(font_path))
    out_chars: list[str] = []
    conversions: list[str] = []
    missing: list[str] = []

    for ch in text:
        if ch.isspace():
            continue
        if prefer_trad:
            order = [SIMP2TRAD.get(ch, ch), ch, TRAD2SIMP.get(ch, ch)]
        else:
            order = [ch, TRAD2SIMP.get(ch, ch), SIMP2TRAD.get(ch, ch)]
        chosen = None
        for cand in dict.fromkeys(order):
            if ord(cand) in cmap:
                chosen = cand
                break
        if chosen is None:
            missing.append(ch)
        else:
            if chosen != ch:
                conversions.append(f"{ch}->{chosen}")
            out_chars.append(chosen)

    if missing:
        raise ValueError(
            f"字体 '{font_path.name}' 缺失字符 {missing}（原文本 '{text}'，已尝试繁简映射仍无字形，拒绝静默输出空白）"
        )
    if not out_chars:
        raise ValueError("印章文本不能为空")
    return "".join(out_chars), conversions


def _smooth_noise(w: int, h: int, sigma: float, seed: int) -> np.ndarray:
    rng = np.random.default_rng(seed)
    a = (rng.random((h, w)) * 255).astype(np.uint8)
    im = Image.fromarray(a, "L").filter(ImageFilter.GaussianBlur(sigma))
    return np.asarray(im, dtype=np.float32) / 255.0


# ============================================================================
# 1. check-res：输入清晰度门禁
# ============================================================================

def resolution_gate(
    image_path: str | Path,
    box_w_in: float,
    box_h_in: float,
    crop_box: tuple[int, int, int, int] | None = None,
    min_width_px: int = 400,
    min_dpi: float = 90.0,
) -> dict[str, Any]:
    """检查参考图/裁切框是否达到最低可用清晰度；不达标直接返回 MUST_REGENERATE。"""
    p = Path(image_path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在: {p}")
    with Image.open(p) as im:
        full_w, full_h = im.size

    if crop_box is not None:
        x0, y0, x1, y1 = crop_box
        src_w, src_h = max(0, x1 - x0), max(0, y1 - y0)
    else:
        src_w, src_h = full_w, full_h

    if src_w <= 0 or src_h <= 0:
        raise ValueError(f"无效源图/裁切尺寸: {src_w}x{src_h}")
    if box_w_in <= 0 or box_h_in <= 0:
        raise ValueError(f"无效目标槽尺寸: {box_w_in}x{box_h_in} in")

    dpi_x = src_w / box_w_in
    dpi_y = src_h / box_h_in
    eff_dpi = min(dpi_x, dpi_y)
    target_px_w = box_w_in / 13.333 * 1920.0
    target_px_h = box_h_in / 7.5 * 1080.0
    upscale = max(target_px_w / src_w, target_px_h / src_h)

    reasons: list[str] = []
    if src_w < min_width_px:
        reasons.append(f"源宽 {src_w}px < 最低门禁 {min_width_px}px")
    if eff_dpi < min_dpi:
        reasons.append(f"等效落位清晰度 {eff_dpi:.1f} DPI < 最低门禁 {min_dpi:.0f} DPI")

    if reasons:
        status = "MUST_REGENERATE"
        ok = False
        action = "严禁硬裁放大低清截图，请改用 AI 原创生图或 asset_kit 矢量/程序化资产"
    elif eff_dpi < 150.0:
        status = "WARN_LOW_RES"
        ok = True
        action = "清晰度勉强可用（90-150 DPI），建议优先使用更高清原图或生图替代"
    else:
        status = "PASS"
        ok = True
        action = "清晰度达标，可安全使用"

    return {
        "file": str(p),
        "full_px": [full_w, full_h],
        "source_px": [src_w, src_h],
        "box_in": [round(box_w_in, 3), round(box_h_in, 3)],
        "effective_dpi": round(eff_dpi, 1),
        "dpi_xy": [round(dpi_x, 1), round(dpi_y, 1)],
        "upscale_factor_1080p": round(upscale, 2),
        "status": status,
        "ok": ok,
        "reasons": reasons,
        "recommendation": action,
    }


def measure_reference(
    image_path: str | Path,
    canvas_w_in: float = 13.333,
    canvas_h_in: float = 7.5,
) -> dict[str, Any]:
    """探测参考单页截图的几何拓扑、垂落边界、象限密度与多边形切边顶点（换算为英寸）。"""
    p = Path(image_path)
    bgr = imread_unicode(p, cv2.IMREAD_COLOR)
    rgb = cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)
    H_full, W_full = rgb.shape[:2]

    work_w = min(640, W_full)
    work_h = max(1, int(round(H_full * work_w / max(1, W_full))))
    small = cv2.resize(rgb, (work_w, work_h), interpolation=cv2.INTER_AREA)

    # 1) 估计底色（四边众数）与前 5 主色
    b = max(4, min(14, work_h // 30))
    border = np.concatenate([
        small[:b].reshape(-1, 3), small[-b:].reshape(-1, 3),
        small[:, :b].reshape(-1, 3), small[:, -b:].reshape(-1, 3),
    ], axis=0)
    q_b = (border // 8) * 8 + 4
    vals_b, cnts_b = np.unique(q_b.reshape(-1, 3), axis=0, return_counts=True)
    bg_rgb = vals_b[int(np.argmax(cnts_b))].astype(np.float32)
    bg_hex = "#{:02X}{:02X}{:02X}".format(int(bg_rgb[0]), int(bg_rgb[1]), int(bg_rgb[2]))

    q_all = (small.reshape(-1, 3) // 16) * 16 + 8
    vals_a, cnts_a = np.unique(q_all, axis=0, return_counts=True)
    top_idx = np.argsort(-cnts_a)[:5]
    palette_top5 = [
        {
            "hex": "#{:02X}{:02X}{:02X}".format(int(vals_a[i][0]), int(vals_a[i][1]), int(vals_a[i][2])),
            "pct": round(float(cnts_a[i]) / max(1, work_w * work_h) * 100.0, 1),
        }
        for i in top_idx
    ]

    # 2) 前景掩膜
    diff = np.linalg.norm(small.astype(np.float32) - bg_rgb[None, None, :], axis=2)
    fg = (diff > 22.0).astype(np.uint8)
    fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))

    # 3) 5 条 X 轴竖带的前景上下延展（英寸）
    band_extents: list[dict[str, Any]] = []
    for x_pct in (0.10, 0.30, 0.50, 0.70, 0.90):
        cx = int(round(x_pct * work_w))
        x0 = max(0, cx - max(4, int(work_w * 0.04)))
        x1 = min(work_w, cx + max(4, int(work_w * 0.04)))
        band = fg[:, x0:x1]
        row_has = band.mean(axis=1) > 0.15
        ys = np.where(row_has)[0]
        if len(ys):
            top_in = round(float(ys[0]) / work_h * canvas_h_in, 2)
            bot_in = round(float(ys[-1] + 1) / work_h * canvas_h_in, 2)
        else:
            top_in, bot_in = None, None
        band_extents.append({
            "x_pct": x_pct,
            "x_in": round(x_pct * canvas_w_in, 2),
            "top_y_in": top_in,
            "bottom_y_in": bot_in,
            "coverage_pct": round(float(band.mean()) * 100.0, 1),
        })

    # 4) 2x2 与 3x3 象限占用率
    def _grid_occ(rows_n: int, cols_n: int) -> list[list[float]]:
        out_g: list[list[float]] = []
        for r in range(rows_n):
            r0, r1 = int(r * work_h / rows_n), int((r + 1) * work_h / rows_n)
            row_vals = []
            for c in range(cols_n):
                c0, c1 = int(c * work_w / cols_n), int((c + 1) * work_w / cols_n)
                row_vals.append(round(float(fg[r0:r1, c0:c1].mean()) * 100.0, 1))
            out_g.append(row_vals)
        return out_g

    # 5) 最大前景连通块边界多边形简化（判断几何折面 vs 有机曲线）
    n_cc, _, stats, cents = cv2.connectedComponentsWithStats(fg, connectivity=8)
    focal_blocks: list[dict[str, Any]] = []
    if n_cc >= 2:
        order = np.argsort(-stats[1:, cv2.CC_STAT_AREA])[:8] + 1
        total_px = float(work_w * work_h)
        for cid in order:
            area_px = int(stats[cid, cv2.CC_STAT_AREA])
            if area_px < total_px * 0.004:
                continue
            bx = int(stats[cid, cv2.CC_STAT_LEFT])
            by = int(stats[cid, cv2.CC_STAT_TOP])
            bw = int(stats[cid, cv2.CC_STAT_WIDTH])
            bh = int(stats[cid, cv2.CC_STAT_HEIGHT])
            focal_blocks.append({
                "x_in": round(bx / work_w * canvas_w_in, 2),
                "y_in": round(by / work_h * canvas_h_in, 2),
                "w_in": round(bw / work_w * canvas_w_in, 2),
                "h_in": round(bh / work_h * canvas_h_in, 2),
                "cx_in": round(float(cents[cid][0]) / work_w * canvas_w_in, 2),
                "cy_in": round(float(cents[cid][1]) / work_h * canvas_h_in, 2),
                "area_pct": round(area_px / total_px * 100.0, 1),
            })

    edge_polygon_hint: dict[str, Any] = {"shape_class": "none", "vertices_in": []}
    contours, _ = cv2.findContours(fg, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if contours:
        main_cnt = max(contours, key=cv2.contourArea)
        peri = cv2.arcLength(main_cnt, True)
        if peri > 20:
            approx = cv2.approxPolyDP(main_cnt, 0.012 * peri, True)
            verts_in = [
                [round(float(pt[0][0]) / work_w * canvas_w_in, 2),
                 round(float(pt[0][1]) / work_h * canvas_h_in, 2)]
                for pt in approx
            ]
            shape_cls = "geometric_polygon" if len(verts_in) <= 10 else "organic_curve"
            edge_polygon_hint = {
                "shape_class": shape_cls,
                "vertex_count": len(verts_in),
                "vertices_in": verts_in[:20],
            }

    return {
        "file": str(p),
        "source_px": [W_full, H_full],
        "canvas_in": [canvas_w_in, canvas_h_in],
        "bg_hex": bg_hex,
        "palette_top5": palette_top5,
        "band_extents_in": band_extents,
        "quadrant_occupancy_2x2": _grid_occ(2, 2),
        "quadrant_occupancy_3x3": _grid_occ(3, 3),
        "edge_polygon_hint": edge_polygon_hint,
        "focal_blocks_in": focal_blocks,
    }


# ============================================================================
# 2. seal：手刻印章（闭合零断口 + cmap 硬校验 + 深浅底自适应 + 自检断言）
# ============================================================================

SEAL_FONT_PRESETS: dict[str, tuple[str, ...]] = {
    "zhuan": (
        "汉仪粗篆繁", "HYCuZhuanF", "汉仪篆书繁", "方正小篆体",
        "王漢宗印篆體-免費商用", "金梅印篆字國際碼", "崇羲篆體",
        "苏新诗古印宋简", "STXINGKA.TTF",
    ),
    "gu_yin": ("苏新诗古印宋简", "方正清刻本悦宋简体", "STSONG.TTF"),
    "kai": ("STXINGKA.TTF", "华文行楷", "STKAITI.TTF", "楷体"),
    "script": ("FZHCJW.ttf", "叶根友毛笔行书", "STXINGKA.TTF", "行楷"),
    "song": ("STSONG.TTF", "方正清刻本悦宋简体", "思源宋体", "宋体"),
}


def _draw_seal_shape_mask(
    W: int, H: int, inset: float, shape: str, stroke_w: float | None = None
) -> Image.Image:
    """绘制平直硬朗的金石印章轮廓（方印/竖印微圆角矩形，或腰圆印椭圆）。"""
    m = Image.new("L", (W, H), 0)
    d = ImageDraw.Draw(m)
    x0, y0 = int(round(inset)), int(round(inset))
    x1, y1 = int(round(W - inset)), int(round(H - inset))
    rad = max(4, int(round(min(W, H) * 0.055)))

    if shape == "oval":
        if stroke_w is None:
            d.ellipse([x0, y0, x1, y1], fill=255)
        else:
            d.ellipse([x0, y0, x1, y1], outline=255, width=max(4, int(round(stroke_w))))
    else:
        if stroke_w is None:
            d.rounded_rectangle([x0, y0, x1, y1], radius=rad, fill=255)
        else:
            d.rounded_rectangle([x0, y0, x1, y1], radius=rad, outline=255, width=max(4, int(round(stroke_w))))
    return m


def _apply_stone_carve_wear(mask_im: Image.Image, W: int, H: int, seed: int, keep_connected: bool = False) -> np.ndarray:
    """给印章边缘施加轻微石刻刀锋肌理（无毛毛虫珠串感），返回 0..1 float 掩膜。"""
    arr = np.asarray(mask_im, dtype=np.float32) / 255.0
    # 轻微平滑抗锯齿后用高频局部噪声做石刻微糙边
    blur = np.asarray(mask_im.filter(ImageFilter.GaussianBlur(1.2)), dtype=np.float32) / 255.0
    n_fine = _smooth_noise(W, H, max(1.6, min(W, H) / 140.0), seed + 17)
    n_coarse = _smooth_noise(W, H, max(4.0, min(W, H) / 38.0), seed + 23)
    edge_band = (blur > 0.05) & (blur < 0.96)
    jitter = (n_fine - 0.5) * 0.34 + (n_coarse - 0.5) * 0.24
    out = np.where(edge_band, np.clip((blur - 0.45 + jitter) * 3.4 + 0.5, 0.0, 1.0), arr)
    if keep_connected:
        # 保证主体连通不被噪点切断
        out = np.maximum(out, (arr > 0.85).astype(np.float32) * 0.9)
    return np.clip(out, 0.0, 1.0)


def _fit_single_glyph(font_path: Path, ch: str, cw: float, chh: float, d: ImageDraw.ImageDraw) -> ImageFont.FreeTypeFont:
    lo, hi = 12, max(24, int(max(cw, chh) * 2.0))
    while lo < hi:
        mid = (lo + hi + 1) // 2
        f = ImageFont.truetype(str(font_path), mid, index=0)
        l, t, r, b = d.textbbox((0, 0), ch, font=f)
        if (r - l) <= cw and (b - t) <= chh:
            lo = mid
        else:
            hi = mid - 1
    return ImageFont.truetype(str(font_path), lo, index=0)


def make_seal(
    text: str,
    out_path: str | Path,
    w_in: float = 0.45,
    h_in: float = 0.62,
    style: str = "auto",
    font_style: str = "zhuan",
    font: str | Path | None = None,
    shape: str = "auto",
    bg_hex: str = "#F2EFE3",
    ink_hex: str | None = None,
    cols: int | None = None,
    rot: float = -1.2,
    ring_w: float = 0.032,
    amp: float = 0.012,
    pad_ratio: float = 0.08,
    seed: int = 31,
    dpi: int = 600,
) -> dict[str, Any]:
    """生成带硬断言的金石手刻印章 PNG（默认实心朱红白文真篆印）。"""
    if style not in ("auto", "zhuwen", "baiwen"):
        raise ValueError(f"无效印章样式: {style}（可选 auto|zhuwen|baiwen）")
    if shape not in ("auto", "square", "rect", "oval"):
        raise ValueError(f"无效印形: {shape}（可选 auto|square|rect|oval）")

    bg_rgb = parse_hex(bg_hex)
    bg_lum = relative_luminance(bg_rgb)
    # auto 默认实心朱红白文印（压阵质感最强），仅显式指定 zhuwen 时出细框朱文印
    effective_style = "baiwen" if style == "auto" else style

    if font is not None:
        font_path = resolve_font(font)
    else:
        presets = SEAL_FONT_PRESETS.get(font_style, (font_style,))
        font_path = resolve_font(None, presets)

    resolved_text, conversions = _pick_seal_text(
        text, font_path, prefer_trad=(font_style in ("zhuan", "gu_yin"))
    )
    chars = list(resolved_text)
    if cols is None:
        cols = 2 if len(chars) >= 4 else 1

    eff_shape = shape
    if eff_shape == "auto":
        eff_shape = "square" if len(chars) in (1, 4) else "rect"

    eff_w_in, eff_h_in = float(w_in), float(h_in)
    if eff_shape == "square" and abs(eff_w_in - eff_h_in) > 0.05:
        side_in = max(eff_w_in, eff_h_in)
        eff_w_in = eff_h_in = side_in

    # 超采样 2x 保证抗锯齿光滑且内存适中
    S = 2
    W = max(240, int(round(eff_w_in * dpi * S)))
    H = max(240, int(round(eff_h_in * dpi * S)))
    inset = max(6.0, min(W, H) * 0.035)

    if effective_style == "zhuwen":
        stroke_w = max(8.0, min(W, H) * ring_w * 2.0)
        ring_layer = _draw_seal_shape_mask(W, H, inset, eff_shape, stroke_w=stroke_w)
        # 硬断言 1：校验边框完整闭合（单连通域且覆盖 >= 80% 宽高）
        ring_bin = (np.asarray(ring_layer) > 60).astype(np.uint8)
        n_cc, _, stats, _ = cv2.connectedComponentsWithStats(ring_bin, connectivity=8)
        assert n_cc >= 2, "印章边框绘制失败（无连通域）"
        areas = stats[1:, cv2.CC_STAT_AREA]
        main_idx = int(np.argmax(areas)) + 1
        main_w = int(stats[main_idx, cv2.CC_STAT_WIDTH])
        main_h = int(stats[main_idx, cv2.CC_STAT_HEIGHT])
        main_share = float(areas.max()) / max(float(areas.sum()), 1.0)
        assert main_share >= 0.96 and main_w >= W * 0.80 and main_h >= H * 0.80, (
            f"印章边框出现断口！主连通占比={main_share:.3f}, 覆盖={main_w}x{main_h}/{W}x{H}"
        )

    # 绘字并逐格断言墨迹非空（收紧内边距、放大占格，细笔篆书自动微加粗）
    glyph_layer = Image.new("L", (W, H), 0)
    dg = ImageDraw.Draw(glyph_layer)
    pad_in = int(min(W, H) * (0.09 if effective_style == "baiwen" else 0.075))
    rows = (len(chars) + cols - 1) // cols
    cw = (W - 2 * pad_in) / cols
    ch_h = (H - 2 * pad_in) / rows

    cell_densities: list[float] = []
    for i, c in enumerate(chars):
        if cols == 2:
            col = 1 - (i // rows)
            row = i % rows
        else:
            col = 0
            row = i
        x0 = pad_in + col * cw
        y0 = pad_in + row * ch_h
        f = _fit_single_glyph(font_path, c, cw * 0.94, ch_h * 0.94, dg)
        l, t, r, b = dg.textbbox((0, 0), c, font=f)
        gx = x0 + (cw - (r - l)) / 2.0 - l
        gy = y0 + (ch_h - (b - t)) / 2.0 - t
        cell_im = Image.new("L", (W, H), 0)
        ImageDraw.Draw(cell_im).text((gx, gy), c, font=f, fill=255)
        cell_arr = np.asarray(cell_im)
        cell_box = cell_arr[int(y0):int(y0 + ch_h), int(x0):int(x0 + cw)]
        dens = float((cell_box > 64).mean()) if cell_box.size else 0.0
        assert dens >= 0.03, f"印章第 {i+1} 字 '{c}' 墨迹密度过低({dens:.4f})，疑似缺字或渲染异常"
        if dens < 0.24:
            k_bold = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
            cell_arr = cv2.dilate(cell_arr, k_bold, iterations=1)
            cell_box = cell_arr[int(y0):int(y0 + ch_h), int(x0):int(x0 + cw)]
            dens = float((cell_box > 64).mean()) if cell_box.size else dens
        cell_densities.append(round(dens, 4))
        glyph_layer = Image.fromarray(np.maximum(np.asarray(glyph_layer), cell_arr), "L")

    # 真实印泥斑驳纹理
    c1 = _smooth_noise(W, H, max(3.0, W / 55.0), seed + 1)
    c2 = _smooth_noise(W, H, 1.0, seed + 2)
    fiber = _smooth_noise(W, H, 0.8, seed + 4)
    texture = (0.86 + 0.22 * c1) * (0.92 + 0.14 * (c2 - 0.5)) * (1.0 - np.clip((0.26 - fiber) * 1.5, 0, 1) * 0.18)

    if effective_style == "zhuwen":
        ink_rgb = parse_hex(ink_hex) if ink_hex else (184, 41, 30)
        ring_a = _apply_stone_carve_wear(ring_layer, W, H, seed, keep_connected=True)
        glyph_a = np.asarray(
            glyph_layer.filter(ImageFilter.GaussianBlur(0.6)), dtype=np.float32
        ) / 255.0
        comb = np.maximum(ring_a, np.clip((glyph_a - 0.25) * 2.0, 0.0, 1.0))
        a = np.clip(comb * texture, 0.0, 1.0)
        rgba = np.zeros((H, W, 4), dtype=np.uint8)
        rgba[..., 0], rgba[..., 1], rgba[..., 2] = ink_rgb
        rgba[..., 3] = (a * 255).astype(np.uint8)
        img = Image.fromarray(rgba, "RGBA")
    else:
        # 实心朱砂白文印（取消廉价内白细圈：浅底透纸镂空阴刻，深底暖白高对比阴刻）
        body_rgb = parse_hex(ink_hex) if ink_hex else (184, 41, 30)
        body_mask = _draw_seal_shape_mask(W, H, inset, eff_shape, stroke_w=None)
        body_a = _apply_stone_carve_wear(body_mask, W, H, seed, keep_connected=False)
        g_a = np.asarray(
            glyph_layer.filter(ImageFilter.GaussianBlur(0.5)), dtype=np.float32
        ) / 255.0
        g_a = np.clip((g_a - 0.26) * 2.2, 0.0, 1.0)

        if bg_lum <= 0.45:
            text_rgb = (245, 239, 224)
            rgb = np.zeros((H, W, 3), dtype=np.float32)
            for ch_i in range(3):
                rgb[..., ch_i] = body_rgb[ch_i] * (1.0 - g_a) + text_rgb[ch_i] * g_a
            alpha = np.clip(body_a * np.clip(texture + 0.12, 0.0, 1.0), 0.0, 1.0)
            rgba = np.dstack([np.clip(rgb, 0, 255), alpha * 255]).astype(np.uint8)
        else:
            alpha = np.clip(body_a * (1.0 - g_a * 0.96) * np.clip(texture + 0.10, 0.0, 1.0), 0.0, 1.0)
            rgba = np.zeros((H, W, 4), dtype=np.uint8)
            rgba[..., 0], rgba[..., 1], rgba[..., 2] = body_rgb
            rgba[..., 3] = (alpha * 255).astype(np.uint8)
        img = Image.fromarray(rgba, "RGBA")

    if abs(rot) > 1e-3:
        img = img.rotate(rot, expand=True, resample=Image.BICUBIC)
    bb = img.getbbox()
    assert bb is not None, "印章生成结果为空白"
    img = img.crop(bb)
    img = img.resize((max(1, img.width // S), max(1, img.height // S)), Image.LANCZOS)

    # 硬规则：自动四周补 >=7% 透明安全边，防 PPT 裁切边框
    eff_pad_ratio = max(0.07, float(pad_ratio))
    pad_px = max(6, int(math.ceil(max(img.width, img.height) * eff_pad_ratio)))
    out = Image.new("RGBA", (img.width + pad_px * 2, img.height + pad_px * 2), (0, 0, 0, 0))
    out.alpha_composite(img, (pad_px, pad_px))

    # 硬断言 2：校验最终成图四周 2px 外框全透明（防边缘截断）
    final_a = np.asarray(out)[..., 3]
    assert (
        final_a[:2, :].max() == 0
        and final_a[-2:, :].max() == 0
        and final_a[:, :2].max() == 0
        and final_a[:, -2:].max() == 0
    ), "印章安全透明边断言失败"

    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_p)
    return {
        "out": str(out_p),
        "text_input": text,
        "text_rendered": resolved_text,
        "conversions": conversions,
        "style": effective_style,
        "shape": eff_shape,
        "bg_hex": bg_hex,
        "bg_luminance": round(bg_lum, 3),
        "font": font_path.name,
        "size_px": [out.width, out.height],
        "pad_px": pad_px,
        "cell_densities": cell_densities,
        "border_connected": True,
    }


# ============================================================================
# 3. calligraphy：书法大字组（透明通道安全叠加 + 边缘防切 + 防撞字断言）
# ============================================================================

def _render_calligraphy_glyph(font_path: Path, ch: str, size: int, stroke_width: int = 0) -> Image.Image:
    f = ImageFont.truetype(str(font_path), size, index=0)
    # 2.5x 画布防止狂草飞笔越出裁切框
    side = int(size * 2.5)
    im = Image.new("L", (side, side), 0)
    d = ImageDraw.Draw(im)
    d.text((side // 2, side // 2), ch, font=f, fill=255, anchor="mm",
           stroke_width=stroke_width, stroke_fill=255)
    bb = im.point(lambda v: 255 if v > 20 else 0).getbbox()
    if bb is None:
        raise ValueError(f"字符 '{ch}' 在字体 '{font_path.name}' 下渲染为空白")
    # 留 6px 余量避免旋转裁角
    x0 = max(0, bb[0] - 6)
    y0 = max(0, bb[1] - 6)
    x1 = min(side, bb[2] + 6)
    y1 = min(side, bb[3] + 6)
    return im.crop((x0, y0, x1, y1))


def make_calligraphy_title(
    text: str,
    font: str | Path,
    out_path: str | Path,
    layout: str = "stagger",
    color_hex: str = "#22482D",
    font_size: int = 520,
    sizes: Sequence[int] | None = None,
    offsets_x: Sequence[int] | None = None,
    offsets_y: Sequence[int] | None = None,
    rotations: Sequence[float] | None = None,
    spacing: float = 0.84,
    ink_bleed: float = 0.5,
    pad: int = 24,
    max_overlap_ratio: float = 0.22,
    outline_hex: str | None = None,
    outline_px: int = 0,
) -> dict[str, Any]:
    """生成书法大字组 PNG，强制 alpha 安全叠加，彻底杜绝无掩膜竖切与撞字。"""
    if layout not in ("row", "stagger", "grid2x2", "col"):
        raise ValueError(f"无效布局: {layout}（可选 row|stagger|grid2x2|col）")

    chars = [c for c in text if not c.isspace()]
    if not chars:
        raise ValueError("书法文本不能为空")

    font_path = resolve_font(font)
    missing = check_text_coverage(font_path, "".join(chars))
    if missing:
        raise ValueError(f"字体 '{font_path.name}' 缺失书法字形 {missing}，禁止静默回退/空白")

    n = len(chars)
    if sizes is None:
        if layout == "stagger" and n == 2:
            sizes_list = [int(font_size * 1.06), int(font_size * 0.92)]
        elif layout == "stagger" and n == 3:
            sizes_list = [int(font_size * 1.04), int(font_size * 0.92), int(font_size * 1.0)]
        elif layout == "stagger":
            sizes_list = [int(font_size * (1.02 if i % 2 == 0 else 0.92)) for i in range(n)]
        elif layout == "grid2x2":
            sizes_list = [int(font_size * (1.02 if i in (0, 3) else 0.94)) for i in range(n)]
        else:
            sizes_list = [int(font_size)] * n
    else:
        sizes_list = [int(s) for s in sizes]
        assert len(sizes_list) == n, "sizes 长度必须与字符数一致"

    if rotations is None:
        if layout == "stagger":
            preset_r = [-4.0, 1.5, 5.0, -2.5, 3.0]
            rots_list = [preset_r[i % len(preset_r)] for i in range(n)]
        elif layout == "grid2x2":
            preset_r = [-4.0, 3.0, -2.5, 4.5]
            rots_list = [preset_r[i % len(preset_r)] for i in range(n)]
        elif layout == "col":
            rots_list = [-1.5 if i % 2 == 0 else 2.0 for i in range(n)]
        else:
            rots_list = [0.0] * n
    else:
        rots_list = [float(r) for r in rotations]
        assert len(rots_list) == n, "rotations 长度必须与字符数一致"

    tiles: list[Image.Image] = []
    for ch, sz, rot in zip(chars, sizes_list, rots_list):
        g = _render_calligraphy_glyph(font_path, ch, sz)
        if abs(rot) > 1e-3:
            g = g.rotate(rot, expand=True, resample=Image.BICUBIC)
        bb = g.point(lambda v: 255 if v > 15 else 0).getbbox()
        assert bb is not None, f"旋转后字符 '{ch}' 丢失"
        tiles.append(g.crop(bb))

    # 计算每字摆放坐标（自适应字宽，杜绝硬编码 dx 撞字）
    if offsets_x is not None and offsets_y is not None:
        xs = [int(v) for v in offsets_x]
        ys = [int(v) for v in offsets_y]
        assert len(xs) == n and len(ys) == n
    elif layout == "row":
        xs, ys = [], []
        cx = 0
        max_h = max(t.height for t in tiles)
        for t in tiles:
            xs.append(cx)
            ys.append((max_h - t.height) // 2)
            cx += int(t.width * max(0.85, spacing))
    elif layout == "stagger":
        xs, ys = [], []
        cx = 0
        max_h = max(t.height for t in tiles)
        wave = [0.16, 0.34, 0.04, 0.28, 0.10]
        for i, t in enumerate(tiles):
            xs.append(cx)
            ys.append(int(max_h * wave[i % len(wave)]))
            cx += int(t.width * max(0.76, spacing))
    elif layout == "col":
        xs, ys = [], []
        cy = 0
        max_w = max(t.width for t in tiles)
        for i, t in enumerate(tiles):
            xs.append((max_w - t.width) // 2 + (int(max_w * 0.04) if i % 2 else 0))
            ys.append(cy)
            cy += int(t.height * max(0.95, spacing))
    else:  # grid2x2（原版封底 2×2 田字错落构图）
        cols_n = 2
        col_w = max(t.width for t in tiles)
        row_h = max(t.height for t in tiles)
        gap_x = int(col_w * max(0.16, spacing - 0.72))
        gap_y = int(row_h * 0.18)
        xs, ys = [], []
        for i, t in enumerate(tiles):
            r, c = i // cols_n, i % cols_n
            # 田字格轻微错落：右上略低、左下略右，保留手工韵律且绝对不撞字
            jx = int(col_w * (0.04 if r == 1 and c == 0 else 0.0))
            jy = int(row_h * (0.10 if c == 1 else 0.0))
            xs.append(c * (col_w + gap_x) + (col_w - t.width) // 2 + jx)
            ys.append(r * (row_h + gap_y) + (row_h - t.height) // 2 + jy)

    min_x, min_y = min(xs), min(ys)
    xs = [x - min_x for x in xs]
    ys = [y - min_y for y in ys]
    work_pad = max(32, int(pad))
    W = max(xs[i] + tiles[i].width for i in range(n)) + work_pad * 2
    H = max(ys[i] + tiles[i].height for i in range(n)) + work_pad * 2

    # 强制使用非破坏性最大叠加 / alpha_composite，严禁裸 paste 覆盖前字
    master_alpha = np.zeros((H, W), dtype=np.uint8)
    placed_masks: list[np.ndarray] = []
    for i, g in enumerate(tiles):
        arr = np.asarray(g, dtype=np.uint8)
        x0, y0 = work_pad + xs[i], work_pad + ys[i]
        layer_m = np.zeros((H, W), dtype=np.uint8)
        layer_m[y0:y0 + arr.shape[0], x0:x0 + arr.shape[1]] = arr
        placed_masks.append(layer_m)
        master_alpha = np.maximum(master_alpha, layer_m)

    # 硬断言 1：每个字 100% 完整保留（无被后字黑底擦除），且两两字间重叠 <= max_overlap_ratio
    max_pair_overlap = 0.0
    for i in range(n):
        mi = placed_masks[i] > 40
        area_i = int(mi.sum())
        assert area_i > 20, f"字符 '{chars[i]}' 墨迹异常偏小"
        retained = float((mi & (master_alpha > 40)).sum()) / area_i
        assert retained >= 0.99, f"字符 '{chars[i]}' 发生非透明覆盖擦除(保留率={retained:.3f})"
        for j in range(i + 1, n):
            mj = placed_masks[j] > 40
            inter = int((mi & mj).sum())
            if inter > 0:
                ov = inter / max(1, min(area_i, int(mj.sum())))
                max_pair_overlap = max(max_pair_overlap, ov)
                assert ov <= max_overlap_ratio, (
                    f"书法字 '{chars[i]}' 与 '{chars[j]}' 重叠度 {ov:.2%} > 上限 {max_overlap_ratio:.0%}，请加大 spacing"
                )

    mask_im = Image.fromarray(master_alpha, "L")
    if ink_bleed > 0:
        mask_im = mask_im.filter(ImageFilter.GaussianBlur(ink_bleed)).point(
            lambda v: 255 if v > 105 else int(v * 2.1)
        )

    bb = mask_im.point(lambda v: 255 if v > 8 else 0).getbbox()
    assert bb is not None, "书法合成结果为空白"
    cropped_m = mask_im.crop(bb)

    safe_pad = max(16, int(pad) + max(0, int(outline_px)) * 2)
    fw, fh = cropped_m.width + safe_pad * 2, cropped_m.height + safe_pad * 2
    final_m = Image.new("L", (fw, fh), 0)
    final_m.paste(cropped_m, (safe_pad, safe_pad))

    # 硬断言 2：四边 2px 外框必须全透明（防裁切残字）
    fa = np.asarray(final_m)
    assert (
        fa[:2, :].max() == 0
        and fa[-2:, :].max() == 0
        and fa[:, :2].max() == 0
        and fa[:, -2:].max() == 0
    ), "书法大字边缘防切断言失败（墨迹触及画布外缘）"

    rgb_color = parse_hex(color_hex)
    if outline_hex and outline_px > 0:
        opx = max(1, int(outline_px))
        k_out = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (opx * 2 + 1, opx * 2 + 1))
        outer_a = cv2.dilate(fa, k_out, iterations=1).astype(np.float32) / 255.0
        inner_a = fa.astype(np.float32) / 255.0
        o_rgb = parse_hex(outline_hex)
        rgba = np.zeros((fh, fw, 4), dtype=np.uint8)
        for ch_i in range(3):
            rgba[..., ch_i] = np.clip(o_rgb[ch_i] * (1.0 - inner_a) + rgb_color[ch_i] * inner_a, 0, 255).astype(np.uint8)
        rgba[..., 3] = np.clip(np.maximum(outer_a, inner_a) * 255.0, 0, 255).astype(np.uint8)
    else:
        rgba = np.zeros((fh, fw, 4), dtype=np.uint8)
        rgba[..., 0], rgba[..., 1], rgba[..., 2] = rgb_color
        rgba[..., 3] = fa
    out_im = Image.fromarray(rgba, "RGBA")

    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_im.save(out_p)
    return {
        "out": str(out_p),
        "text": "".join(chars),
        "layout": layout,
        "font": font_path.name,
        "size_px": [fw, fh],
        "safe_pad_px": safe_pad,
        "max_pair_overlap": round(max_pair_overlap, 4),
        "edge_clean": True,
    }


# ============================================================================
# 4. cutout：智能抠图（边缘连通保内部浅色 + 棚拍去灰影 + GrabCut + 中式异形蒙版）
# ============================================================================

def _build_ornamental_mask(
    w: int, h: int, shape: str, border_px: int = 0, feather_px: int = 16,
    drape_profile: Sequence[float] | None = None,
) -> tuple[np.ndarray, np.ndarray]:
    """生成抗锯齿中式异形/斜向有机羽化蒙版，返回 (alpha_float01, border_alpha_float01)。"""
    if shape == "none":
        return np.ones((h, w), dtype=np.float32), np.zeros((h, w), dtype=np.float32)

    if shape == "diagonal-drape":
        prof = list(drape_profile) if drape_profile else [0.78, 0.72, 0.58, 0.48, 0.52]
        if len(prof) < 2:
            prof = [prof[0], prof[0]]
        xs_ctrl = np.linspace(0.0, w - 1.0, len(prof))
        ys_ctrl = np.array(prof, dtype=np.float32) * h
        xs_all = np.arange(w, dtype=np.float32)
        # 余弦平滑分段插值，保证曲线柔顺流动
        y_edge = np.zeros(w, dtype=np.float32)
        for i in range(len(prof) - 1):
            x0, x1 = xs_ctrl[i], xs_ctrl[i + 1]
            mask_seg = (xs_all >= x0) & (xs_all <= x1)
            t = (xs_all[mask_seg] - x0) / max(1e-6, x1 - x0)
            mu = 0.5 - 0.5 * np.cos(np.pi * t)
            y_edge[mask_seg] = ys_ctrl[i] * (1.0 - mu) + ys_ctrl[i + 1] * mu
        yy = np.arange(h, dtype=np.float32)[:, None]
        fspan = float(max(48, int(round(max(feather_px * 3.0, h * 0.14)))))
        t_y = np.clip((yy - (y_edge[None, :] - fspan * 0.5)) / fspan, 0.0, 1.0)
        m = 1.0 - t_y * t_y * (3.0 - 2.0 * t_y)
        return m.astype(np.float32), np.zeros((h, w), dtype=np.float32)

    if shape == "soft-edge":
        def _ramp(n: int, f: int) -> np.ndarray:
            t = np.arange(n, dtype=np.float32)
            r = np.clip(np.minimum(t, n - 1 - t) / max(1, f), 0.0, 1.0)
            return r * r * (3.0 - 2.0 * r)
        m = np.minimum(_ramp(h, feather_px)[:, None], _ramp(w, feather_px)[None, :])
        return m, np.zeros((h, w), dtype=np.float32)

    S = 2
    W, H = w * S, h * S
    pad = max(4, border_px * S + 4)
    canvas = Image.new("L", (W, H), 0)
    d = ImageDraw.Draw(canvas)

    if shape == "circle":
        r = min(W, H) // 2 - pad
        cx, cy = W // 2, H // 2
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=255)
    elif shape == "oval":
        d.ellipse([pad, pad, W - pad, H - pad], fill=255)
    elif shape == "octagon":
        ch = int(min(W, H) * 0.22)
        pts = [
            (pad + ch, pad), (W - pad - ch, pad),
            (W - pad, pad + ch), (W - pad, H - pad - ch),
            (W - pad - ch, H - pad), (pad + ch, H - pad),
            (pad, H - pad - ch), (pad, pad + ch),
        ]
        d.polygon(pts, fill=255)
    elif shape == "arch":
        # 经典中式/画廊圆拱门窗：上半圆弧 + 下方挺直方角
        rw = (W - 2 * pad) / 2.0
        arch_h = min(rw, (H - 2 * pad) * 0.45)
        d.pieslice([pad, pad, W - pad, int(pad + arch_h * 2)], start=180, end=360, fill=255)
        d.rectangle([pad, int(pad + arch_h), W - pad, H - pad], fill=255)
    elif shape == "quatrefoil":
        # 经典海棠花窗：中心圆角方框 + 四向丰满弧瓣 + 内凹转角
        yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
        cx, cy = W / 2.0, H / 2.0
        rx = (W - 2 * pad) * 0.5
        ry = (H - 2 * pad) * 0.5
        nx = (xx - cx) / max(rx, 1.0)
        ny = (yy - cy) / max(ry, 1.0)
        # 四瓣海棠方程：上下左右 4 个圆瓣并集 + 中心小方核
        lobe_r = 0.64
        shift = 0.36
        in_lobe = (
            ((nx - shift) ** 2 + ny ** 2 <= lobe_r ** 2)
            | ((nx + shift) ** 2 + ny ** 2 <= lobe_r ** 2)
            | (nx ** 2 + (ny - shift) ** 2 <= lobe_r ** 2)
            | (nx ** 2 + (ny + shift) ** 2 <= lobe_r ** 2)
            | ((np.abs(nx) <= 0.55) & (np.abs(ny) <= 0.55))
        )
        # 外切限制防止超边界
        in_lobe &= (np.abs(nx) <= 1.0) & (np.abs(ny) <= 1.0)
        canvas = Image.fromarray((in_lobe.astype(np.uint8) * 255), "L")
        canvas = canvas.filter(ImageFilter.GaussianBlur(1.5))
    else:
        raise ValueError(f"不支持的蒙版类型: {shape}")

    mask_hi = np.asarray(canvas, dtype=np.float32) / 255.0
    border_hi = np.zeros_like(mask_hi)
    if border_px > 0:
        bw = max(2, border_px * S)
        k_outer = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (bw * 2 + 1, bw * 2 + 1))
        bin_hi = (mask_hi > 0.5).astype(np.uint8)
        eroded = cv2.erode(bin_hi, k_outer, iterations=1)
        ring = np.clip(bin_hi.astype(np.float32) - eroded.astype(np.float32), 0.0, 1.0)
        # 加一道经典双线内细丝（距外框 2.4*bw）
        if min(w, h) >= 300 and shape in ("quatrefoil", "octagon", "arch", "circle", "oval"):
            gap = max(3, int(bw * 1.8))
            k_g1 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, ((bw + gap) * 2 + 1, (bw + gap) * 2 + 1))
            k_g2 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, ((bw * 2 + gap) * 2 + 1, (bw * 2 + gap) * 2 + 1))
            inner_ring = np.clip(
                cv2.erode(bin_hi, k_g1).astype(np.float32) - cv2.erode(bin_hi, k_g2).astype(np.float32),
                0.0, 1.0,
            ) * 0.65
            ring = np.maximum(ring, inner_ring)
        border_hi = ring

    mask_lo = np.asarray(
        Image.fromarray((mask_hi * 255).astype(np.uint8)).resize((w, h), Image.LANCZOS),
        dtype=np.float32,
    ) / 255.0
    border_lo = np.asarray(
        Image.fromarray((border_hi * 255).astype(np.uint8)).resize((w, h), Image.LANCZOS),
        dtype=np.float32,
    ) / 255.0
    return mask_lo, border_lo


def smart_cutout(
    src_path: str | Path,
    out_path: str | Path,
    remove_bg: bool = True,
    remove_shadow: bool = False,
    use_grabcut: bool = False,
    grabcut_iters: int = 3,
    bg_tol: float = 11.5,
    shadow_sat_max: float = 0.14,
    shadow_lum_min: float = 105.0,
    defringe: bool = True,
    target_paper_hex: str | None = None,
    mask: str = "none",
    mask_border_hex: str | None = None,
    mask_border_px: int = 0,
    feather_px: int = 16,
    drape_profile: Sequence[float] | None = None,
    crop_tight: bool = True,
    min_fg_ratio: float = 0.04,
    max_fg_ratio: float = 0.995,
) -> dict[str, Any]:
    """智能前景抠图 + 棚拍去灰影 + 中式异形蒙版（绝不抠穿主体内部浅色纸面）。"""
    with Image.open(src_path) as im0:
        has_alpha = im0.mode == "RGBA"
        im_rgba = im0.convert("RGBA")
        rgb = np.asarray(im_rgba)[..., :3].copy()
        orig_a = np.asarray(im_rgba)[..., 3].astype(np.float32) / 255.0 if has_alpha else np.ones(rgb.shape[:2], np.float32)

    h, w = rgb.shape[:2]
    shadow_removed_px = 0

    if remove_bg:
        # 1) 从四周 8px 边缘稳健估计外部底色
        b = min(8, h // 10, w // 10)
        b = max(2, b)
        border_pxs = np.concatenate([
            rgb[:b].reshape(-1, 3), rgb[-b:].reshape(-1, 3),
            rgb[:, :b].reshape(-1, 3), rgb[:, -b:].reshape(-1, 3),
        ], axis=0)
        bg_rgb = np.median(border_pxs, axis=0).astype(np.float32)

        # 转 CIE Lab 算感知色差（比裸 RGB 阈值抗光照波动得多）
        lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB).astype(np.float32)
        bg_lab = cv2.cvtColor(bg_rgb.reshape(1, 1, 3).astype(np.uint8), cv2.COLOR_RGB2LAB).astype(np.float32)[0, 0]
        d_lab = np.linalg.norm(lab - bg_lab[None, None, :], axis=2)

        # HSV 饱和度与亮度
        rgb_f = rgb.astype(np.float32)
        mx = rgb_f.max(axis=2)
        mn = rgb_f.min(axis=2)
        sat = (mx - mn) / np.maximum(mx, 1.0)
        lum = rgb_f @ np.array([0.299, 0.587, 0.114], dtype=np.float32)
        bg_lum = float(bg_rgb @ np.array([0.299, 0.587, 0.114], dtype=np.float32))

        # 2) 边缘障碍引导的外部背景种子填充：
        #    - 结合平滑背景色差与清晰边缘阻挡（Sobel 梯度），既剥离外背景，又保护像无深色滚边折扇（cover_fan）的浅色扇纸不被漏穿！
        bg_std = float(np.mean(np.std(border_pxs.astype(np.float32), axis=0)))
        eff_tol = max(bg_tol, min(18.0, bg_std * 1.45 + 4.5))

        # 计算感知梯度障碍（保护折扇纸缘等低色差但清晰分界的轮廓线）
        L_blur = cv2.GaussianBlur(lab[..., 0], (3, 3), 0.7)
        gx = cv2.Sobel(L_blur, cv2.CV_32F, 1, 0, ksize=3)
        gy = cv2.Sobel(L_blur, cv2.CV_32F, 0, 1, ksize=3)
        grad_L = np.hypot(gx, gy)
        # 用 2px 闭运算连接纸缘细微断口
        edge_bar = (grad_L > 16.0).astype(np.uint8)
        edge_bar = cv2.morphologyEx(edge_bar, cv2.MORPH_CLOSE, np.ones((3, 3), np.uint8)) > 0

        # 外部纯背景种子（不跨越强边缘）
        bg_cand = ((d_lab <= eff_tol) & (~edge_bar)) | ((orig_a < 0.05) if has_alpha else False)
        _, labels = cv2.connectedComponents(bg_cand.astype(np.uint8), connectivity=4)
        border_labels = set(np.unique(np.concatenate([
            labels[0, :], labels[-1, :], labels[:, 0], labels[:, -1]
        ]))) - {0}
        ext_bg = np.isin(labels, list(border_labels))
        # 把紧贴 ext_bg 且色差极小的 1-2px 边缘像素纳入背景，避免留白描边
        k3 = np.ones((3, 3), np.uint8)
        ext_dil = cv2.dilate(ext_bg.astype(np.uint8), k3, iterations=2) > 0
        ext_bg = ext_bg | (ext_dil & (d_lab <= eff_tol * 0.9))

        # 3) 可选棚拍灰/暖影剥离：
        #    利用纸面棚拍投影四大物理特征：
        #    ① 严格比底色暗（d_L >= 6）且亮于深墨/深木（L >= 68）；
        #    ② 色度落在底纸暖灰投影方向（d_ab <= 13.0，且不偏青绿 a >= bg_a - 2.5）；
        #    ③ 表面平滑无笔触纹理（局部 7x7 L 通道标准差低，且受强主体边 strong_edge 阻挡不吃进扇纸折痕）；
        #    ④ 处于外背景有限距离内并与其连通（测地连通剥离）。
        if remove_shadow:
            d_L = bg_lab[0] - lab[..., 0]
            d_ab = np.hypot(lab[..., 1] - bg_lab[1], lab[..., 2] - bg_lab[2])
            strong_edge = grad_L > 26.0
            # 局部亮度标准差（投影区光滑，画心笔触/墨骨粗糙）
            mean_L = cv2.boxFilter(lab[..., 0], cv2.CV_32F, (7, 7))
            mean_L2 = cv2.boxFilter(lab[..., 0] * lab[..., 0], cv2.CV_32F, (7, 7))
            local_std = np.sqrt(np.maximum(mean_L2 - mean_L * mean_L, 0.0))

            max_sh_dist = max(72, int(round(max(h, w) * 0.075)))
            dist_from_bg = cv2.distanceTransform((~ext_bg).astype(np.uint8), cv2.DIST_L2, 5)
            shadow_cand = (
                (~ext_bg)
                & (dist_from_bg <= max_sh_dist)
                & (d_L >= 6.0)
                & (lab[..., 0] >= max(68.0, shadow_lum_min * 0.65))
                & (d_ab <= 13.5)
                & (lab[..., 1] >= bg_lab[1] - 2.5)
                & (local_std <= 9.5)
                & (~strong_edge)
            )
            union_cand = (ext_bg | shadow_cand).astype(np.uint8)
            _, u_labels = cv2.connectedComponents(union_cand, connectivity=8)
            seed_u = set(np.unique(u_labels[ext_bg])) - {0}
            ext_with_shadow = np.isin(u_labels, list(seed_u))
            # 再清一次紧贴新阴影边界的 3px 暗灰过渡边（跨过强投影边缘残留的 1-2px 细线）
            sh_dil = cv2.dilate(ext_with_shadow.astype(np.uint8), k3, iterations=3) > 0
            ext_with_shadow = ext_with_shadow | (
                sh_dil & (d_L >= 3.0) & (lab[..., 0] >= 72.0) & (d_ab <= 13.5) & (lab[..., 1] >= bg_lab[1] - 2.5)
            )
            shadow_mask = ext_with_shadow & (~ext_bg)
            shadow_removed_px = int(shadow_mask.sum())
            ext_bg = ext_with_shadow

        # 4) 可选 GrabCut 细化（以边缘连通结果为强先验，防止破坏内部亮纸）
        if use_grabcut and ext_bg.any() and (~ext_bg).any():
            # 在中等分辨率上跑 GrabCut 再双线性插值回原图，兼顾速度与边缘平滑
            max_side = 768
            scale = min(1.0, max_side / max(h, w))
            sw, sh = max(32, int(w * scale)), max(32, int(h * scale))
            rgb_s = cv2.resize(rgb, (sw, sh), interpolation=cv2.INTER_AREA)
            bg_s = cv2.resize(ext_bg.astype(np.uint8), (sw, sh), interpolation=cv2.INTER_NEAREST) > 0
            # 强前景：高饱和或深墨像素且不在外部背景
            d_s = cv2.resize(d_lab, (sw, sh), interpolation=cv2.INTER_AREA)
            sat_s = cv2.resize(sat, (sw, sh), interpolation=cv2.INTER_AREA)

            gc_mask = np.full((sh, sw), cv2.GC_PR_FGD, dtype=np.uint8)
            k_er = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (9, 9))
            sure_bg = cv2.erode(bg_s.astype(np.uint8), k_er) > 0
            gc_mask[bg_s] = cv2.GC_PR_BGD
            gc_mask[sure_bg] = cv2.GC_BGD
            sure_fg = (~bg_s) & ((d_s > max(26.0, bg_tol * 2.4)) | (sat_s > 0.22))
            if sure_fg.sum() > 20 and sure_bg.sum() > 20:
                gc_mask[sure_fg] = cv2.GC_FGD
                bgd_model = np.zeros((1, 65), np.float64)
                fgd_model = np.zeros((1, 65), np.float64)
                try:
                    cv2.grabCut(rgb_s, gc_mask, None, bgd_model, fgd_model, grabcut_iters, cv2.GC_INIT_WITH_MASK)
                    fg_s = np.isin(gc_mask, [cv2.GC_FGD, cv2.GC_PR_FGD]).astype(np.float32)
                    fg_full = cv2.resize(fg_s, (w, h), interpolation=cv2.INTER_LINEAR)
                    ext_bg = fg_full < 0.5
                except cv2.error:
                    pass

        # 5) 软边过渡 + 轻微去毛刺
        fg_bin = (~ext_bg).astype(np.uint8)
        # 去除极小孤立噪点（面积 < 0.02% 画面）
        n_fc, flab, fstats, _ = cv2.connectedComponentsWithStats(fg_bin, connectivity=8)
        min_area = max(16, int(h * w * 0.0002))
        clean_fg = np.zeros_like(fg_bin)
        for idx in range(1, n_fc):
            if fstats[idx, cv2.CC_STAT_AREA] >= min_area:
                clean_fg[flab == idx] = 1
        if clean_fg.sum() == 0:
            clean_fg = fg_bin

        # 仅在前景边缘 3px 内做软过渡与平滑，不吞噬主体内部
        dist_in = cv2.distanceTransform(clean_fg, cv2.DIST_L2, 5)
        edge_band = (dist_in > 0) & (dist_in <= 3.5)
        alpha = clean_fg.astype(np.float32)
        if edge_band.any():
            # 边缘处结合色差实现自然抗锯齿羽化
            soft = np.clip((d_lab - bg_tol * 0.65) / max(bg_tol * 1.1, 6.0), 0.0, 1.0)
            ramp = np.clip(dist_in / 2.5, 0.0, 1.0)
            alpha[edge_band] = np.clip(np.maximum(ramp[edge_band], soft[edge_band]) * ramp[edge_band] ** 0.5, 0.0, 1.0)
        alpha = cv2.GaussianBlur(alpha, (0, 0), 0.75)
        alpha[clean_fg == 0] = np.minimum(alpha[clean_fg == 0], 0.0)
        alpha *= orig_a

        # 6) 边缘去白边 / 去底色污染（defringe）
        rgb_out = rgb.astype(np.float32)
        if defringe:
            fringe = (alpha > 0.02) & (alpha < 0.92)
            if fringe.any():
                a_safe = np.maximum(alpha[fringe], 0.30)[:, None]
                unmixed = (rgb_out[fringe] - (1.0 - alpha[fringe])[:, None] * bg_rgb[None, :]) / a_safe
                rgb_out[fringe] = np.clip(unmixed, 0.0, 255.0)
    else:
        alpha = orig_a.copy()
        rgb_out = rgb.astype(np.float32)

    # 可选：轻微纸色白场归一化（使水墨画高光与目标宣纸色一致）
    if target_paper_hex:
        paper = np.array(parse_hex(target_paper_hex), dtype=np.float32)
        vis = alpha > 0.5
        if vis.any():
            for ch_i in range(3):
                hi = float(np.percentile(rgb_out[vis, ch_i], 94))
                if hi > 180.0:
                    gain = (paper[ch_i] / hi) ** 0.75
                    rgb_out[..., ch_i] = np.clip(rgb_out[..., ch_i] * gain, 0.0, 255.0)

    # 先紧裁前景（仅当不使用几何窗格蒙版时紧裁；使用窗格蒙版则先按原构图或前景裁切后再套窗格）
    if crop_tight and mask in ("none", "soft-edge"):
        ys, xs = np.where(alpha > 0.04)
        if len(ys) > 0:
            pad_c = 4
            y0, y1 = max(0, int(ys.min()) - pad_c), min(h, int(ys.max()) + 1 + pad_c)
            x0, x1 = max(0, int(xs.min()) - pad_c), min(w, int(xs.max()) + 1 + pad_c)
            rgb_out = rgb_out[y0:y1, x0:x1]
            alpha = alpha[y0:y1, x0:x1]
            h, w = alpha.shape

    # 应用中式异形装饰蒙版与可选细边框线
    if mask != "none":
        m_a, b_a = _build_ornamental_mask(
            w, h, mask, border_px=mask_border_px, feather_px=feather_px, drape_profile=drape_profile
        )
        alpha = alpha * m_a
        if mask_border_hex and mask_border_px > 0 and b_a.max() > 0.01:
            b_rgb = np.array(parse_hex(mask_border_hex), dtype=np.float32)
            # 边框处覆盖为清晰框色并保持不透明
            for ch_i in range(3):
                rgb_out[..., ch_i] = rgb_out[..., ch_i] * (1.0 - b_a) + b_rgb[ch_i] * b_a
            alpha = np.maximum(alpha, b_a)

    # 硬断言：前景有效像素占比必须落在合理区间（防抠穿或抠失败）
    fg_ratio = float((alpha > 0.5).mean())
    assert min_fg_ratio <= fg_ratio <= max_fg_ratio, (
        f"抠图自检失败：前景占比={fg_ratio:.3f} 超出合理范围 [{min_fg_ratio}, {max_fg_ratio}]"
    )

    rgba_final = np.dstack([np.clip(rgb_out, 0, 255), np.clip(alpha * 255.0, 0, 255)]).astype(np.uint8)
    out_im = Image.fromarray(rgba_final, "RGBA")
    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_im.save(out_p)
    return {
        "out": str(out_p),
        "src": str(src_path),
        "size_px": [w, h],
        "mask": mask,
        "remove_bg": remove_bg,
        "remove_shadow": remove_shadow,
        "shadow_removed_px": shadow_removed_px,
        "fg_ratio": round(fg_ratio, 4),
    }


# ============================================================================
# 5. brush：干笔飞白笔刷 / 水墨云头数字徽章 / 淡彩宣纸底纹
# ============================================================================

def make_brush_asset(
    kind: str,
    out_path: str | Path,
    width: int = 1600,
    height: int = 280,
    color_hex: str = "#22502F",
    text: str = "壹",
    font: str | Path | None = None,
    text_color_hex: str = "#F7F4E9",
    paper_hex: str = "#EFECE0",
    seed: int = 23,
) -> dict[str, Any]:
    """生成标准化笔触与肌理资产，带自检断言。"""
    if kind not in ("dry_banner", "ink_cloud", "paper_wash"):
        raise ValueError(f"无效笔刷类型: {kind}（可选 dry_banner|ink_cloud|paper_wash）")

    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)

    if kind == "dry_banner":
        W, H = int(width), int(height)
        yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
        t = xx / max(W - 1, 1)

        # 真实毛笔横扫：左侧顿笔起锋（略圆厚）、中段饱满扎实、右侧散锋长飞白收笔
        cy = H * 0.50 + np.sin(np.pi * t) * (-H * 0.035) + (t - 0.5) * (-H * 0.04)
        # 每行独立的随机起止点（模拟毛笔笔毫长短参差，告别呆板尖针或平切头！）
        row_rng = np.random.default_rng(seed + 11)
        row_noise_l = np.asarray(
            Image.fromarray((row_rng.random((H, 1)) * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.4)),
            dtype=np.float32,
        )[:, 0] / 255.0
        row_noise_r = np.asarray(
            Image.fromarray((row_rng.random((H, 1)) * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.2)),
            dtype=np.float32,
        )[:, 0] / 255.0

        yn = np.abs(yy - cy) / max(H * 0.36, 1.0)
        # 笔锋轮廓：中轴伸得更远，上下缘略短，叠加参差毫丝
        x_start = 0.025 + 0.045 * (yn ** 1.6) + row_noise_l[:, None] * 0.055
        x_end = 0.975 - 0.060 * (yn ** 1.4) - row_noise_r[:, None] * 0.085

        n_top = (_smooth_noise(W, 1, 28.0, seed)[0] - 0.5) * H * 0.14
        n_bot = (_smooth_noise(W, 1, 24.0, seed + 1)[0] - 0.5) * H * 0.14
        n_rag_t = (_smooth_noise(W, 1, 4.0, seed + 8)[0] - 0.5) * H * 0.045
        n_rag_b = (_smooth_noise(W, 1, 4.0, seed + 9)[0] - 0.5) * H * 0.045
        half = H * 0.33 * (0.92 + 0.10 * np.sin(np.pi * t))
        top = cy - half + n_top[None, :] + n_rag_t[None, :]
        bot = cy + half + n_bot[None, :] + n_rag_b[None, :]

        # 横向长纤维飞白（拉长噪声形成真实笔毫拉丝）
        bristle_lo = _smooth_noise(max(12, W // 26), H, 0.9, seed + 2)
        bristle = np.asarray(
            Image.fromarray((bristle_lo * 255).astype(np.uint8)).resize((W, H), Image.BILINEAR),
            dtype=np.float32,
        ) / 255.0
        fine_lo = _smooth_noise(max(24, W // 10), H, 0.7, seed + 3)
        fine = np.asarray(
            Image.fromarray((fine_lo * 255).astype(np.uint8)).resize((W, H), Image.BILINEAR),
            dtype=np.float32,
        ) / 255.0
        streak = 0.65 * bristle + 0.35 * fine

        in_y = (yy >= top) & (yy <= bot)
        in_x = (t >= x_start) & (t <= x_end)
        # 实墨核心区（占中间 ~70% 高度与主体长度，硬朗饱和不发虚）
        dist_edge_y = np.minimum(yy - top, bot - yy) / np.maximum(half, 1.0)
        dist_edge_x = np.minimum(t - x_start, x_end - t)
        # 越靠近上下边缘或右端收笔，飞白开裂越明显
        dry_thresh = np.where(
            (dist_edge_y > 0.24) & (dist_edge_x > 0.07),
            0.16,  # 实墨核心：偶见极细枯笔飞白
            0.44 + 0.22 * np.clip(1.0 - dist_edge_y * 3.0, 0.0, 1.0),  # 边缘与笔尾：拉丝分叉
        )
        raw_mask = (in_y & in_x & (streak > dry_thresh)).astype(np.float32)
        # 轻度抗锯齿并拉回实墨对比度（杜绝喷枪糊感）
        alpha = cv2.GaussianBlur(raw_mask, (0, 0), 1.1)
        alpha = np.clip((alpha - 0.22) * 1.9, 0.0, 1.0)
        alpha[:, :4] = 0.0
        alpha[:, -4:] = 0.0
        alpha[:4, :] = 0.0
        alpha[-4:, :] = 0.0

        rgb = parse_hex(color_hex)
        rgba = np.zeros((H, W, 4), dtype=np.uint8)
        rgba[..., 0], rgba[..., 1], rgba[..., 2] = rgb
        rgba[..., 3] = (alpha * 255).astype(np.uint8)
        assert float((alpha > 0.3).mean()) >= 0.15, "干笔横带墨迹过少"
        Image.fromarray(rgba, "RGBA").save(out_p)
        return {"out": str(out_p), "kind": kind, "size_px": [W, H], "ink_ratio": round(float((alpha > 0.3).mean()), 4)}

    if kind == "ink_cloud":
        S = max(320, int(width if width == height else min(width, height)))
        if S < 320:
            S = 560
        font_path = resolve_font(font, ("刀隶", "阿里妈妈刀隶体", "华康隶书", "隶书", "STXINGKA.TTF", "楷体"))
        missing = check_text_coverage(font_path, text)
        if missing:
            raise ValueError(f"云头字字体 '{font_path.name}' 缺失字符 {missing}")

        yy, xx = np.mgrid[0:S, 0:S].astype(np.float32)
        cx = cy = S / 2.0
        dx, dy = xx - cx, yy - cy
        rad = np.hypot(dx, dy)
        ang = np.arctan2(dy, dx)
        rng = np.random.default_rng(seed)
        p1, p2, p3 = rng.random(3) * 6.28
        wob = 0.085 * np.sin(3 * ang + p1) + 0.055 * np.sin(5 * ang + p2) + 0.032 * np.sin(8 * ang + p3)
        base_r = S * 0.40
        m = (rad < base_r * (1.0 + wob)).astype(np.float32)
        ba = np.asarray(
            Image.fromarray((m * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(S * 0.012)),
            dtype=np.float32,
        ) / 255.0
        ba = np.clip((ba - 0.42) * 3.0, 0.0, 1.0)
        # 边缘留白保证
        ba[:6, :] = 0.0
        ba[-6:, :] = 0.0
        ba[:, :6] = 0.0
        ba[:, -6:] = 0.0

        # 渲染文字并严格裁在云头轮廓内（绝不压出绿团外留白缺口！）
        g = _render_calligraphy_glyph(font_path, text, int(S * 0.65))
        scale = S * 0.54 / max(g.width, g.height)
        gn = g.resize((max(1, int(g.width * scale)), max(1, int(g.height * scale))), Image.LANCZOS)
        ga = np.zeros((S, S), dtype=np.float32)
        ox, oy = (S - gn.width) // 2, (S - gn.height) // 2
        ga[oy:oy + gn.height, ox:ox + gn.width] = np.asarray(gn, dtype=np.float32) / 255.0

        # 校验字形未被绿团过度裁切
        raw_glyph_sum = float((ga > 0.3).sum())
        clipped_ga = ga * ba
        clipped_sum = float((clipped_ga > 0.3).sum())
        assert raw_glyph_sum > 20 and clipped_sum / raw_glyph_sum >= 0.96, (
            f"云头字 '{text}' 超出云团边界过多(保留率={clipped_sum / max(raw_glyph_sum, 1):.2%})"
        )

        bg_c = np.array(parse_hex(color_hex), dtype=np.float32)
        fg_c = np.array(parse_hex(text_color_hex), dtype=np.float32)
        rgb = bg_c[None, None, :] * (1.0 - clipped_ga[..., None]) + fg_c[None, None, :] * clipped_ga[..., None]
        rgba = np.dstack([np.clip(rgb, 0, 255), ba * 255.0]).astype(np.uint8)
        Image.fromarray(rgba, "RGBA").save(out_p)
        return {
            "out": str(out_p),
            "kind": kind,
            "text": text,
            "font": font_path.name,
            "size_px": [S, S],
            "glyph_retention": round(clipped_sum / raw_glyph_sum, 4),
        }

    # paper_wash：淡彩宣纸 + 远山淡墨气（非素白平面底）
    W, H = max(640, int(width)), max(360, int(height))
    base_rgb = np.array(parse_hex(paper_hex), dtype=np.float32)
    tint_rgb = np.array(parse_hex(color_hex), dtype=np.float32)
    canvas = np.ones((H, W, 3), dtype=np.float32) * base_rgb[None, None, :]

    # 1) 多尺度淡彩墨韵
    n_big = (_smooth_noise(W, H, max(40.0, W * 0.08), seed + 1) - 0.5) * 2.0
    n_mid = (_smooth_noise(W, H, max(16.0, W * 0.025), seed + 2) - 0.5) * 2.0
    wash = np.clip(0.5 + 0.38 * n_big + 0.18 * n_mid, 0.0, 1.0)
    # 底部与四角微聚一层极淡远山墨雾
    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    nx, ny = xx / W, yy / H
    mountain = np.clip((ny - (0.68 + 0.07 * np.sin(nx * 5.2 + 0.7) + 0.04 * np.cos(nx * 11.0))) * 4.5, 0.0, 1.0)
    mist = np.clip(mountain * (0.65 + 0.35 * wash), 0.0, 1.0)
    ink_mix = np.clip(wash * 0.045 + mist * 0.075, 0.0, 0.14)
    canvas = canvas * (1.0 - ink_mix[..., None]) + tint_rgb[None, None, :] * ink_mix[..., None]

    # 2) 横向宣纸细纤维 + 微颗粒 + 柔和暗角
    fib_lo = _smooth_noise(max(16, W // 8), H, 0.6, seed + 5)
    fib = np.asarray(Image.fromarray((fib_lo * 255).astype(np.uint8)).resize((W, H), Image.BILINEAR), np.float32) / 255.0 - 0.5
    rng = np.random.default_rng(seed + 7)
    grain = rng.normal(0.0, 1.6, (H, W)).astype(np.float32)
    vig = ((nx - 0.5) ** 2 + (ny - 0.5) ** 2) * 18.0
    canvas += (fib * 5.5 + grain - vig)[..., None]

    out_im = Image.fromarray(np.clip(canvas, 0, 255).astype(np.uint8), "RGB")
    if out_p.suffix.lower() in (".jpg", ".jpeg"):
        out_im.save(out_p, quality=95)
    else:
        out_im.save(out_p)
    return {"out": str(out_p), "kind": kind, "size_px": [W, H], "paper_hex": paper_hex}


# ============================================================================
# CLI
# ============================================================================

def _parse_int_list(val: str | None) -> list[int] | None:
    if not val:
        return None
    return [int(x.strip()) for x in val.split(",") if x.strip()]


def _parse_float_list(val: str | None) -> list[float] | None:
    if not val:
        return None
    return [float(x.strip()) for x in val.split(",") if x.strip()]


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="标准化视觉资产算子库与清晰度门禁（asset_kit.py）")
    sub = p.add_subparsers(dest="cmd", required=True)

    # 1) check-res
    p_res = sub.add_parser("check-res", help="输入参考图/裁切区域清晰度门禁")
    p_res.add_argument("image", type=Path, help="参考图路径")
    p_res.add_argument("--box-w", type=float, required=True, help="目标 PPT 槽位宽（英寸）")
    p_res.add_argument("--box-h", type=float, required=True, help="目标 PPT 槽位高（英寸）")
    p_res.add_argument("--crop", type=str, default=None, help="可选裁切框 x0,y0,x1,y1（像素）")
    p_res.add_argument("--min-width", type=int, default=400, help="最低源图宽（默认 400px）")
    p_res.add_argument("--min-dpi", type=float, default=90.0, help="最低等效 DPI（默认 90）")
    p_res.add_argument("--no-fail", action="store_true", help="即使 MUST_REGENERATE 也返回 0")

    # 1b) measure-ref
    p_mref = sub.add_parser("measure-ref", help="探测参考单页几何拓扑、垂落边界与多边形切边顶点")
    p_mref.add_argument("image", type=Path, help="参考单页图路径")
    p_mref.add_argument("--canvas-w", type=float, default=13.333, help="目标画布宽（英寸，默认 13.333）")
    p_mref.add_argument("--canvas-h", type=float, default=7.5, help="目标画布高（英寸，默认 7.5）")

    # 2) seal
    p_seal = sub.add_parser("seal", help="生成带闭环自检的金石手刻印章")
    p_seal.add_argument("--text", required=True, help="印文（支持繁简自动适配，缺字硬报错）")
    p_seal.add_argument("--out", type=Path, required=True, help="输出 PNG 路径")
    p_seal.add_argument("--w-in", type=float, default=0.45)
    p_seal.add_argument("--h-in", type=float, default=0.62)
    p_seal.add_argument("--style", choices=["auto", "zhuwen", "baiwen"], default="auto")
    p_seal.add_argument("--font-style", default="zhuan", help="zhuan|gu_yin|kai|script|song")
    p_seal.add_argument("--font", default=None, help="显式指定字体路径或字族名")
    p_seal.add_argument("--shape", choices=["auto", "square", "rect", "oval"], default="auto")
    p_seal.add_argument("--bg-hex", default="#F2EFE3", help="宿主背景色 HEX（透纸/深底阴刻自适应）")
    p_seal.add_argument("--ink-hex", default=None)
    p_seal.add_argument("--cols", type=int, default=None)
    p_seal.add_argument("--rot", type=float, default=-1.2)
    p_seal.add_argument("--pad-ratio", type=float, default=0.08)
    p_seal.add_argument("--seed", type=int, default=31)

    # 3) calligraphy
    p_cal = sub.add_parser("calligraphy", help="生成书法大字组（alpha 安全叠加 + 防切/防撞断言）")
    p_cal.add_argument("--text", required=True)
    p_cal.add_argument("--font", required=True, help="字体路径或字族关键字")
    p_cal.add_argument("--out", type=Path, required=True)
    p_cal.add_argument("--layout", choices=["row", "stagger", "grid2x2", "col"], default="stagger")
    p_cal.add_argument("--color-hex", default="#22482D")
    p_cal.add_argument("--font-size", type=int, default=520)
    p_cal.add_argument("--sizes", default=None, help="逗号分隔逐字像素字号")
    p_cal.add_argument("--offsets-x", default=None)
    p_cal.add_argument("--offsets-y", default=None)
    p_cal.add_argument("--rotations", default=None)
    p_cal.add_argument("--spacing", type=float, default=0.84)
    p_cal.add_argument("--ink-bleed", type=float, default=0.5)
    p_cal.add_argument("--pad", type=int, default=24)
    p_cal.add_argument("--outline-hex", default=None, help="可选描边色 HEX（如细描金边）")
    p_cal.add_argument("--outline-px", type=int, default=0, help="描边像素宽度")

    # 4) cutout
    p_cut = sub.add_parser("cutout", help="智能前景抠图 + 棚拍去阴影 + 中式异形蒙版")
    p_cut.add_argument("src", type=Path, help="源图像路径")
    p_cut.add_argument("--out", type=Path, required=True, help="输出 RGBA PNG 路径")
    p_cut.add_argument("--no-remove-bg", action="store_true", help="跳过背景抠除，仅做蒙版/纸色处理")
    p_cut.add_argument("--remove-shadow", action="store_true", help="剥离贴边棚拍低饱和灰影")
    p_cut.add_argument("--grabcut", action="store_true", help="启用 GrabCut 边缘细化")
    p_cut.add_argument("--bg-tol", type=float, default=11.5)
    p_cut.add_argument("--target-paper-hex", default=None)
    p_cut.add_argument(
        "--mask",
        choices=["none", "quatrefoil", "octagon", "arch", "circle", "oval", "soft-edge", "diagonal-drape"],
        default="none",
    )
    p_cut.add_argument("--mask-border-hex", default=None, help="异形蒙版细边线颜色（如 #22502F）")
    p_cut.add_argument("--mask-border-px", type=int, default=0, help="异形蒙版边线像素宽度")
    p_cut.add_argument("--feather-px", type=int, default=16)
    p_cut.add_argument("--drape-profile", default=None, help="diagonal-drape 底边垂落比例，如 0.78,0.72,0.58,0.48,0.52")
    p_cut.add_argument("--no-crop", action="store_true")

    # 5) brush
    p_br = sub.add_parser("brush", help="生成干笔飞白横带 / 水墨云头数字 / 淡彩宣纸底纹")
    p_br.add_argument("--kind", choices=["dry_banner", "ink_cloud", "paper_wash"], required=True)
    p_br.add_argument("--out", type=Path, required=True)
    p_br.add_argument("--width", type=int, default=1600)
    p_br.add_argument("--height", type=int, default=280)
    p_br.add_argument("--color-hex", default="#22502F")
    p_br.add_argument("--text", default="壹")
    p_br.add_argument("--font", default=None)
    p_br.add_argument("--text-color-hex", default="#F7F4E9")
    p_br.add_argument("--paper-hex", default="#EFECE0")
    p_br.add_argument("--seed", type=int, default=23)

    return p


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.cmd == "check-res":
        crop = None
        if args.crop:
            vals = _parse_int_list(args.crop)
            if not vals or len(vals) != 4:
                raise SystemExit("--crop 必须为 x0,y0,x1,y1 四个整数")
            crop = (vals[0], vals[1], vals[2], vals[3])
        res = resolution_gate(
            args.image, args.box_w, args.box_h, crop_box=crop,
            min_width_px=args.min_width, min_dpi=args.min_dpi,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if (res["ok"] or args.no_fail) else 2

    if args.cmd == "measure-ref":
        res = measure_reference(args.image, canvas_w_in=args.canvas_w, canvas_h_in=args.canvas_h)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "seal":
        res = make_seal(
            text=args.text, out_path=args.out, w_in=args.w_in, h_in=args.h_in,
            style=args.style, font_style=args.font_style, font=args.font, shape=args.shape,
            bg_hex=args.bg_hex, ink_hex=args.ink_hex, cols=args.cols,
            rot=args.rot, pad_ratio=args.pad_ratio, seed=args.seed,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "calligraphy":
        res = make_calligraphy_title(
            text=args.text, font=args.font, out_path=args.out, layout=args.layout,
            color_hex=args.color_hex, font_size=args.font_size,
            sizes=_parse_int_list(args.sizes),
            offsets_x=_parse_int_list(args.offsets_x),
            offsets_y=_parse_int_list(args.offsets_y),
            rotations=_parse_float_list(args.rotations),
            spacing=args.spacing, ink_bleed=args.ink_bleed, pad=args.pad,
            outline_hex=args.outline_hex, outline_px=args.outline_px,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "cutout":
        res = smart_cutout(
            src_path=args.src, out_path=args.out,
            remove_bg=not args.no_remove_bg,
            remove_shadow=args.remove_shadow,
            use_grabcut=args.grabcut,
            bg_tol=args.bg_tol,
            target_paper_hex=args.target_paper_hex,
            mask=args.mask,
            mask_border_hex=args.mask_border_hex,
            mask_border_px=args.mask_border_px,
            feather_px=args.feather_px,
            drape_profile=_parse_float_list(args.drape_profile),
            crop_tight=not args.no_crop,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "brush":
        res = make_brush_asset(
            kind=args.kind, out_path=args.out,
            width=args.width, height=args.height,
            color_hex=args.color_hex, text=args.text, font=args.font,
            text_color_hex=args.text_color_hex, paper_hex=args.paper_hex,
            seed=args.seed,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
