# XZ-ppt-skill

**丢一个链接，出一套原生可编辑的 PPT。**

把小红书 / 抖音上的参考模板，拆成「骨架 + 皮肤」两层：骨架（坐标、层级、字号、字数红线）全部锁死，
皮肤（配色、插画、文案）整套换掉。产出 100% 可编辑的 `.pptx`，不是截图拼的片子。

![演示](examples/demo.gif)

![全册示例](examples/01_all_pages.jpg)

> 示例为一套 18 页作品集模板换主题后的成品（原模板骨架来自公开分享，仅作技术演示）。

## v2.2 更新了什么

1. **标准化资产算子库（`asset_kit.py`）**：内置 `check-res`（清晰度门禁，<400px 严禁硬裁）、`seal`（闭合超椭圆无断口 + 深浅底自动反色 + `fontTools` 缺字硬失败）、`calligraphy`（防竖切透明叠加排版）、`cutout`（梯度障碍连通背景抠图 + `--remove-shadow` 去棚拍灰影 + 6 种中式异形蒙版）与 `brush`（干笔飞白/水墨云头/宣纸底纹），彻底取代每案手写临时脚本。
2. **蓝图与编译器 v2.1（`deck_model.py` + `build_deck.py`）**：
   - 新增基于目标**着墨矩形（`ink_box`）**的相对锚定 `anchor`，印章/角标自动贴字且自动钳制在画布内；
   - 新增原生矢量 `line` / `oval`、`rect`/`round_rect` 纯描边无填充线框与 `radius=0` 修复、`fill_opacity`/`rotation`/`shadow`；
   - 修复图片透明度 OOXML 为合法 `a:alphaModFix`，并内置 250 DPI 智能降采样显著缩小 `.pptx` 体积；
   - 竖排文本独立字步进（`vertical="eaVert"` / `stacked`）+ 中文避头点分列工具 + `single_line`/`auto_shrink_pct` 生效 + `fontTools` 实际文案字形校验 + 6 种动效预设与 `morph` 过渡接线。
3. **视觉+排版+字形硬门禁（`lint_deck.py` + `visual_audit.py`）**：
   - `lint_deck.py` 联动 `*_fit_report.json`，新增中文避头点、WCAG 图文/印章低对比度、印章压字（`seal_overlaps_host`）、Z 轴遮挡/穿线/切图、嵌入 PNG 边缘硬切/缺字印章/棚拍阴影残边、`fontTools` 缺字检测与同页字号层级一致性；全面兼容 Windows 中文路径与 RGBA 透明掩膜。
   - `visual_audit.py` 对渲染 PNG 自动生成带本机真实中文字体标注的 `contact_sheet.jpg`（零豆腐块）、原稿对照图及逐页视觉自检清单。
4. **字体索引引擎升级（`scan_fonts.py` + `pick_font.py`）**：恢复西文字体收录（`role="latin"`）、修复系统安装 `gdi` 判定、校准 `ink`/`weight` 消除常规体污染 `hero_title`、扩充古诗词高频字覆盖检测；`pick_font.py` 新增 `--text` 实际文案 100% 字形过滤与 `--embed-ok`。
5. **前置管线与通用动效注入收口**：`intake.py` 修正仓内 `cases/` 落盘与中文路径安全；`slice_pages.py` 增强无黑框拼图/2×2 缩略卡自适应切分、开放顶底裁切比例 CLI 参数并输出每卡像素分辨率；`analyze_pages.py` 支持深底浅字/浅底深字双极性检测、横/竖排区分与分辨率体检摘要；`inject_motion.py` 重构为兼容 v1.0/v2.0 蓝图的通用 PPTX 动效注入 CLI，并优雅探测动效引擎。

> v2.0 基础能力继续保留：`tokens` 字号阶与 `archetypes` 页型复用、`contain/cover/focal` 图片落位、文字容差内自动微缩。

---

## 这是什么

一套**增强 AI agent 能力的前置与编译质检管线**，贯通从链接采集到原生 PPTX 交付：

```
链接 → 无水印素材 → 切页 → 骨架探测 → 字体量化选型 → 资产算子 → 蓝图 → 编译/动效 → 硬门禁体检 → 真机视觉自检
```

## 这不是什么

- **不是一个双击即用的独立软件**。它是给 AI agent（如 WorkBuddy / Claude Code）读的技能包，需要 AI 来做「读图定版式」与「终审审美判断」。
- **不保证任意链接都能下**。抖音靠第三方补丁版 yt-dlp，小红书需要登录态。
- **不是跨平台**。PowerPoint COM 真机渲染验收依赖 Windows + Microsoft PowerPoint。

---

## 依赖

| 依赖 | 用途 | 必需性 |
|---|---|---|
| Python 3.10+ | 全部脚本 | 必需 |
| `python-pptx` `lxml` `pillow` `numpy` `opencv-python` | 编译、图像处理与视觉质检 | 必需 |
| `fonttools` | 本机字体索引、真机字宽与实际文案字形校验 | 必需 |
| ffmpeg | 视频抽帧 / 合成 | 仅视频源必需 |
| Microsoft PowerPoint（Windows） | 真机渲染与动效验收 | 仅验收环节必需 |
| `uv` / `uvx` | 拉取抖音补丁版 yt-dlp | 抖音必需 |
| `playwright` + Edge | 小红书抓取 | 小红书必需 |
| `pptx_motion_engine.py`（可选外置引擎） | OOXML 动效与页间过渡写入 | 动效可选 |

安装：

```bash
pip install python-pptx lxml pillow numpy opencv-python playwright fonttools
```

---

## 快速开始

### 1. 拿素材

```bash
# 抖音（免 Cookie，自动用补丁版 yt-dlp）
python scripts/intake.py "<分享链接>" --case "我的案例"

# 小红书（先扫码登录一次）
python scripts/xhs_login.py
python scripts/intake.py "<分享链接>" --case "我的案例"
```

产物落在 `cases/<案例名>/`：抖音是 `source_video.mp4`，小红书图文是 `02_pages/*.jpg`。

### 2. 长图切页（自适应细黑框 / 无黑框阴影 / 2×2 缩略拼图）

```bash
python scripts/slice_pages.py cases/我的案例/02_pages cases/我的案例/pages --header-ratio 0.08 --footer-ratio 0.04
```

逐卡打印精确像素分辨率并自动标出 `<600px` 低清缩略页，支持 `--json` 导出切页清单。

### 3. 骨架探测 + 分辨率体检

```bash
python scripts/analyze_pages.py cases/我的案例/pages 1 18
```

输出 `bbox_01_18.json`，同时检出**浅底深字 / 深底浅字**文本块、区分**横排 / 竖排**并附带全册分辨率体检摘要。

### 4. 建本机字体索引（选字体不再靠猜）

```bash
# 首次扫描本机字体并建索引（1–3 分钟；之后增量 2–3 秒，纯查询 <0.5 秒）
python scripts/scan_fonts.py --build-index

# 按「用途 + 气质 + 实际文案」选字体，过滤 100% 字形覆盖并出搭配样张
python scripts/pick_font.py --brief "国风 封面 浓墨书法大字" --role title --text "雨霖铃寒蝉凄切" --pair --specimen "雨霖铃"

# 西文字体同样支持量化选型
python scripts/pick_font.py --brief "优雅 衬线" --role latin
```

索引记录风格标签、墨量 `ink`、字重 `weight`、字面宽高比、中文/西文覆盖率与本机 `gdi` 安装状态。**只记录路径与指标，不复制字体文件**（索引文件已 `.gitignore`），换机重跑一次即可。

### 5. 标准化素材制备（`asset_kit.py`）

```bash
# 清晰度门禁（<400px 或 <90 DPI 直接返回 MUST_REGENERATE）
python scripts/asset_kit.py check-res cases/我的案例/pages/04.jpg --box-w 4.0 --box-h 2.5

# 闭合超椭圆印章（深底自动切换朱底白文印，缺字硬失败）
python scripts/asset_kit.py seal --text "词牌" --bg-hex "#22502F" --out cases/我的案例/assets/seal.png

# 书法大字透明 PNG（非破坏性透明叠加 + 防边切与撞字断言）
python scripts/asset_kit.py calligraphy --text "感谢观看" --font "C:\Windows\Fonts\STXINGKA.TTF" --layout grid2x2 --out cases/我的案例/assets/thanks.png

# 智能抠图（保护内部浅色纸面 + 剥离棚拍灰影 + 异形花窗蒙版）
python scripts/asset_kit.py cutout raw_fan.png --remove-shadow --mask quatrefoil --out fan.png

# 干笔飞白笔刷 / 水墨云头数字徽章 / 宣纸远山底纹
python scripts/asset_kit.py brush --kind dry_banner --out banner.png
```

### 6. 写蓝图（这一步由 AI 做）

按 `references/blueprint_spec.md` 写 v2.1 `blueprint.json`（schema：`schemas/template_blueprint.schema.json`）：
顶层写 `tokens`（字号阶/行距/收缩容差），同类页抽成 `archetypes`，逐页只写 `overrides`，优先用原生矢量（`line`/`rect`/`oval`）与相对锚定 `anchor`。

### 7. 编译 + 动效 + 硬门禁体检 + 视觉自检

```bash
# 编译（v2.1：相对锚定、原生矢量、250 DPI 智能降采样、自动微缩文字，输出 _manifest.json 与 _fit_report.json）
python scripts/build_deck.py cases/我的案例/bp.json cases/我的案例/deck.pptx

# 可选：事后向任意已有 PPTX 注入动效与过渡（兼容 v1.0 / v2.0 蓝图，未装动效引擎时优雅提示跳过）
python scripts/inject_motion.py cases/我的案例/bp.json cases/我的案例/deck.pptx cases/我的案例/deck_motion.pptx

# 几何 + 视觉 + 字形硬门禁（联动 fit_report，有 error 退出码非 0）
python scripts/lint_deck.py cases/我的案例/deck.pptx --json cases/我的案例/lint.json

# 真机导图后的视觉自检总览（生成无豆腐块中文 contact_sheet.jpg + 逐页核查清单）
python scripts/visual_audit.py cases/我的案例/verify --orig-dir cases/我的案例/pages
```

`build_pptx.py` 是 v1.0 兼容编译器，继续保留可用；新项目建议走 `build_deck.py`。

---

## 脚本一览

| 脚本 | 作用 | 输出 |
|---|---|---|
| `scripts/intake.py` | 抖音/小红书 链接 → 无水印视频或图集 | `cases/<名>/source_video.mp4` 或 `02_pages/` |
| `scripts/xhs_login.py` | 小红书扫码登录（一次性，登录态持久化） | `.edge_profile/.logged_in` |
| `scripts/slice_pages.py` | 展示长图 → 单页 PPT（自适应细黑框/无框阴影/2×2 缩略卡） | `pages/01.jpg …` + 分辨率报告 |
| `scripts/analyze_pages.py` | 批量探测文字块坐标（深浅双底 + 横竖排区分 + 分辨率体检） | `bbox_<起>_<止>.json` |
| `scripts/scan_fonts.py` | 扫描本机中/西文字体 → 覆盖率/墨量/字重/GDI/标签 → 建索引 | `references/font_index.json/.md` |
| `scripts/pick_font.py` | 按气质与实际文案选字体 + 标题×正文搭配 + 样张 | 候选清单 / `_font_specimen.jpg` |
| `scripts/asset_kit.py` | 标准化资产算子（清晰度门禁/印章/书法字/去影抠图/花窗/笔刷） | 透明 PNG / 门禁 JSON |
| `scripts/deck_model.py` | v2.1 蓝图解析层（tokens/页型展开/相对锚定/横竖排折行与字形检查） | — |
| `scripts/build_deck.py` | 蓝图 v2.1 → 原生 pptx（原生矢量/透明/250 DPI 降采样/动效） | `.pptx` + `_manifest.json` + `_fit_report.json` |
| `scripts/build_pptx.py` | 蓝图 v1.0 兼容编译器 | `.pptx` |
| `scripts/inject_motion.py` | 通用 PPTX 动效与过渡注入器（兼容 v1.0/v2.0，支持 `--auto` 与 `morph`） | `<out>.pptx` |
| `scripts/lint_deck.py` | 出片后几何+视觉+字形硬门禁（溢出/避头点/低对比/遮挡/坏图/缺字） | 终端表 + `lint.json` |
| `scripts/visual_audit.py` | 渲染 PNG 总览拼图（真实中文字体标注）与像素级自检清单 | `contact_sheet.jpg` + `visual_audit.json/.md` |

---

## 动效语法（本项目的默认口径）

| 元素 | 效果 | 时长 / 延迟 |
|---|---|---|
| 页间过渡 | 淡入 | 0.5s |
| 花体主标 | 上浮渐显 | 0.65s / 0ms |
| 衬线大标 | 上浮渐显 | 0.55s / 130ms |
| 卡片 | 上浮渐显 | 0.55s / 240ms |
| 图片 | 上浮渐显 | 0.5s / 320ms 起错峰 |
| 正文 | 纯淡入 | 0.45s / 430ms |
| 时间轴节点 | 逐点亮 | 每个错 110ms |

原则：**背景与装饰线静止；非必要不滥用夸张弹跳。** 如需动效写入，将可选 `pptx_motion_engine.py` 所在目录配入环境变量 `PPT_ENGINE_DIR` 即可，未配置时脚本自动跳过且不报错。

![动效过程](examples/02_motion.jpg)

---

## 已知限制

1. **抖音**依赖第三方补丁版 yt-dlp（`viking1304/yt-dlp@douyin-fix`）。上游改接口后可能失效。
2. **小红书**需要账号登录态，游客看不到笔记正文。
3. **裁切精度**：从压缩位图反推坐标，误差约 ±5–10px；源图小于 600px 宽时仅作版式参考，小于 400px 时请用 `asset_kit.py check-res` 拦停并重新生图。
4. **背景无法像素级还原**：文字压在复杂插画上时，要 1:1 请直接获取原始 `.pptx` 或用外部生图重绘干净背景。
5. **生图**：写实/国画主视觉仍需外部生图平台按 `image_spec` 产出，本仓库不含大模型生图能力（参数化印章/书法/笔刷/花窗抠图已由 `asset_kit.py` 覆盖）。
6. **审美仍需终审**：`lint_deck.py` 与 `visual_audit.py` 已覆盖溢出、避头点、低对比度、遮挡、边缘硬切、缺字与空洞检测，但整体版面气韵与图文叙事契合度仍建议结合 `contact_sheet.jpg` 做一次人工/干净上下文视觉终审。
7. **自动微缩不避让**：单个框装不下会在容差内微缩，超限时直接报 `error` 拦停，不会静默击穿字号下限，需调整文案或框体。

---

## 声明

- 本仓库仅提供**自研工具链（MIT）**，不包含任何第三方模板的原始素材或无授权第三方脚本。
- 用本工具复刻他人作品时，**仅限个人学习与内部演示**。对外发布或商用，请确保素材与字体均为原创或已获授权。
- 示例中的骨架来自公开分享的模板，仅用于演示技术可行性，不代表原创设计。

## 贡献

提 Issue 前先搜重复；PR 请从 `master` 切分支，并保持不引入新的重依赖。详见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## License

[MIT](LICENSE)
