# XZ-ppt-skill

**丢一个链接，出一套原生可编辑的 PPT。**

把小红书 / 抖音上的参考模板，拆成「骨架 + 皮肤」两层：骨架（坐标、层级、字号、字数红线）全部锁死，
皮肤（配色、插画、文案）整套换掉。产出 100% 可编辑的 `.pptx`，不是截图拼的片子。

![演示](examples/demo.gif)

![全册示例](examples/01_all_pages.jpg)

> 示例为一套 18 页作品集模板换主题后的成品（原模板骨架来自公开分享，仅作技术演示）。

## v2.0 更新了什么

1. 坐标不再散落在几百个槽位里，收进 **tokens**（字号阶/行距/收缩容差/图片适配）与 **页型 archetypes**——同类页只写一份默认槽位，逐页只写差异。换主题时坐标不可能被改坏。
2. 图片按 **contain / cover / focal 焦点**落位，不再一律拉伸变形；文字排不进框会按 8% 容差**自动微缩**并打印清单。
3. 出片后有 **`lint_deck.py` 几何体检**：出界 / 文字溢出 / 图片拉伸 / 字号地板 / 文字互压。有 error 直接 exit 1，不靠眼睛找。
4. 本机字体索引（`scan_fonts.py` + `pick_font.py`）——选字体先量化再决定，不靠模型猜字体名。

---

## 这是什么

一套**增强 AI agent 能力的前置管线**，补上「从链接到蓝图」这一段：

```
链接 → 无水印素材 → 切页 → 量坐标 → 蓝图 → 动效 → pptx → 真机验收
```

## 这不是什么

- **不是一个双击即用的独立软件**。它是给 AI agent（如 WorkBuddy / Claude Code）读的技能包，需要 AI 来做「读图定版式」这一步判断。
- **不保证任意链接都能下**。抖音靠第三方补丁版 yt-dlp，小红书需要登录态。
- **不是跨平台**。真机验收依赖 Windows + Microsoft PowerPoint。

---

## 依赖

| 依赖 | 用途 | 必需性 |
|---|---|---|
| Python 3.10+ | 全部脚本 | 必需 |
| `python-pptx` `lxml` `pillow` `numpy` `opencv-python` | 生成与图像处理 | 必需 |
| `fonttools` | 读字体文件、建本机字体索引 | 选字体时必需 |
| ffmpeg | 视频抽帧 / 合成 | 必需 |
| Microsoft PowerPoint（Windows） | 真机渲染与动效验收 | 必需（仅验收环节） |
| `uv` / `uvx` | 拉取抖音补丁版 yt-dlp | 抖音必需 |
| `playwright` + Edge | 小红书抓取 | 小红书必需 |
| [ppt-template-cloner](https://github.com/) 技能 | 抽帧、校验、动效引擎、渲染验收 | 动效可选 |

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

### 2. 长图切页（如果是模板展示长图）

```bash
python scripts/slice_pages.py cases/我的案例/02_pages cases/我的案例/pages
```

### 3. 量坐标

```bash
python scripts/analyze_pages.py cases/我的案例/pages 1 18
```

输出 `bbox_1_18.json`，每页每个文字块的像素框与英寸坐标。

### 4. 建本机字体索引（选字体不再靠猜）

```bash
# 首次自动扫描本机字体目录并建索引（1–3 分钟；之后按 mtime 增量，几秒）
python scripts/scan_fonts.py --build-index

# 按「用途 + 气质」选字体，并给出「标题 × 正文」搭配 + 对比样张
python scripts/pick_font.py --brief "国风 封面 浓墨书法大字" --role title --pair --specimen "诗仙李白"
```

索引把每个字体量成可比较的数：风格标签、墨量 `ink`（单字墨/框比）、字面宽高比、
中文覆盖率 `cov`、PowerPoint 能否直接调用。**只记录字体文件名与路径，不复制字体文件**，
所以索引是每台机器现扫现用（已 gitignore），换机器重跑一次即可。

### 5. 写蓝图（这一步由 AI 做）

按 `references/blueprint_spec.md` 写 `blueprint.json`（schema：`schemas/template_blueprint.schema.json`）。
2.0 写法：顶层写 `tokens`（字号阶等），同类页抽成 `archetypes`，逐页只写 `overrides`。

### 6. 注入动效

```bash
python scripts/inject_motion.py
```

按语义自动给标题、卡片、图片、时间轴配动效与错峰延迟。

### 7. 编译 + 体检 + 验收

```bash
# 编译（2.0：自动适配图片、自动微缩文字，写出 <deck>_manifest.json）
python scripts/build_deck.py cases/我的案例/bp.json cases/我的案例/deck.pptx

# 几何体检（error 退出码非 0，可挂进流水线）
python scripts/lint_deck.py cases/我的案例/deck.pptx --json cases/我的案例/lint.json
```

`build_pptx.py` 是 v1.0 的编译器，保留可用；新案子建议走 `build_deck.py`。
在 Windows 上再用原版技能的 `render_verify.py` 导出 PNG / MP4 逐帧核对。

---

## 脚本一览

| 脚本 | 作用 | 输出 |
|---|---|---|
| `scripts/intake.py` | 抖音/小红书 链接 → 无水印视频或图集 | `cases/<名>/source_video.mp4` 或 `02_pages/` |
| `scripts/xhs_login.py` | 小红书扫码登录（一次性，登录态持久化） | `.edge_profile/.logged_in` |
| `scripts/slice_pages.py` | 模板展示长图 → 单页 PPT（自动识别卡片边界） | `pages/01.jpg …` |
| `scripts/analyze_pages.py` | 批量探测文字块坐标（像素 + 英寸） | `bbox_<起>_<止>.json` |
| `scripts/scan_fonts.py` | 扫描本机字体 → 覆盖率/墨量/标签 → 建索引 | `references/font_index.json/.md` |
| `scripts/pick_font.py` | 按气质选字体 + 标题×正文搭配 + 样张 | 候选清单 / `_font_specimen.jpg` |
| `scripts/build_pptx.py` | 蓝图 → 原生 pptx（v1.0 编译器，全部拉伸填框） | `.pptx` |
| `scripts/build_deck.py` | 蓝图 2.0 → 原生 pptx（tokens/页型/图片 contain-cover/文字自动微缩） | `.pptx` + `_manifest.json` |
| `scripts/lint_deck.py` | 出片后几何体检（出界/溢出/拉伸/字号地板/文字互压） | 终端表 + `lint.json` |
| `scripts/deck_model.py` | 2.0 解析层（tokens 合并 / 页型展开 / 折行与裁切计算，纯计算无 pptx 依赖） | — |
| `scripts/inject_motion.py` | 按语义批量注入动效与页间过渡 | `bp_motion.json` |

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

原则：**背景与装饰线不动；不用 Morph；不用 pop_in / spin。**

![动效过程](examples/02_motion.jpg)

---

## 已知限制

1. **抖音**依赖第三方补丁版 yt-dlp（`viking1304/yt-dlp@douyin-fix`）。上游改接口后可能失效。
2. **小红书**需要账号登录态，游客看不到笔记正文。
3. **裁切精度**：从压缩位图反推坐标，误差约 ±5–10px。源图小于 600px 宽时误差更明显。
4. **背景无法像素级还原**：文字压在插画上时，抹字只能靠 inpaint 猜回，会留痕。要 1:1 请直接要原始 `.pptx`。
5. **生图**：图片槽位需要外部生图平台按 `image_spec` 的构图约束产出，本仓库不含生图能力。
6. **lint 只算几何**：能抓溢出、重叠、拉伸、越界、字号过小，抓不了"标题压字难不难看""印章像不像手刻"。审美仍需人看渲染图。
7. **自动微缩不避让**：单个框装不下会自动缩字（≤8%），但文字撞到隔壁块不会自动挪位，只由 lint 报 `text_overlap`，需人改文案或调框。

---

## 声明

- 本仓库仅提供**工具链**，不包含任何第三方模板的原始素材。
- 用本工具复刻他人作品时，**仅限个人学习与内部演示**。对外发布或商用，请确保素材与字体均为原创或已获授权。
- 示例中的骨架来自公开分享的模板，仅用于演示技术可行性，不代表原创设计。

## 贡献

提 Issue 前先搜重复；PR 请从 `master` 切分支，并保持不引入新的重依赖。详见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## License

[MIT](LICENSE)
