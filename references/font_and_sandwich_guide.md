# 字体防错位、三明治分层与标准化资产指南（v2.1）

## 1. 面向普通人交付的「免费商用字体白名单」
为避免普通人打开 `.pptx` 后全部回退为微软雅黑，通用交付模式（`portable_free_commercial`）严格锁定单套演示不超过 **2 个中文字体家族（可配 1 个西文字体）**，优先从以下免费可商用字体中匹配最接近原片气质的组合：

| 风格气质 | 推荐标题字体 | 推荐正文字体 | 推荐西文 / 数字辅标 |
|---|---|---|---|
| 现代极简 / 科技汇报 | 思源黑体 Bold / 得意黑 | 思源黑体 Regular / MiSans | Inter / Georgia |
| 国风 / 杂志画报 / 人文 | 思源宋体 SemiBold / 霞鹜文楷 / 阿里妈妈刀隶体 | 思源宋体 Regular / 霞鹜文楷 | Georgia / Times New Roman |
| 活力波普 / 小红书亮色 | 站酷快乐体 / 得意黑 | 思源黑体 Medium | Montserrat / Arial |

> **字形覆盖与双节点铁律**：
> 1. 选定字体前必须通过 `scripts/pick_font.py --text "<实际文案>"` 或 `scan_fonts.py` 校验 `gdi=True` 与 **100% 字形覆盖**（特别排查繁体字、古诗词生僻字及直角引号 `「」` 风格，杜绝缺字静默回退或细线框违和）。
> 2. 写入 `.pptx` 时，统一由 `build_deck.py` / `pptx_motion_engine.apply_font()` 同时写入 `a:latin`、`a:ea`、`a:cs` 与 `defRPr`，并显式写入 `para.line_spacing` 与 `deck_model.py` 口径对齐。

---

## 2. 三明治分层策略（保神韵 + 保可编辑 + 严禁裸写临时脚本）

| 层级 | 载体与蓝图类型 | 适用元素 | 标准化生产方式（门禁要求） |
|---|---|---|---|
| **底层（底纹肌理层）** | `image` (`z=0`, `fit=cover`) | 淡彩宣纸肌理、远山墨韵、轻肌理卡片底 | `asset_kit.py brush --kind paper_wash` 或原创高清生图（须过门禁 0 `check-res`） |
| **中层（插图与装饰层）** | 原生矢量 `line`/`rect`/`oval` + 透明 PNG (`image`/`decor_asset`) | 细分隔线、内白框、圆环标记优先**原生矢量**；折扇/水墨画/海棠花窗/干笔笔刷/手刻印章下沉透明 PNG | 统一调 `scripts/asset_kit.py`（`cutout --remove-shadow`、`cutout --mask quatrefoil`、`seal --style auto`、`brush --kind dry_banner/ink_cloud`），严禁裸用 `stretch` 把固定比例 PNG 强拉变形 |
| **顶层（信息与艺术字层）** | **原生可编辑 `text`** + 少量下沉 `art_title_png` | 副标、目录、正文、竖排诗词、表格、页脚 **100% 原生可编辑文本框**；仅 120pt+ 错落毛笔主标、2×2 书法题字下沉透明 PNG | 原生文字强制使用 `tokens.type_scale` 角色（禁全写 `role="body"`）；书法大字统一调 `asset_kit.py calligraphy`（强制 alpha 叠加，内置防切/防撞/缺字断言） |

### 关键防翻车规则（源自青玉案/李白实战教训）
1. **印章深浅底自适应与防压字**：
   - 浅底宣纸用朱文（阳刻），深底（如 `#22502F` 墨绿或赭石，相对亮度 `<= 0.45`）必须用 `asset_kit.py seal --style auto --bg-hex "<底色>"` 自动切换高对比**实心朱底白文印**。
   - 印章坐标必须通过蓝图 `anchor` 相对锚定到宿主着墨区（或角标挂 `host: "@page"`），严禁多页共用死坐标导致长标题被骑脸压字。
2. **书法大字与云头数字安全边**：
   - 严禁手写无掩膜 `mask.paste(glyph, xy)` 叠加多字（会把前字一刀竖切）；必须走 `asset_kit.py calligraphy` 或 `brush --kind ink_cloud`，保证四边 ≥16px 透明安全边且云头白字不压出绿团留白缺口。
3. **竖排中文与拉丁字母口径**：
   - 竖排中文诗词用 `vertical: "eaVert"`，并先经 `deck_model.split_vertical_columns()` 按中文避头点分栏（杜绝列首出现孤逗号/孤句号）。
   - 正立竖排装饰英文（如 `Y U L I N L I N G` 字母正立纵向排列）使用 `vertical: "stacked"`，避免 `eaVert` 把拉丁字母整体顺时针放倒 90°。
4. **抠图严禁裸跑全局色键**：
   - 折扇/古画常含与底色接近的内部浅色纸面，裸跑全局色差阈值会把主体内部抠穿；统一调用 `asset_kit.py cutout`（边缘连通背景保护内部纸面 + `--remove-shadow` 剥离棚拍灰影 + 异形窗格蒙版替代粗糙 22px 矩形羽化）。

---

## 3. Windows 环境与中文路径操作要点
- **Python 路径**：优先用能 `import pptx, PIL, cv2, numpy, fontTools` 的系统 `python`；次选 `%USERPROFILE%\.workbuddy\skill-envs\ppt-skill\Scripts\python.exe`（若存在）。不要调用 Windows Store 占位 `python`。
- **中文路径读写**：所有图像读写必须使用 `PIL.Image.open` 或 `np.fromfile` + `cv2.imdecode`（见 `asset_kit.imread_unicode`），严禁裸调 `cv2.imread` / `cv2.imwrite`。
- **交付前嵌入字体提示**：如需将 `.pptx` 发到未安装对应字体的电脑播放，在 Microsoft PowerPoint 中打开一次，勾选 **「文件 → 选项 → 保存 → 将字体嵌入文件（仅嵌入演示文稿中使用的字符）」** 后保存即可；如已生成 `font_index.json`，同时确认目标字体 `embed_ok=True`。
