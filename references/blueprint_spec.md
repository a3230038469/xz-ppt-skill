# 1:1 锁槽蓝图规范（Blueprint Specification v2.2）

本规范定义 `templates/<模板名>/blueprint.json` 的核心契约（对应 Schema：`schemas/template_blueprint.schema.json`），确保静态与动态参考统一编译为可校验、可复用的资产包，并保持对 v1.0 / v2.0 / v2.1 蓝图的完全向后兼容。

---

## 1. 静态几何层（Strict Slot Lock）
- 坐标统一使用 16:9 标准英寸坐标系（`13.333 × 7.5 in`），直接映射到 `python-pptx` 的 `Inches()`。
- 每个元素显式标注 `z_index`（自底向上渲染顺序：底图 `0` → 肌理/色块 `10` → 主体图 `20` → 艺术大标题/正文 `30+`），确保遮挡层次 1:1 复刻。
- 文本槽位建议填写 `max_chars`（按原模板实测字数的 `0.85×–1.05×` 锁死）与 `max_lines` / `single_line`；无论是否填 `max_chars`，编译器与校验器均会按真实框宽/框高执行 `fit_text()` 拟合兜底。

## 2. 图片槽位构图护栏（Anti-Clash Copy Space）
模板态下（`file_path` 为空）每个 `kind: "image"` 槽位必须完整填写 `image_spec` 构图护栏：
- `subject_zone`：画面主体所在区域（如“右侧 1/3 人物半身”）；
- `copy_space_zone`：为叠加文字预留的干净留白区（如“左侧 45% 深色柔和背景”）；
- `copy_space_min_pct`：留白占比下限（默认 `35`）；
- `tone_brightness`：与叠字颜色匹配的明暗基调（深底配浅字，浅底配深字）；
- `flow_direction`：主视觉构图动势与视线流动方向（如“上部满幅、左缘下垂至78%、右下斜向留白”）；
- `edge_treatment`：边界处理方式（`organic_diagonal_fade | vector_polygon_cut | quatrefoil_window | hard_frame | full_bleed`）；
- `prompt_template`：强制包含“无任何文字/水印（no text, no letters）”及上述构图与动势约束。

## 3. 动态编排层与 Morph 防断链规则
- **相邻绑定对**：当某页 `transition.type == "morph"` 时，必须在 `transition.morph_paired_prev_id` 中记录依赖的前一页 `slide_id`，两页对应图形设置一致的 `morph_anchor`（`build_deck.py` 自动补齐 `!!` 前缀并调用 `enable_morph()`）。
- **删页降级**：若删掉或重排导致 `morph_paired_prev_id` 断链，`validate_blueprint.py --auto-fix-morph` 自动将该页平滑降级为 `transition.type = "fade"` + `silky_rise`。
- **完整动效预设**：`build_deck.py` 支持 `silky_rise` / `silky_glide` / `fade_in` / `scale_in` / `wipe` / `pop_in` 六种预设与 `fade` / `morph` / `push` / `wipe` / `cut` 五种页间过渡，并通过 `_locate_engine()` 自动探测 `pptx_motion_engine.py`（未安装时优雅跳过不崩溃）。

---

## 4. tokens（设计令牌）

蓝图顶层 `tokens` 将散落的数字常量收口管理，缺省按 `deck_model.DEFAULT_TOKENS` 补全：

```json
"tokens": {
  "version": "2.1",
  "type_scale": { "hero": 180, "title": 30, "subhead": 18, "body": 11.5, "caption": 9, "numeral": 46 },
  "shrink_tolerance": 0.08,
  "line_spacing": { "title": 1.15, "body": 1.45 },
  "vertical_char_step": 1.06,
  "vertical_col_spacing": 1.25,
  "image_fit_default": "cover",
  "downsample_dpi": 250,
  "floor_pt": 8.0,
  "canvas_tolerance_in": 0.05
}
```

- **语义字号阶（`role`）**：`text_spec.role ∈ {hero, title, subhead, body, caption, numeral}`。**禁止把全册不同层级文本都标成 `role: "body"` 并硬编码字号**（`validate_blueprint.py` 会发出 `type_scale` 架空预警）。
- **微缩容差与优先级**：`tokens.shrink_tolerance` 优先；若未显式写，则自动继承 `font_policy.auto_shrink_pct / 100`；默认 `0.08`。**横排与竖排一律严守 `shrink_tolerance` 与 `floor_pt` 双下限**，装不下时如实标记 `ok: false` 报错，绝不无上限硬缩。
- **行距与字宽口径一致**：`build_deck.py` 真正写入 `para.line_spacing`（与 `deck_model.fit_text()` 完全同口径），并完整写入 `a:latin` + `a:ea` + `a:cs` 及 `defRPr`；若本机存在 `references/font_index.json`，`deck_model.py` 自动读取字体真实 `aspect` 校准字宽。
- **图片默认适配**：照片类默认 `cover`（配合 `focal: [fx, fy]` 裁切不变形）；`art_title_png` / `decor_asset` 默认 `stretch`；立轴/整幅手卷/抠图主体显式写 `"fit": "contain"`。

---

## 5. 页型（archetypes）与递归深合并（overrides）

同一类页只写一份默认槽位，逐页只写差异：

```json
"archetypes": {
  "chapter": {
    "role": "chapter",
    "slots": [ { "slot_id": "title", "kind": "text", "box": {...}, "text_spec": {...} }, ... ]
  }
},
"slides": [
  {
    "slide_id": "P03",
    "archetype": "chapter",
    "overrides": {
      "title": { "text_spec": { "content": "调名与格律" } },
      "r":     { "_remove": true }
    }
  }
]
```

规则（与 `deck_model._deep_merge` 严格一致）：
- `overrides.<slot_id>` 是**递归深合并（Deep Merge）**：嵌套字典（如 `text_spec`、`image_spec`、`box`、`anchor`、`motion`）只覆盖写出的子键，未写子键自动沿用页型默认值；
- `{"_remove": true}` 删除继承来的槽位；任意键写 `null` 表示删除该键（如 `"fill_hex": null` 删除继承的实心填充，变为纯线框）；
- `overrides.<新slot_id>` 作为本页新增槽位注入（自动补齐 `slot_id`）；
- v1.0 扁平 `slides[].slots` 与 v2.0/v2.1 `archetype` 完全兼容，解析统一入口为 `deck_model.resolve_slides(bp, base_dir=...)`（保留 `resolve_pages` 别名）。

---

## 6. v2.1 / v2.2 核心能力：多目标拓扑锚定、原生矢量与设计豁免权

### 6.1 相对锚定与比例约束（`anchor`）
用于印章、角标、分隔竖线等依附于可变长文字的元素，支持单目标或组合目标外接框（`target: ["title", "sub"]`）及 `match_height` / `match_width`、`side: "overlay"`：

```json
{
  "slot_id": "vline",
  "kind": "line",
  "orientation": "vertical",
  "box": { "w_in": 0.02, "h_in": 1.2 },
  "anchor": { "target": ["title", "sub"], "side": "left", "align": "center", "gap_in": 0.25, "match_height": 1.05 }
}
```

- 在 `resolve_slides()` 阶段按拓扑序解析，基于 `target` 的**估算着墨矩形 `ink_box`**动态计算 `x_in` / `y_in` / `w_in` / `h_in`，并自动同步 `line` 的 `x1_in..y2_in`；
- 默认钳制在画布边界 `[0, W-w] × [0, H-h]` 内（`allow_bleed: true` 或 `clamp: false` 时跳过）；
- `seal*` 槽位使用 `anchor` 时自动回填 `host = targets[0]`。

### 6.2 原生矢量原语与异形母题（支持图片填充与 Morph）
- `kind: "line"`：原生直线连接符（`MSO_CONNECTOR.STRAIGHT`），支持 `orientation`（`horizontal`/`vertical`/`diag_down`/`diag_up`）或显式 `x1_in/y1_in/x2_in/y2_in`、`line_hex`、`line_pt`、`line_dash`、`line_opacity`，**严禁用 301% 拉伸的细条 PNG 充当分隔线**；
- `kind: "polygon"`：原生自由多边形（`points_in: [[x0,y0], ...]`），用于几何折面切边，**严禁用随机锯齿撕纸代替几何折面**；
- `kind: "custom_shape"`：原生 `<a:custGeom>` 矢量异形母题（`shape_preset: quatrefoil | arch | octagon | diamond | pill | cloud_top`），支持纯色填充 OR `image_spec.file_path` 图片填充（`<a:blipFill>` + `cover` 裁切），并支持 `morph_anchor` 跨页平滑变形；
- `kind: "oval"`：原生椭圆/正圆；`rect` / `round_rect` / `oval` / `polygon` / `custom_shape` 全面支持描边、透明填充、`rotation`、`shadow`。

### 6.3 原作设计豁免权（`design_intent`）
在 `archetypes.*` 或 `slides[]` 上声明 `design_intent`（支持 `intentional_bleed`、`intentional_whitespace`、`intentional_rich_artwork`、`intentional_overlap`），以及槽位级 `morph_stage: true`（离屏预备元素），`validate_blueprint` / `lint_deck` / `visual_audit` 将如实记为“设计豁免”而不报伪预警。

### 6.4 竖排排版与避头点
- `text_spec.vertical` 支持：
  - `true` / `"eaVert"`：中文古籍竖排（`a:bodyPr vert="eaVert"`，拉丁字母顺时针旋 90°）；
  - `"stacked"`：正立堆叠竖排（`a:bodyPr vert="wordArtVert"`，拉丁字母正立上下排布，适合竖排英文装饰标）；
- 竖排字步进采用独立的 `tokens.vertical_char_step`（默认 `1.06`），**不再误乘横排行距 `1.45`**；显式 `\n` 作为换列符保留；`valign` 不再被粗暴覆盖；
- `text_spec.single_line` 与 `word_wrap` 前后端口径完全统一；
- 切分多列古诗词/长文时，调用 `deck_model.split_vertical_columns(text, max_chars)` 自动处理中文避头点（严禁 `，。、；：！？）》】」』”’·…` 落于列首）。

---

## 7. 媒体智能降采样与契约输出

- **智能降采样**：`build_deck.py` 嵌入本地 PNG/JPG 前，若文件 > 200KB 且分辨率超过目标槽位在 `250 DPI`（考虑 cover 裁切后的可视区）需求的 `1.6×`，自动在内存中 LANCZOS 等比降采样（保留 RGBA 透明通道），遏制 PPTX 体积膨胀。
- **`<deck>_manifest.json`（v2.1）**：保留顶层 `<slide_id>` 字典兼容，同时新增有序 `"slides": [{index, slide_id, role, archetype, slots}, ...]`，单槽记录 `kind / shape_name / z_index / box / ink_box / fit / role / content / font_name / size_pt / vertical / single_line / allow_bleed / host / allow_overlap / file / source_px / stretch_pct / line_hex / fill_hex`。
- **`<deck>_fit_report.json`（v2.1）**：顶层提供 `shrink_tolerance` 与 `summary: {ok, overflow_count, severe_shrink_count, stretch_warn_count, missing_glyph_count}`，基于 `fontTools` 对每条实际文案执行字形覆盖校验。

---

## 8. 双闸门校验口径（编译前 + 编译后）

```bash
# 闸门 1：编译前蓝图护栏（v1.0 / v2.0 / v2.1 全量展开校验）
python scripts/validate_blueprint.py blueprint.json

# 编译原生 PPTX（写出 _manifest.json 与 _fit_report.json）
python scripts/build_deck.py blueprint.json deck.pptx

# 闸门 2：出片后几何 + 视觉特征体检（自动联动 _manifest.json 与 _fit_report.json）
python scripts/lint_deck.py deck.pptx --json lint.json
```

### 闸门 1：`validate_blueprint.py` 核心拦截项
- **error**：未定义 archetype、Morph 断链、**逻辑页序错误**（章节封面置末或紧挨封底无正文）、宽高非法、严重越界、超 `max_chars` 容差、`fit_text` 溢出或低于 `floor_pt`、行首/竖排列首避头标点、字体缺字、图片缺失、**引用 `02_pages/` / `03_slides/` 原截图裁片**、**素材分辨率门禁失败**（`image` 源宽 `<400px` 或落位 `<72 DPI`）、未填图槽缺构图护栏。
- **warn**：略超 `max_chars`、`fit=stretch` 比例畸变 `>15%`、静态文本互压、文本穿线、印章覆盖宿主着墨区、同页 `body` 字号混乱、全局架空 `tokens.type_scale`、`anchor` 触发画布边界钳制。

### 闸门 2：`lint_deck.py` 核心判定口径
- `error` 级：`out_of_canvas`、`text_overflow`（含横向溢出与竖排）、`image_stretch`、`font_floor`、`asset_from_source`、`seal_orphan` / `seal_overlaps_host`、避头标点、图文极低对比度、缺失字形、联动 `fit_report.json` 溢出/暴缩。
- 退出码：无 error 为 `0`，有 error 为 `1`（`--strict` 时 warn 也算失败）。双闸门均 0 error 后方可进入 `render_verify.py` 真机渲染与视觉终审。
