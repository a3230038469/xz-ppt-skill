# 1:1 锁槽蓝图规范（Blueprint Specification）

本规范定义 `templates/<模板名>/blueprint.json` 的核心字段，确保静态与动态参考均编译为同一套可校验、可复用的资产包。

## 1. 静态几何层（Strict Slot Lock）
- 坐标统一使用 16:9 标准英寸坐标系（`13.333 × 7.5 in`），便于直接映射到 `python-pptx` 的 `Inches()`。
- 每个元素必须显式标注 `z_index`（自底向上渲染顺序：底图 `0` → 肌理/色块 `10` → 主体图 `20` → 艺术大标题/正文 `30+`），确保遮挡层次 1:1 复刻。
- 文字槽位必须填写 `max_chars`（按原模板实测字数的 `0.85×–1.05×` 锁死）与 `max_lines`，换主题时 AI 严禁超额写长文。

## 2. 图片槽位构图护栏（Anti-Clash Copy Space）
每个 `kind: "image"` 槽位必须完整填写 `image_spec`：
- `subject_zone`：画面主体所在区域（如“右侧 1/3 人物半身”）；
- `copy_space_zone`：为叠加文字预留的干净留白区（如“左侧 45% 深色柔和背景”）；
- `copy_space_min_pct`：留白占比下限（默认 `35`）；
- `tone_brightness`：与叠字颜色匹配的明暗基调（深底配浅字，浅底配深字）；
- `prompt_template`：强制包含“无任何文字/水印（no text, no letters）”及上述构图约束。

## 3. 动态编排层与 Morph 防断链规则
- **相邻绑定对**：当某页 `transition.type == "morph"` 时，必须在 `transition.morph_paired_prev_id` 中记录它依赖的前一页 `slide_id`，且两页对应图形使用一致的 `!!` 开头 `morph_anchor`。
- **删页降级**：若用户在阶段 2 删掉了 `morph_paired_prev_id` 对应的页面，或调整了页面顺序使其不再紧邻上一页，`validate_blueprint.py` 会自动报错并提示将该页平滑降级为 `transition.type = "fade"` + 领舞元素 `silky_rise`。
- **静态模板默认态**：静态截图生成的蓝图默认 `transition.type = "none"` 或轻量 `"fade"`，各槽位 `motion.preset = "none"`；若用户希望静图也带丝滑动态，可一键对标题与正文群组施加 `silky_rise` + `80ms` 错峰。

---

## 4. 2.0 新增：tokens（设计令牌）

蓝图顶层可加 `tokens`，把"凭手感填数字"的地方收成一套常量。缺省时按 `deck_model.DEFAULT_TOKENS` 补全。

```json
"tokens": {
  "type_scale": { "hero": 180, "title": 30, "subhead": 18, "body": 11.5, "caption": 9, "numeral": 46 },
  "shrink_tolerance": 0.08,
  "line_spacing": { "title": 1.15, "body": 1.45 },
  "image_fit_default": "cover",
  "floor_pt": 8.0
}
```

- **槽位可以只写 `role` 不写字号**：`text_spec.role ∈ {hero, title, subhead, body, caption, numeral}`，字号由 `type_scale` 取。写了 `font_size_pt` 则以写的为准（老稿迁移即此路径，不动既有设计）。
- **`shrink_tolerance`**：文字排不进框时允许自动微缩的比例上限（默认 8%）。超过则**报错而不是硬缩**，交人判断改写文案或调框。
- **`image_fit_default`**：照片类默认 `cover`。理由：框是从参考稿描出来的，长宽比和图片素材几乎不会相等，`contain` 会留白边，`cover` 只裁掉一点边。需要完整露全图（立轴、整幅手卷、产品抠图）时对单个槽位显式写 `"fit": "contain"`。
- **`floor_pt`**：字号地板。低于它是 error，不是审美问题——投屏看不清。
- 字体只走 `font_policy`（heading / body）+ 槽位 `font_name` 覆盖，不做字体变量替换；换字体请用 `pick_font.py` 选好后改 `font_policy`。

## 5. 2.0 新增：页型（archetypes）与单页 override

同一类页（封面/目录/章节/赏析/结尾）只写一份默认槽位，每页只写差异，换主题时坐标不可能被改坏。

```json
"archetypes": {
  "chapter": { "slots": [ { "slot_id": "sub", "kind": "text", "box": {...}, "text_spec": {...} }, ... ] }
},
"slides": [
  { "slide_id": "P03", "archetype": "chapter",
    "overrides": { "ch": { "image_spec": { "file_path": "theme/ch1_word.png" } },
                   "pg": { "text_spec": { "content": "03" } },
                   "r":  { "_remove": true } } }
]
```

规则：
- `overrides.<slot_id>` 是**浅合并**：写哪个键就替换哪个键（`box`、`text_spec`、`image_spec`、`motion`、`z_index`、`kind`），没写的沿用页型。
- `{"_remove": true}` 删掉继承来的槽位；槽位里某个键写 `null` 表示删该键。
- `overrides.<新slot_id>` 整块就是新槽位（不复用页型里的同名位置）。
- 页型里的 `slots` 必须自带 `slot_id`；同一页型内 `slot_id` 唯一。
- 老蓝图不必改：`slides[].slots` 与 `archetype` 二选一，解析器两者都认（有 `archetype` 走合并，没有就直接用 `slots`）。

## 6. 出片后体检（lint）与判定口径

`build_deck.py` 只管编译并写出 `*_manifest.json`（记录每槽 kind / fit / role），**判定交给 `lint_deck.py`**，两者口径分离，避免"自己判自己"。

| 级别 | 检查项 | 判据 |
|---|---|---|
| error | `out_of_canvas` | 元素越出画布 ±0.06in |
| error | `text_overflow` | 按真实字号与框宽折行算，用高 > 框高 ×1.12 |
| error | `image_stretch` | 无裁剪且长宽比偏差 >5%（`fit: stretch` 的装饰/艺术字槽除外） |
| error | `font_floor` | 字号 < `floor_pt`（默认 8pt） |
| warn | `text_overlap` | 两块文字**着墨区**交叠 > 28%（按实际行数算，不按空框） |
| warn | `empty_text` | 纯文本框无内容（形状/色块不算） |
| info | `text_over_image` | 文字压在小图（<45% 画布）上；标题压图常是设计意图 |

退出码：无 error 为 0，有 error 为 1（`--strict` 时 warn 也算失败）。CI 或批量出片时串起来用：

```bash
python scripts/build_deck.py blueprint.json deck.pptx && python scripts/lint_deck.py deck.pptx || exit 1
```

已知边界（不要指望它替你审美）：lint 只算几何，不管"标题压字是否难看""撕纸是否太平""印章像不像手工刻的"；也没有"文字撞进邻块"的自动避让——只报不改。出现 `text_overlap` 时要人改文案或挪框。

