# 蓝图规范（精简版）

完整规范见 ppt-template-cloner 技能的 `references/blueprint_spec.md`，此处只列本仓库编译器的必备字段。

## 画布
- 统一 16:9：`width_in: 13.333`，`height_in: 7.5`
- 所有坐标使用英寸

## slot 结构
```json
{
  "slot_id": "唯一标识",
  "kind": "text | image | rect | round_rect | art_title_png | decor_asset",
  "z_index": 0,
  "box": {"x_in": 0, "y_in": 0, "w_in": 1, "h_in": 1},
  "text_spec": { "content": "", "font_size_pt": 18, "max_chars": 20,
                 "max_lines": 1, "color_hex": "#EDE6D5", "align": "left",
                 "valign": "top", "font_name": "Didot" },
  "image_spec": { "file_path": "theme/bg.jpg", "subject_zone": "",
                  "copy_space_zone": "", "tone_brightness": "dark" },
  "fill_hex": "#29344F",
  "line_hex": "#A9A18C",
  "radius": 0.08,
  "motion": { "preset": "silky_rise", "duration_s": 0.5, "delay_ms": 240 }
}
```

## z_index 分层
| 层 | 范围 | 内容 |
|---|---|---|
| 背景 | 0 | 插画 / 底图 |
| 装饰 | 10 | 分隔线、色块 |
| 卡片 | 14–16 | 圆角矩形 |
| 图片 | 20 | 照片、艺术字 PNG |
| 文字 | 30 | 标题与正文 |

> **背景图必须 z_index = 0**，否则会盖住卡片。

## 硬规则
1. 单行文本 `max_lines: 1` 时编译器关闭自动换行，避免被挤断
2. 文字 `max_chars` 超出 ±8% 会被校验器报错
3. 图片框比例必须跟随素材比例，否则拉伸
4. `round_rect` 的 `radius` 是短边比例，0.5 = 胶囊
