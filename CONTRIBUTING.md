# 贡献指南

## 提 Issue 前

先搜一遍已有 Issue，避免重复。

## 提 PR

1. 从 `master` 切分支：`git checkout -b feat/your-feature`
2. 保持脚本**不引入新的重依赖**（已经够多了）
3. 涉及 Windows 路径的地方，用 `pathlib.Path`，不要手拼字符串
4. 提交前跑一遍自检：

```bash
python -m py_compile scripts/*.py
```

5. PR 描述里写清楚：**改了什么、为什么、怎么验证的**

## 代码风格

- 中文注释可以，但日志和报错信息尽量简洁
- 不要 `print` 大段调试信息，用有意义的提示
- 所有用户可见的输出保持中文

## 不要提交

- `cases/` 下的素材（体积大且有版权）
- `.edge_profile/`（含登录态）
- 任何 `.pptx` 成品

这些已在 `.gitignore` 里。
