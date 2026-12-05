# Changelog

## 0.3.0 — 2026-12-05

首次公开发布版本。

### 新增
- `build_docx.py`
  - `reference` 块：英文参考文献，悬挂缩进、左对齐、五号
  - `note` 块：表注五号、不缩进
  - 表格 `widths_cm` 固定列宽（关闭 autofit，同时设列宽与单元格宽）
  - 单元格 `\n` 手动换行
  - 段落 `align="left"`、`indent=false`
- `figure_localize.py`
  - `legend_rows`：任意组数、多行图例
  - 跨平台字体查找（`TRANSLATE_PAPER_FONTS` 可覆盖）
- `probe_figure.py`：量图片尺寸、轴框、色块行/列范围
- `tests/`：标准库 unittest，覆盖建稿、盘点、量图、图片本地化
- `examples/spec-minimal.json`

### 修复
- 图例标签顺序错误（`组1/均值/组2/中位数` 被取成 `组1/组2/均值/中位数`）
- 去掉个人机器上的 pandoc 绝对路径，改为 `PANDOC_PATH` / `PATH` / 常见位置

### 规则调整
- 缩写：括号内保留英文，括号外译中文
- 表格：保持原文行列、表号、分组，不擅自拆并
- 存疑：不默认标红，统一进清单并写建议
- 参考文献：英文原文附后，不翻译
- PDF 导出不属于本 skill

## 0.1.0 — 2026-12-03

内部初版：盘点、预读、术语、正文、基础图表、build_docx。
