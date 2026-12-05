# translate-paper

[![tests](https://github.com/lantrump/translate-paper-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/lantrump/translate-paper-skill/actions/workflows/tests.yml)

一个 Claude Code skill：把英文文献翻译成中文 Word，并尽量保持图表结构、把图内英文汉化。

> 状态：v0.4.0 公开测试版。已在文字版英文 PDF、matplotlib 统计图、Word 模板上完整实测；扫描版与复杂模板尚未覆盖。

它不是“PDF 一键翻译器”，而是一套可检查、可追溯的工作流：盘点 → 预读 → 术语 → 正文 → 图表 → 成稿 → 自查 → 交付。

## 能做什么

- 文字版 PDF / DOCX 的正文翻译，按指定模板输出 `.docx`
- 图内文字汉化：标题、坐标轴、图例、子图题；保留坐标、数据和显著性标记
- 原生 Word 表格（三线表 / 网格线）、表注、固定列宽、单元格换行
- 公式转原生 OMML（需要 pandoc）
- 文末附英文参考文献（不翻译）
- 存疑清单：每条写位置、原文、译法、依据、备选、**建议**

## 不能做什么

- 扫描版 PDF 的 OCR 全文识别（只提供图内文字的 OCR 辅助脚本）
- 自动判断所有术语；术语表需要人审
- 保证任意模板都能直接套用；模板是参数，首次使用需核对
- 图表矢量文字重排；复杂图仍可能需要手工微调

## 目录结构

```
SKILL.md                  # Claude Code 技能入口与规则
references/               # 工作流、图表手册、存疑模板、实测记录
scripts/
  inventory.py            # PDF 盘点：页数、文本量、图片、扫描判断
  ocr_labels.py           # 可选：图内文字 OCR（需 rapidocr）
  probe_figure.py         # 量图：尺寸、轴框、色块行/列范围
  figure_localize.py      # 按 plan.json 覆盖/重排/图例/刻度
  build_docx.py           # 按 spec.json 生成 Word
tests/                    # unittest，可离线复跑
examples/                 # 最小 spec 示例
```

## 环境要求

- Python 3.10+
- 依赖：`pip install -r requirements.txt`
- 公式：安装 [pandoc](https://pandoc.org/) 并加入 `PATH`（或设 `PANDOC_PATH`）
- 图内汉化：系统需有中文字体；找不到时设 `TRANSLATE_PAPER_FONTS=/path/to/fonts`
- 打开/导出 `.docx`：Word 或 LibreOffice（脚本本身不依赖）

可选 OCR：

```bash
pip install -r requirements-ocr.txt
```

## 安装为 Claude Code skill

把仓库放到 Claude Code 的 skills 目录：

```bash
# macOS / Linux
git clone https://github.com/lantrump/translate-paper-skill.git \
  ~/.claude/skills/translate-paper

# Windows (PowerShell)
git clone https://github.com/lantrump/translate-paper-skill.git `
  "$env:USERPROFILE\.claude\skills\translate-paper"
```

之后在 Claude Code 里说“翻译这篇文献 / 把图里的英文也翻译”，会匹配到本 skill。

## 快速开始

### 1. 盘点 PDF

```bash
python scripts/inventory.py paper.pdf inventory.json
```

### 2. 图片汉化

先量坐标：

```bash
python scripts/probe_figure.py fig.png --colors "190,76,234;242,91,172"
```

按输出写 `plan.json`，再执行：

```bash
python scripts/figure_localize.py plan.json
```

`plan.json` 支持 `covers`、`replacements`（含 `rotated`）、`legends`（双组）、`legend_rows`（任意组数/多行）、`redraw_ticks`。完整字段见 `scripts/figure_localize.py` 顶部说明。

### 3. 生成 Word

```bash
python scripts/build_docx.py specs/paper1.json
```

最小示例见 `examples/spec-minimal.json`。`config` 是**必填**的格式清单，没有内置默认；缺项会直接报错并列出缺哪些。格式必须来自模板、用户明确要求，或经用户确认的我方方案。

支持块类型：

`title / authors / heading / paragraph / abstract / keywords / figure / table / note / equation / reference / source / pagebreak`

要点：

- 表格给 `widths_cm` 会自动固定列宽；单元格内 `\n` 换行
- 表注用 `note` 块（五号、不缩进）
- 参考文献用 `reference` 块（英文、悬挂缩进）
- 段落可用 `"align": "left"`、`"indent": false` 放长链接

### 4. 跑测试

```bash
python -m unittest discover -s tests -v
```

测试会跳过缺少的字体或 pandoc，不写仓库目录。

## 规则摘要

- **缩写**：括号内保留英文；括号外单独出现译中文。方法名、电极名、统计量符号保留。
- **表格**：保持原文行列、表号、分组，不擅自拆表或并表。
- **参考文献**：英文原样附在文末，不翻译。
- **存疑**：默认不标红；统一进清单，每条写“我的建议”。
- **图表**：图不能降级成文字，表不能贴图；坐标、图例、刻度、显著性标记必须完整。
- **格式**：必须有出处（模板 / 用户要求 / 我方提案经确认）；不静默套默认，没确认不出 Word 成稿。

## 已知限制

- 只在文字版英文 PDF + matplotlib 统计图 + Word 模板上做过完整实测
- 扫描版、矢量图文字、复杂合并单元格未充分验证
- 图例/坐标仍需按 `probe_figure.py` 的量测结果手工填写 plan
- 公式字号跟随正文；模板要求不同字号时需自行调整
- 表格线只支持 `three_line` / `grid` 两种；.docx 模板由使用者读成 `config`，脚本不直接解析模板文件

## License

MIT
