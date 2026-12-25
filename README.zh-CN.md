# sheet-analyst

[English](README.md) | [简体中文](README.zh-CN.md)

一个零依赖的 Agent Skill 与命令行工具，用于清洗、剖析、分组汇总并可视化 CSV / TSV / Excel（`.xlsx`）表格。仅依赖 Python 3.8+ 标准库，无需 `pip install`，无需 pandas、openpyxl 或 matplotlib，也无需联网。

## 亮点

- **开箱即用**：复制目录后直接 `python scripts/analyze_sheet.py <文件>`。
- **真实清洗**：表头规范化、首尾空格清理、缺失标记识别、空行与重复行去除、数值/日期类型转换、可选数值缺失填充。
- **真实统计**：逐列类型推断、缺失与唯一值计数、数值列 min/max/mean/median/sum/stdev、类别频次 Top N。
- **分组聚合**：支持按一列或多列做 `sum`、`mean`、`count`、`min`、`max`。
- **不靠绘图库出图**：生成独立 SVG 柱状图与直方图，以及可离线打开的单文件 HTML 报告。
- **符合 Agent Skill 规范**：`SKILL.md` 含 YAML 元数据与调用流程，便于 AI Agent 加载使用。

## 环境要求

Python 3.8 及以上，无任何第三方包。

## 快速开始

```bash
# 1. 获取代码（GitHub 页面点 "Code" > "Download ZIP"，或 clone 本仓库）
git clone <repository-url>
cd sheet-analyst

# 2. 分析自带脏数据示例
python scripts/analyze_sheet.py examples/sales.csv \
  --outdir output/demo \
  --group region --value amount --agg sum

# 3. 用浏览器打开 output/demo/report.html
```

分析 `.xlsx` 示例：

```bash
python scripts/analyze_sheet.py examples/sales.xlsx \
  --outdir output/xlsx_demo --sheet Sales \
  --group category --value amount --agg sum
```

如需重新生成示例 Excel 文件（同样零依赖）：

```bash
python scripts/make_example_xlsx.py
```

### 实际运行结果

对 `examples/sales.csv`（原始 24 行）执行默认清洗：

```text
Rows   : 24 -> 22 (1 blank, 1 duplicates removed)
Columns: 11 | Missing cells: 3
Charts : 3
```

示例数据刻意包含：带空格的表头、整行空白、重复订单、混合日期格式、货币符号与千分位数字，以及 `N/A` / `null` / `-` 等缺失标记。

## 输出文件

| 文件 | 说明 |
| --- | --- |
| `cleaned.csv` | 清洗后的表格（UTF-8 BOM，Excel 直接打开不乱码） |
| `summary.json` | 机器可读的清洗日志、列统计、分组结果、图表清单 |
| `summary.md` | Markdown 汇总报告 |
| `group_summary.csv` | 分组聚合结果（使用 `--group` 时生成） |
| `charts/*.svg` | 独立矢量图，可直接嵌入文档 |
| `report.html` | 单文件可视化报告，内嵌全部 SVG 图表 |

## 常用参数

| 参数 | 说明 |
| --- | --- |
| `--outdir PATH` | 输出目录，默认 `<输入文件名>_analysis` |
| `--sheet NAME` | 指定 Excel 工作表，默认第一个 |
| `--encoding ENC` / `--delimiter DELIM` | 强制指定编码或分隔符（默认自动探测） |
| `--group COL[,COL]` | 分组列，支持多列 |
| `--value COL` / `--agg` | 聚合列与函数（`sum`/`mean`/`count`/`min`/`max`） |
| `--fill-missing` | 数值列缺失填充：`none`/`zero`/`mean`/`median`/`mode` |
| `--no-dedupe` | 保留重复行 |
| `--chart {auto,bar,hist,none}` | 图表模式，默认 `auto` |
| `--no-report` | 不生成 HTML 报告 |

完整规则见 [references/cli_reference.md](references/cli_reference.md)。

## 作为 Agent Skill 使用

本仓库本身就是标准 Skill 包：`SKILL.md` 负责告诉 AI Agent 何时触发、如何调用，`scripts/analyze_sheet.py` 负责确定性地完成计算。在 WorkBuddy 中可将整个目录放到 `~/.workbuddy/skills/sheet-analyst/`。

## 运行测试

```bash
python -m unittest discover -s tests -v
```

## 限制

- 支持 `.xlsx`（OOXML），不支持旧版二进制 `.xls` 或加密工作簿。
- 不计算 Excel 公式，仅读取单元格已有缓存值。
- 全表载入内存，超大文件请先拆分。

## 许可

MIT，见 [LICENSE](LICENSE)。
