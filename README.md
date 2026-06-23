# shandong-2026-gaokao-plan-ocr

山东省 2026 年普通高校招生计划（大绿本）PDF OCR 解析与 Excel 数据校验工具。

这个仓库保留了已解析完成的 Excel/JSON 结果、可复核的校验产物，以及从 PDF 重新解析的脚本。最终数据来自 PDF/OCR 解析；参考 xlsx 只用于样式参考、行数/聚合校验，不用于回填招生计划数据。

## 已有成果

最终 Excel：

```text
outputs/填报志愿指南_夏季高考_PDF解析_复核中.xlsx
```

数据内容：

- 数据范围：山东省 2026 年夏季高考招生计划相关数据。
- 数据行数：`33293` 行，不含表头。
- 工作表：`Sheet1`。
- 字段数：`19` 列。
- 字段：`批次`、`小标题`、`学校代码`、`学校名`、`代号`、`名称`、`选考科目要求`、`学制`、`计划数`、`学校备注`、`年收费`、`整行校准`、`行图片链接`、`表图片链接`、`页图片链接`、`行索引`、`表索引`、`页索引`、`书索引`。

关键校验结果：

- 最终 xlsx 与 `ocr_out_pdf_only/rows_pdf_only.json` 均为 `33293` 行。
- 常规批学校汇总计划数为 `279444`。
- 常规批分项：普通计划 `255764`，高校专项计划 `1125`，地方专项计划 `3500`，中外合作办学 `19012`，边防军人子女预科班 `43`。

注意：常规批人数按“学校汇总行”统计，筛选规则是 `批次 == "4.常规批"`、`学校代码` 非空、专业 `代号` 为空。不能直接汇总所有常规批行，否则会把学校汇总行和专业行重复相加。

## 仓库结构

```text
scripts/
  pdf_only_pipeline.py       # 最终 PDF-only 主解析脚本
  ocr_pipeline.py            # 早期/辅助 OCR 管线
  build_final_workbook.py    # 历史合并脚本，仅用于追溯
  verify_outputs.py          # 校验最终 xlsx 与 JSON
  vision_ocr_safe.swift      # macOS Vision OCR helper
outputs/
  填报志愿指南_夏季高考_PDF解析_复核中.xlsx
ocr_out_pdf_only/
  rows_pdf_only.json
  validation_pdf_only.json
  page_map.json
  page_detection.json
  school_count_digit_model.npz
docs/
  validation_summary.md
  file_manifest.md
```

## 快速校验现有结果

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python scripts/verify_outputs.py
```

成功时会输出 JSON 摘要，其中应包含：

```json
{
  "json_rows": 33293,
  "xlsx_rows": 33293,
  "regular_school_summary_total_from_xlsx": 279444
}
```

## 重新解析 PDF

主脚本是：

```text
scripts/pdf_only_pipeline.py
```

它不依赖固定 PDF 文件名。通过 `--pdf` 指定任意本地 PDF 路径，通过 `--output` 和 `--output-dir` 控制结果与缓存位置。

典型命令：

```bash
python scripts/pdf_only_pipeline.py \
  --pdf path/to/admission_plan.pdf \
  --start-page 18 \
  --end-page 608 \
  --output-dir ocr_out_pdf_only \
  --output outputs/shandong_2026_summer_plan.xlsx \
  --reuse-ocr \
  --tail-ocr \
  --code-ocr
```

如果有格式参考或聚合校验用的 xlsx，可以额外传入：

```bash
python scripts/pdf_only_pipeline.py \
  --pdf path/to/admission_plan.pdf \
  --reference path/to/reference.xlsx \
  --start-page 18 \
  --end-page 608 \
  --output-dir ocr_out_pdf_only \
  --output outputs/shandong_2026_summer_plan.xlsx \
  --reuse-ocr \
  --tail-ocr \
  --code-ocr
```

`--reference` 是可选项，只用于复制 xlsx 样式和生成参考聚合校验，不作为数据来源。没有 `--reference` 时，脚本仍会生成基础格式的 xlsx。

## pdf_only_pipeline.py 参数

| 参数 | 是否必需 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `--pdf` | 是 | 无 | 输入 PDF 路径，文件名不限。 |
| `--start-page` | 否 | `18` | PDF 起始页码，按 PDF 查看器页码计，从 1 开始。 |
| `--end-page` | 否 | `608` | PDF 结束页码，包含该页。 |
| `--scale` | 否 | `3.0` | PDF 渲染倍率，倍率越高 OCR 越清晰但更慢。 |
| `--output-dir` | 否 | `ocr_out_pdf_only` | OCR 缓存、行级 JSON、校验 JSON 的输出目录。 |
| `--output` | 否 | `outputs/parsed_plan.xlsx` | 生成的 Excel 文件路径。 |
| `--reference` | 否 | 无 | 可选参考 xlsx，仅用于样式和聚合校验。 |
| `--ocr-helper` | 否 | `scripts/vision_ocr_safe.swift` | Swift Vision OCR helper 路径。 |
| `--reuse-ocr` | 否 | 关闭 | 复用已有 OCR 缓存，避免重复识别。 |
| `--tail-ocr` | 否 | 关闭 | 对右侧学制、计划数、年收费等数字列做补充 OCR。 |
| `--code-ocr` | 否 | 关闭 | 对专业代号列做补充 OCR，用于拆分主 OCR 漏识别的专业行。 |
| `--precache-only` | 否 | 关闭 | 只生成 OCR 缓存，不输出最终 xlsx。 |

## 生成产物

运行 `pdf_only_pipeline.py` 后，通常会得到：

- `outputs/*.xlsx`：最终 Excel。
- `ocr_out_pdf_only/rows_pdf_only.json`：行级结构化数据。
- `ocr_out_pdf_only/validation_pdf_only.json`：校验摘要和问题样本。
- `ocr_out_pdf_only/page_map.json`：PDF 页码到书内页索引映射。
- `ocr_out_pdf_only/page_detection.json`：数据页识别结果。
- `ocr_out_pdf_only/images/`、`cols_images/`、`cols_json/` 等缓存目录：用于复跑和人工抽查，默认不提交到 Git。

## 脚本优点

- 文件名可控：输入 PDF、输出 xlsx、缓存目录、OCR helper、参考 xlsx 都通过参数指定。
- 可复核：保留行级 JSON、校验 JSON、页码映射、页识别记录和最终 xlsx。
- 可断点复跑：`--reuse-ocr` 可以复用已有缓存，避免完整 OCR 重跑。
- 数据来源清晰：最终数据来自 PDF/OCR，参考 xlsx 不参与回填。
- 样式可选：有参考 xlsx 时复用样式，没有参考 xlsx 时生成基础表格样式。
- 数字列增强：`--tail-ocr` 和 `--code-ocr` 针对计划数、收费、专业代号等易错列做补充识别。

## 环境要求

- Python 3.10+。
- macOS + Swift + Vision 框架用于重新 OCR。
- Python 依赖见 `requirements.txt`。

安装依赖：

```bash
pip install -r requirements.txt
```

如果希望依赖也放在仓库目录下，而不是安装到全局或用户环境：

```bash
python3 -m pip install --target vendor -r requirements.txt
```

脚本会优先加载仓库根目录下的 `vendor/`。

## 隐私与提交边界

仓库不需要提交本地原始 PDF、参考表、虚拟环境、依赖目录、OCR 图片缓存或临时截图。`.gitignore` 已排除这些内容。

已提交的校验文件不应包含本机绝对路径、用户名、系统配置路径或私有凭据。新增产物提交前建议执行：

```bash
rg -n "token|secret|password|api[_-]?key" .
rg -n "$(whoami)" .
```

## 其他脚本

- `scripts/verify_outputs.py`：读取现有 `rows_pdf_only.json` 和最终 xlsx，校验行数与常规批汇总。
- `scripts/ocr_pipeline.py`：早期/辅助 OCR 管线，现在同样支持 `--pdf`、`--output-dir`、`--output`、`--reference`、`--ocr-helper` 参数。
- `scripts/build_final_workbook.py`：历史合并脚本，支持 `--reference`、`--ocr-rows`、`--output`、`--summary` 参数；不是最终 PDF-only 数据来源。
