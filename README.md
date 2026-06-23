# shandong-2026-gaokao-plan-ocr

山东省 2026 年普通高校招生计划（大绿本）PDF OCR 解析与 Excel 数据校验工具。

本仓库整理了从《填报志愿指南.pdf》中解析山东夏季高考招生计划数据的脚本、最终 Excel 结果和关键校验产物。最终数据来自 PDF/OCR 解析，`参考.xlsx` 只用于格式参考和聚合校验，不作为数据回填来源。

## 仓库内容

- `scripts/pdf_only_pipeline.py`: 最终 PDF-only 解析主线，从 PDF/OCR 生成行级 JSON、校验 JSON 和 xlsx。
- `scripts/ocr_pipeline.py`: 早期/辅助 OCR 解析管线，保留用于追溯处理过程。
- `scripts/build_final_workbook.py`: 旧阶段合并脚本，仅作历史参考，不是最终数据来源。
- `scripts/vision_ocr_safe.swift`: macOS Vision OCR helper。
- `scripts/verify_outputs.py`: 快速校验最终 xlsx 与 JSON 的行数和常规批汇总。
- `outputs/填报志愿指南_夏季高考_PDF解析_复核中.xlsx`: 最终结果文件。
- `ocr_out_pdf_only/rows_pdf_only.json`: 最终行级解析数据。
- `ocr_out_pdf_only/validation_pdf_only.json`: 解析校验元数据。
- `ocr_out_pdf_only/page_map.json`: PDF 页码到书内页索引映射。
- `ocr_out_pdf_only/page_detection.json`: 数据页识别记录。
- `ocr_out_pdf_only/school_count_digit_model.npz`: 学校计划数数字识别辅助模型。

## 快速校验

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python scripts/verify_outputs.py
```

期望核心结果：

- 最终 xlsx 数据行数：`33293`
- 常规批学校汇总计划数：`279444`
- 常规批分项：普通计划 `255764`，高校专项计划 `1125`，地方专项计划 `3500`，中外合作办学 `19012`，边防军人子女预科班 `43`

## 重新解析

如需从 PDF 重新跑解析，将 `填报志愿指南.pdf` 放到仓库根目录，然后执行：

```bash
python scripts/pdf_only_pipeline.py --pdf 填报志愿指南.pdf --start-page 18 --end-page 608 --reuse-ocr --tail-ocr --code-ocr --output outputs/填报志愿指南_夏季高考_PDF解析_复核中.xlsx
```

如果必须把依赖也放在当前文件夹而不是系统环境，可使用：

```bash
python3 -m pip install --target vendor -r requirements.txt
```

脚本会优先加载项目根目录下的 `vendor/`。OCR helper 依赖 macOS 的 Vision 框架和 `swift` 命令。

## 数据口径

- xlsx 中的 `页索引` 为书内页码/页索引，不是 PDF 查看器页码。
- 本次夏季高考数据覆盖 PDF 实际页码约第 18 页至第 608 页，对应结果中的页索引约第 4 页至第 562 页。
- 常规批 `279444` 按学校汇总行统计，规则为：`批次 == "4.常规批"` 且有 `学校代码`、无专业 `代号`，再汇总 `计划数`。不能直接汇总所有常规批行，否则会把学校汇总行和专业行重复相加。

## 不纳入仓库的文件

以下文件体积大或属于可再生缓存，默认不提交：

- `填报志愿指南.pdf`
- `参考.xlsx`
- `vendor/`
- `ocr_out/`
- `ocr_out_pdf_only/images/`
- `ocr_out_pdf_only/cols_images/`
- `ocr_out_pdf_only/cols_json/`
- `ocr_out_pdf_only/school_count_json/`
- 临时截图和中间 xlsx
