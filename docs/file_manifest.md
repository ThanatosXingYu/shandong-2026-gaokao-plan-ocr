# 文件清单

## 建议提交

| 路径 | 用途 |
| --- | --- |
| `README.md` | 项目说明、运行方式、数据口径 |
| `requirements.txt` | Python 依赖版本 |
| `.gitignore` | 排除 PDF、缓存、虚拟环境和临时文件 |
| `scripts/pdf_only_pipeline.py` | 最终解析主线 |
| `scripts/ocr_pipeline.py` | 辅助/历史 OCR 管线 |
| `scripts/build_final_workbook.py` | 历史合并脚本，仅保留追溯 |
| `scripts/vision_ocr_safe.swift` | macOS Vision OCR helper |
| `scripts/verify_outputs.py` | 结果校验脚本 |
| `outputs/填报志愿指南_夏季高考_PDF解析_复核中.xlsx` | 最终结果 |
| `ocr_out_pdf_only/rows_pdf_only.json` | 最终行级 JSON |
| `ocr_out_pdf_only/validation_pdf_only.json` | 校验元数据 |
| `ocr_out_pdf_only/page_map.json` | PDF 到书内页映射 |
| `ocr_out_pdf_only/page_detection.json` | 数据页识别记录 |
| `ocr_out_pdf_only/school_count_digit_model.npz` | 学校计划数数字识别辅助模型 |
| `docs/validation_summary.md` | 校验摘要 |
| `docs/file_manifest.md` | 文件清单 |

## 不建议提交

| 路径 | 原因 |
| --- | --- |
| 原始招生计划 PDF | 体积大，且可能涉及版权/来源限制 |
| 参考/人工校验 xlsx | 只作参考验证，不是最终数据源 |
| `vendor/` | 可由 `requirements.txt` 重建 |
| `.venv_pdf/`、`.venv/` | 本地虚拟环境 |
| `ocr_out/` | 早期 OCR 过程缓存 |
| `ocr_out_pdf_only/images/` | PDF 渲染图片缓存，体积大 |
| `ocr_out_pdf_only/cols_images/` | 列裁剪图片缓存，体积大 |
| `ocr_out_pdf_only/cols_json/` | 中间 OCR 缓存，量大 |
| `ocr_out_pdf_only/cols_tsv/` | 中间 OCR 缓存，量大 |
| `ocr_out_pdf_only/school_count_images/` | 学校计划数裁剪图片缓存 |
| `ocr_out_pdf_only/school_count_json/` | 学校计划数 OCR 明细缓存 |
| `check_*.png`、`sample_*.png`、`scan_*.png`、`page_*.png` | 临时截图 |
| 旧候选 xlsx | 中间结果，容易误用 |
