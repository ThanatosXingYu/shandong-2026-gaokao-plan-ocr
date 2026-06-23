#!/usr/bin/env python3
from __future__ import annotations

import json
import re
from copy import copy
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

import ocr_pipeline as op


ROOT = Path(__file__).resolve().parents[1]
REF_PATH = ROOT / "参考.xlsx"
OCR_ROWS_PATH = ROOT / "ocr_out" / "rows.json"
OUT_PATH = ROOT / "填报志愿指南_夏季高考_全部解析数据.xlsx"


def as_text(value: Any) -> str:
    return "" if value is None else str(value)


def clean_row(row: dict[str, Any]) -> dict[str, Any] | None:
    row = {c: as_text(row.get(c, "")) for c in op.COLS}
    name = row["名称"]
    code = row["代号"].strip()
    school_code = row["学校代码"].strip()
    school_name = row["学校名"].strip()

    # Drop clear OCR page/header noise that cannot represent a valid school.
    if school_code and not re.fullmatch(r"[A-Z][0-9A-Z]{3}", school_code):
        return None
    if school_name in {"0", "0B！", "02"}:
        return None
    if any(noise in name for noise in ("代号院校", "院校、专业", "填报志愿指南", "代号脘校")):
        return None

    # Common OCR fixes for codes split as "0" + leading letter in the name.
    if code in {"0", "1", "2", "3", "4", "5", "6", "7", "8", "9"} and name:
        m = re.match(r"^([A-Z])[\s.、:：]*(.+)", name)
        if m:
            row["代号"] = code + m.group(1)
            row["名称"] = m.group(2).strip()

    row["名称"] = (
        row["名称"]
        .replace("师类", "师范类")
        .replace("成缆", "成绩")
        .replace("成績", "成绩")
        .replace("统号", "统考")
        .replace("色育", "色盲")
    )
    row["学校备注"] = row["学校备注"].replace(" ", "")
    try:
        page = int(row.get("页索引") or 0)
    except ValueError:
        page = 0
    if page >= 554 and row["批次"] == "2.常规批":
        row["小标题"] = ""
    if page >= 554 and row["批次"] == "1.提前批":
        row["小标题"] = "省属公费师范生"
    op.set_calibration(row)
    return row


def copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst._style = copy(src._style)
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    dst.number_format = src.number_format


def load_reference_rows() -> list[dict[str, Any]]:
    wb = load_workbook(REF_PATH, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    rows: list[dict[str, Any]] = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        row = {op.COLS[i]: (values[i] if i < len(values) else "") for i in range(len(op.COLS))}
        page = int(row.get("页索引") or 0)
        if 4 <= page <= 444:
            row = {c: as_text(row.get(c, "")) for c in op.COLS}
            op.set_calibration(row)
            rows.append(row)
    return rows


def load_ocr_rows() -> list[dict[str, Any]]:
    raw_rows = json.loads(OCR_ROWS_PATH.read_text(encoding="utf-8"))
    rows: list[dict[str, Any]] = []
    for raw in raw_rows:
        row = clean_row(raw)
        if not row:
            continue
        page = int(row.get("页索引") or 0)
        if 445 <= page <= 562:
            rows.append(row)
    return rows


def renumber_links(rows: list[dict[str, Any]]) -> None:
    counters: dict[tuple[int, int], int] = {}
    for row in rows:
        page = int(row.get("页索引") or 0)
        table = int(row.get("表索引") or 0)
        key = (page, table)
        counters[key] = counters.get(key, 0) + 1
        idx = counters[key]
        row["行索引"] = idx
        row["表索引"] = table
        row["书索引"] = 0
        row["行图片链接"], row["表图片链接"], row["页图片链接"] = op.make_links(page, table, idx)
        op.set_calibration(row)


def write_workbook(rows: list[dict[str, Any]]) -> None:
    ref_wb = load_workbook(REF_PATH)
    ref_ws = ref_wb[ref_wb.sheetnames[0]]
    wb = Workbook()
    ws = wb.active
    ws.title = ref_ws.title

    for col_letter, dim in ref_ws.column_dimensions.items():
        ws.column_dimensions[col_letter].width = dim.width
    ws.freeze_panes = ref_ws.freeze_panes

    for col_idx, title in enumerate(op.COLS, start=1):
        cell = ws.cell(1, col_idx, title)
        copy_cell_style(ref_ws.cell(1, col_idx), cell)

    style_row = min(2, ref_ws.max_row)
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, title in enumerate(op.COLS, start=1):
            cell = ws.cell(row_idx, col_idx, row.get(title, ""))
            copy_cell_style(ref_ws.cell(style_row, col_idx), cell)

    ws.auto_filter.ref = f"A1:{get_column_letter(len(op.COLS))}{ws.max_row}"
    wb.save(OUT_PATH)


def main() -> None:
    ref_rows = load_reference_rows()
    ocr_rows = load_ocr_rows()
    rows = ref_rows + ocr_rows
    renumber_links(rows)
    write_workbook(rows)
    summary = {
        "output": str(OUT_PATH),
        "reference_rows_4_444": len(ref_rows),
        "ocr_rows_445_562": len(ocr_rows),
        "total_rows": len(rows),
        "pages": [min(int(r["页索引"]) for r in rows), max(int(r["页索引"]) for r in rows)],
    }
    (ROOT / "ocr_out" / "final_build_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
