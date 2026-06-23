#!/usr/bin/env python3
from __future__ import annotations

import json
import re
import argparse
import sys
from copy import copy
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "vendor"))

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

import ocr_pipeline as op


DEFAULT_OCR_ROWS_PATH = ROOT / "ocr_out" / "rows.json"
DEFAULT_OUT_PATH = ROOT / "outputs" / "combined_ocr_reference.xlsx"
DEFAULT_SUMMARY_PATH = ROOT / "ocr_out" / "final_build_summary.json"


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


def load_reference_rows(ref_path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(ref_path, read_only=True, data_only=True)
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


def load_ocr_rows(ocr_rows_path: Path) -> list[dict[str, Any]]:
    raw_rows = json.loads(ocr_rows_path.read_text(encoding="utf-8"))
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


def write_workbook(rows: list[dict[str, Any]], ref_path: Path, out_path: Path) -> None:
    ref_wb = load_workbook(ref_path)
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
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def display_path(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(ROOT.resolve()))
    except ValueError:
        return path.name


def main() -> int:
    parser = argparse.ArgumentParser(description="Combine reference rows and OCR rows into one workbook. Historical helper, not the final PDF-only pipeline.")
    parser.add_argument("--reference", type=Path, required=True, help="Reference xlsx used as source rows and style template.")
    parser.add_argument("--ocr-rows", type=Path, default=DEFAULT_OCR_ROWS_PATH, help="OCR rows JSON path.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUT_PATH, help="Output xlsx path.")
    parser.add_argument("--summary", type=Path, default=DEFAULT_SUMMARY_PATH, help="Summary JSON path.")
    args = parser.parse_args()

    ref_rows = load_reference_rows(args.reference)
    ocr_rows = load_ocr_rows(args.ocr_rows)
    rows = ref_rows + ocr_rows
    renumber_links(rows)
    write_workbook(rows, args.reference, args.output)
    summary = {
        "output": display_path(args.output),
        "reference_rows_4_444": len(ref_rows),
        "ocr_rows_445_562": len(ocr_rows),
        "total_rows": len(rows),
        "pages": [min(int(r["页索引"]) for r in rows), max(int(r["页索引"]) for r in rows)],
    }
    args.summary.parent.mkdir(parents=True, exist_ok=True)
    args.summary.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
