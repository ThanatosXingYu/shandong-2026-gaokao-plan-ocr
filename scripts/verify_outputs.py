#!/usr/bin/env python3
from __future__ import annotations

import json
import argparse
import sys
from collections import Counter
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
ROWS_JSON = ROOT / "ocr_out_pdf_only" / "rows_pdf_only.json"
OUTPUT_XLSX = ROOT / "outputs" / "填报志愿指南_夏季高考_PDF解析_复核中.xlsx"

EXPECTED_TOTAL_ROWS = 33293
EXPECTED_REGULAR_TOTAL = 279444
EXPECTED_REGULAR_BY_SUBTITLE = {
    "普通计划": 255764,
    "高校专项计划": 1125,
    "地方专项计划": 3500,
    "中外合作办学": 19012,
    "边防军人子女预科班": 43,
}


def load_json_rows(path: Path) -> list[dict[str, Any]]:
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, list):
        raise ValueError(f"{path} is not a JSON row list")
    return data


def summarize_regular_school_rows(rows: list[dict[str, Any]]) -> dict[str, int]:
    sums: Counter[str] = Counter()
    for row in rows:
        if row.get("批次") != "4.常规批":
            continue
        if not row.get("学校代码") or row.get("代号"):
            continue
        plan_count = str(row.get("计划数") or "")
        if not plan_count.isdigit():
            raise ValueError(f"invalid plan count in row: {row}")
        sums[str(row.get("小标题") or "")] += int(plan_count)
    return dict(sums)


def load_xlsx_rows(path: Path) -> list[dict[str, Any]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook[workbook.sheetnames[0]]
    headers = [worksheet.cell(1, col).value for col in range(1, worksheet.max_column + 1)]
    rows: list[dict[str, Any]] = []
    for values in worksheet.iter_rows(min_row=2, values_only=True):
        rows.append({str(headers[i]): values[i] for i in range(len(headers))})
    return rows


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify parsed row JSON and xlsx outputs.")
    parser.add_argument("--rows-json", type=Path, default=ROWS_JSON, help="Parsed row JSON path.")
    parser.add_argument("--xlsx", type=Path, default=OUTPUT_XLSX, help="Parsed xlsx path.")
    parser.add_argument("--expected-total-rows", type=int, default=EXPECTED_TOTAL_ROWS)
    parser.add_argument("--expected-regular-total", type=int, default=EXPECTED_REGULAR_TOTAL)
    parser.add_argument("--skip-expected", action="store_true", help="Only print summary; do not assert repository default expected values.")
    args = parser.parse_args()

    json_rows = load_json_rows(args.rows_json)
    xlsx_rows = load_xlsx_rows(args.xlsx)

    json_regular = summarize_regular_school_rows(json_rows)
    xlsx_regular = summarize_regular_school_rows(xlsx_rows)
    summary = {
        "json_rows": len(json_rows),
        "xlsx_rows": len(xlsx_rows),
        "regular_school_summary_from_json": json_regular,
        "regular_school_summary_total_from_json": sum(json_regular.values()),
        "regular_school_summary_from_xlsx": xlsx_regular,
        "regular_school_summary_total_from_xlsx": sum(xlsx_regular.values()),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))

    if args.skip_expected:
        return 0

    if len(json_rows) != args.expected_total_rows:
        raise AssertionError(f"JSON rows mismatch: {len(json_rows)} != {args.expected_total_rows}")
    if len(xlsx_rows) != args.expected_total_rows:
        raise AssertionError(f"XLSX rows mismatch: {len(xlsx_rows)} != {args.expected_total_rows}")
    if json_regular != EXPECTED_REGULAR_BY_SUBTITLE:
        raise AssertionError("JSON regular batch subtotal mismatch")
    if xlsx_regular != EXPECTED_REGULAR_BY_SUBTITLE:
        raise AssertionError("XLSX regular batch subtotal mismatch")
    if sum(xlsx_regular.values()) != args.expected_regular_total:
        raise AssertionError("regular batch total mismatch")

    return 0


if __name__ == "__main__":
    sys.exit(main())
