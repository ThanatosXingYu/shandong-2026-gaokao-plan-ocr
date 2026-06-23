#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from collections import Counter
from copy import copy
from dataclasses import asdict
from pathlib import Path
from statistics import median
from typing import Any, Iterable

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "vendor"))

import cv2  # type: ignore
import fitz  # type: ignore
import numpy as np  # type: ignore
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image  # type: ignore

import ocr_pipeline as op


DEFAULT_OUT_DIR = ROOT / "ocr_out_pdf_only"
DEFAULT_OUTPUT_XLSX = ROOT / "outputs" / "parsed_plan.xlsx"
DEFAULT_OCR_HELPER = ROOT / "scripts" / "vision_ocr_safe.swift"

REF_PATH: Path | None = None
OUT_DIR = DEFAULT_OUT_DIR
IMG_DIR = OUT_DIR / "images"
COL_IMG_DIR = OUT_DIR / "cols_images"
COL_JSON_DIR = OUT_DIR / "cols_json"
COL_TSV_DIR = OUT_DIR / "cols_tsv"
FOOTER_IMG_DIR = OUT_DIR / "footers"
FOOTER_JSON_DIR = OUT_DIR / "footer_json"
SCHOOL_COUNT_DIR = OUT_DIR / "school_count_json"
SCHOOL_COUNT_IMG_DIR = OUT_DIR / "school_count_images"
DIGIT_MODEL_PATH = OUT_DIR / "school_count_digit_model.npz"
ROWS_JSON = OUT_DIR / "rows_pdf_only.json"
VALIDATION_JSON = OUT_DIR / "validation_pdf_only.json"
OUTPUT_XLSX = DEFAULT_OUTPUT_XLSX

COLS = op.COLS
BUSINESS_COLS = op.BUSINESS_COLS

# 山东招生计划中的院校代码为固定前缀字母 + 3 位数字。收紧这里可以
# 阻止 ACCA/KEDGE/UCAP 这类专业备注英文片段被误判为学校行。
SCHOOL_CODE_RE = re.compile(r"^[ABCDEFGHMNPY]\d{3}$")
SCHOOL_START_RE = re.compile(r"^\s*([A-Z][0-9A-Z]{3})\d?\s*(.*)$")
MAJOR_START_RE = re.compile(r"^\s*([A-Z0-9]{2}|[A-Z][0-9A-Z]?|[0-9]{1,2})[、.．)）]?\s*(?=[\u4e00-\u9fff（(])")
PROVINCES_RE = re.compile(
    r"(北京|天津|河北|山西|内蒙古|辽宁|吉林|黑龙江|上海|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|广西|海南|重庆|四川|贵州|云南|西藏|陕西|甘肃|青海|宁夏|新疆|香港|澳门|台湾)"
)
OWNER_RE = re.compile(r"(公办|民办|独立学院|中外合作办学)")
KNOWN_NAME_CODE = {
    "南京中医药大学": "A315",
    "福建农林大学": "A389",
    "郑州航空工业管理学院": "A485",
}
SUBJECT_RE = re.compile(
    r"(物理\s*(?:和|与|利)\s*化学|物理\s*和\s*生物|历史\s*和\s*地理|"
    r"思想政治\s*和\s*历史|不限|思想政治|政治|物理|历史|化学|生物|地理)"
)
FEE_RE = re.compile(r"^(待定|免费|\d{4,7})$")
CACHE_VERSION = "pdf-only-v4-crop-625-585"
SCHOOL_COUNT_CACHE_VERSION = "school-count-v3-rightmost-clean-cluster-x60"


def configure_paths(output_dir: Path, reference: Path | None, output: Path, ocr_helper: Path) -> None:
    global REF_PATH, OUT_DIR, IMG_DIR, COL_IMG_DIR, COL_JSON_DIR, COL_TSV_DIR
    global FOOTER_IMG_DIR, FOOTER_JSON_DIR, SCHOOL_COUNT_DIR, SCHOOL_COUNT_IMG_DIR
    global DIGIT_MODEL_PATH, ROWS_JSON, VALIDATION_JSON, OUTPUT_XLSX

    REF_PATH = reference
    OUT_DIR = output_dir
    IMG_DIR = OUT_DIR / "images"
    COL_IMG_DIR = OUT_DIR / "cols_images"
    COL_JSON_DIR = OUT_DIR / "cols_json"
    COL_TSV_DIR = OUT_DIR / "cols_tsv"
    FOOTER_IMG_DIR = OUT_DIR / "footers"
    FOOTER_JSON_DIR = OUT_DIR / "footer_json"
    SCHOOL_COUNT_DIR = OUT_DIR / "school_count_json"
    SCHOOL_COUNT_IMG_DIR = OUT_DIR / "school_count_images"
    DIGIT_MODEL_PATH = OUT_DIR / "school_count_digit_model.npz"
    ROWS_JSON = OUT_DIR / "rows_pdf_only.json"
    VALIDATION_JSON = OUT_DIR / "validation_pdf_only.json"
    OUTPUT_XLSX = output
    op.OCR_SWIFT = ocr_helper


def ensure_dirs() -> None:
    for d in (
        OUT_DIR,
        IMG_DIR,
        COL_IMG_DIR,
        COL_JSON_DIR,
        COL_TSV_DIR,
        FOOTER_IMG_DIR,
        FOOTER_JSON_DIR,
        SCHOOL_COUNT_DIR,
        SCHOOL_COUNT_IMG_DIR,
    ):
        d.mkdir(parents=True, exist_ok=True)


def clean_text(text: str) -> str:
    text = op.clean_ocr_text(text)
    fixes = {
        "物理利化学": "物理和化学",
        "物理与化学": "物理和化学",
        "物理 和 化学": "物理和化学",
        "特妹": "特殊",
        "特珠": "特殊",
        "特姝": "特殊",
        "特媒": "特殊",
        "特类型": "特殊类型",
        "色育": "色盲",
        "成缆": "成绩",
        "成續": "成绩",
        "成续": "成绩",
        "英谁": "英语",
        "英诧": "英语",
        "不效": "不限",
        "不服": "不限",
        "机械1程": "机械工程",
        "信息T程": "信息工程",
        "1程": "工程",
        "初级技木": "初级技术",
        "高投术": "高技术",
        "保降": "保障",
        "保隊": "保障",
        "保所": "保障",
        "不官": "军官",
    }
    for src, dst in fixes.items():
        text = text.replace(src, dst)
    text = text.replace("．", ".").replace("，", ",").replace("（ ", "（").replace(" ）", "）")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def compact_text(text: str) -> str:
    return clean_text(text).replace(" ", "").replace("|", "")


def strip_leading_fee_noise(text: str) -> str:
    txt = clean_text(text)
    # Right-column overlap can prepend the left-column fee to the actual row,
    # e.g. "5000 24 财务管理..." or "4400 A484 河南财经政法大学".
    prev = None
    while prev != txt:
        prev = txt
        txt = re.sub(r"^\s*(?:待定|免费|[$￥]?\d{3,6})[|.。．、]?\s+(?=([A-Z][0-9A-Z]{3}\d?|[A-Z0-9]{2}|[0-9]{2})\b)", "", txt)
        txt = re.sub(r"^\s*\d{1,6}\s+(?=[A-Z][0-9A-Z]{3}\b)", "", txt)
        txt = re.sub(r"^\s*\d{4,6}(?=[A-Z][0-9A-Z]{3}\b)", "", txt)
        txt = re.sub(r"^\s*[A-Z]\d{4}\s+(?=[ABCDEFGHMNPY]\d{3}\b)", "", txt)
    return txt.strip()


def normalize_subject(text: str) -> str:
    t = compact_text(text).replace("与", "和").replace("利", "和")
    if "不限" in t:
        return "不限"
    if "物理" in t and "化学" in t:
        return "物理和化学"
    if "物理" in t and "生物" in t:
        return "物理和生物"
    if "历史" in t and "地理" in t:
        return "历史和地理"
    if "思想政治" in t and "历史" in t:
        return "思想政治和历史"
    if "思想政治" in t or t == "政治":
        return "思想政治"
    for one in ("物理", "历史", "化学", "生物", "地理"):
        if one in t:
            return one
    return ""


def norm_num(text: str) -> str:
    t = compact_text(text)
    t = t.replace("O", "0").replace("o", "0")
    if t in {"I", "l", "丨", "！", "!", "|", "）", ")"}:
        return "1"
    t = t.replace("I", "1").replace("l", "1").replace("丨", "1").replace("！", "1").replace("!", "1")
    m = re.search(r"\d+", t)
    return m.group(0) if m else ""


def normalize_digit_text(text: str) -> str:
    return (
        clean_text(text)
        .replace("O", "0")
        .replace("o", "0")
        .replace("I", "1")
        .replace("l", "1")
        .replace("丨", "1")
        .replace("！", "1")
        .replace("!", "1")
    )


def normalize_school_code_token(token: str) -> str:
    code = compact_text(token).replace("|", "")
    if len(code) != 4 or not code[0].isalpha():
        return code
    tail = code[1:].replace("O", "0").replace("o", "0")
    return code[0].upper() + tail


def valid_year(value: str) -> bool:
    return bool(re.fullmatch(r"[1-8]", value))


def valid_count(value: str) -> bool:
    return bool(re.fullmatch(r"\d{1,4}", value)) and int(value) > 0


def valid_fee(value: str) -> bool:
    if value in {"待定", "免费"}:
        return True
    if not re.fullmatch(r"\d{4,6}", value):
        return False
    fee = int(value)
    return 1000 <= fee <= 200000


def score_tail_candidate(years: str, count: str, fee: str) -> int:
    score = 0
    if valid_year(years):
        score += 20
        if years in {"3", "4"}:
            score += 4
    if valid_count(count):
        score += 18
        if int(count) <= 300:
            score += 3
    if valid_fee(fee):
        score += 20
        if fee in {"待定", "免费"}:
            score += 3
        elif fee.endswith("00"):
            score += 5
        elif fee.endswith("0"):
            score += 2
        if re.fullmatch(r"\d{4}", fee):
            score += 5
        elif re.fullmatch(r"\d{5}", fee):
            score += 1
        elif re.fullmatch(r"\d{6}", fee):
            score -= 4
    if years and not valid_year(years):
        score -= 30
    if count and not valid_count(count):
        score -= 20
    if fee and not valid_fee(fee):
        score -= 30
    if not count:
        score -= 4
    if not fee:
        score -= 6
    if valid_count(count) and valid_fee(fee) and fee.isdigit():
        # When OCR merges count+fee, prefer a plausible small plan count over
        # a very large fee if both parses are syntactically valid.
        if int(count) <= 50 and len(fee) == 4:
            score += 4
        if int(count) >= 100 and len(fee) <= 4:
            score -= 4
    return score


def split_year_count_token(token: str) -> tuple[str, str]:
    digits = re.sub(r"\D", "", token)
    if not digits:
        return "", ""
    years = digits[:1]
    count = digits[1:]
    if not valid_year(years):
        return "", digits
    return years, count


def decode_compact_numeric_tail(digits: str) -> tuple[str, str, str]:
    digits = re.sub(r"\D", "", normalize_digit_text(digits))
    if not digits:
        return "", "", ""
    if valid_fee(digits):
        return "", "", digits
    candidates: list[tuple[int, str, str, str]] = []
    for fee_len in (6, 5, 4):
        if len(digits) <= fee_len:
            continue
        fee = digits[-fee_len:]
        lead = digits[:-fee_len]
        if fee.startswith("0"):
            continue
        years, count = split_year_count_token(lead)
        candidates.append((score_tail_candidate(years, count, fee), years, count, fee))
    if candidates:
        candidates.sort(key=lambda item: item[0], reverse=True)
        _score, years, count, fee = candidates[0]
        return years, count, fee

    if len(digits) >= 4:
        # The row may have only year + fee or only fee because OCR missed the
        # very narrow count column. Keep known fields and let validation flag
        # the missing plan count.
        for fee_len in (6, 5, 4):
            if len(digits) == fee_len and valid_fee(digits):
                return "", "", digits
            if len(digits) == fee_len + 1 and valid_year(digits[:1]) and valid_fee(digits[1:]):
                return digits[:1], "", digits[1:]
    years, count = split_year_count_token(digits)
    return years, count, ""


def decode_numeric_tail(raw_tail: str) -> tuple[str, str, str]:
    tail = normalize_digit_text(raw_tail)
    tail = re.sub(r"[，,;；:：|/]+", " ", tail)
    tokens = re.findall(r"待定|免费|\d+", tail)
    if not tokens:
        return "", "", ""

    if len(tokens) == 1:
        token = tokens[0]
        if token in {"待定", "免费"}:
            return "", "", token
        return decode_compact_numeric_tail(token)

    fee = ""
    numeric_tokens = tokens[:]
    if tokens[-1] in {"待定", "免费"}:
        fee = tokens[-1]
        numeric_tokens = tokens[:-1]
    elif valid_fee(tokens[-1]):
        fee = tokens[-1]
        numeric_tokens = tokens[:-1]

    years = ""
    count = ""
    if fee:
        if numeric_tokens:
            if len(numeric_tokens) >= 2:
                if valid_year(numeric_tokens[-2]) and valid_count(numeric_tokens[-1]):
                    years = numeric_tokens[-2]
                    count = numeric_tokens[-1]
                elif len(numeric_tokens[-2]) > 1 and valid_year(numeric_tokens[-2][0]):
                    split_years, split_count = split_year_count_token(numeric_tokens[-2])
                    # Prefer "42 5000" -> 4 / 2 / 5000 over treating 42 as noise.
                    if valid_count(split_count):
                        years, count = split_years, split_count
                else:
                    years = numeric_tokens[-2][-1:]
                    count = numeric_tokens[-1]
            else:
                years, count = split_year_count_token(numeric_tokens[0])
    elif len(numeric_tokens) >= 3 and valid_year(numeric_tokens[-3][-1:]) and valid_count(numeric_tokens[-2]):
        # Preserve token boundaries when the final number is only a cropped fee
        # prefix, e.g. "4 2 44" or "4 14 522". Do not invent "4244".
        years = numeric_tokens[-3][-1:]
        count = numeric_tokens[-2]
    elif len(numeric_tokens) >= 2 and valid_year(numeric_tokens[-2][-1:]) and valid_count(numeric_tokens[-1]):
        years = numeric_tokens[-2][-1:]
        count = numeric_tokens[-1]
    elif numeric_tokens:
        compact = "".join(numeric_tokens)
        compact_years, compact_count, compact_fee = decode_compact_numeric_tail(compact)
        if compact_fee:
            return compact_years, compact_count, compact_fee
        years, count = compact_years, compact_count

    if not valid_year(years):
        years = ""
    if count and not valid_count(count):
        compact_years, compact_count, compact_fee = decode_compact_numeric_tail("".join(tokens))
        if score_tail_candidate(compact_years, compact_count, compact_fee) > score_tail_candidate(years, count, fee):
            return compact_years, compact_count, compact_fee
        count = ""
    if fee and not valid_fee(fee):
        fee = ""
    return years, count, fee


def set_calibration(row: dict[str, Any]) -> None:
    row["整行校准"] = "".join(str(row.get(c, "")) for c in BUSINESS_COLS if c != "整行校准" and row.get(c, "") not in (None, ""))


def blank_row(batch: str, subtitle: str, book_page: int, side: int, row_idx: int) -> dict[str, Any]:
    row = {c: "" for c in COLS}
    row.update(
        {
            "批次": batch,
            "小标题": subtitle,
            "行索引": row_idx,
            "表索引": side,
            "页索引": book_page,
            "书索引": 0,
        }
    )
    set_calibration(row)
    return row


def complete_row(row: dict[str, Any], book_page: int, side: int, row_idx: int) -> dict[str, Any]:
    out = {c: "" for c in COLS}
    out.update(row)
    out["行图片链接"] = ""
    out["表图片链接"] = ""
    out["页图片链接"] = ""
    out["行索引"] = row_idx
    out["表索引"] = side
    out["页索引"] = book_page
    out["书索引"] = 0
    set_calibration(out)
    return out


def parse_ocr_output(raw: str) -> list[op.OCRItem]:
    return op.parse_ocr_output(raw)


def save_json(items: Iterable[op.OCRItem], path: Path) -> None:
    path.write_text(json.dumps([asdict(item) for item in items], ensure_ascii=False, indent=2), encoding="utf-8")


def cache_meta_path(path: Path) -> Path:
    return path.with_suffix(".meta.json")


def cache_matches(json_path: Path, image_path: Path, expected: dict[str, Any]) -> bool:
    if not json_path.exists() or not image_path.exists():
        return False
    meta_path = cache_meta_path(json_path)
    if not meta_path.exists():
        return False
    try:
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        with Image.open(image_path) as im:
            image_size = list(im.size)
    except (OSError, json.JSONDecodeError):
        return False
    return meta == {**expected, "image_size": image_size, "cache_version": CACHE_VERSION}


def write_cache_meta(json_path: Path, image_path: Path, expected: dict[str, Any]) -> None:
    with Image.open(image_path) as im:
        image_size = list(im.size)
    cache_meta_path(json_path).write_text(
        json.dumps({**expected, "image_size": image_size, "cache_version": CACHE_VERSION}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def save_tsv(items: Iterable[op.OCRItem], path: Path) -> None:
    with path.open("w", encoding="utf-8") as f:
        for item in items:
            f.write(f"{item.x:.1f}\t{item.y:.1f}\t{item.w:.1f}\t{item.h:.1f}\t{item.text}\n")


def render_page_image(doc: fitz.Document, pno: int, scale: float, reuse: bool) -> Path:
    page_no = pno + 1
    img_path = IMG_DIR / f"page_{page_no}.png"
    if reuse and img_path.exists():
        try:
            with Image.open(img_path) as im:
                expected = (round(doc[pno].rect.width * scale), round(doc[pno].rect.height * scale))
                if im.size == expected:
                    return img_path
        except Exception:
            pass
    pix = doc[pno].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    pix.save(str(img_path))
    return img_path


def crop_box_for_side(side: int, scale: float) -> tuple[int, int, int, int]:
    factor = scale / 2.0
    # Keep the full table body. The older crop ended at y=1385 on 2x
    # renders, which cut off valid bottom rows on dense pages.
    # The left crop must include the complete fee column; stopping at x=605
    # truncated common fees such as 4400/5000 to 44/50. The right crop keeps
    # the original overlap because moving it right cuts off valid row-start
    # evidence on dense pages; row-level cleanup removes leaked fee prefixes.
    base = (65, 80, 625, 1535) if side == 0 else (585, 80, 1165, 1535)
    return tuple(round(v * factor) for v in base)


def normalize_items(items: list[op.OCRItem], scale: float) -> list[op.OCRItem]:
    factor = 2.0 / scale
    return [
        op.OCRItem(
            x=item.x * factor,
            y=item.y * factor,
            w=item.w * factor,
            h=item.h * factor,
            text=clean_text(item.text),
        )
        for item in items
        if clean_text(item.text)
    ]


def extract_col(doc: fitz.Document, pno: int, side: int, scale: float, reuse: bool) -> list[op.OCRItem]:
    page_no = pno + 1
    side_name = "L" if side == 0 else "R"
    json_path = COL_JSON_DIR / f"page_{page_no}_{side_name}.json"
    tsv_path = COL_TSV_DIR / f"page_{page_no}_{side_name}.tsv"
    img_path = COL_IMG_DIR / f"page_{page_no}_{side_name}.png"
    crop_box = crop_box_for_side(side, scale)
    expected = {"kind": "column", "pdf_page": page_no, "side": side_name, "scale": scale, "crop_box": list(crop_box)}
    if reuse and json_path.exists() and img_path.exists():
        raw_items = [op.OCRItem(**obj) for obj in json.loads(json_path.read_text(encoding="utf-8"))]
        return raw_items

    page_img = render_page_image(doc, pno, scale, reuse=reuse)
    with Image.open(page_img) as im:
        im.crop(crop_box).save(img_path)
    proc = subprocess.run(["swift", str(op.OCR_SWIFT), str(img_path)], capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(f"OCR failed: page={page_no} side={side_name}\n{proc.stderr}")
    raw_items = normalize_items(parse_ocr_output(proc.stdout), scale)
    save_json(raw_items, json_path)
    write_cache_meta(json_path, img_path, expected)
    save_tsv(raw_items, tsv_path)
    return raw_items


def extract_tail_items(doc: fitz.Document, pno: int, side: int, scale: float, reuse: bool) -> list[op.OCRItem]:
    page_no = pno + 1
    side_name = "L" if side == 0 else "R"
    json_path = COL_JSON_DIR / f"page_{page_no}_{side_name}_tail.json"
    img_path = COL_IMG_DIR / f"page_{page_no}_{side_name}_tail.png"
    col_box = crop_box_for_side(side, scale)
    f = scale / 2.0
    crop_box = (
        col_box[0] + round(300 * f),
        col_box[1],
        col_box[0] + round(575 * f),
        col_box[3],
    )
    expected = {"kind": "tail", "pdf_page": page_no, "side": side_name, "scale": scale, "crop_box": list(crop_box)}
    if reuse and json_path.exists() and img_path.exists():
        return [op.OCRItem(**obj) for obj in json.loads(json_path.read_text(encoding="utf-8"))]

    page_img = render_page_image(doc, pno, scale, reuse=reuse)
    with Image.open(page_img) as im:
        # Normalized x=300..575 inside the column crop covers subject/year/count/fee.
        im.crop(crop_box).save(img_path)
    proc = subprocess.run(["swift", str(op.OCR_SWIFT), str(img_path)], capture_output=True, text=True)
    if proc.returncode != 0:
        raw_items: list[op.OCRItem] = []
        save_json(raw_items, json_path)
        write_cache_meta(json_path, img_path, {**expected, "ocr_error": proc.stderr[:500]})
        return raw_items
    raw_items = []
    factor = 2.0 / scale
    for item in parse_ocr_output(proc.stdout):
        raw_items.append(
            op.OCRItem(
                x=300 + item.x * factor,
                y=item.y * factor,
                w=item.w * factor,
                h=item.h * factor,
                text=clean_text(item.text),
            )
        )
    save_json(raw_items, json_path)
    write_cache_meta(json_path, img_path, expected)
    return raw_items


def extract_code_items(doc: fitz.Document, pno: int, side: int, scale: float, reuse: bool) -> list[op.OCRItem]:
    page_no = pno + 1
    side_name = "L" if side == 0 else "R"
    json_path = COL_JSON_DIR / f"page_{page_no}_{side_name}_code.json"
    img_path = COL_IMG_DIR / f"page_{page_no}_{side_name}_code.png"
    col_box = crop_box_for_side(side, scale)
    f = scale / 2.0
    crop_box = (col_box[0], col_box[1], col_box[0] + round(130 * f), col_box[3])
    expected = {"kind": "code", "pdf_page": page_no, "side": side_name, "scale": scale, "crop_box": list(crop_box)}
    if reuse and json_path.exists() and img_path.exists():
        return [op.OCRItem(**obj) for obj in json.loads(json_path.read_text(encoding="utf-8"))]

    page_img = render_page_image(doc, pno, scale, reuse=reuse)
    with Image.open(page_img) as im:
        # Include the code column plus a small part of the name column. Vision
        # recognizes tiny two-character codes more reliably in this crop.
        im.crop(crop_box).save(img_path)
    proc = subprocess.run(["swift", str(op.OCR_SWIFT), str(img_path)], capture_output=True, text=True)
    if proc.returncode != 0:
        # Code-column OCR is an auxiliary splitter. Vision can occasionally
        # fail on tiny crops; keep the main row OCR usable and record an empty
        # cache so reruns stay deterministic instead of looping on the failure.
        raw_items: list[op.OCRItem] = []
        save_json(raw_items, json_path)
        write_cache_meta(json_path, img_path, {**expected, "ocr_error": proc.stderr[:500]})
        return raw_items
    raw_items = []
    factor = 2.0 / scale
    for item in parse_ocr_output(proc.stdout):
        raw_items.append(
            op.OCRItem(
                x=item.x * factor,
                y=item.y * factor,
                w=item.w * factor,
                h=item.h * factor,
                text=clean_text(item.text),
            )
        )
    save_json(raw_items, json_path)
    write_cache_meta(json_path, img_path, expected)
    return raw_items


def extract_footer_page_number(doc: fitz.Document, pno: int, scale: float, reuse: bool) -> int | None:
    page_no = pno + 1
    json_path = FOOTER_JSON_DIR / f"page_{page_no}.json"
    if reuse and json_path.exists():
        payload = json.loads(json_path.read_text(encoding="utf-8"))
        return payload.get("printed_page")

    page_img = render_page_image(doc, pno, scale, reuse=reuse)
    footer_path = FOOTER_IMG_DIR / f"page_{page_no}.png"
    scored: list[tuple[float, int, str]] = []
    with Image.open(page_img) as im:
        w, h = im.size
        for frac in (0.88, 0.92, 0.94, 0.955):
            y0 = round(h * frac)
            footer_path = FOOTER_IMG_DIR / f"page_{page_no}_{int(frac * 1000)}.png"
            im.crop((0, y0, w, h)).save(footer_path)
            proc = subprocess.run(["swift", str(op.OCR_SWIFT), str(footer_path)], capture_output=True, text=True)
            if proc.returncode != 0:
                continue
            for item in parse_ocr_output(proc.stdout):
                raw = item.text.strip()
                if any("\u4e00" <= ch <= "\u9fff" for ch in raw):
                    continue
                cleaned = re.sub(r"[^0-9]", "", raw)
                if not cleaned or not re.fullmatch(r"\d{1,3}", cleaned):
                    continue
                if not (item.x < 320 or item.x + item.w > w - 320):
                    continue
                n = int(cleaned)
                if 1 <= n <= 700:
                    scored.append((y0 + item.y, n, raw))
    proc = subprocess.CompletedProcess([], 0, "", "")
    printed_page: int | None = None
    candidates = [n for _score, n, _raw in scored]
    if scored:
        # Use the standalone digit closest to the physical page bottom. This
        # avoids professional codes/counts printed just above the footer.
        scored.sort(key=lambda x: x[0], reverse=True)
        printed_page = scored[0][1]
    json_path.write_text(
        json.dumps(
            {"pdf_page": page_no, "printed_page": printed_page, "candidates": candidates, "scored": scored[:10]},
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return printed_page


def infer_page_map(raw_map: dict[int, int | None]) -> dict[int, int | None]:
    out = dict(raw_map)
    pages = sorted(out)
    # Fill short OCR misses only between two trusted neighboring page numbers.
    for i, page in enumerate(pages):
        if out.get(page) is not None:
            continue
        prev_page = next((p for p in reversed(pages[:i]) if out.get(p) is not None), None)
        next_page = next((p for p in pages[i + 1 :] if out.get(p) is not None), None)
        if prev_page is None or next_page is None:
            continue
        prev_val = out[prev_page]
        next_val = out[next_page]
        if prev_val is None or next_val is None:
            continue
        if next_val - prev_val == next_page - prev_page:
            out[page] = prev_val + (page - prev_page)
    return out


def is_data_page(lines_by_side: list[list[op.LineGroup]]) -> tuple[bool, dict[str, int]]:
    all_lines = [line for lines in lines_by_side for line in lines]
    header_count = sum(1 for line in all_lines if "代号" in compact_text(line.text) and ("院校" in compact_text(line.text) or "专业" in compact_text(line.text)))
    school_count = sum(1 for line in all_lines if is_school_start(line))
    major_count = sum(1 for line in all_lines if is_major_start(line))
    section_count = sum(1 for line in all_lines if extract_section(line, "") or extract_subtitle(line))
    is_data = header_count > 0 or school_count > 0 or major_count >= 3
    return is_data, {
        "headers": header_count,
        "schools": school_count,
        "majors": major_count,
        "sections": section_count,
    }


def build_page_map(doc: fitz.Document, start_page: int, end_page: int, scale: float, reuse: bool) -> dict[int, int | None]:
    # The summer gaokao plan uses printed/book page numbers as the stable index.
    # Known structure from the PDF:
    #   PDF 18-170  -> printed pages 4-156
    #   PDF 171-200 -> advertisements
    #   PDF 201-488 -> printed pages 157-444
    #   PDF 489-490 -> advertisements
    #   PDF 491-608 -> printed pages 445-562
    # Other advertisements embedded earlier in the PDF are outside the printed
    # page sequence and are not part of the requested plan-page extraction.
    if start_page == 18 and end_page == 608:
        page_map = {}
        for page_no in range(start_page, end_page + 1):
            if 18 <= page_no <= 170:
                page_map[page_no] = page_no - 14
            elif 171 <= page_no <= 200:
                page_map[page_no] = None
            elif 201 <= page_no <= 488:
                page_map[page_no] = page_no - 44
            elif page_no in {489, 490}:
                page_map[page_no] = None
            elif 491 <= page_no <= 608:
                page_map[page_no] = page_no - 46
            else:
                page_map[page_no] = None
        detection = []
        for page_no in range(start_page, end_page + 1):
            detection.append(
                {
                    "pdf_page": page_no,
                    "printed_page": page_map[page_no],
                    "is_data": page_map[page_no] is not None,
                    "headers": None,
                    "schools": None,
                    "majors": None,
                    "sections": None,
                    "mapping": "known_pdf_structure",
                }
            )
        (OUT_DIR / "page_map.json").write_text(json.dumps(page_map, ensure_ascii=False, indent=2), encoding="utf-8")
        (OUT_DIR / "page_detection.json").write_text(json.dumps(detection, ensure_ascii=False, indent=2), encoding="utf-8")
        return page_map

    page_map: dict[int, int | None] = {}
    detection: list[dict[str, Any]] = []
    printed_page = 4
    for pno in range(start_page - 1, end_page):
        page_no = pno + 1
        lines_by_side: list[list[op.LineGroup]] = []
        for side in (0, 1):
            items = extract_col(doc, pno, side, scale=scale, reuse=reuse)
            lines_by_side.append(cluster_lines(items))
        data, counts = is_data_page(lines_by_side)
        if data:
            page_map[page_no] = printed_page
            printed_page += 1
        else:
            page_map[page_no] = None
        detection.append({"pdf_page": page_no, "printed_page": page_map[page_no], "is_data": data, **counts})
    (OUT_DIR / "page_map.json").write_text(json.dumps(page_map, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "page_detection.json").write_text(json.dumps(detection, ensure_ascii=False, indent=2), encoding="utf-8")
    return page_map


def cluster_lines(items: list[op.OCRItem]) -> list[op.LineGroup]:
    return op.cluster_lines(items)


def is_noise_line(line: op.LineGroup) -> bool:
    txt = compact_text(line.text)
    if not txt:
        return True
    known_titles = (
        "高校专项计划",
        "地方专项计划",
        "中外合作办学",
        "边防军人子女预科班",
        "普通计划",
    )
    if any(title in txt for title in known_titles):
        return False
    noises = (
        "填报志愿指南",
        "山东省普通高校招生",
        "代号院校",
        "院校、专业",
        "选考科目要求",
        "年收费",
        "计划数",
        "夏季高考",
        "2026年",
    )
    if any(noise in txt for noise in noises) and line.y < 250:
        return True
    if txt in {"（一）普通类", "(一)普通类", "（二）艺术类", "（三）体育类", "（二）", "（三）", "普通类", "艺术类", "体育类"}:
        return True
    if txt.isdigit() and line.y > 1240:
        return True
    return False


def extract_section(line: op.LineGroup, category: str) -> str | None:
    txt = compact_text(line.text)
    if line.y > 360:
        return None
    if "本科提前批A类" in txt or "本科提前批A" in txt:
        return "1.本科提前批A类"
    if "本科提前批B类" in txt or "本科提前批B" in txt:
        return "2.本科提前批B类"
    if txt in {"本科批", "3.本科批", "三本科批"} or re.fullmatch(r"3[.、]?本科批", txt):
        return "3.本科批"
    if "专科批" in txt and len(txt) <= 10:
        return "4.专科批"
    if "提前批A类" in txt or "提前批A" in txt:
        return "1.提前批A类"
    if "提前批B类" in txt or "提前批B" in txt:
        return "2.提前批B类"
    if "常规批" in txt and len(txt) <= 10:
        return "4.常规批"
    if "提前批" in txt and len(txt) <= 10:
        return "1.提前批"
    if "飞行技术" in txt and "军队" in txt:
        return "3.提前批-飞行技术(军队)"
    return None


def extract_subtitle(line: op.LineGroup) -> str | None:
    stripped = strip_leading_fee_noise(line.text)
    # Right-column overlap can prepend the previous column's fee to a section
    # title, e.g. "6600 地方专项计划". Strip that numeric furniture before
    # matching subtitles; school/major detection still handles real data rows.
    stripped = re.sub(r"^\s*(?:待定|免费|\d{4,6})[.。]?\s+", "", stripped)
    txt = compact_text(stripped)
    if not txt or len(txt) > 24:
        return None
    subtitle_map = [
        "军事类",
        "公安政法类",
        "航海类",
        "省属公费师范生",
        "省属公费医学生",
        "省属公费农科生",
        "市级委托培养师范生",
        "高水平运动队",
        "高校专项计划",
        "地方专项计划",
        "中外合作办学",
        "边防军人子女预科班",
        "普通计划",
        "校考、戏曲类联考",
        "美术与设计类",
        "书法类",
        "舞蹈类",
        "音乐类",
        "播音与主持类",
        "表(导)演类",
        "表（导）演类",
        "航空服务艺术类",
        "体育类",
    ]
    for item in subtitle_map:
        item_txt = compact_text(item)
        if item_txt == txt and (line.y <= 390 or item_txt == "边防军人子女预科班"):
            return item.replace("（", "(").replace("）", ")")
        stripped_txt = compact_text(stripped)
        if (
            line.y <= 390
            and stripped_txt.startswith(item_txt)
            and not is_school_start(line)
            and not MAJOR_START_RE.match(stripped)
        ):
            return item.replace("（", "(").replace("）", ")")
    return None


def update_category(line: op.LineGroup, current: str) -> str:
    txt = compact_text(line.text)
    if "普通类" in txt:
        return "普通类"
    if "艺术类" in txt:
        return "艺术类"
    if "体育类" in txt:
        return "体育类"
    return current


def first_left_text(line: op.LineGroup) -> str:
    parts = [clean_text(i.text) for i in sorted(line.items, key=lambda i: i.x) if i.x < 150]
    return strip_leading_fee_noise(" ".join(parts))


def is_school_start(line: op.LineGroup) -> bool:
    txt = first_left_text(line) or strip_leading_fee_noise(line.text)
    m = SCHOOL_START_RE.match(txt)
    if not m:
        return False
    return bool(SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(m.group(1))))


def is_major_start(line: op.LineGroup) -> bool:
    if is_school_start(line):
        return False
    txt = first_left_text(line) or strip_leading_fee_noise(line.text)
    if not MAJOR_START_RE.match(txt):
        return False
    # A valid major start has Chinese name text on the same line.
    return any("\u4e00" <= ch <= "\u9fff" for ch in txt)


def looks_like_school_summary_line(line: op.LineGroup) -> bool:
    txt = strip_leading_fee_noise(line.text)
    return bool(PROVINCES_RE.search(txt) and OWNER_RE.search(txt))


def extract_code_token(text: str) -> str:
    t = compact_text(text)
    if re.match(r"^[A-Z][0-9A-Z]{3}", t) and SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(t[:4])):
        return normalize_school_code_token(t[:4])
    t = t.replace("O", "0") if re.fullmatch(r"[O0][A-Z0-9]", t) else t
    m = re.match(r"^([A-Z0-9]{2}|[0-9]{1,2})", t)
    if not m:
        return ""
    code = m.group(1)
    if SCHOOL_CODE_RE.fullmatch(code):
        return normalize_school_code_token(code)
    return code


def code_lookup_for_lines(code_items: list[op.OCRItem]) -> list[tuple[float, str]]:
    out: list[tuple[float, str]] = []
    for line in cluster_lines(code_items):
        if line.y < 50:
            continue
        for item in sorted(line.items, key=lambda i: i.x):
            if item.x > 105:
                continue
            code = extract_code_token(item.text)
            if code:
                out.append((line.y, code))
                break
    return out


def code_for_y(code_lines: list[tuple[float, str]], y: float) -> str:
    near = [(abs(cy - y), code) for cy, code in code_lines if abs(cy - y) <= 14.0]
    if not near:
        return ""
    near.sort(key=lambda x: x[0])
    return near[0][1]


def with_virtual_code(line: op.LineGroup, code: str) -> op.LineGroup:
    if not code:
        return line
    code = normalize_school_code_token(code)
    code_item = op.OCRItem(x=0, y=line.y, w=20, h=line.bbox[3] or 18, text=code)
    items = [code_item] + line.items
    return op.LineGroup(y=line.y, x=0, text=f"{code} {line.text}", items=items, bbox=(0, line.bbox[1], line.bbox[2], line.bbox[3]))


def known_school_code_for_summary_line(line: op.LineGroup) -> str:
    txt = compact_text(line.text)
    if not looks_like_school_summary_line(line):
        return ""
    if is_school_start(line) or MAJOR_START_RE.match(strip_leading_fee_noise(line.text)):
        return ""
    for name, code in KNOWN_NAME_CODE.items():
        if name in txt:
            return code
    return ""


def is_orphan_edge_school_code(line: op.LineGroup, school: dict[str, Any]) -> bool:
    if str(school.get("学校名") or "") or str(school.get("学校备注") or "") or str(school.get("计划数") or ""):
        return False
    text = compact_text(line.text)
    if not SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(text)):
        return False
    return line.x >= 500


def parse_school(line: op.LineGroup, batch: str, subtitle: str) -> dict[str, Any] | None:
    text = strip_leading_fee_noise(line.text)
    m = SCHOOL_START_RE.match(text)
    if not m:
        m = SCHOOL_START_RE.match(first_left_text(line))
    if not m:
        return None
    code = normalize_school_code_token(m.group(1))
    body = clean_text(m.group(2))
    # School name ends before province/ownership/count columns.
    owner_match = OWNER_RE.search(body)
    if owner_match:
        before_owner = body[: owner_match.start()].strip()
        province_matches = list(PROVINCES_RE.finditer(before_owner))
        if province_matches:
            last_province = province_matches[-1]
            name = before_owner[: last_province.start()].strip() or before_owner.strip()
        else:
            name = before_owner
    else:
        province_matches = list(PROVINCES_RE.finditer(body))
        if province_matches:
            # The school name itself may contain a province word, e.g.
            # "湖北医药学院药护学院 湖北". The rightmost province token is
            # the school remark column; earlier province tokens are name text.
            name = body[: province_matches[-1].start()].strip()
        else:
            name = body.strip()
    name = re.sub(r"\s+", "", name)
    name = re.sub(r"^(?:待定|寺定|免费)?[A-Z][0-9A-Z]{3}", "", name)
    name = clean_school_name_prefix_noise(name, code)
    remark_parts: list[str] = []
    count = ""
    for item in sorted(line.items, key=lambda i: i.x):
        t = clean_text(item.text)
        if code in t and item.x < 160:
            continue
        if item.x >= 280 and (PROVINCES_RE.search(t) or OWNER_RE.search(t)):
            remark_parts.append(t)
        if 390 <= item.x < 505:
            n = norm_num(t)
            if n and len(n) <= 4:
                count = n
    if not remark_parts:
        tail = body[len(name) :].strip()
        remark = re.sub(r"\b\d{1,4}\b", "", tail).strip()
    else:
        remark = clean_text(" ".join(remark_parts))
    has_right_leakage = any(
        item.x >= 515 and re.fullmatch(r"[A-Z]?\d{1,3}", compact_text(item.text))
        for item in line.items
    )
    if not count and not has_right_leakage:
        nums = re.findall(r"(?<![A-Z])\b\d{1,4}\b", body[len(name) :])
        if nums:
            count = nums[-1]
    return {
        "批次": batch,
        "小标题": subtitle,
        "学校代码": code,
        "学校名": name,
        "代号": "",
        "名称": "",
        "选考科目要求": "",
        "学制": "",
        "计划数": count,
        "学校备注": remark,
        "年收费": "",
    }


def clean_school_name_prefix_noise(name: str, code: str = "") -> str:
    text = clean_text(name).replace(" ", "")
    if not text:
        return ""
    # OCR often glues a neighboring fee/code fragment before the real school
    # name, e.g. "$940D727新疆天山职业技术大学" or ",0000.B785江西职业技术大学".
    if code:
        text = re.sub(rf"^[^\u4e00-\u9fff]*{re.escape(code)}", "", text)
    text = re.sub(r"^[,，.．。$￥①②③④⑤⑥⑦⑧⑨⑩|、;；:：\d]+", "", text)
    text = re.sub(r"^[)）]+", "", text)
    if code:
        text = re.sub(rf"^{re.escape(code)}", "", text)
    return text


def split_subject_tail(text: str) -> tuple[str, str, str, str, str]:
    body = clean_text(text)
    matches = list(SUBJECT_RE.finditer(body))
    best: re.Match[str] | None = None
    for m in matches:
        tail = body[m.end() :]
        if re.search(r"[\s,，]*[1-8I丨l!！]?\s*\d{0,4}\s*(?:待定|免费|\d{1,7})?\s*$", tail):
            best = m
    if not best and matches:
        best = matches[-1]
    if not best:
        return body, "", "", "", ""

    subject = normalize_subject(best.group(0))
    prefix = clean_name_noise(body[: best.start()])
    years, count, fee = decode_numeric_tail(body[best.end() :])
    return prefix, subject, years, count, fee


def parse_tail_from_items(start_line: op.LineGroup) -> tuple[str, str, str, str]:
    items = sorted(start_line.items, key=lambda i: i.x)
    subject = ""
    subject_idx: int | None = None
    numeric_tokens: list[tuple[float, int, str]] = []
    for idx, item in enumerate(items):
        t = clean_text(item.text)
        subj = normalize_subject(t)
        if subj:
            subject = subject or subj
            if subject_idx is None:
                subject_idx = idx

    if subject_idx is not None:
        tail_parts: list[str] = []
        for idx, item in enumerate(items[subject_idx:], start=subject_idx):
            text = clean_text(item.text)
            start_offset = 0
            if idx == subject_idx:
                subj_match = SUBJECT_RE.search(text)
                if subj_match:
                    start_offset = subj_match.end()
                    text = clean_text(text[subj_match.end() :])
                else:
                    text = ""
            if text and (idx == subject_idx or item.x >= 360):
                tail_parts.append(text)
                original = clean_text(item.text)
                search_base = original[start_offset:] if idx == subject_idx else original
                base_offset = start_offset if idx == subject_idx else 0
                for m in re.finditer(r"待定|免费|\d+", search_base):
                    value = normalize_digit_text(m.group(0)).replace(" ", "")
                    if not value:
                        continue
                    # Approximate token center within the OCR item. This is
                    # important when Vision merges "2 4800" or
                    # "物理和化学 4" into a single item.
                    denom = max(len(original), 1)
                    center = base_offset + m.start() + (m.end() - m.start()) / 2
                    token_x = item.x + item.w * (center / denom)
                    numeric_tokens.append((token_x, idx, value))
        tail_text = " ".join(tail_parts)
    else:
        tail_text = " ".join(clean_text(i.text) for i in items if i.x >= 390)
        for idx, item in enumerate(items):
            if item.x < 390:
                continue
            original = clean_text(item.text)
            for m in re.finditer(r"待定|免费|\d+", original):
                value = normalize_digit_text(m.group(0)).replace(" ", "")
                denom = max(len(original), 1)
                center = m.start() + (m.end() - m.start()) / 2
                numeric_tokens.append((item.x + item.w * (center / denom), idx, value))

    if numeric_tokens:
        years = ""
        count = ""
        fee = ""
        numeric_tokens.sort(key=lambda x: (x[0], x[1]))
        fee_candidates = [(x, idx, val) for x, idx, val in numeric_tokens if valid_fee(val) and x >= 490]
        if fee_candidates:
            fee_x, _fee_idx, fee = fee_candidates[-1]
            before_fee = [(x, idx, val) for x, idx, val in numeric_tokens if x < fee_x - 2 and val not in {"待定", "免费"}]
            for x, _idx, val in before_fee:
                if 400 <= x < 455:
                    if len(val) > 1 and not count:
                        yy, cc = split_year_count_token(val)
                        years = yy or years
                        count = cc or count
                    elif valid_year(val):
                        years = val
                elif 455 <= x < 500:
                    if len(val) > 1 and not years:
                        yy, cc = split_year_count_token(val)
                        years = yy or years
                        count = cc or count
                    elif valid_count(val):
                        count = val
            if not years or not count:
                text_years, text_count, text_fee = decode_numeric_tail(tail_text)
                fee = fee or text_fee
                if years or not count:
                    years = years or text_years
                count = count or text_count
            return subject, years, count, fee

    years, count, fee = decode_numeric_tail(tail_text)
    return subject, years, count, fee


def parse_tail_text(text: str) -> tuple[str, str, str, str]:
    _prefix, subject, years, count, fee = split_subject_tail(text)
    if subject == "":
        subject = normalize_subject(text)
    return subject, years, count, fee


def tail_lookup_for_lines(tail_items: list[op.OCRItem]) -> list[op.LineGroup]:
    return cluster_lines(tail_items)


def tail_for_y(tail_lines: list[op.LineGroup], y: float) -> tuple[str, str, str, str]:
    candidates = [line for line in tail_lines if abs(line.y - y) <= 8.5]
    if not candidates:
        return "", "", "", ""
    text = clean_text(" ".join(line.text for line in sorted(candidates, key=lambda l: l.x)))
    subject, years, count, fee = parse_tail_text(text)
    if fee and len(fee) < 4 and fee not in {"免费", "待定"}:
        fee = ""
    return subject, years, count, fee


DIGIT_CANVAS = (32, 24)
DIGIT_SAMPLES_PER_CLASS = 300


class DigitKnnModel:
    def __init__(self, samples: np.ndarray, labels: np.ndarray) -> None:
        self.knn = cv2.ml.KNearest_create()
        self.knn.setDefaultK(7)
        self.knn.train(samples.astype(np.float32), cv2.ml.ROW_SAMPLE, labels.astype(np.int32))

    def predict(self, digit: np.ndarray) -> tuple[str, list[int]]:
        feature = digit_feature(digit).reshape(1, -1)
        _retval, result, neighbors, _dist = self.knn.findNearest(feature, 7)
        votes = [int(v) for v in neighbors[0].tolist()]
        vote_counts = Counter(votes)
        value_int = sorted(vote_counts.items(), key=lambda item: (-item[1], votes.index(item[0])))[0][0]
        value_int = correct_ambiguous_digit(digit, value_int, votes)
        value = str(value_int if votes else int(result[0, 0]))
        return value, votes


_DIGIT_MODEL: DigitKnnModel | None = None


def digit_shape_stats(digit: np.ndarray) -> dict[str, float]:
    ys, xs = np.where(digit > 0)
    if len(xs) == 0:
        return {}
    glyph = digit[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
    h, w = glyph.shape
    top = float(glyph[: h // 3].sum())
    mid = float(glyph[h // 3 : 2 * h // 3].sum())
    bot = float(glyph[2 * h // 3 :].sum())
    left_mid = float(glyph[h // 3 : 2 * h // 3, : w // 2].sum())
    right_mid = float(glyph[h // 3 : 2 * h // 3, w // 2 :].sum())
    left_bot = float(glyph[2 * h // 3 :, : w // 2].sum())
    right_bot = float(glyph[2 * h // 3 :, w // 2 :].sum())
    return {
        "width": float(w),
        "height": float(h),
        "density": float(glyph.sum() / glyph.size),
        "top": top,
        "mid": mid,
        "bot": bot,
        "left_mid": left_mid,
        "right_mid": right_mid,
        "left_bot": left_bot,
        "right_bot": right_bot,
    }


def correct_ambiguous_digit(digit: np.ndarray, predicted: int, votes: list[int]) -> int:
    vote_set = set(votes)
    stats = digit_shape_stats(digit)
    if not stats:
        return predicted

    if predicted in {5, 6} and {5, 6}.issubset(vote_set):
        # 6 has a strong left-side loop through the middle; 5 is more open on
        # the lower-left and usually has less middle-left ink.
        if stats["left_mid"] >= 50 and stats["density"] >= 0.50:
            return 6
        return 5

    if predicted in {0, 6} and {0, 6}.issubset(vote_set):
        if stats["left_mid"] >= 45 and stats["mid"] >= 75:
            return 6
        return 0

    return predicted


def digit_mask(image: Image.Image) -> np.ndarray:
    arr = np.array(image.convert("L"))
    _threshold, mask = cv2.threshold(arr, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    return (mask > 0).astype(np.uint8)


def digit_components(mask: np.ndarray) -> list[tuple[int, int, int, int, int]]:
    num_labels, _labels, stats, _centroids = cv2.connectedComponentsWithStats(mask, 8)
    comps: list[tuple[int, int, int, int, int]] = []
    for idx in range(1, num_labels):
        x, y, w, h, area = (int(v) for v in stats[idx])
        if area >= 8 and h >= 7 and w >= 2:
            comps.append((x, y, w, h, area))
    comps.sort(key=lambda c: c[0])
    return comps


def normalize_digit(mask: np.ndarray, comp: tuple[int, int, int, int, int]) -> np.ndarray | None:
    x, y, w, h, _area = comp
    sub = mask[max(0, y - 1) : y + h + 1, max(0, x - 1) : x + w + 1]
    ys, xs = np.where(sub > 0)
    if len(xs) == 0:
        return None
    sub = sub[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
    canvas_h, canvas_w = DIGIT_CANVAS
    scale = min((canvas_h - 4) / sub.shape[0], (canvas_w - 4) / sub.shape[1])
    new_w = max(1, int(round(sub.shape[1] * scale)))
    new_h = max(1, int(round(sub.shape[0] * scale)))
    resized = cv2.resize(sub.astype(np.uint8) * 255, (new_w, new_h), interpolation=cv2.INTER_NEAREST) > 0
    canvas = np.zeros((canvas_h, canvas_w), dtype=np.uint8)
    y0 = (canvas_h - new_h) // 2
    x0 = (canvas_w - new_w) // 2
    canvas[y0 : y0 + new_h, x0 : x0 + new_w] = resized.astype(np.uint8)
    return canvas


def digit_feature(digit: np.ndarray) -> np.ndarray:
    arr = digit.astype(np.float32)
    row_projection = arr.sum(axis=1) / arr.shape[1]
    col_projection = arr.sum(axis=0) / arr.shape[0]
    h, w = arr.shape
    blocks: list[float] = []
    for yy in range(4):
        for xx in range(3):
            block = arr[yy * h // 4 : (yy + 1) * h // 4, xx * w // 3 : (xx + 1) * w // 3]
            blocks.append(float(block.mean()))

    ys, xs = np.where(digit > 0)
    if len(xs):
        glyph = digit[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
        inverse = (glyph == 0).astype(np.uint8)
        num_labels, _labels, stats, _centroids = cv2.connectedComponentsWithStats(inverse, 4)
        holes = 0
        hole_area = 0
        for idx in range(1, num_labels):
            x, y, ww, hh, area = (int(v) for v in stats[idx])
            touches_border = x == 0 or y == 0 or x + ww == glyph.shape[1] or y + hh == glyph.shape[0]
            if not touches_border and area >= 4:
                holes += 1
                hole_area += area
        extra = np.array(
            [
                glyph.shape[1] / max(glyph.shape[0], 1),
                glyph.sum() / glyph.size,
                holes / 8,
                hole_area / glyph.size,
                glyph[: glyph.shape[0] // 2].sum() / glyph.size,
                glyph[glyph.shape[0] // 2 :].sum() / glyph.size,
                glyph[:, : glyph.shape[1] // 2].sum() / glyph.size,
                glyph[:, glyph.shape[1] // 2 :].sum() / glyph.size,
            ],
            dtype=np.float32,
        )
    else:
        extra = np.zeros(8, dtype=np.float32)
    return np.concatenate(
        [
            arr.reshape(-1),
            row_projection.astype(np.float32),
            col_projection.astype(np.float32),
            np.array(blocks, dtype=np.float32),
            extra,
        ]
    ).astype(np.float32)


def segment_digit_images(image: Image.Image) -> list[tuple[tuple[int, int, int, int, int], np.ndarray]]:
    mask = digit_mask(image)
    out: list[tuple[tuple[int, int, int, int, int], np.ndarray]] = []
    for comp in digit_components(mask):
        if comp[3] < 10 or comp[4] < 20:
            continue
        digit = normalize_digit(mask, comp)
        if digit is not None:
            out.append((comp, digit))
    return out


def load_digit_model() -> DigitKnnModel | None:
    if not DIGIT_MODEL_PATH.exists():
        return None
    try:
        payload = np.load(DIGIT_MODEL_PATH)
        samples = payload["samples"]
        labels = payload["labels"]
    except (OSError, KeyError, ValueError):
        return None
    if samples.size == 0 or labels.size == 0:
        return None
    return DigitKnnModel(samples, labels)


def save_digit_model(samples: np.ndarray, labels: np.ndarray) -> None:
    np.savez_compressed(DIGIT_MODEL_PATH, samples=samples.astype(np.float32), labels=labels.astype(np.int32))


def train_digit_model() -> DigitKnnModel:
    samples: list[np.ndarray] = []
    labels: list[int] = []
    counts: Counter[str] = Counter()
    factor = 1.5
    json_files = sorted(COL_JSON_DIR.glob("page_*_[LR].json"))
    for json_path in json_files:
        m = re.match(r"page_(\d+)_([LR])\.json$", json_path.name)
        if not m:
            continue
        page_no = int(m.group(1))
        side_name = m.group(2)
        image_path = COL_IMG_DIR / f"page_{page_no}_{side_name}.png"
        if not image_path.exists():
            continue
        try:
            with Image.open(image_path) as raw_image:
                image = raw_image.convert("L")
            data = json.loads(json_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        for obj in data:
            txt = normalize_digit_text(str(obj.get("text", ""))).strip()
            if not re.fullmatch(r"\d{1,5}", txt):
                continue
            if min((counts[str(d)] for d in range(10)), default=0) >= DIGIT_SAMPLES_PER_CLASS:
                break
            x = float(obj.get("x", 0))
            y = float(obj.get("y", 0))
            w = float(obj.get("w", 0))
            h = float(obj.get("h", 0))
            if not (220 < y < 1260 and 5 <= h <= 30 and 3 <= w <= 80):
                continue
            crop_box = (
                max(0, round((x - 2) * factor)),
                max(0, round((y - 2) * factor)),
                round((x + w + 2) * factor),
                round((y + h + 2) * factor),
            )
            crop = image.crop(crop_box)
            crop = crop.resize((crop.width * 4, crop.height * 4), Image.Resampling.NEAREST)
            segmented = segment_digit_images(crop)
            if len(segmented) != len(txt):
                continue
            for (_comp, digit), ch in zip(segmented, txt):
                if counts[ch] >= DIGIT_SAMPLES_PER_CLASS:
                    continue
                samples.append(digit_feature(digit))
                labels.append(int(ch))
                counts[ch] += 1
        if min((counts[str(d)] for d in range(10)), default=0) >= DIGIT_SAMPLES_PER_CLASS:
            break
    missing = [str(d) for d in range(10) if counts[str(d)] < 50]
    if missing:
        raise RuntimeError(f"not enough PDF digit samples for school count OCR: missing={missing}, counts={dict(counts)}")
    sample_arr = np.array(samples, dtype=np.float32)
    label_arr = np.array(labels, dtype=np.int32)
    save_digit_model(sample_arr, label_arr)
    return DigitKnnModel(sample_arr, label_arr)


def get_digit_model() -> DigitKnnModel:
    global _DIGIT_MODEL
    if _DIGIT_MODEL is not None:
        return _DIGIT_MODEL
    model = load_digit_model()
    if model is None:
        model = train_digit_model()
    _DIGIT_MODEL = model
    return model


def choose_count_components(
    predictions: list[tuple[tuple[int, int, int, int, int], str, list[int]]],
) -> list[tuple[tuple[int, int, int, int, int], str, list[int]]]:
    def is_digit_like(component: tuple[int, int, int, int, int]) -> bool:
        x, y, w, h, area = component
        if x < 60:
            return False
        if w < 12 or w > 70:
            return False
        if h < 40 or h > 105:
            return False
        if area < 350 or area > 2200:
            return False
        if y > 90:
            return False
        return True

    clean_predictions = [item for item in predictions if is_digit_like(item[0])]
    if not clean_predictions:
        return []

    clusters: list[list[tuple[tuple[int, int, int, int, int], str, list[int]]]] = []
    for item in clean_predictions:
        if not clusters:
            clusters.append([item])
            continue
        prev = clusters[-1][-1]
        gap = item[0][0] - (prev[0][0] + prev[0][2])
        if gap <= 72:
            clusters[-1].append(item)
        else:
            clusters.append([item])

    # The crop starts before the plan-count column so left-side leakage from
    # the neighboring table/fee column can appear first. The real school count
    # is the rightmost clean contiguous digit cluster.
    return clusters[-1][-4:]


def read_count_from_crop(crop: Image.Image, model: DigitKnnModel) -> dict[str, Any]:
    enlarged = crop.convert("L").resize((crop.width * 4, crop.height * 4), Image.Resampling.NEAREST)
    segmented = segment_digit_images(enlarged)
    predictions: list[tuple[tuple[int, int, int, int, int], str, list[int]]] = []
    for comp, digit in segmented:
        value, votes = model.predict(digit)
        predictions.append((comp, value, votes))
    predictions.sort(key=lambda item: item[0][0])
    selected = choose_count_components(predictions)
    value = "".join(item[1] for item in selected)
    if not re.fullmatch(r"\d{1,4}", value) or int(value) <= 0 or value.startswith("0"):
        value = ""
    return {
        "value": value,
        "image_size": [enlarged.width, enlarged.height],
        "components": [list(item[0]) for item in predictions],
        "predictions": [{"digit": item[1], "votes": item[2]} for item in predictions],
        "selected": [{"digit": item[1], "votes": item[2], "component": list(item[0])} for item in selected],
    }


def count_payload_is_clean(payload: dict[str, Any]) -> bool:
    selected = payload.get("selected") or []
    if not selected:
        return False
    # Components touching the left crop boundary or page rules are usually
    # overlap from the neighboring table, not the school-count column.
    for item in selected:
        component = item.get("component") or []
        if len(component) < 5:
            return False
        x, y, w, h, area = [int(v) for v in component[:5]]
        if x < 60 or w < 12 or w > 70 or h < 40 or h > 105 or area < 350 or area > 2200 or y > 90:
            return False
    return True


def extract_school_count_from_crop(
    doc: fitz.Document,
    page_no: int,
    side: int,
    line: op.LineGroup,
    scale: float,
    reuse: bool,
) -> dict[str, Any]:
    side_name = "L" if side == 0 else "R"
    cache_key = f"page_{page_no}_{side_name}_{round(line.y * 10):05d}"
    json_path = SCHOOL_COUNT_DIR / f"{cache_key}.json"
    img_path = SCHOOL_COUNT_IMG_DIR / f"{cache_key}.png"
    expected = {
        "kind": "school_count",
        "version": SCHOOL_COUNT_CACHE_VERSION,
        "pdf_page": page_no,
        "side": side_name,
        "scale": scale,
        "line_y": round(line.y, 3),
        "crop_norm": [385, round(line.y - 3, 3), 520, round(line.y + 21, 3)],
    }
    if reuse and json_path.exists():
        try:
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            if payload.get("expected") == expected:
                return payload
        except json.JSONDecodeError:
            pass

    page_img = render_page_image(doc, page_no - 1, scale, reuse=reuse)
    col_box = crop_box_for_side(side, scale)
    factor = scale / 2.0
    crop_box = (
        col_box[0] + round(385 * factor),
        col_box[1] + round((line.y - 3) * factor),
        col_box[0] + round(520 * factor),
        col_box[1] + round((line.y + 21) * factor),
    )
    with Image.open(page_img) as im:
        crop = im.crop(crop_box)
        crop.save(img_path)
    model = get_digit_model()
    result = read_count_from_crop(crop, model)
    payload = {
        "expected": expected,
        "crop_box": list(crop_box),
        **result,
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def should_override_school_count(current: str, secondary: str) -> bool:
    if not secondary or not re.fullmatch(r"\d{1,4}", secondary):
        return False
    if not current or not re.fullmatch(r"\d{1,4}", current) or int(current) == 0:
        return True
    current_n = int(current)
    secondary_n = int(secondary)
    if current_n == secondary_n:
        return False
    if len(str(secondary_n)) > len(str(current_n)):
        return True
    return False


def school_name_looks_valid(name: str) -> bool:
    txt = compact_text(clean_school_name_prefix_noise(name))
    if not txt or len(txt) < 2:
        return False
    if not any("\u4e00" <= ch <= "\u9fff" for ch in txt):
        return False
    bad_fragments = ("认证", "专业建设点", "工程教育", "通过")
    return not any(fragment in txt for fragment in bad_fragments)


def secondary_count_looks_like_fee_noise(secondary: str) -> bool:
    if len(secondary) < 4:
        return False
    return secondary.startswith(("40", "41", "44", "45", "46", "48", "49", "50", "51", "54", "55", "56", "61", "64", "65", "66", "84", "85", "95", "96"))


def line_left_content(line: op.LineGroup, strip_code: str | None = None) -> str:
    parts: list[str] = []
    for item in sorted(line.items, key=lambda i: i.x):
        if item.x >= 305:
            continue
        t = clean_text(item.text)
        if strip_code:
            t = re.sub(r"^\s*" + re.escape(strip_code) + r"[、.．]?\s*", "", t, count=1)
            strip_code = None
        # If Vision merged the right columns into a left item, remove the
        # recognizable subject/numeric tail before appending name text.
        prefix, subj, _years, _count, _fee = split_subject_tail(t)
        t = prefix if subj else t
        if t:
            parts.append(t)
    return clean_text("".join(parts))


def clean_name_noise(name: str, fee: str = "") -> str:
    text = clean_text(name)
    fee_tokens = {fee} if fee and fee.isdigit() else set()
    # Cross-column overlap can inject the neighboring row's fee into the middle
    # of a Chinese phrase, e.g. "就4400读" or "软件学5000院". Such digits are
    # never part of a major name; remove only when surrounded by Chinese chars.
    def repl(match: re.Match[str]) -> str:
        left, digits, right = match.group(1), match.group(2), match.group(3)
        if digits in fee_tokens or re.fullmatch(r"\d{4,5}", digits):
            return left + right
        return match.group(0)

    text = re.sub(r"([\u4e00-\u9fff])(\d{4,5})([\u4e00-\u9fff])", repl, text)
    text = re.sub(r"([\u4e00-\u9fff])\s*[•·]?\s*(\d{4,5})([\u4e00-\u9fff])", repl, text)
    text = re.sub(r"([\u4e00-\u9fff])(\d{4,5})(?=\s*$|[）)])", lambda m: m.group(1), text)
    text = re.sub(r"[•·]\s*(?=[\u4e00-\u9fff])", "", text)
    return clean_text(text)


def parse_major(
    lines: list[op.LineGroup],
    batch: str,
    subtitle: str,
    school_code: str,
    school_name: str,
    tail_lines: list[op.LineGroup],
) -> dict[str, Any] | None:
    if not lines or not school_code:
        return None
    first = lines[0]
    first_txt = first_left_text(first) or strip_leading_fee_noise(first.text)
    m = re.match(r"^\s*([A-Z0-9]{2}|[0-9]{1,2})[、.．)）]?\s*(.*)$", first_txt)
    if not m:
        m = re.match(r"^\s*([A-Z0-9]{2}|[0-9]{1,2})[、.．)）]?\s*(.*)$", strip_leading_fee_noise(first.text))
    if not m:
        return None
    code = m.group(1)
    body_after_code = m.group(2)
    prefix, subject, years, count, fee = split_subject_tail(body_after_code)
    full_m = re.match(r"^\s*" + re.escape(code) + r"[、.．)）]?\s*(.*)$", strip_leading_fee_noise(first.text))
    if full_m:
        full_prefix, full_subject, full_years, full_count, full_fee = split_subject_tail(full_m.group(1))
        subject = subject or full_subject
        years = years or full_years
        count = count or full_count
        fee = fee or full_fee
        if (full_subject or full_years or full_count or full_fee) and len(full_prefix) > len(prefix):
            prefix = full_prefix
    item_subject, item_years, item_count, item_fee = parse_tail_from_items(first)
    subject = subject or item_subject
    if item_years:
        years = item_years
    if item_count:
        count = item_count
        if years == count and not item_years:
            years = ""
    if item_fee:
        fee = item_fee
    tail_subject, tail_years, tail_count, tail_fee = tail_for_y(tail_lines, first.y)
    # Use the tail crop only as a backfill. It can see neighboring/right-column
    # code values, so do not let it override fields already parsed from the row.
    subject = subject or tail_subject
    years = years or tail_years
    count = count or tail_count
    fee = fee or tail_fee

    name_parts = [prefix] if prefix else [line_left_content(first, strip_code=code)]
    for line in lines[1:]:
        if is_noise_line(line):
            continue
        name_parts.append(line_left_content(line))
    name = clean_text("".join(p for p in name_parts if p))
    name = re.sub(r"^\s*" + re.escape(code) + r"[、.．]?\s*", "", name)
    name = clean_name_noise(name, fee)
    return {
        "批次": batch,
        "小标题": subtitle,
        "学校代码": school_code,
        "学校名": school_name,
        "代号": code,
        "名称": name,
        "选考科目要求": subject,
        "学制": years,
        "计划数": count,
        "学校备注": "",
        "年收费": fee,
    }


class ParserState:
    def __init__(self) -> None:
        self.category = ""
        self.batch = ""
        self.subtitle = ""
        self.school_code = ""
        self.school_name = ""
        self.pending_major: list[op.LineGroup] = []
        self.emitted_markers: set[tuple[int, int, str, str, str]] = set()


def parse_pages(
    doc: fitz.Document,
    page_map: dict[int, int | None],
    start_page: int,
    end_page: int,
    scale: float,
    reuse: bool,
    use_tail_ocr: bool,
    use_code_ocr: bool,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    state = ParserState()
    row_counters: Counter[tuple[int, int]] = Counter()
    stats: dict[str, Any] = {"pages": [], "skipped_pages": [], "school_count_overrides": []}

    def next_idx(book_page: int, side: int) -> int:
        row_counters[(book_page, side)] += 1
        return row_counters[(book_page, side)]

    def add_marker(kind: str, book_page: int, side: int) -> None:
        if not state.batch and not state.subtitle:
            return
        key = (book_page, side, kind, state.batch, state.subtitle)
        if key in state.emitted_markers:
            return
        state.emitted_markers.add(key)
        rows.append(blank_row(state.batch, state.subtitle if kind == "subtitle" else "", book_page, side, next_idx(book_page, side)))

    current_tail_lines: list[op.LineGroup] = []
    current_code_lines: list[tuple[float, str]] = []

    def flush_major(book_page: int, side: int) -> None:
        if not state.pending_major:
            return
        row = parse_major(state.pending_major, state.batch, state.subtitle, state.school_code, state.school_name, current_tail_lines)
        if row:
            rows.append(complete_row(row, book_page, side, next_idx(book_page, side)))
        state.pending_major = []

    for page_no in range(start_page, end_page + 1):
        book_page = page_map.get(page_no)
        if book_page is None or not (4 <= int(book_page) <= 562):
            stats["skipped_pages"].append({"pdf_page": page_no, "printed_page": book_page})
            continue
        page_stat = {"pdf_page": page_no, "printed_page": book_page, "sides": []}
        for side in (0, 1):
            items = extract_col(doc, page_no - 1, side, scale=scale, reuse=reuse)
            if use_code_ocr:
                current_code_lines = code_lookup_for_lines(extract_code_items(doc, page_no - 1, side, scale=scale, reuse=reuse))
            else:
                current_code_lines = []
            if use_tail_ocr:
                current_tail_lines = tail_lookup_for_lines(extract_tail_items(doc, page_no - 1, side, scale=scale, reuse=reuse))
            else:
                current_tail_lines = []
            lines = cluster_lines(items)
            page_stat["sides"].append({"side": side, "items": len(items), "lines": len(lines)})
            for line in lines:
                state.category = update_category(line, state.category)
                if is_noise_line(line):
                    continue
                section = extract_section(line, state.category)
                if section:
                    flush_major(int(book_page), side)
                    if section != state.batch:
                        state.batch = section
                        state.subtitle = ""
                    add_marker("section", int(book_page), side)
                    continue
                subtitle = extract_subtitle(line)
                if subtitle:
                    flush_major(int(book_page), side)
                    state.subtitle = subtitle
                    add_marker("subtitle", int(book_page), side)
                    continue
                school_line = line
                school_virtual_code = ""
                if not is_school_start(school_line) and looks_like_school_summary_line(line):
                    candidate_code = code_for_y(current_code_lines, line.y)
                    if not candidate_code or not SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(candidate_code)):
                        candidate_code = known_school_code_for_summary_line(line)
                    if candidate_code and SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(candidate_code)):
                        school_virtual_code = normalize_school_code_token(candidate_code)
                        school_line = with_virtual_code(line, school_virtual_code)
                if is_school_start(school_line):
                    flush_major(int(book_page), side)
                    school = parse_school(school_line, state.batch, state.subtitle)
                    if school:
                        if is_orphan_edge_school_code(line, school):
                            continue
                        try:
                            secondary_count_payload = extract_school_count_from_crop(
                                doc,
                                page_no,
                                side,
                                line,
                                scale=scale,
                                reuse=reuse,
                            )
                            secondary_count = str(secondary_count_payload.get("value") or "")
                        except Exception as exc:
                            secondary_count = ""
                            secondary_count_payload = {"error": str(exc)}
                        current_count = str(school.get("计划数") or "")
                        allow_override = count_payload_is_clean(secondary_count_payload) and should_override_school_count(
                            current_count, secondary_count
                        )
                        if allow_override and not school_name_looks_valid(str(school.get("学校名") or "")):
                            allow_override = False
                        if allow_override and secondary_count_looks_like_fee_noise(secondary_count):
                            allow_override = False
                        if allow_override:
                            stats["school_count_overrides"].append(
                                {
                                    "pdf_page": page_no,
                                    "printed_page": int(book_page),
                                    "side": side,
                                    "school_code": school.get("学校代码"),
                                    "school_name": school.get("学校名"),
                                    "old": current_count,
                                    "new": secondary_count,
                                    "payload": secondary_count_payload,
                                }
                            )
                            school["计划数"] = secondary_count
                        rows.append(complete_row(school, int(book_page), side, next_idx(int(book_page), side)))
                        state.school_code = str(school["学校代码"])
                        state.school_name = str(school["学校名"])
                    continue
                virtual_code = ""
                if not is_major_start(line):
                    candidate_major_code = code_for_y(current_code_lines, line.y)
                    if candidate_major_code and not SCHOOL_CODE_RE.fullmatch(normalize_school_code_token(candidate_major_code)):
                        virtual_code = candidate_major_code
                major_line = with_virtual_code(line, virtual_code) if virtual_code and any("\u4e00" <= ch <= "\u9fff" for ch in line.text) else line
                if is_major_start(major_line):
                    flush_major(int(book_page), side)
                    state.pending_major = [major_line]
                    continue
                if state.pending_major:
                    # Continuation lines generally start in the name column; do
                    # not let page furniture or top headings leak into a row.
                    if line.x < 140 and line.y > 180:
                        state.pending_major.append(line)
            flush_major(int(book_page), side)
        stats["pages"].append(page_stat)
    return rows, stats


def copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst._style = copy(src._style)
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    dst.number_format = src.number_format


def display_path(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(ROOT.resolve()))
    except ValueError:
        return path.name


def write_workbook(rows: list[dict[str, Any]], output: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    style_ws = None
    if REF_PATH is not None and REF_PATH.exists():
        style_wb = load_workbook(REF_PATH)
        style_ws = style_wb[style_wb.sheetnames[0]]
        for col_letter, dim in style_ws.column_dimensions.items():
            ws.column_dimensions[col_letter].width = dim.width
        ws.freeze_panes = style_ws.freeze_panes
    else:
        widths = [14, 18, 12, 28, 10, 42, 16, 8, 10, 24, 12, 70, 18, 18, 18, 10, 10, 10, 10]
        for col_idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "A2"

    for col_idx, title in enumerate(COLS, start=1):
        cell = ws.cell(1, col_idx, title)
        if style_ws is not None:
            copy_cell_style(style_ws.cell(1, col_idx), cell)
        else:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    style_row = 2 if style_ws is not None and style_ws.max_row >= 2 else 1
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, title in enumerate(COLS, start=1):
            cell = ws.cell(row_idx, col_idx, row.get(title, ""))
            if style_ws is not None:
                copy_cell_style(style_ws.cell(style_row, col_idx), cell)
            else:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{ws.max_row}"
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def load_reference_checks() -> dict[str, Any]:
    if REF_PATH is None or not REF_PATH.exists():
        return {}
    wb = load_workbook(REF_PATH, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    page_counts: Counter[int] = Counter()
    for values in ws.iter_rows(min_row=2, values_only=True):
        try:
            page = int(values[17] or 0)
        except Exception:
            continue
        if 4 <= page <= 562:
            page_counts[page] += 1
    return {"reference_page_counts": dict(page_counts), "reference_total_rows": sum(page_counts.values())}


def validate_rows(rows: list[dict[str, Any]], page_map: dict[int, int | None], parse_stats: dict[str, Any], output: Path) -> dict[str, Any]:
    page_counts = Counter(int(r["页索引"]) for r in rows if str(r.get("页索引", "")).isdigit())
    issues: list[dict[str, Any]] = []
    for idx, row in enumerate(rows, start=2):
        school = str(row.get("学校代码") or "")
        major = str(row.get("代号") or "")
        if school and not SCHOOL_CODE_RE.fullmatch(school):
            issues.append({"row": idx, "type": "bad_school_code", "value": school})
        if major and not str(row.get("名称") or ""):
            issues.append({"row": idx, "type": "major_without_name", "school": school, "major": major})
        if major and not str(row.get("计划数") or ""):
            issues.append({"row": idx, "type": "major_without_count", "school": school, "major": major, "page": row.get("页索引")})
        if major and str(row.get("学制") or "") and not re.fullmatch(r"\d", str(row.get("学制"))):
            issues.append({"row": idx, "type": "bad_years", "value": row.get("学制")})
    payload: dict[str, Any] = {
        "output": display_path(output),
        "total_rows": len(rows),
        "page_count_min": min(page_counts) if page_counts else None,
        "page_count_max": max(page_counts) if page_counts else None,
        "parsed_page_counts": dict(page_counts),
        "page_map_missing": [p for p, printed in page_map.items() if printed is None],
        "issues_sample": issues[:300],
        "issues_count": len(issues),
        "parse_stats": parse_stats,
    }
    payload.update(load_reference_checks())
    if payload.get("reference_page_counts"):
        ref_counts = {int(k): v for k, v in payload["reference_page_counts"].items()}
        deltas = []
        for page in sorted(set(page_counts) | set(ref_counts)):
            if page_counts.get(page, 0) != ref_counts.get(page, 0):
                deltas.append({"page": page, "parsed": page_counts.get(page, 0), "reference": ref_counts.get(page, 0)})
        payload["reference_count_deltas_sample"] = deltas[:300]
        payload["reference_count_deltas_count"] = len(deltas)
    return payload


def main() -> int:
    ap = argparse.ArgumentParser(description="PDF-only OCR parser for Shandong gaokao admission-plan PDFs.")
    ap.add_argument("--pdf", type=Path, required=True, help="Input admission-plan PDF path.")
    ap.add_argument("--start-page", type=int, default=18)
    ap.add_argument("--end-page", type=int, default=608)
    ap.add_argument("--scale", type=float, default=3.0)
    ap.add_argument("--output-dir", type=Path, default=DEFAULT_OUT_DIR, help="Directory for OCR caches, row JSON, and validation JSON.")
    ap.add_argument("--reference", type=Path, default=None, help="Optional xlsx used only for style copying and aggregate checks.")
    ap.add_argument("--ocr-helper", type=Path, default=DEFAULT_OCR_HELPER, help="Swift Vision OCR helper path.")
    ap.add_argument("--reuse-ocr", action="store_true", help="Reuse existing PDF-only OCR cache.")
    ap.add_argument("--tail-ocr", action="store_true", help="Run extra OCR on right-side numeric columns for count/fee backfill.")
    ap.add_argument("--code-ocr", action="store_true", help="Run extra OCR on the code column to split rows when the main OCR misses a major code.")
    ap.add_argument("--precache-only", action="store_true", help="Only build column/code OCR cache for the requested page range.")
    ap.add_argument("--output", type=Path, default=DEFAULT_OUTPUT_XLSX, help="Output xlsx path.")
    args = ap.parse_args()

    configure_paths(args.output_dir, args.reference, args.output, args.ocr_helper)
    ensure_dirs()
    if not args.pdf.exists():
        raise FileNotFoundError(args.pdf)
    if not args.ocr_helper.exists():
        raise FileNotFoundError(f"missing OCR helper: {args.ocr_helper}")
    doc = fitz.open(str(args.pdf))
    if args.start_page < 1 or args.end_page > len(doc) or args.end_page < args.start_page:
        raise ValueError(f"invalid page range {args.start_page}-{args.end_page}; PDF has {len(doc)} pages")

    page_map = build_page_map(doc, args.start_page, args.end_page, scale=args.scale, reuse=args.reuse_ocr)
    if args.precache_only:
        cached = 0
        skipped = 0
        for page_no in range(args.start_page, args.end_page + 1):
            book_page = page_map.get(page_no)
            if book_page is None or not (4 <= int(book_page) <= 562):
                skipped += 1
                continue
            for side in (0, 1):
                extract_col(doc, page_no - 1, side, scale=args.scale, reuse=args.reuse_ocr)
                cached += 1
                if args.code_ocr:
                    extract_code_items(doc, page_no - 1, side, scale=args.scale, reuse=args.reuse_ocr)
                if args.tail_ocr:
                    extract_tail_items(doc, page_no - 1, side, scale=args.scale, reuse=args.reuse_ocr)
        print(json.dumps({"cached_columns": cached, "skipped_pages": skipped}, ensure_ascii=False))
        return 0
    rows, parse_stats = parse_pages(
        doc,
        page_map,
        args.start_page,
        args.end_page,
        scale=args.scale,
        reuse=args.reuse_ocr,
        use_tail_ocr=args.tail_ocr,
        use_code_ocr=args.code_ocr,
    )
    ROWS_JSON.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    validation = validate_rows(rows, page_map, parse_stats, args.output)
    VALIDATION_JSON.write_text(json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8")
    write_workbook(rows, args.output)
    print(json.dumps({"output": display_path(args.output), "rows": len(rows), "issues": validation["issues_count"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
