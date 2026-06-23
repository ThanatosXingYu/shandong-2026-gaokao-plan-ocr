#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, asdict
from pathlib import Path
from statistics import median
from typing import Any, Iterable

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "vendor"))

import fitz  # type: ignore
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DEFAULT_OCR_HELPER = ROOT / "scripts" / "vision_ocr_safe.swift"
DEFAULT_OUT_DIR = ROOT / "ocr_out"
OCR_SWIFT = DEFAULT_OCR_HELPER
OUT_DIR = DEFAULT_OUT_DIR
RAW_DIR = OUT_DIR / "raw"
IMG_DIR = OUT_DIR / "images"
PAGE_JSON_DIR = OUT_DIR / "pages_json"
PAGE_TSV_DIR = OUT_DIR / "pages_tsv"
COL_JSON_DIR = OUT_DIR / "cols_json"
COL_TSV_DIR = OUT_DIR / "cols_tsv"
COL_IMG_DIR = OUT_DIR / "cols_images"
DEFAULT_START_PAGE = 491
DEFAULT_END_PAGE = 608
BUSINESS_COLS = [
    "批次",
    "小标题",
    "学校代码",
    "学校名",
    "代号",
    "名称",
    "选考科目要求",
    "学制",
    "计划数",
    "学校备注",
    "年收费",
    "整行校准",
]
COLS = BUSINESS_COLS + [
    "行图片链接",
    "表图片链接",
    "页图片链接",
    "行索引",
    "表索引",
    "页索引",
    "书索引",
]

SUBJECT_RE = re.compile(
    r"(不限|物理(?:和化学|与化学|和生物)?|历史(?:和政治|和地理)?|思想政治(?:和历史)?|"
    r"物理\s*和\s*化学|物理\s*和\s*历史|物理\s*和\s*生物|历史\s*和\s*地理|物理|历史|生物|地理)"
)
SCHOOL_CODE_RE = re.compile(r"^[A-Z]\d{3}$")
SCHOOL_CODE_INLINE_RE = re.compile(r"\b([A-Z]\d{3})\s*(.+)")
CODE_RE = re.compile(r"^[A-Z0-9]{1,4}$")
NUM_RE = re.compile(r"^\d+$")
FEE_RE = re.compile(r"^(待定|免费|\d{4,7})$")
SECTION_HINT_RE = re.compile(r"(提前批|本科提前批|艺术类|普通类|高职类|一段|二段|三段|院校|专业|来源计划)")
PROVINCES_RE = re.compile(
    r"(北京|天津|河北|山西|内蒙古|辽宁|吉林|黑龙江|上海|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|广西|海南|重庆|四川|贵州|云南|西藏|陕西|甘肃|青海|宁夏|新疆|香港|澳门|台湾)"
)


def configure_paths(output_dir: Path, ocr_helper: Path) -> None:
    global OCR_SWIFT, OUT_DIR, RAW_DIR, IMG_DIR, PAGE_JSON_DIR, PAGE_TSV_DIR
    global COL_JSON_DIR, COL_TSV_DIR, COL_IMG_DIR

    OCR_SWIFT = ocr_helper
    OUT_DIR = output_dir
    RAW_DIR = OUT_DIR / "raw"
    IMG_DIR = OUT_DIR / "images"
    PAGE_JSON_DIR = OUT_DIR / "pages_json"
    PAGE_TSV_DIR = OUT_DIR / "pages_tsv"
    COL_JSON_DIR = OUT_DIR / "cols_json"
    COL_TSV_DIR = OUT_DIR / "cols_tsv"
    COL_IMG_DIR = OUT_DIR / "cols_images"


@dataclass
class OCRItem:
    x: float
    y: float
    w: float
    h: float
    text: str


@dataclass
class LineGroup:
    y: float
    x: float
    text: str
    items: list[OCRItem]
    bbox: tuple[float, float, float, float]


def ensure_dirs() -> None:
    for d in (OUT_DIR, RAW_DIR, IMG_DIR, PAGE_JSON_DIR, PAGE_TSV_DIR, COL_JSON_DIR, COL_TSV_DIR, COL_IMG_DIR):
        d.mkdir(parents=True, exist_ok=True)


def parse_ocr_output(raw: str) -> list[OCRItem]:
    items: list[OCRItem] = []
    for line in raw.splitlines():
        parts = line.split("\t", 4)
        if len(parts) != 5:
            continue
        try:
            x, y, w, h = map(float, parts[:4])
        except ValueError:
            continue
        text = parts[4].strip()
        if not text:
            continue
        items.append(OCRItem(x=x, y=y, w=w, h=h, text=text))
    return items


def save_tsv(items: Iterable[OCRItem], path: Path) -> None:
    with path.open("w", encoding="utf-8") as f:
        for item in items:
            f.write(f"{item.x:.1f}\t{item.y:.1f}\t{item.w:.1f}\t{item.h:.1f}\t{item.text}\n")


def save_json(items: Iterable[OCRItem], path: Path) -> None:
    with path.open("w", encoding="utf-8") as f:
        json.dump([asdict(item) for item in items], f, ensure_ascii=False, indent=2)


def cluster_lines(items: list[OCRItem]) -> list[LineGroup]:
    if not items:
        return []
    heights = [i.h for i in items if i.h > 0]
    tol = max(4.0, (median(heights) if heights else 12.0) * 0.6)
    lines: list[list[OCRItem]] = []
    for item in sorted(items, key=lambda i: (i.y, i.x)):
        if not lines:
            lines.append([item])
            continue
        last = lines[-1]
        last_y = median([i.y for i in last])
        if abs(item.y - last_y) <= tol:
            last.append(item)
        else:
            lines.append([item])

    groups: list[LineGroup] = []
    for cluster in lines:
        cluster.sort(key=lambda i: i.x)
        xs = [i.x for i in cluster]
        ys = [i.y for i in cluster]
        ws = [i.x + i.w for i in cluster]
        hs = [i.y + i.h for i in cluster]
        text = " ".join(i.text for i in cluster).strip()
        groups.append(
            LineGroup(
                y=median(ys),
                x=min(xs),
                text=text,
                items=cluster,
                bbox=(min(xs), min(ys), max(ws) - min(xs), max(hs) - min(ys)),
            )
        )
    return groups


def is_school_header_line(line: LineGroup) -> bool:
    if not line.items:
        return False
    first = line.items[0].text.strip()
    if SCHOOL_CODE_RE.match(first):
        return True
    return False


def is_section_title(line: LineGroup) -> bool:
    txt = line.text.replace(" ", "")
    return bool(SECTION_HINT_RE.search(txt)) and line.y < 250


def is_major_start(line: LineGroup) -> bool:
    if not line.items:
        return False
    first = line.items[0].text.strip()
    if SCHOOL_CODE_RE.match(first):
        return False
    if not CODE_RE.match(first):
        return False
    # We only treat a line as a major row start if it has some content after the code.
    return len(line.items) >= 2 or any(ch > "\u4e00" for ch in first)


def token_text(item: OCRItem) -> str:
    return clean_ocr_text(item.text.strip())


def has_chinese(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def is_header_or_noise(line: LineGroup) -> bool:
    txt = clean_ocr_text(line.text).replace(" ", "")
    if not txt:
        return True
    noise = (
        "山东省普通高校招生",
        "山东省2026年普通高等学校分专业招生来源计划",
        "填报志愿指南",
        "代号院校",
        "院校、专业",
        "选考科目要求",
        "年收费",
        "2026年",
    )
    if any(x in txt for x in noise):
        return True
    if txt.isdigit() and line.y > 1200:
        return True
    return False


def extract_section(line: LineGroup, current_batch: str, current_subtitle: str) -> tuple[str, str] | None:
    txt = clean_ocr_text(line.text).replace(" ", "")
    if "艺术类" in txt and len(txt) <= 20:
        return None
    if "体育类" in txt and len(txt) <= 20:
        return None
    if "本科提前批A类" in txt or "本科提前批A" in txt:
        return "1.本科提前批A类", current_subtitle
    if "本科提前批B类" in txt or "本科提前批B" in txt:
        return "2.本科提前批B类", ""
    if "本科批" in txt and len(txt) <= 12:
        return "3.本科批", ""
    if "提前批A类" in txt:
        return "1.提前批A类", current_subtitle
    if "提前批B类" in txt:
        return "2.提前批B类", current_subtitle
    if "飞行技术" in txt and "军队" in txt:
        return "3.提前批—飞行技术(军队)", current_subtitle
    if "提前批" in txt and len(txt) <= 12:
        return "1.提前批", current_subtitle
    if "常规批" in txt and len(txt) <= 12:
        return "2.常规批", current_subtitle
    if "专科批" in txt and len(txt) <= 12:
        return "4.专科批", ""
    return None


def extract_subtitle(line: LineGroup) -> str | None:
    if line.y > 360 or line.x < 80:
        return None
    txt = clean_ocr_text(line.text).strip()
    compact_txt = txt.replace(" ", "")
    if not txt or len(compact_txt) > 24:
        return None
    if compact_txt in {"校考、戏曲类联考", "校考、双曲类联考", "校考、戏曲类联号"}:
        return "校考、戏曲类联考"
    subtitle_map = {
        "省属公费师范生": "省属公费师范生",
        "普通计划": "普通计划",
    }
    for key, value in subtitle_map.items():
        if key in compact_txt:
            return value
    return None


def split_inline_school(text: str) -> tuple[str, str] | None:
    txt = clean_ocr_text(text)
    m = SCHOOL_CODE_INLINE_RE.search(txt)
    if not m:
        return None
    code = m.group(1)
    rest = m.group(2).strip()
    # Stop the school name before province/ownership fragments if OCR merged them.
    pm = PROVINCES_RE.search(rest)
    if pm and pm.start() > 1:
        name = rest[: pm.start()].strip()
    else:
        name = rest
    name = re.sub(r"(北京|天津|河北|山西|内蒙古|辽宁|吉林|黑龙江|上海|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|广西|海南|重庆|四川|贵州|云南|西藏|陕西|甘肃|青海|宁夏|新疆|香港|澳门|台湾)?\s*(公办|民办|独立学院|中外合作办学).*$", "", name)
    name = re.sub(r"\s+", "", name)
    if not name:
        return None
    return code, name


def is_school_line(line: LineGroup) -> bool:
    return split_inline_school(line.text) is not None


def parse_numeric_tail(items: list[OCRItem]) -> tuple[str, str, str, str]:
    subject = ""
    years = ""
    count = ""
    fee = ""
    right_items = sorted(items, key=lambda i: i.x)
    for item in right_items:
        t = token_text(item).replace(" ", "").replace("|", "")
        subj = normal_subject(t)
        if subj and not subject:
            subject = subj
            continue
        if not t:
            continue
        if t.endswith("."):
            t = t[:-1]
        if FEE_RE.fullmatch(t):
            # In art/PE rows fees are usually the last long number; avoid treating
            # one-digit year/count tokens as fees.
            fee = t
            continue
        nums = re.findall(r"\d+", t)
        for n in nums:
            if not years and len(n) == 1:
                years = n
            elif years and not count and len(n) <= 3:
                count = n
            elif len(n) >= 4:
                fee = n
    return subject, years, count, fee


def parse_school_line(
    line: LineGroup,
    batch: str,
    subtitle: str,
    page_no: int,
    table_idx: int,
    row_idx: int,
) -> dict[str, Any] | None:
    split = split_inline_school(line.text)
    if not split:
        return None
    code, name = split
    remark_parts: list[str] = []
    count = ""
    for item in line.items:
        t = token_text(item)
        if PROVINCES_RE.search(t) or "公办" in t or "民办" in t or "独立学院" in t or "中外合作办学" in t:
            if code not in t:
                remark_parts.append(t)
        cleaned = t.replace(" ", "").replace("|", "")
        if NUM_RE.fullmatch(cleaned) and item.x > 320:
            count = cleaned
    remark = clean_ocr_text(" ".join(remark_parts))
    row = {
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
    set_calibration(row)
    book_page = pdf_page_to_book_page(page_no)
    row_link, table_link, page_link = make_links(book_page, table_idx, row_idx)
    row.update({"行图片链接": row_link, "表图片链接": table_link, "页图片链接": page_link, "行索引": row_idx, "表索引": table_idx, "页索引": book_page, "书索引": 0})
    return row


def major_start_code(line: LineGroup) -> str | None:
    if not line.items:
        return None
    items = sorted(line.items, key=lambda i: i.x)
    for item in items:
        if item.x > 130:
            continue
        raw = token_text(item).replace(".", "").strip()
        t = raw.replace(" ", "")
        if "%" in t or "％" in t:
            continue
        if item.w < 18 and t.isdigit():
            continue
        if SCHOOL_CODE_INLINE_RE.search(raw):
            continue
        if re.match(r"^\d{4,}", t):
            continue
        # OCR often reads I/1/l similarly; keep original code as seen.
        remainder = re.sub(r"^([A-Z][A-Z0-9]{0,2}|\d{1,2})\s*", "", raw)
        has_name_after = has_chinese(remainder) or any(i.x > item.x + max(item.w, 10) and i.x < 280 and has_chinese(token_text(i)) for i in items)
        if not has_name_after:
            continue
        if re.fullmatch(r"\d{1,2}", t):
            return t
        if re.fullmatch(r"[A-Z][A-Z0-9]{0,2}", t) and not SCHOOL_CODE_RE.fullmatch(t):
            return t
        m = re.match(r"^([A-Z][A-Z0-9]{0,2}|\d{1,2})\s*(.+)", raw)
        if m and not SCHOOL_CODE_RE.fullmatch(m.group(1)):
            return m.group(1)
    return None


def parse_major_lines(
    major_lines: list[LineGroup],
    batch: str,
    subtitle: str,
    school_code: str,
    school_name: str,
    page_no: int,
    table_idx: int,
    row_idx: int,
) -> dict[str, Any] | None:
    if not major_lines:
        return None
    first = major_lines[0]
    code = major_start_code(first)
    if not code:
        return None
    name_parts: list[str] = []
    all_items: list[OCRItem] = []
    for line in major_lines:
        all_items.extend(line.items)
        for item in sorted(line.items, key=lambda i: i.x):
            if item.x >= 280:
                continue
            t = token_text(item)
            if not t:
                continue
            stripped = t.replace(" ", "").replace("|", "").replace(".", "")
            if re.fullmatch(r"\d{4,6}", stripped):
                continue
            if re.fullmatch(r"\d{1,3}%?.*", stripped) and item.x < 70 and line is not first:
                continue
            if item is sorted(first.items, key=lambda i: i.x)[0] and t.replace(" ", "").startswith(code):
                t = t.replace(code, "", 1).strip()
            elif line is first and item.x < 95 and code in t:
                t = re.sub(r"^\s*" + re.escape(code) + r"\s*", "", t)
            if t:
                name_parts.append(t)
    right_items = [i for i in all_items if i.x >= 260]
    subject, years, count, fee = parse_numeric_tail(right_items)
    name = clean_ocr_text("".join(name_parts))
    # If OCR merged code and name into one token, restore the name remainder.
    if not name:
        text = clean_ocr_text(first.text)
        m = re.match(r"^\s*" + re.escape(code) + r"\s*(.+)", text)
        if m:
            name = m.group(1)
    row = {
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
    set_calibration(row)
    book_page = pdf_page_to_book_page(page_no)
    row_link, table_link, page_link = make_links(book_page, table_idx, row_idx)
    row.update({"行图片链接": row_link, "表图片链接": table_link, "页图片链接": page_link, "行索引": row_idx, "表索引": table_idx, "页索引": book_page, "书索引": 0})
    return row


def looks_like_subject(token: str) -> bool:
    return bool(SUBJECT_RE.fullmatch(token.strip())) or any(
        kw in token for kw in ("不限", "物理", "历史", "化学")
    )


def normalize_text(text: str) -> str:
    text = (
        text.replace("丨", "|")
        .replace("／", "/")
        .replace("，", ",")
        .replace("（ ", "（")
        .replace(" ）", "）")
    )
    text = re.sub(r"\s+", " ", text).strip()
    return text


def clean_ocr_text(text: str) -> str:
    text = normalize_text(text)
    text = text.replace("成缆", "成绩").replace("成續", "成绩").replace("成续", "成绩")
    text = text.replace("色育", "色盲").replace("师花", "师范")
    text = text.replace("不效", "不限")
    text = text.replace("统号", "统考")
    return text


def normal_subject(text: str) -> str:
    t = clean_ocr_text(text).replace(" ", "").replace("|", "").replace("。", "")
    t = t.replace("物理和化学：", "物理和化学").replace("物理与化学", "物理和化学")
    if "不限" in t:
        return "不限"
    if "物理" in t and "化学" in t:
        return "物理和化学"
    if "历史" in t:
        return "历史"
    if "物理" in t:
        return "物理"
    return ""


def compact(values: Iterable[Any]) -> str:
    return "".join(str(v) for v in values if v not in (None, ""))


def get_field(row: dict[str, Any], name: str) -> str:
    value = row.get(name)
    return "" if value is None else str(value)


def set_calibration(row: dict[str, Any]) -> None:
    row["整行校准"] = compact(row.get(c, "") for c in BUSINESS_COLS if c != "整行校准")


def make_links(page_no: int, table_idx: int, row_idx: int) -> tuple[str, str, str]:
    src = f"00_{page_no:04d}"
    table = f"{src}_{table_idx:02d}"
    row = f"{table}_{row_idx:03d}"
    base = "http://192.168.0.189:8888/show/00Img/school_plan/2026/shandong"
    return f"{base}/row?index={row}", f"{base}/table?index={table}", f"{base}/src?index={src}"


def pdf_page_to_book_page(page_no: int) -> int:
    # Summer gaokao plan pages begin at PDF page 18, printed/book page 4.
    # The same offset holds through the art/PE section: PDF 491 -> book 477
    # is the physical printed number, but the legacy school-plan link index used
    # by the reference data keeps PDF 491 -> 445. Keep this function for the
    # OCR addendum range where the link index is expected by existing data.
    return page_no - 46


def parse_school_row(line: LineGroup, batch: str, subtitle: str) -> dict[str, Any]:
    items = line.items
    code = ""
    name = ""
    remark = ""
    count = ""

    if items and SCHOOL_CODE_RE.match(items[0].text.strip()):
        code = items[0].text.strip()
        remainder = items[1:]
        numeric = [i for i in remainder if NUM_RE.fullmatch(i.text.strip())]
        if numeric:
            count = numeric[-1].text.strip()
        name_candidates = [i for i in remainder if i.x < 320 and not NUM_RE.fullmatch(i.text.strip())]
        if name_candidates:
            name = "".join(i.text.strip() for i in name_candidates).strip()
        remark_items = [i for i in remainder if 300 <= i.x < 500 and not NUM_RE.fullmatch(i.text.strip())]
        if remark_items:
            remark = " ".join(i.text.strip() for i in remark_items).strip()
        # Fallbacks from OCR text layout
        if not name and remainder:
            name = remainder[0].text.strip()
    else:
        txt = line.text
        m = re.search(r"(A\d{3})\s*(.+)", txt)
        if m:
            code = m.group(1)
            name = m.group(2)

    row = {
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
    row["整行校准"] = "".join(str(row[c]) for c in COLS if c != "整行校准" and row.get(c))
    return row


def parse_major_row(text: str, items: list[OCRItem], batch: str, subtitle: str, school_code: str, school_name: str) -> dict[str, Any]:
    txt = normalize_text(text)
    code = ""
    name = ""
    subject = ""
    years = ""
    count = ""
    fee = ""

    if items and CODE_RE.match(items[0].text.strip()) and not SCHOOL_CODE_RE.match(items[0].text.strip()):
        code = items[0].text.strip()
        body_items = items[1:]
    else:
        m = re.match(r"^([A-Z0-9]{1,4})\s*(.+)$", txt)
        if m and not SCHOOL_CODE_RE.match(m.group(1)):
            code = m.group(1)
            txt = m.group(2)
        body_items = items

    # Use x positions to split the main columns when possible.
    if body_items:
        left = [i for i in body_items if i.x < 330]
        right = [i for i in body_items if i.x >= 330]
        # Major name/remarks text comes first.
        if left:
            name = "".join(i.text.strip() for i in left if not looks_like_subject(i.text.strip()) and not NUM_RE.fullmatch(i.text.strip()))
        else:
            name = txt
        if right:
            # Find subject-like token and numerical tail.
            for i in right:
                t = i.text.strip().replace(" ", "")
                if not subject and looks_like_subject(t):
                    subject = t.replace("：", "")
                    continue
                if subject and not years and NUM_RE.fullmatch(t):
                    years = t
                    continue
                if subject and years and not count and NUM_RE.fullmatch(t):
                    count = t
                    continue
                if NUM_RE.fullmatch(t) or t == "待定":
                    fee = t
        if not subject:
            for i in right:
                t = i.text.strip()
                if looks_like_subject(t):
                    subject = t.replace("：", "")
                    break

    # Fallback to string parsing.
    if not name:
        name = txt
        if code and name.startswith(code):
            name = name[len(code):].strip()

    # Strip trailing column-like parts from the name.
    tail = " ".join(x for x in [subject, years, count, fee] if x)
    if tail and tail in name:
        name = name.split(tail, 1)[0].strip()

    row = {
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
    row["整行校准"] = "".join(str(row[c]) for c in COLS if c != "整行校准" and row.get(c))
    return row


def align_with_reference(rows: list[dict[str, Any]], ref_path: Path) -> tuple[list[dict[str, Any]], dict[str, int]]:
    if not ref_path.exists():
        return rows, {"matched": 0, "unmatched": len(rows)}
    wb = load_workbook(ref_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    ref_by_key: dict[tuple[str, str], dict[str, Any]] = {}
    ref_by_school: dict[str, dict[str, Any]] = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        row = {COLS[i]: (r[i] if i < len(r) else "") for i in range(len(COLS))}
        school_code = str(row.get("学校代码") or "").strip()
        major_code = str(row.get("代号") or "").strip()
        if school_code and not major_code:
            ref_by_school[school_code] = row
        if school_code and major_code:
            ref_by_key[(school_code, major_code)] = row

    matched = 0
    out: list[dict[str, Any]] = []
    current_school = ""
    for row in rows:
        school_code = str(row.get("学校代码") or "").strip()
        major_code = str(row.get("代号") or "").strip()
        if school_code:
            current_school = school_code
        key = (school_code or current_school, major_code)
        ref = ref_by_key.get(key)
        if not ref and school_code and not major_code:
            ref = ref_by_school.get(school_code)
        if ref:
            matched += 1
            merged = dict(row)
            for c in ("批次", "小标题", "学校备注"):
                if not merged.get(c) and ref.get(c):
                    merged[c] = ref[c]
            # Keep OCR-extracted fields first, then fill blanks from reference.
            for c in ("学校代码", "学校名", "代号", "名称", "选考科目要求", "学制", "计划数", "年收费", "整行校准"):
                if not merged.get(c) and ref.get(c):
                    merged[c] = ref[c]
            out.append(merged)
        else:
            out.append(row)
    return out, {"matched": matched, "unmatched": len(rows) - matched}


def copy_reference_style(src_path: Path | None, dst_path: Path, rows: list[dict[str, Any]]) -> None:
    if src_path is None or not src_path.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        widths = [14, 18, 12, 28, 10, 42, 16, 8, 10, 24, 12, 70, 18, 18, 18, 10, 10, 10, 10]
        for col_idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "A2"
        for col_idx, title in enumerate(COLS, start=1):
            cell = ws.cell(1, col_idx, title)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row_idx, row in enumerate(rows, start=2):
            for col_idx, title in enumerate(COLS, start=1):
                ws.cell(row_idx, col_idx, row.get(title, "")).alignment = Alignment(vertical="top", wrap_text=True)
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{ws.max_row}"
        dst_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(dst_path)
        return

    ref_wb = load_workbook(src_path)
    ref_ws = ref_wb[ref_wb.sheetnames[0]]

    wb = Workbook()
    ws = wb.active
    ws.title = ref_ws.title

    # Copy column widths from reference.
    for col_letter, dim in ref_ws.column_dimensions.items():
        ws.column_dimensions[col_letter].width = dim.width

    # Header row.
    for col_idx, title in enumerate(COLS, start=1):
        cell = ws.cell(1, col_idx, title)
        ref_cell = ref_ws.cell(1, col_idx)
        cell.font = Font(name=ref_cell.font.name, size=ref_cell.font.size, bold=ref_cell.font.bold, italic=ref_cell.font.italic, color=ref_cell.font.color.rgb if ref_cell.font.color and ref_cell.font.color.type == "rgb" else None)
        cell.fill = PatternFill(fill_type=ref_cell.fill.fill_type, fgColor=ref_cell.fill.fgColor.rgb if ref_cell.fill.fgColor and ref_cell.fill.fgColor.type == "rgb" else "FFFFFF")
        cell.alignment = Alignment(horizontal=ref_cell.alignment.horizontal, vertical=ref_cell.alignment.vertical, wrap_text=ref_cell.alignment.wrap_text)

    # Freeze/panes if present in reference.
    ws.freeze_panes = ref_ws.freeze_panes

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, title in enumerate(COLS, start=1):
            ws.cell(row_idx, col_idx, row.get(title, ""))

    # Basic formatting for readability.
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{ws.max_row}"
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst_path)


def copy_cell_style(src, dst) -> None:
    from copy import copy

    if src.has_style:
        dst._style = copy(src._style)
    if src.number_format:
        dst.number_format = src.number_format
    if src.alignment:
        dst.alignment = copy(src.alignment)


def append_to_reference(src_path: Path, dst_path: Path, rows: list[dict[str, Any]]) -> None:
    wb = load_workbook(src_path)
    ws = wb[wb.sheetnames[0]]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    if headers[: len(COLS)] != COLS:
        # Reference has the authoritative 19-column shape; keep its exact headers.
        headers = headers[: ws.max_column]

    style_row = ws.max_row
    start = ws.max_row + 1
    for offset, row in enumerate(rows):
        target_row = start + offset
        for col_idx, title in enumerate(headers, start=1):
            cell = ws.cell(target_row, col_idx, row.get(title, ""))
            copy_cell_style(ws.cell(style_row, col_idx), cell)
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    wb.save(dst_path)


def extract_page(doc: fitz.Document, pno: int, scale: float, reuse: bool = True) -> dict[str, Any]:
    page_no = pno + 1
    img_path = IMG_DIR / f"page_{page_no}.png"
    json_path = PAGE_JSON_DIR / f"page_{page_no}.json"
    tsv_path = PAGE_TSV_DIR / f"page_{page_no}.tsv"
    raw_path = RAW_DIR / f"page_{page_no}.txt"

    if reuse and json_path.exists() and tsv_path.exists():
        with json_path.open("r", encoding="utf-8") as f:
            items = [OCRItem(**obj) for obj in json.load(f)]
        return {"page": page_no, "items": items}

    page = doc[pno]
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    pix.save(str(img_path))
    if not OCR_SWIFT.exists():
        raise FileNotFoundError(f"missing OCR helper: {OCR_SWIFT}")
    cmd = ["swift", str(OCR_SWIFT), str(img_path)]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(
            f"OCR failed on page {page_no}: {proc.returncode}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    raw_path.write_text(proc.stdout, encoding="utf-8")
    items = parse_ocr_output(proc.stdout)
    save_json(items, json_path)
    save_tsv(items, tsv_path)
    return {"page": page_no, "items": items}


def render_page_image(doc: fitz.Document, pno: int, scale: float) -> Path:
    page_no = pno + 1
    img_path = IMG_DIR / f"page_{page_no}.png"
    if img_path.exists():
        try:
            from PIL import Image  # type: ignore

            with Image.open(img_path) as im:
                expected = (round(doc[pno].rect.width * scale), round(doc[pno].rect.height * scale))
                if im.size == expected:
                    return img_path
        except Exception:
            pass
    page = doc[pno]
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    pix.save(str(img_path))
    return img_path


def crop_box_for_side(side: int, scale: float) -> tuple[int, int, int, int]:
    # Coordinates are for 2x A4-ish renders (1224x1584). The crop removes
    # page furniture and prevents Vision from merging left/right table rows.
    factor = scale / 2.0
    if side == 0:
        # Keep the plan count / fee columns. Earlier narrow crops stopped near
        # x=545 and dropped the rightmost numeric columns on many pages.
        base = (65, 80, 615, 1385)
    else:
        base = (610, 80, 1135, 1385)
    return tuple(round(v * factor) for v in base)


def extract_col(doc: fitz.Document, pno: int, side: int, scale: float, reuse: bool = True) -> dict[str, Any]:
    page_no = pno + 1
    side_name = "L" if side == 0 else "R"
    json_path = COL_JSON_DIR / f"page_{page_no}_{side_name}.json"
    tsv_path = COL_TSV_DIR / f"page_{page_no}_{side_name}.tsv"
    img_path = COL_IMG_DIR / f"page_{page_no}_{side_name}.png"

    if reuse and json_path.exists() and tsv_path.exists():
        with json_path.open("r", encoding="utf-8") as f:
            items = [OCRItem(**obj) for obj in json.load(f)]
        return {"page": page_no, "side": side, "items": items}

    from PIL import Image  # type: ignore

    page_img = render_page_image(doc, pno, scale)
    with Image.open(page_img) as im:
        box = crop_box_for_side(side, scale)
        im.crop(box).save(img_path)

    if not OCR_SWIFT.exists():
        raise FileNotFoundError(f"missing OCR helper: {OCR_SWIFT}")
    proc = subprocess.run(["swift", str(OCR_SWIFT), str(img_path)], capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(
            f"OCR failed on page {page_no} side {side_name}: {proc.returncode}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    items = parse_ocr_output(proc.stdout)
    save_json(items, json_path)
    save_tsv(items, tsv_path)
    return {"page": page_no, "side": side, "items": items}


def build_rows_from_pages(doc: fitz.Document, start_page: int, end_page: int, scale: float, reuse_ocr: bool) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    rows: list[dict[str, Any]] = []
    page_summaries: list[dict[str, Any]] = []
    batch = ""
    subtitle = ""
    current_school_code = ""
    current_school_name = ""
    pending_major: list[LineGroup] = []
    row_indices: dict[tuple[int, int], int] = {}

    def next_row_index(page_no: int, side: int) -> int:
        key = (page_no, side)
        row_indices[key] = row_indices.get(key, 0) + 1
        return row_indices[key]

    def flush_major(page_no: int, side: int) -> None:
        nonlocal pending_major
        if not pending_major:
            return
        if current_school_code and current_school_name:
            idx = next_row_index(page_no, side)
            row = parse_major_lines(
                pending_major,
                batch=batch,
                subtitle=subtitle,
                school_code=current_school_code,
                school_name=current_school_name,
                page_no=page_no,
                table_idx=side,
                row_idx=idx,
            )
            if row:
                rows.append(row)
        pending_major = []

    for pno in range(start_page - 1, end_page):
        page_no = pno + 1
        page_summary = {"page": page_no, "cols": []}
        for side in (0, 1):
            data = extract_col(doc, pno, side, scale=scale, reuse=reuse_ocr)
            items: list[OCRItem] = data["items"]
            lines = cluster_lines(items)
            page_summary["cols"].append(
                {
                    "side": side,
                    "items": len(items),
                    "lines": len(lines),
                    "school_headers": sum(1 for l in lines if is_school_line(l)),
                    "major_starts": sum(1 for l in lines if major_start_code(l)),
                }
            )
            for line in lines:
                if is_header_or_noise(line):
                    continue
                section = extract_section(line, batch, subtitle)
                if section:
                    flush_major(page_no, side)
                    new_batch, new_subtitle = section
                    batch = new_batch
                    subtitle = new_subtitle
                    continue
                new_subtitle = extract_subtitle(line)
                if new_subtitle:
                    flush_major(page_no, side)
                    subtitle = new_subtitle
                    continue
                if is_school_line(line):
                    flush_major(page_no, side)
                    idx = next_row_index(page_no, side)
                    school_row = parse_school_line(line, batch, subtitle, page_no, side, idx)
                    if school_row:
                        rows.append(school_row)
                        current_school_code = get_field(school_row, "学校代码")
                        current_school_name = get_field(school_row, "学校名")
                    continue
                if major_start_code(line):
                    flush_major(page_no, side)
                    pending_major = [line]
                    continue
                if pending_major:
                    pending_major.append(line)
        page_summaries.append(page_summary)
    flush_major(end_page, 1)
    return rows, page_summaries


def write_validation(path: Path, page_summaries: list[dict[str, Any]], row_stats: dict[str, int]) -> None:
    payload = {
        "pages": page_summaries,
        "rows": row_stats,
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def split_embedded_major_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    pattern = re.compile(r"(?<!\d)([A-Z]?[0-9]{2}|[A-Z][A-Z0-9])([\u4e00-\u9fff][^0-9A-Z]*)")
    for row in rows:
        name = get_field(row, "名称")
        code = get_field(row, "代号")
        matches = list(pattern.finditer(name))
        # Split only obvious embedded following majors. Avoid splitting descriptive
        # numbers such as 90%, 85分, 4+0, or prices.
        valid = [
            m
            for m in matches
            if m.start() > 8
            and not name[max(0, m.start() - 3) : m.start()].endswith(("第", "不低于", "低于"))
            and not re.match(r"^\d{2}(分|%|％)", name[m.start() :])
        ]
        if not code or not valid:
            if re.fullmatch(r"\d", code or "") and re.match(r"^[A-Z]\s+", name):
                row = dict(row)
                row["代号"] = code + name[0]
                row["名称"] = name[2:].strip()
                set_calibration(row)
            out.append(row)
            continue
        first = dict(row)
        first["名称"] = name[: valid[0].start()].strip()
        set_calibration(first)
        out.append(first)
        for idx, m in enumerate(valid):
            start = m.start()
            end = valid[idx + 1].start() if idx + 1 < len(valid) else len(name)
            new = dict(row)
            new["代号"] = m.group(1)
            new["名称"] = name[m.end(1) : end].strip()
            set_calibration(new)
            out.append(new)
    # Re-number row indices and links within each page/table after splitting.
    counters: dict[tuple[int, int], int] = {}
    for row in out:
        page = int(row.get("页索引") or 0)
        side = int(row.get("表索引") or 0)
        if not page:
            continue
        key = (page, side)
        counters[key] = counters.get(key, 0) + 1
        idx = counters[key]
        row["行索引"] = idx
        row["行图片链接"], row["表图片链接"], row["页图片链接"] = make_links(page, side, idx)
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="Render PDF pages, OCR them, and write a new xlsx.")
    ap.add_argument("--pdf", type=Path, required=True, help="Input admission-plan PDF path.")
    ap.add_argument("--reference", type=Path, default=None, help="Optional xlsx used only for style copying and reference alignment.")
    ap.add_argument("--start-page", type=int, default=DEFAULT_START_PAGE)
    ap.add_argument("--end-page", type=int, default=DEFAULT_END_PAGE)
    ap.add_argument("--scale", type=float, default=1.75)
    ap.add_argument("--output-dir", type=Path, default=DEFAULT_OUT_DIR, help="Directory for OCR caches, row JSON, and validation JSON.")
    ap.add_argument("--ocr-helper", type=Path, default=DEFAULT_OCR_HELPER, help="Swift Vision OCR helper path.")
    ap.add_argument("--no-reference-align", action="store_true", help="Skip reference-based field alignment.")
    ap.add_argument("--reocr", action="store_true", help="Ignore cached OCR artifacts.")
    ap.add_argument("--append-reference", action="store_true", help="Append parsed rows to the reference workbook instead of creating an OCR-only workbook.")
    ap.add_argument("--output", type=Path, default=DEFAULT_OUT_DIR / "ocr_result.xlsx")
    args = ap.parse_args()

    configure_paths(args.output_dir, args.ocr_helper)
    ensure_dirs()
    if not args.pdf.exists():
        raise FileNotFoundError(args.pdf)
    if not args.ocr_helper.exists():
        raise FileNotFoundError(f"missing OCR helper: {args.ocr_helper}")
    doc = fitz.open(str(args.pdf))
    if args.start_page < 1 or args.end_page < args.start_page or args.end_page > len(doc):
        raise ValueError(f"invalid page range: {args.start_page}-{args.end_page} for {len(doc)} pages")

    rows, page_summaries = build_rows_from_pages(doc, args.start_page, args.end_page, args.scale, reuse_ocr=not args.reocr)
    rows = split_embedded_major_rows(rows)
    row_stats = {"parsed_rows": len(rows)}

    if not args.no_reference_align and args.reference is not None:
        rows, align_stats = align_with_reference(rows, args.reference)
        row_stats.update(align_stats)
    else:
        row_stats.update({"matched": 0, "unmatched": len(rows)})

    out_path = args.output
    if args.append_reference:
        if args.reference is None:
            raise ValueError("--append-reference requires --reference")
        append_to_reference(args.reference, out_path, rows)
    else:
        copy_reference_style(args.reference, out_path, rows)
    write_validation(OUT_DIR / "validation.json", page_summaries, row_stats)

    # Also keep combined TSV/JSON for sampling.
    combined_tsv = OUT_DIR / "rows.tsv"
    combined_json = OUT_DIR / "rows.json"
    with combined_tsv.open("w", encoding="utf-8") as f:
        f.write("\t".join(COLS) + "\n")
        for row in rows:
            f.write("\t".join(str(row.get(c, "")) for c in COLS) + "\n")
    combined_json.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "output": str(out_path),
        "rows": len(rows),
        "pages": f"{args.start_page}-{args.end_page}",
        "validation": row_stats,
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
