#!/usr/bin/env python3
"""Extract an Excel workbook's structure contract (v2).

Output contains no cell values: header text, column types, date formats, numeric
ranges (rounded), shape hints, read recipe, row counts. Designed for agents that
must write correct code without seeing the data.

Usage:
    python3 extract_schema.py <file> [sheet] [header_row]
        [--sample-rows N] [--max-bytes N] [--max-sheets N]

Exit codes: 0 success, 2 structured error (JSON on stdout).
"""

from __future__ import annotations

import hashlib
import json
import numbers
import re
import sys
import datetime as dt
from itertools import chain
from pathlib import Path

CONTRACT_VERSION = 2
DEFAULT_SAMPLE_ROWS = 500
DEFAULT_MAX_BYTES = 512 * 1024 * 1024
DEFAULT_MAX_SHEETS = 50
HEADER_SCAN_ROWS = 10

ENGINES = {
    ".xlsx": "openpyxl",
    ".xlsm": "openpyxl",
    ".xltx": "openpyxl",
    ".xltm": "openpyxl",
    ".xls": "xlrd",
}

HEADER_WORDS = {
    "姓名", "名称", "编号", "日期", "时间", "部门", "岗位", "类型", "地址",
    "电话", "手机", "身份证", "性别", "民族", "学历", "职称", "合同", "状态",
    "备注", "序号", "年龄", "工资", "编码", "分类", "来源", "关系", "单位",
    "院校", "专业", "学位", "银行卡", "籍贯", "户口", "居住", "政治面貌",
    "入职", "离职", "转正", "签订", "参加工作时间", "加入公司", "是否",
    "原", "现", "变化", "费用", "类别", "项目",
    # English header terms (substring match; keep them long enough to avoid
    # matching ordinary data values such as "id" or "no").
    "name", "date", "time", "type", "status", "amount", "price", "total",
    "category", "email", "phone", "mobile", "address", "department", "position",
    "salary", "gender", "age", "length", "width", "height", "weight",
    "count", "number", "remark", "note", "code", "group", "class", "label",
}

SEMANTIC_RULES = (
    (("手机", "电话", "联系方式", "mobile", "phone"), "phone"),
    (("身份证", "证件号", "id_card"), "id"),
    (("邮箱", "邮件", "email"), "email"),
    (("姓名", "名字", "联系人", "name"), "person"),
    (("地址", "住址", "address"), "address"),
    (("薪资", "工资", "金额", "费用", "价格", "收入", "月薪", "salary", "amount", "price"), "money"),
    (("日期", "时间", "date", "time"), "date"),
    (("状态", "status"), "status"),
    (("部门", "岗位", "单位", "公司", "dept", "department", "position"), "org"),
)

DATE_PATTERNS = (
    (re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$"), "dash"),
    (re.compile(r"^(\d{4})/(\d{1,2})/(\d{1,2})$"), "slash"),
    (re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日$"), "cjk"),
    (re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$"), "dash_time"),
    (re.compile(r"^(\d{4})/(\d{1,2})/(\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$"), "slash_time"),
)

NUMBER_TEXT_RE = re.compile(
    r"^[+-]?[0-9]{1,3}(,[0-9]{3})*(\.[0-9]+)?$|^[+-]?[0-9]+(\.[0-9]+)?$"
)

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
LATIN_RE = re.compile(r"[A-Za-z]")
DIGIT_RE = re.compile(r"\d")
SPACE_RE = re.compile(r"\s")
PUNCT_RE = re.compile(r"[^\w\s\u4e00-\u9fff]")


class ContractError(Exception):
    def __init__(self, code: str, message: str, hint: str):
        super().__init__(message)
        self.code = code
        self.message = message
        self.hint = hint


def emit(payload: dict) -> None:
    print(json.dumps(payload, ensure_ascii=False, separators=(",", ":")))


def fail(code: str, message: str, hint: str) -> None:
    emit({
        "ok": False,
        "contract_version": CONTRACT_VERSION,
        "error": {"code": code, "message": message, "hint": hint},
    })
    raise SystemExit(2)


def is_blank(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and value != value:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    return False


def text_of(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date)):
        return value.isoformat()
    return str(value).strip()


def sig2(value):
    """Round to two significant digits to avoid exposing exact values."""
    if not isinstance(value, numbers.Real) or value == 0:
        return value
    magnitude = int(__import__("math").floor(__import__("math").log10(abs(value))))
    digits = 1 - magnitude
    rounded = round(value, digits)
    return int(rounded) if isinstance(value, numbers.Integral) else rounded


def ratio(part: int, total: int) -> float:
    return round(part / total, 2) if total else 1.0


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def score_header_row(row) -> tuple[float, bool]:
    cells = [text_of(v) for v in row if not is_blank(v)]
    if not cells:
        return -999.0, False
    numeric = sum(
        1
        for c in cells
        if c.replace(".", "").replace("-", "").replace("/", "").replace(":", "").isdigit()
    )
    score = len(cells) * (1 - numeric / len(cells))
    for c in cells:
        if len(c) == 18 and c[:17].isdigit():
            score -= 5
        elif len(c) == 11 and c.isdigit() and c.startswith("1"):
            score -= 5
        elif len(c) > 6 and any(kw in c for kw in ("省", "市", "区", "路", "号")):
            score -= 2
        elif c.isascii() and len(c) <= 3 and not any(w in c for w in HEADER_WORDS):
            score -= 1
    has_word = any(any(w in c for w in HEADER_WORDS) for c in cells)
    return score, has_word


def choose_header(preview: list[tuple]) -> tuple[int, str, list[dict]]:
    scored = []
    for index, row in enumerate(preview[:HEADER_SCAN_ROWS]):
        score, has_word = score_header_row(row)
        scored.append((index, score, has_word))
    best = max(scored, key=lambda item: item[1])
    confidence = "high" if best[2] and best[1] >= 3 else "low"
    if confidence == "high" and best[0] > 2:
        earlier = [item for item in scored[:best[0]] if item[2] and item[1] > 0]
        if earlier:
            confidence = "low"
    candidates = [
        {"row": index + 1, "score": round(score, 1)}
        for index, score, has_word in sorted(scored, key=lambda item: -item[1])
        if score > 0 and has_word
    ][:3]
    return best[0], confidence, candidates


def list_sheets(path: Path, engine: str) -> list[str]:
    if engine == "openpyxl":
        from openpyxl import load_workbook

        workbook = load_workbook(filename=str(path), read_only=True)
        try:
            return list(workbook.sheetnames)
        finally:
            workbook.close()
    import pandas as pd

    return list(pd.ExcelFile(str(path), engine="xlrd").sheet_names)


def iter_rows(path: Path, sheet: str, engine: str):
    if engine == "openpyxl":
        from openpyxl import load_workbook

        workbook = load_workbook(
            filename=str(path), read_only=True, data_only=True, keep_links=False
        )
        try:
            for row in workbook[sheet].iter_rows(values_only=True):
                yield row
        finally:
            workbook.close()
        return

    import pandas as pd

    frame = pd.read_excel(str(path), sheet_name=sheet, header=None, engine="xlrd")
    for row in frame.itertuples(index=False, name=None):
        yield row


def last_non_empty(row) -> int:
    for index in range(len(row) - 1, -1, -1):
        if not is_blank(row[index]):
            return index
    return -1


def value_kind(value) -> str:
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, numbers.Integral):
        return "integer"
    if isinstance(value, numbers.Real):
        return "float"
    if isinstance(value, dt.datetime):
        return "datetime" if (value.hour or value.minute or value.second) else "date"
    if isinstance(value, dt.date):
        return "date"
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return "blank"
        for pattern, kind in DATE_PATTERNS:
            if pattern.match(stripped):
                return "datetime_string" if kind.endswith("_time") else "date_string"
        if NUMBER_TEXT_RE.match(stripped):
            return "number_string"
        return "text"
    return "text"


def date_format_of(values: list[str]) -> str | None:
    for pattern, kind in DATE_PATTERNS:
        matches = [pattern.match(value) for value in values]
        if not all(matches):
            continue
        groups = [match.groups() for match in matches if match]
        padded_month = all(len(group[1]) == 2 for group in groups)
        padded_day = all(len(group[2]) == 2 for group in groups)
        month = "MM" if padded_month else "M"
        day = "dd" if padded_day else "d"
        if kind == "dash":
            return f"yyyy-{month}-{day}"
        if kind == "slash":
            return f"yyyy/{month}/{day}"
        if kind == "cjk":
            return f"yyyy年{month}月{day}日"
        padded_hour = all(len(group[3]) == 2 for group in groups)
        has_seconds = all(group[5] is not None for group in groups)
        hour = "HH" if padded_hour else "H"
        base = f"yyyy-{month}-{day} {hour}:mm" if kind == "dash_time" else f"yyyy/{month}/{day} {hour}:mm"
        return f"{base}:ss" if has_seconds else base
    return None


CLASS_ORDER = ("cjk", "latin", "digit", "space", "punct")


def char_classes(value: str) -> set[str]:
    classes: set[str] = set()
    if CJK_RE.search(value):
        classes.add("cjk")
    if LATIN_RE.search(value):
        classes.add("latin")
    if DIGIT_RE.search(value):
        classes.add("digit")
    if SPACE_RE.search(value):
        classes.add("space")
    if PUNCT_RE.search(value):
        classes.add("punct")
    return classes


def text_shape(values: list[str]) -> dict:
    lengths = [len(value) for value in values]
    classes: set[str] = set()
    for value in values:
        classes.update(char_classes(value))
    return {
        "min_length": min(lengths) if lengths else 0,
        "max_length": max(lengths) if lengths else 0,
        "classes": [name for name in CLASS_ORDER if name in classes],
    }


def semantic_of(name: str) -> str | None:
    lowered = name.lower()
    for keywords, semantic in SEMANTIC_RULES:
        if any(keyword in lowered for keyword in keywords):
            return semantic
    return None


def infer_column(values: list, sample_count: int) -> dict:
    present = [value for value in values if not is_blank(value)]
    null_ratio = ratio(sample_count - len(present), sample_count)
    if not present:
        return {"type": "empty", "null_ratio": null_ratio, "distinct": 0}

    kinds = {value_kind(value) for value in present}
    strings = [value.strip() for value in present if isinstance(value, str)]

    result: dict = {"type": "mixed"}
    date_kinds = {"date", "datetime", "date_string", "datetime_string"}
    if kinds <= {"integer", "float"}:
        numeric = [value for value in present if isinstance(value, numbers.Real) and not isinstance(value, bool)]
        is_integer = kinds == {"integer"}
        result = {
            "type": "integer" if is_integer else "float",
            "range": {"min": sig2(min(numeric)), "max": sig2(max(numeric))},
        }
    elif kinds <= date_kinds:
        has_time = bool(kinds & {"datetime", "datetime_string"})
        fmt = date_format_of(strings) if strings else None
        if fmt is None:
            fmt = "yyyy-MM-dd HH:mm:ss" if has_time else "yyyy-MM-dd"
        result = {"type": "datetime" if has_time else "date", "format": fmt}
    elif kinds == {"boolean"}:
        result = {"type": "boolean"}
    elif kinds <= {"text", "number_string"}:
        result = {"type": "text"}
        if kinds == {"number_string"}:
            result["hint"] = "numeric_string"
        if strings:
            result["shape"] = text_shape(strings)

    distinct = len({text_of(value) for value in present})
    result["null_ratio"] = null_ratio
    result["distinct"] = distinct
    return result


def blank_stats() -> dict:
    return {
        "present": [],
        "kinds": [],
        "distinct": [],
        "capped": [],
        "min_len": [],
        "max_len": [],
        "classes": [],
        "first_strings": [],
    }


def ensure_stats(stats: dict, index: int) -> None:
    while len(stats["present"]) <= index:
        stats["present"].append(0)
        stats["kinds"].append(set())
        stats["distinct"].append(set())
        stats["capped"].append(False)
        stats["min_len"].append(None)
        stats["max_len"].append(None)
        stats["classes"].append(set())
        stats["first_strings"].append([])


def observe_full(stats: dict, index: int, value, max_distinct: int) -> None:
    """Accumulate one whole-column observation without storing the row."""
    ensure_stats(stats, index)
    stats["present"][index] += 1
    kind = value_kind(value)
    stats["kinds"][index].add(kind)
    if kind in ("text", "number_string", "date_string", "datetime_string"):
        text = value.strip() if isinstance(value, str) else text_of(value)
        length = len(text)
        if stats["min_len"][index] is None or length < stats["min_len"][index]:
            stats["min_len"][index] = length
        if stats["max_len"][index] is None or length > stats["max_len"][index]:
            stats["max_len"][index] = length
        stats["classes"][index].update(char_classes(text))
        if len(stats["first_strings"][index]) < 20:
            stats["first_strings"][index].append(text)
    if not stats["capped"][index]:
        stats["distinct"][index].add(text_of(value))
        if len(stats["distinct"][index]) > max_distinct:
            stats["capped"][index] = True
            stats["distinct"][index] = None


def infer_from_stats(stats: dict, index: int, data_count: int, max_distinct: int,
                     numeric_min: list, numeric_max: list) -> dict:
    present = stats["present"][index]
    null_ratio = ratio(data_count - present, data_count)
    if present == 0:
        return {"type": "empty", "null_ratio": null_ratio, "distinct": 0}

    kinds = stats["kinds"][index]
    strings = stats["first_strings"][index]
    result: dict = {"type": "mixed"}
    date_kinds = {"date", "datetime", "date_string", "datetime_string"}
    if kinds <= {"integer", "float"}:
        result = {"type": "integer" if kinds == {"integer"} else "float"}
        if index < len(numeric_min) and numeric_min[index] is not None:
            result["range"] = {
                "min": sig2(numeric_min[index]),
                "max": sig2(numeric_max[index]),
            }
    elif kinds <= date_kinds:
        has_time = bool(kinds & {"datetime", "datetime_string"})
        fmt = date_format_of(strings) if strings else None
        if fmt is None:
            fmt = "yyyy-MM-dd HH:mm:ss" if has_time else "yyyy-MM-dd"
        result = {"type": "datetime" if has_time else "date", "format": fmt}
    elif kinds == {"boolean"}:
        result = {"type": "boolean"}
    elif kinds <= {"text", "number_string"}:
        result = {"type": "text"}
        if kinds == {"number_string"}:
            result["hint"] = "numeric_string"
        if stats["min_len"][index] is not None:
            result["shape"] = {
                "min_length": stats["min_len"][index],
                "max_length": stats["max_len"][index],
                "classes": [name for name in CLASS_ORDER if name in stats["classes"][index]],
            }

    result["null_ratio"] = null_ratio
    if stats["capped"][index]:
        result["distinct"] = max_distinct
        result["distinct_capped"] = True
    else:
        result["distinct"] = len(stats["distinct"][index])
    return result


def process_sheet(
    path: Path,
    sheet: str,
    engine: str,
    header_row: int | None,
    sample_rows: int,
    full_scan: bool = False,
    max_distinct: int = 50000,
) -> dict:
    rows = iter_rows(path, sheet, engine)
    warnings: list[str] = []
    try:
        if header_row is not None:
            for _ in range(header_row - 1):
                try:
                    next(rows)
                except StopIteration:
                    raise ContractError(
                        "HEADER_OUT_OF_RANGE",
                        f"header_row {header_row} exceeds the sheet's row count",
                        "Omit header_row to let the tool detect it, or pass a smaller value.",
                    )
            try:
                header_values = next(rows)
            except StopIteration:
                raise ContractError(
                    "HEADER_OUT_OF_RANGE",
                    f"header_row {header_row} exceeds the sheet's row count",
                    "Omit header_row to let the tool detect it, or pass a smaller value.",
                )
            header_index = header_row - 1
            confidence = "manual"
            candidates: list[dict] = []
            following = rows
        else:
            preview: list[tuple] = []
            for _ in range(HEADER_SCAN_ROWS):
                try:
                    preview.append(next(rows))
                except StopIteration:
                    break
            if not preview:
                return {
                    "name": sheet,
                    "header": {"row": None, "confidence": "none", "candidates": []},
                    "read": {"sheet": sheet, "header": None, "engine": engine},
                    "rows": {"data": 0, "scanned": 0, "sampled": False},
                    "columns": [],
                    "warnings": ["EMPTY_SHEET"],
                }
            header_index, confidence, candidates = choose_header(preview)
            header_values = preview[header_index]
            in_preview = list(preview[header_index + 1:])
            following = chain(in_preview, rows)
            if confidence == "low":
                warnings.append("LOW_CONFIDENCE")
            else:
                candidates = []

        header_width = last_non_empty(header_values) + 1
        width = header_width
        data_count = 0
        sample: list[tuple] = []
        stats = blank_stats() if full_scan else None
        numeric_min: list = []
        numeric_max: list = []
        for row in following:
            last = last_non_empty(row)
            if last < 0:
                continue
            data_count += 1
            width = max(width, last + 1)
            for index in range(last + 1):
                value = row[index]
                if not is_blank(value) and stats is not None:
                    observe_full(stats, index, value, max_distinct)
                if isinstance(value, bool) or not isinstance(value, numbers.Real):
                    continue
                if value != value:  # NaN
                    continue
                while len(numeric_min) <= index:
                    numeric_min.append(None)
                    numeric_max.append(None)
                if numeric_min[index] is None:
                    numeric_min[index] = value
                    numeric_max[index] = value
                else:
                    if value < numeric_min[index]:
                        numeric_min[index] = value
                    if value > numeric_max[index]:
                        numeric_max[index] = value
            if not full_scan and len(sample) < sample_rows:
                sample.append(tuple(row))

        sampled = (not full_scan) and data_count > len(sample)
        if sampled:
            warnings.append("SAMPLED")
        if full_scan and stats is not None and any(stats["capped"]):
            warnings.append("DISTINCT_CAPPED")
        if width > header_width:
            warnings.append("EXTRA_COLUMNS_WITHOUT_HEADER")

        names: list[str] = []
        seen: dict[str, int] = {}
        for index in range(width):
            raw = text_of(header_values[index]) if index < len(header_values) else ""
            name = raw or f"Column_{index + 1}"
            count = seen.get(name, 0) + 1
            seen[name] = count
            names.append(name if count == 1 else f"{name}__{count}")
        duplicates = any(count > 1 for count in seen.values())
        if duplicates:
            warnings.append("DUPLICATE_COLUMN_NAMES")

        columns: list[dict] = []
        dtypes: dict[str, str] = {}
        parse_dates: list[str] = []
        for index in range(width):
            if full_scan and stats is not None:
                info = infer_from_stats(stats, index, data_count, max_distinct, numeric_min, numeric_max)
            else:
                values = [
                    row[index] if index < len(row) else None for row in sample
                ]
                info = infer_column(values, len(sample))
            column = {"index": index + 1, "name": names[index], "type": info["type"]}
            semantic = semantic_of(names[index])
            if semantic and info["type"] != "empty":
                column["semantic"] = semantic
            if info["type"] in ("integer", "float") and index < len(numeric_min) and numeric_min[index] is not None:
                info["range"] = {
                    "min": sig2(numeric_min[index]),
                    "max": sig2(numeric_max[index]),
                }
            for key in ("format", "hint", "range", "shape"):
                if key in info:
                    column[key] = info[key]
            if info.get("distinct_capped"):
                column["distinct_capped"] = True
            if column.get("hint") == "numeric_string" and semantic in ("phone", "id", "email", "address"):
                column.pop("hint", None)
            column["null_ratio"] = info["null_ratio"]
            column["distinct"] = info["distinct"]
            columns.append(column)

            if not duplicates and width == header_width:
                if info["type"] == "integer":
                    dtypes[names[index]] = "Int64"
                elif info["type"] == "float":
                    dtypes[names[index]] = "Float64"
                elif info["type"] == "text":
                    dtypes[names[index]] = "string"
                elif info["type"] in ("date", "datetime"):
                    parse_dates.append(names[index])

        if data_count == 0:
            warnings.append("NO_DATA_ROWS")

        read: dict = {
            "sheet": sheet,
            "header": header_index,
            "engine": engine,
        }
        if dtypes:
            read["dtypes"] = dtypes
        if parse_dates:
            read["parse_dates"] = parse_dates

        scanned = data_count if full_scan else len(sample)
        return {
            "name": sheet,
            "header": {
                "row": header_index + 1,
                "confidence": confidence,
                "candidates": candidates,
            },
            "read": read,
            "rows": {"data": data_count, "scanned": scanned, "sampled": sampled},
            "columns": columns,
            "warnings": warnings,
        }
    finally:
        close = getattr(rows, "close", None)
        if close is not None:
            close()


def parse_args(argv: list[str]) -> dict:
    if not argv:
        fail(
            "USAGE",
            "missing file path",
            "Usage: extract_schema.py <file> [sheet] [header_row] [--sample-rows N] [--max-bytes N] [--max-sheets N] [--full-scan] [--max-distinct N]",
        )
    options = {
        "sample_rows": DEFAULT_SAMPLE_ROWS,
        "max_bytes": DEFAULT_MAX_BYTES,
        "max_sheets": DEFAULT_MAX_SHEETS,
        "full_scan": False,
        "max_distinct": 50000,
    }
    positional: list[str] = []
    index = 0
    while index < len(argv):
        token = argv[index]
        if token == "--full-scan":
            options["full_scan"] = True
            index += 1
            continue
        if token in ("--sample-rows", "--max-bytes", "--max-sheets", "--max-distinct"):
            if index + 1 >= len(argv):
                fail("USAGE", f"{token} requires a value", "Pass an integer value.")
            try:
                value = int(argv[index + 1])
            except ValueError:
                fail("USAGE", f"{token} must be an integer", "Pass an integer value.")
            options[token[2:].replace("-", "_")] = value
            index += 2
            continue
        positional.append(token)
        index += 1

    if options["max_distinct"] < 1:
        fail("USAGE", "--max-distinct must be at least 1", "Pass a positive integer.")

    file_path = positional[0]
    sheet = positional[1] if len(positional) > 1 and positional[1] != "-" else None
    header_row = None
    if len(positional) > 2 and positional[2] != "-":
        try:
            header_row = int(positional[2])
        except ValueError:
            fail("USAGE", "header_row must be an integer", "Pass a 1-based row number or omit it.")
    return {
        "file": file_path,
        "sheet": sheet,
        "header_row": header_row,
        **options,
    }


def main(argv: list[str]) -> None:
    args = parse_args(argv)
    path = Path(args["file"]).expanduser()
    if not path.exists():
        fail("FILE_NOT_FOUND", f"file not found: {path.name}", "Check the path or ask the user for the correct file.")
    if not path.is_file():
        fail("UNSUPPORTED_FORMAT", f"not a regular file: {path.name}", "Pass an Excel workbook path.")
    extension = path.suffix.lower()
    engine = ENGINES.get(extension)
    if engine is None:
        supported = ", ".join(sorted(ENGINES))
        fail(
            "UNSUPPORTED_FORMAT",
            f"unsupported extension: {extension or '(none)'}",
            f"Supported formats: {supported}. Convert the file first.",
        )
    size_bytes = path.stat().st_size
    if size_bytes > args["max_bytes"]:
        fail(
            "FILE_TOO_LARGE",
            f"file is {size_bytes} bytes, above the {args['max_bytes']} byte limit",
            "Raise --max-bytes or split the workbook.",
        )
    if args["header_row"] is not None and args["header_row"] < 1:
        fail("HEADER_OUT_OF_RANGE", "header_row must be a 1-based positive integer", "Pass 1 or greater.")

    try:
        sheets = list_sheets(path, engine)
    except ImportError as error:
        fail("MISSING_DEPENDENCY", f"missing Python dependency: {error}", "Install pandas and openpyxl (and xlrd for .xls).")
    except Exception as error:
        fail("CORRUPT_FILE", f"cannot read workbook: {error}", "Verify the file opens in Excel; re-export it if needed.")

    if args["sheet"] is not None:
        if args["sheet"] not in sheets:
            preview = ", ".join(sheets[:20])
            fail(
                "SHEET_NOT_FOUND",
                f"sheet not found: {args['sheet']}",
                f"Available sheets: {preview or '(none)'}",
            )
        selected = [args["sheet"]]
    else:
        selected = sheets

    top_warnings: list[str] = []
    truncated = len(selected) > args["max_sheets"]
    selected = selected[: args["max_sheets"]]
    if truncated:
        top_warnings.append("SHEETS_TRUNCATED")

    results = []
    try:
        for sheet in selected:
            results.append(
                process_sheet(
                path, sheet, engine, args["header_row"], args["sample_rows"],
                args["full_scan"], args["max_distinct"],
            )
            )
    except ContractError as error:
        fail(error.code, error.message, error.hint)
    except ImportError as error:
        fail("MISSING_DEPENDENCY", f"missing Python dependency: {error}", "Install pandas and openpyxl (and xlrd for .xls).")
    except Exception as error:
        fail("CORRUPT_FILE", f"cannot parse workbook: {error}", "Verify the file opens in Excel; re-export it if needed.")

    emit({
        "ok": True,
        "contract_version": CONTRACT_VERSION,
        "guidance": (
            "This contract is authoritative for this workbook in this session. "
            "Do not read, convert, or print the same workbook again; use the `read` recipe."
        ),
        "file": {
            "basename": path.name,
            "extension": extension,
            "size_bytes": size_bytes,
            "sha256": sha256_of(path),
        },
        "sheet_count": len(sheets),
        "sheets": results,
        "warnings": top_warnings,
    })


if __name__ == "__main__":
    main(sys.argv[1:])
