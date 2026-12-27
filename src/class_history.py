"""按材料日期解析历史班级；只读数据，不依赖 Office 或第三方包。"""
from __future__ import annotations

import calendar
import math
import re
import unicodedata
from datetime import date, datetime, timedelta
from typing import Any, Callable, Iterable


def _text(value: Any) -> str:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "nat"} else text


def _header(value: Any) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", _text(value)))


def _class_number(header: str) -> int | None:
    if header == "原班级":
        return 1
    match = re.fullmatch(r"原班级([1-9]\d*)", header)
    return int(match[1]) if match else None


def _cutoff_number(header: str) -> int | None:
    for pattern in (r"原班级([1-9]\d*)(?:截止时间|截止日期)",
                    r"(?:截止时间|截止日期)([1-9]\d*)",
                    r"原班级(?:截止时间|截止日期)([1-9]\d*)"):
        match = re.fullmatch(pattern, header)
        if match:
            return int(match[1])
    return None


def normalize_history_headers(headers: Iterable[Any]) -> list[str]:
    """先按列位置配对重复的“截止时间”，再转为不会互相覆盖的字典键。"""
    result: list[str] = []
    counts: dict[str, int] = {}
    previous = ""
    for value in headers:
        original = _text(value)
        header = _header(value)
        number = _cutoff_number(header)
        if header in {"截止时间", "截止日期"}:
            number = _class_number(previous)
        class_number = _class_number(header)
        if number is not None:
            key = f"原班级{number}截止时间"
        elif class_number is not None:
            key = f"原班级{class_number}"
        else:
            key = original
        if number is not None or class_number is not None:
            counts[key] = counts.get(key, 0) + 1
            if counts[key] > 1:
                key += f"__重复{counts[key]}"
        result.append(key)
        previous = header
    return result


def _cutoff_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isfinite(value) and 36526 <= value <= 100000:
            return (datetime(1899, 12, 30) + timedelta(days=value)).date()
        return None
    text = unicodedata.normalize("NFKC", _text(value))
    match = re.fullmatch(r"(\d{4})\s*(?:年|[-/.])\s*(\d{1,2})\s*月?", text)
    if match:
        try:
            year, month = map(int, match.groups())
            return date(year, month, calendar.monthrange(year, month)[1])
        except ValueError:
            return None
    match = re.fullmatch(
        r"(\d{4})\s*(?:年|[-/.])\s*(\d{1,2})\s*(?:月|[-/.])\s*(\d{1,2})\s*日?"
        r"(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?", text)
    if match:
        try:
            return date(*map(int, match.groups()))
        except ValueError:
            return None
    return None


def _history_entries(row: dict[str, Any]) -> tuple[list[tuple[int, str, Any, date | None]], list[str]]:
    periods: dict[int, dict[str, Any]] = {}
    issues: list[str] = []
    keys = normalize_history_headers(row.keys())
    for key, value in zip(keys, row.values()):
        header = _header(key)
        duplicate = re.search(r"__重复\d+$", header)
        base = header[:duplicate.start()] if duplicate else header
        number = _class_number(base)
        kind = "班级"
        if number is None:
            number = _cutoff_number(base)
            kind = "截止时间"
        if number is None:
            continue
        period = periods.setdefault(number, {})
        if duplicate or kind in period:
            issues.append(f"原班级{number}的{kind}列重复，请保留唯一一列。")
        else:
            period[kind] = value
    entries: list[tuple[int, str, Any, date | None]] = []
    previous: date | None = None
    for number, period in sorted(periods.items()):
        class_name = _text(period.get("班级"))
        cutoff = period.get("截止时间")
        if not class_name and not _text(cutoff):
            continue
        if not class_name:
            issues.append(f"原班级{number}为空，但填写了截止时间。")
        end = _cutoff_date(cutoff)
        if end is None:
            issues.append(f"原班级{number}截止时间未填写或无效，请填写年月日或年月。")
        elif previous is not None and end <= previous:
            issues.append(f"原班级{number}截止时间必须晚于前一个截止时间。")
        if end is not None:
            previous = end
        entries.append((number, class_name, cutoff, end))
    return entries, issues


def profile_class_history(row: dict[str, Any]) -> tuple[list[tuple[int, str, str]], list[str]]:
    """汇总表保留已填写的历史及原日期精度；空的预留列不生成行。"""
    entries, issues = _history_entries(row)
    result = []
    for number, name, raw, end in entries:
        text = _text(raw)
        if end is not None:
            if isinstance(raw, str) and re.fullmatch(r"\d{4}\s*(?:年|[-/.])\s*\d{1,2}\s*月?", unicodedata.normalize("NFKC", text)):
                text = f"{end.year}年{end.month}月"
            else:
                text = end.strftime("%Y.%m.%d")
        result.append((number, name, text))
    return result, issues


def resolve_class(row: dict[str, Any], when: Any, current_class: Any,
                  parser: Callable[[Any], date | None]) -> tuple[str, list[str]]:
    """截止日含当天；最后一个截止日之后回到现“班级”列。异常时不猜测。"""
    entries, issues = _history_entries(row)
    if issues:
        return "", issues
    if not entries:
        return _text(current_class), []
    material_date = parser(when)
    if material_date is None:
        return "", ["材料日期缺失或无效，无法确定当时班级。"]
    if isinstance(material_date, datetime):
        material_date = material_date.date()
    for _number, class_name, _raw, end in entries:
        if material_date <= end:
            return class_name, []
    current = _text(current_class)
    return (current, []) if current else ("", ["材料日期已超过历史班级截止时间，但现班级未填写。"])
