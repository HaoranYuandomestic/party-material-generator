"""按毕业截止时间选择历任培养联系人；不依赖 Office，不推算毕业日期。"""
from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any, Callable, Iterable

from class_history import _cutoff_date, _header, _text


def _contact_key(value: Any) -> str:
    return _header(value).translate(str.maketrans({"－": "-", "—": "-", "–": "-", "−": "-"}))


def normalize_contact_headers(headers: Iterable[Any]) -> list[str]:
    """将新列名规范化并保留重复列，以免读取 Excel 时静默覆盖。"""
    result, counts = [], {}
    for original in headers:
        key = _contact_key(original)
        recognized = re.fullmatch(r"培养联系人(?:[1-9]\d*-[12]|[1-9]\d*毕业(?:时间|日期|年份)|[12])", key)
        if recognized:
            key = re.sub(r"毕业(?:日期|年份)$", "毕业时间", key)
            counts[key] = counts.get(key, 0) + 1
            if counts[key] > 1:
                key += f"__重复{counts[key]}"
            result.append(key)
        else:
            result.append(_text(original))
    return result


def contact_periods(row: dict[str, Any]) -> tuple[list[dict[str, Any]], list[str]]:
    periods, legacy, issues = {}, {}, []
    for key, value in zip(normalize_contact_headers(row), row.values()):
        key = _contact_key(key)
        match = re.fullmatch(r"培养联系人([1-9]\d*)(?:-([12])|毕业时间)(__重复\d+)?", key)
        if match:
            number, slot = int(match[1]), match[2] or "毕业时间"
            period = periods.setdefault(number, {})
            if match[3] or slot in period:
                issues.append(f"培养联系人{number}的{slot}列重复，请保留唯一一列。")
            else:
                period[slot] = value
        else:
            old = re.fullmatch(r"培养联系人([12])(__重复\d+)?", key)
            if old:
                if old[2] or old[1] in legacy:
                    issues.append(f"培养联系人{old[1]}列重复，请保留唯一一列。")
                else:
                    legacy[old[1]] = value
    # 新格式一旦有任期数据，不混入旧列中的过期姓名。
    has_new_data = any(_text(v) for p in periods.values() for v in p.values())
    if not has_new_data and any(_text(v) for v in legacy.values()):
        periods = {1: legacy}
    result, previous = [], None
    for number, period in sorted(periods.items()):
        names = (_text(period.get("1")), _text(period.get("2")))
        raw = period.get("毕业时间")
        if not any(names) and not _text(raw):
            continue
        for slot, name in enumerate(names, 1):
            if not name:
                issues.append(f"培养联系人{number}-{slot}姓名未填写。")
        text = _header(raw)
        year_match = re.fullmatch(r"(\d{4})(?:\.0|年)?", text)
        end = _cutoff_date(raw)
        low = high = None
        year = ""
        if year_match and 1900 <= int(year_match[1]) <= 9999:
            year = year_match[1]
            low, high = date(int(year), 1, 1), date(int(year), 12, 31)
        elif end is not None:
            low = high = end
            year = str(end.year)
        elif text:
            issues.append(f"培养联系人{number}毕业时间无效，请填写年份、年月或年月日。")
        if low is not None:
            if previous is not None and high <= previous:
                issues.append(f"培养联系人{number}毕业时间必须晚于前一组。")
            previous = low
        result.append({"number": number, "names": names, "raw": raw,
                       "low": low, "high": high, "year": year})
    return result, issues


def resolve_contacts(row: dict[str, Any], when: Any,
                     parser: Callable[[Any], date | None]) -> tuple[tuple[str, str], list[str]]:
    """截止日仍属前组，次日起启用下一组；年月按月末。仅年份不猜具体日期。"""
    periods, issues = contact_periods(row)
    # 缺一位姓名不阻碍另一位的读取；重复或日期错误则不得猜测。
    if any("姓名未填写" not in issue for issue in issues):
        return ("", ""), issues
    if not periods:
        return ("", ""), ["未填写培养联系人。"]
    material_date = parser(when)
    if isinstance(material_date, datetime):
        material_date = material_date.date()
    if material_date is None and (len(periods) > 1 or periods[0]["low"] is not None):
        return ("", ""), issues + ["材料日期缺失或无效，无法确定当时培养联系人。"]
    for index, period in enumerate(periods):
        number, low, high = period["number"], period["low"], period["high"]
        if low is None:
            if index < len(periods) - 1:
                return ("", ""), issues + [f"已填写后续培养联系人，但培养联系人{number}毕业时间缺失，无法确定更换时间。"]
            return period["names"], issues
        if low == high:
            if material_date <= high:
                return period["names"], issues
        elif material_date < low:
            return period["names"], issues
        elif material_date <= high:
            return ("", ""), issues + [f"培养联系人{number}只填写了毕业年份，材料日期处于同一年；请补充毕业月份或日期。"]
    return ("", ""), issues + ["材料日期已晚于最后一组培养联系人的毕业时间，请补充接任联系人。"]


def profile_contacts(row: dict[str, Any]) -> tuple[list[tuple[int, str, str]], list[str]]:
    periods, issues = contact_periods(row)
    result = []
    for period in periods:
        number, year = period["number"], period["year"]
        result.append((number, *(f"{name}（{year}）" if name and year else name
                                 for name in period["names"])))
    if not periods:
        issues.append("未填写培养联系人，汇总表联系人栏已留空。")
    return result, issues
