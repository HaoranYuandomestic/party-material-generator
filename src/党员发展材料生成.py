#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从本机导出的党员信息表生成党员发展材料，并记录待人工确认事项。"""

from __future__ import annotations

import csv
import json
import re
import shutil
import sys
import tempfile
from copy import copy, deepcopy
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any
from personal_profile import fill_personal_profile, profile_details, profile_text, profile_date, ACTIVE_WORKFLOW_FIELDS
from class_history import normalize_history_headers, resolve_class, profile_class_history
from contact_history import normalize_contact_headers, resolve_contacts, profile_contacts
from contact_changes import contact_transitions, fill_contact_change
from development_notice import build_notice, DATE_ALIASES
from kdocs_import import find_main_sheet

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    from docx.text.paragraph import Paragraph
except ImportError:
    print("缺少 python-docx。请执行：python -m pip install python-docx openpyxl")
    raise SystemExit(1)

def discover_application_root() -> Path:
    """定位应用主目录，兼容根目录运行、源码子目录运行和独立 EXE。"""
    if getattr(sys, "frozen", False):
        executable = Path(sys.executable).resolve()
        start = executable.parent
        if sys.platform == "darwin":
            app_bundle = next((parent for parent in executable.parents if parent.suffix == ".app"), None)
            if app_bundle is not None:
                start = app_bundle.parent
        for candidate in (start, *start.parents):
            if (candidate / "_数据导入").exists() or (candidate / "_模板库").exists():
                return candidate
        return start
    source_dir = Path(__file__).resolve().parent
    for candidate in (source_dir, *source_dir.parents):
        if (candidate / "_数据导入").exists() or (candidate / "_模板库").exists():
            return candidate
    return source_dir


ROOT = discover_application_root()
IMPORT_DIR = ROOT / "_数据导入"
OUTPUT_DIR = ROOT / "_生成结果"
TEMPLATE_DIR = ROOT / "_模板库"
PROGRAM_DIR = ROOT / "_程序文件"
CONFIG_DIR = PROGRAM_DIR / "配置"
BRANCH_INFO_FILE = IMPORT_DIR / "(各支部信息)表格视图.xlsx"
BRANCH_SETTINGS_FILE = CONFIG_DIR / "支部设置.json"
LEGACY_BRANCH_SETTINGS_FILE = ROOT / "支部设置.json"
COLLEGE_SETTINGS_FILE = CONFIG_DIR / "学院与支部设置.json"


def find_template_by_name(filename: str) -> Path | None:
    """在整理后的模板库中查找文件，同时兼容旧版根目录结构。"""
    if TEMPLATE_DIR.exists():
        matches = [
            path for path in TEMPLATE_DIR.rglob(filename)
            if path.is_file() and not path.name.startswith("~$")
        ]
        if matches:
            return max(matches, key=lambda path: path.stat().st_mtime)
    legacy = ROOT / filename
    return legacy if legacy.is_file() else None


def locate_template(prefix: str, suffix: str, fallback_name: str) -> Path:
    """按编号和扩展名识别模板；支持分阶段模板库和旧版根目录。"""
    candidates: list[Path] = []
    if TEMPLATE_DIR.exists():
        candidates.extend(
            path for path in TEMPLATE_DIR.rglob(f"{prefix}*{suffix}")
            if path.is_file() and not path.name.startswith("~$")
        )
    candidates.extend(
        path for path in ROOT.glob(f"{prefix}*{suffix}")
        if path.is_file() and not path.name.startswith("~$")
    )
    # 11-2 公示也是 docx，但不是 11 号备案报告，不得被编号兜底误选。
    if prefix == "11-" and suffix == ".docx":
        candidates = [path for path in candidates if "公示" not in path.name]
    usable = [path for path in candidates if path.stat().st_size > 0]
    fallback = find_template_by_name(fallback_name) or (TEMPLATE_DIR / fallback_name)
    if fallback.is_file() and fallback.stat().st_size > 0:
        return fallback
    undergraduate = [path for path in usable if path.stem.endswith("-本科")]
    if undergraduate:
        return max(undergraduate, key=lambda path: path.stat().st_mtime)
    if usable:
        return max(usable, key=lambda path: path.stat().st_mtime)
    if candidates:
        return max(candidates, key=lambda path: path.stat().st_mtime)
    return ROOT / fallback_name


CHECKLIST_TEMPLATE = locate_template("0-", ".docx", "0-党员材料清单.docx")
TALK_TEMPLATE = locate_template("2-", ".docx", "2-入党申请人谈话记录.docx")
RECOMMEND_TEMPLATE = locate_template("3-", ".docx", "3-推荐登记表.docx")
ACTIVE_MEETING_TEMPLATE = locate_template("4-", ".docx", "4-入党积极分子会议记录.docx")
ACTIVE_FILING_TEMPLATE = locate_template("5-", ".docx", "5-积极分子备案报告.docx")
ACTIVE_REPLY_TEMPLATE = locate_template("6-", ".docx", "6-积极分子党委批复.docx")
DEV_MEETING_TEMPLATE = locate_template("10-", ".docx", "10-讨论发展对象会议记录.docx")
DEV_REPORT_TEMPLATE = locate_template("11-", ".docx", "11-发展对象备案报告.docx")
DEV_REPORT_TABLE = locate_template("11-2", ".xlsx", "11-2-发展对象备案表.xlsx")
_notice_templates = [
    path for path in TEMPLATE_DIR.rglob("*.docx")
    if "发展对象" in path.name and "公示" in path.name and not path.name.startswith("~$")
]
DEV_NOTICE_TEMPLATE = max(_notice_templates, key=lambda p: p.stat().st_mtime) if _notice_templates else TEMPLATE_DIR / "02-发展对象与预审阶段/11-2-发展对象公示.docx"
DEV_REPLY_TEMPLATE = locate_template("12-", ".docx", "12-发展对象批复.docx")
POLITICAL_REVIEW_TEMPLATE = locate_template("13-", ".docx", "13-政治审查报告.docx")
PRE_REVIEW_TEMPLATE = locate_template("15-", ".docx", "15-发展对象预审的请示.docx")
PRE_REVIEW_TABLE = locate_template("15-2", ".xlsx", "15-2发展对象基本信息表.xlsx")
PRE_REPLY_TEMPLATE = locate_template("16-", ".docx", "16-预审批复.docx")
ACCEPT_MEETING_TEMPLATE = locate_template("18-", ".docx", "18-接收预备党员会议记录.docx")
ACCEPT_REQUEST_TEMPLATE = locate_template("19-", ".docx", "19-接收预备党员的请示.docx")
ACCEPT_TABLE = locate_template("19-2", ".xlsx", "19-2接收预备党员基本信息表.xlsx")
FORMAL_OPINION_TEMPLATE = locate_template("24-", ".docx", "24-群众意见表.docx")
FORMAL_MEETING_TEMPLATE = locate_template("25-", ".docx", "25-转正会议记录.docx")
FORMAL_NOTICE_TEMPLATE = locate_template("26-", ".docx", "26-转正公示.docx")
FORMAL_REQUEST_TEMPLATE = locate_template("27-", ".docx", "27-转正请示.docx")
# 两张 27-2 表用途不同，必须按完整名称独立查找，不能按编号互相兜底。
FORMAL_TABLE_TEMPLATE = find_template_by_name("27-2转正党员信息.xlsx") or TEMPLATE_DIR / "04-转正阶段/27-2转正党员信息.xlsx"
FORMAL_REQUEST_LIST_TEMPLATE = find_template_by_name("27-2-转正请示名单.xlsx") or TEMPLATE_DIR / "04-转正阶段/27-2-转正请示名单.xlsx"
DEVELOPMENT_BATCH_COLUMN = "发展对象批次"
ACTIVE_BATCH_COLUMN = "积极分子批次"
MISSING = "待补充"
STUDENT_CATEGORY = "本科"
UNIT_NAME = "励志书院"
CURRENT_COLLEGE_NAME = "数学学院"
MATERIAL_COLLEGE_NAME = "数学与统计学院"
CURRENT_ACADEMY_NAME = "励志书院"
MATERIAL_STAGES = [
    "积极分子材料",
    "发展对象与预审材料",
    "预备党员材料",
    "转正材料",
]

AFFECTED_TEMPLATE_FILENAMES = (
    "5-积极分子备案报告.docx",
    "10-讨论发展对象会议记录.docx",
    "11-2-发展对象备案表.xlsx",
    "13-政治审查报告.docx",
    "15-2发展对象基本信息表.xlsx",
    "19-2接收预备党员基本信息表.xlsx",
    "27-转正请示.docx",
)


def template_variant_path(filename: str, category: str) -> Path:
    source_name = Path(filename)
    variant_name = f"{source_name.stem}-{category}{source_name.suffix}"
    existing = find_template_by_name(variant_name)
    if existing is not None:
        return existing
    source = find_template_by_name(filename)
    if source is not None:
        return source.with_name(variant_name)
    return TEMPLATE_DIR / variant_name


def ensure_undergraduate_template_names() -> None:
    """首次运行时把仍使用旧名称的受影响模板重命名为“-本科”。"""
    for filename in AFFECTED_TEMPLATE_FILENAMES:
        original = find_template_by_name(filename)
        undergraduate = template_variant_path(filename, "本科")
        if original is not None and original.exists() and not undergraduate.exists():
            original.replace(undergraduate)


def configure_student_category(category: str) -> None:
    """切换本科/研究生模板；不涉及书院的模板继续共用原文件。"""
    global STUDENT_CATEGORY, UNIT_NAME
    global ACTIVE_FILING_TEMPLATE, DEV_MEETING_TEMPLATE, DEV_REPORT_TABLE
    global POLITICAL_REVIEW_TEMPLATE, PRE_REVIEW_TABLE, ACCEPT_TABLE
    global FORMAL_REQUEST_TEMPLATE

    if category not in {"本科", "研究生"}:
        raise ValueError("培养对象类型只能是“本科”或“研究生”。")
    STUDENT_CATEGORY = category
    UNIT_NAME = CURRENT_ACADEMY_NAME if category == "本科" else MATERIAL_COLLEGE_NAME

    mapping = {
        "ACTIVE_FILING_TEMPLATE": "5-积极分子备案报告.docx",
        "DEV_MEETING_TEMPLATE": "10-讨论发展对象会议记录.docx",
        "DEV_REPORT_TABLE": "11-2-发展对象备案表.xlsx",
        "POLITICAL_REVIEW_TEMPLATE": "13-政治审查报告.docx",
        "PRE_REVIEW_TABLE": "15-2发展对象基本信息表.xlsx",
        "ACCEPT_TABLE": "19-2接收预备党员基本信息表.xlsx",
        "FORMAL_REQUEST_TEMPLATE": "27-转正请示.docx",
    }
    namespace = globals()
    for constant, filename in mapping.items():
        variant = template_variant_path(filename, category)
        shared = find_template_by_name(filename)
        namespace[constant] = variant if variant.exists() else (shared or TEMPLATE_DIR / filename)

BRANCHES = {
    "数学学院励志书院师生联合第一党支部": "数学学院励志书院师生联合第一支部委员会",
    "数学学院励志书院师生联合第二党支部": "数学学院励志书院师生联合第二支部委员会",
    "数学学院励志书院数学试验班师生联合党支部": "数学学院励志书院数学试验班师生联合支部委员会",
}

# “各支部信息”表使用的简称与原有三个党支部全称之间的对应关系。
BRANCH_ALIASES = {
    "数学学院励志书院师生联合第一党支部": "数一党支部",
    "数学学院励志书院师生联合第二党支部": "数二党支部",
    "数学学院励志书院数学试验班师生联合党支部": "数试党支部",
}

# 兼容旧设置文件和旧版党员信息表中的错别字；所有新生成材料统一使用“试验班”。
LEGACY_BRANCH_NAMES = {
    "数学学院励志书院数学实验班师生联合党支部": "数学学院励志书院数学试验班师生联合党支部",
}

FIELDS = {
    "姓名": ["姓名", "学生姓名"],
    "支部": ["支部", "所属支部", "党支部", "党支部名称", "支部名称"],
    "性别": ["性别"],
    "民族": ["民族"],
    "籍贯": ["籍贯", "籍贯（精确到区/县）", "籍贯（精确到区/县/县级市）"],
    "出生日期": ["出生日期", "出生年月"],
    "入团时间": ["入团时间"],
    "职务": ["职务", "班级职务"],
    "入学年份": ["入学年份", "入学时间"],
    "年级": ["年级"],
    "班级": ["班级", "现班级", "当前班级", "所在班级"],
    "学号": ["学号"],
    "递交入党申请书时间": ["递交入党申请书时间", "提交入党申请书时间", "申请书提交时间", "入党申请书时间"],
    "谈话时间": ["谈话时间", "申请人谈话时间", "谈话记录时间"],
    "推荐登记表时间": ["推荐登记表时间"],
    "积极分子批次": ["积极分子批次"],
    "积极分子会议时间": ["积极分子会议时间", "积极分子会议记录时间"],
    "积极分子备案报告时间": ["积极分子备案报告时间"],
    "积极分子批复时间": ["积极分子批复时间", "积极分子批复"],
    "发展对象会议时间": ["发展对象会议时间"],
    "发展对象公示时间": list(DATE_ALIASES),
    "发展对象备案报告时间": ["发展对象备案报告时间"],
    "发展对象批复时间": ["发展对象批复", "发展对象批复时间"],
    "预审请示时间": ["预审请示时间"],
    "预审批复时间": ["预审批复时间"],
    "转预备会议时间": ["转预备会议时间"],
    "转预备请示时间": ["转预备请示时间"],
    "培养联系人1": ["培养联系人1"],
    "培养联系人2": ["培养联系人2"],
    "入党介绍人1": ["入党介绍人1"],
    "入党介绍人2": ["入党介绍人2"],
    "短期集中培训开始时间": ["短期集中培训开始时间", "集中培训开始时间"],
    "短期集中培训结束时间": ["短期集中培训结束时间", "集中培训结束时间"],
    "政审报告时间": ["政审报告时间", "政治审查报告时间", "政审时间"],
    "入党时间": ["入党时间", "转预备会议时间"],
    "转正时间": ["转正时间"],
    "群众意见表时间": ["群众意见表时间"],
    "转正会议时间": ["转正会议时间"],
    "转正请示时间": ["转正请示时间"],
    "转正公示时间": ["转正公示时间"],
    "转正党委批复时间": ["转正党委批复时间"],
    "导师": ["导师", "学业导师"],
    "手机号": ["手机号", "手机号码", "联系电话"],
    "家庭地址": ["家庭地址", "家庭住址"],
    "身份证号": ["身份证号", "身份证号码"],
}

MANUAL_REMINDERS = [
    "1-入党申请书：由本人手写，不自动生成。",
    "3-推荐登记表：需推荐人或团支书填写意见、签字并按实际盖章。",
    "7-积极分子考察登记表：当前文件为空，需补充正式模板后方可处理。",
    "8-思想汇报：由本人按培养期实际情况撰写；模板提示为每季度一篇。",
    "12-发展对象批复、16-预审批复：由上级组织出具，程序仅按所给模板整理。",
    "13-政治审查报告：父母情况按模板原文保留，小学、初中、高中个人简历需逐人核对并人工补充。",
    "14-短期培训证书、17-入党志愿书：当前文件为空，需补充实际材料或正式模板。",
]

FORMAL_REMINDERS = [
    "20-预备党员党委批复、28-党委转正批复：当前文件为空，且应由上级党组织出具。",
    "21-预备党员考察登记表、21/22-预备期思想汇报、23-转正申请书：当前文件为空或需本人据实撰写，不自动生成。",
    "24-群众意见表：日期及当届支委按“群众意见表时间”确定，缺失时不使用转正时间代替；征求意见人按本人填写；有第四名支委时，支委栏填书记、宣传委员，党员代表首位填第四名支委；没有第四名支委时，支委栏填书记、组织委员，党员代表首位填宣传委员；后两位保留模板姓名并需据实核对。",
    "25-转正会议记录：参会名单、应到/实到人数、候选人汇报、票数和签字须按实际情况核对。",
    "26-转正公示：公示结束日期、支部书记电话和邮箱未录入 Excel，需人工补充。",
    "27-转正请示：有表决权党员人数、实到人数和票数沿用模板占位，需人工补充。",
    "27-2转正党员信息：情况介绍、导师、手机号、家庭地址和身份证号若 Excel 无对应列，将标为待补充。",
    "27-2-转正请示名单：是否按期转正、书院/学院审查意见只读取原表明确填写的内容；未填写则留空，请人工核对补齐。",
]

STAGE_REMINDERS = {
    "积极分子材料": [
        "1-入党申请书：由本人手写，不自动生成。",
        "3-推荐登记表：推荐意见、签字和盖章须按实际情况人工完成。",
        "7-积极分子考察登记表：不自动生成。",
        "8-思想汇报：由本人据实撰写，不自动生成。",
    ],
    "发展对象与预审材料": [
        "12-发展对象批复、16-预审批复：按现有模板整理，最终内容须以上级党组织意见为准。",
        "13-政治审查报告：父母情况保留模板原文，个人简历和家庭情况须逐人核对。",
        "14-短期培训证书：不自动生成。",
        "会议参会名单、人数、票数和签字须按实际情况人工核对。",
    ],
    "预备党员材料": [
        "17-入党志愿书：由本人及有关组织据实填写，不自动生成。",
        "18-接收预备党员会议记录：个人汇报、介绍人意见、政治审查、人数和票数须人工核对。",
        "20-预备党员党委批复：由上级党组织出具，不自动生成。",
    ],
    "转正材料": FORMAL_REMINDERS,
}


def clean(value: Any) -> str:
    if value is None or (isinstance(value, float) and value != value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "nat"} else text


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean(value)
    match = re.search(r"(20\d{2})\D+(\d{1,2})\D+(\d{1,2})", text)
    if not match:
        # 金山文档的“入团时间”常以“YYYY年M月”文本导出；按当月 1 日承载年月信息。
        year_month = re.search(r"(20\d{2})\D+(\d{1,2})", text)
        if not year_month:
            return None
        try:
            return date(int(year_month.group(1)), int(year_month.group(2)), 1)
        except ValueError:
            return None
    try:
        return date(*map(int, match.groups()))
    except ValueError:
        return None


def date_cn(value: Any) -> str:
    parsed = parse_date(value)
    return f"{parsed.year}年{parsed.month}月{parsed.day}日" if parsed else (clean(value) or MISSING)


def date_dot(value: Any) -> str:
    """Excel 表格使用的点分日期格式。"""
    parsed = parse_date(value)
    return f"{parsed.year}.{parsed.month:02d}.{parsed.day:02d}" if parsed else (clean(value) or MISSING)


def date_range_dot(start_value: Any, end_value: Any) -> str:
    start, end = parse_date(start_value), parse_date(end_value)
    if not start or not end:
        return MISSING
    return f"{start.year}.{start.month:02d}.{start.day:02d}-{end.year}.{end.month:02d}.{end.day:02d}"


def date_cn_upper(value: Any) -> str:
    """公文落款使用的中文大写日期，如二〇二六年六月八日。"""
    parsed = parse_date(value)
    if not parsed:
        return clean(value) or MISSING
    digits = "〇一二三四五六七八九"

    def month_or_day(number: int) -> str:
        if number < 10:
            return digits[number]
        if number == 10:
            return "十"
        if number < 20:
            return "十" + digits[number - 10]
        tens, ones = divmod(number, 10)
        return digits[tens] + "十" + (digits[ones] if ones else "")

    year = "".join(digits[int(char)] for char in str(parsed.year))
    return f"{year}年{month_or_day(parsed.month)}月{month_or_day(parsed.day)}日"


def add_one_year(value: Any) -> date | None:
    """转正日期口径：入党日期满一年；2月29日顺延口径落在次年2月28日。"""
    parsed = parse_date(value)
    if not parsed:
        return None
    try:
        return parsed.replace(year=parsed.year + 1)
    except ValueError:
        return parsed.replace(year=parsed.year + 1, day=28)


def formal_membership_date(row: dict[str, Any]) -> date | None:
    """入党时间取接收预备党员会议时间，转正时间为其加一年。"""
    return add_one_year(column_value(row, "转预备会议时间"))


def political_review_date(row: dict[str, Any]) -> date | None:
    """政审报告落款直接读取党员信息表中的政审报告时间。"""
    return parse_date(column_value(row, "政审报告时间"))


def safe_name(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|\r\n]+', "_", text).strip(" .") or "未命名"


def generation_batch_directory(branch_name: str, stage: str, batch: str) -> Path:
    """统一生成“支部/阶段/批次”三级结果目录。"""
    return OUTPUT_DIR / safe_name(branch_name) / safe_name(stage) / safe_name(batch)


def normalize_branch_name(value: Any) -> str:
    """统一保存不带“中共西安交通大学”前缀、以“党支部”结尾的支部名称。"""
    name = clean(value).replace(" ", "")
    if name.startswith("中共西安交通大学"):
        name = name[len("中共西安交通大学"):]
    if name and not name.endswith("党支部"):
        name += "党支部"
    name = LEGACY_BRANCH_NAMES.get(name, name)
    return name


def committee_name_for_branch(branch_name: str) -> str:
    """返回程序内部使用的支委会名称（不含“中共西安交通大学”前缀）。"""
    branch_name = normalize_branch_name(branch_name)
    return branch_name[:-3] + "支部委员会" if branch_name.endswith("党支部") else branch_name + "支部委员会"


def full_committee_name(branch_name: str) -> str:
    return "中共西安交通大学" + committee_name_for_branch(branch_name)


def normalize_college_name(value: Any) -> str:
    """规范学院名称，保留“学院”字样并去除空格。"""
    name = clean(value).replace(" ", "")
    if name and not name.endswith("学院"):
        name += "学院"
    return name


def qualify_branch_name(college_name: str, value: Any) -> str:
    """把支部简称扩展为带学院前缀的正式名称。"""
    branch = normalize_branch_name(value)
    college = normalize_college_name(college_name)
    if not branch or not college:
        return branch
    if branch.startswith(college):
        return branch
    return college + branch


def normalize_alias_values(value: Any) -> list[str]:
    if isinstance(value, str):
        values = re.split(r"[，,、；;\n]+", value)
    elif isinstance(value, (list, tuple, set)):
        values = list(value)
    else:
        values = []
    result: list[str] = []
    seen: set[str] = set()
    for item in values:
        alias = normalize_branch_name(item)
        if alias and alias not in seen:
            result.append(alias)
            seen.add(alias)
    return result


def _legacy_research_branch_names() -> list[str]:
    """读取旧版研究生支部目录，用于首次升级到多学院配置。"""
    settings_file = BRANCH_SETTINGS_FILE if BRANCH_SETTINGS_FILE.exists() else LEGACY_BRANCH_SETTINGS_FILE
    if not settings_file.exists():
        return []
    try:
        data = json.loads(settings_file.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError, TypeError):
        return []
    values = data.get("支部", []) if isinstance(data, dict) else data if isinstance(data, list) else []
    result: list[str] = []
    seen: set[str] = set()
    for value in values:
        name = normalize_branch_name(value)
        if name and name not in seen:
            result.append(name)
            seen.add(name)
    return result


def default_college_catalog() -> list[dict[str, Any]]:
    """建立数学学院默认目录，并迁移旧版研究生支部及其简称。"""
    branches: list[dict[str, Any]] = []
    for full_name, alias in BRANCH_ALIASES.items():
        branches.append({
            "支部名称": normalize_branch_name(full_name),
            "人员类型": "本科",
            "书院": "励志书院",
            "别名": [normalize_branch_name(alias)],
        })
    known = {normalize_branch_name(item["支部名称"]) for item in branches}
    for legacy_name in _legacy_research_branch_names():
        full_name = qualify_branch_name("数学学院", legacy_name)
        if full_name in known:
            continue
        aliases = [] if full_name == legacy_name else [legacy_name]
        branches.append({
            "支部名称": full_name,
            "人员类型": "研究生",
            "书院": "",
            "别名": aliases,
        })
        known.add(full_name)
    return [{
        "学院名称": "数学学院",
        "材料学院名称": "数学与统计学院",
        "默认书院": "励志书院",
        "支部": branches,
    }]


def normalize_college_catalog(values: Any) -> list[dict[str, Any]]:
    """校验并规范学院—支部层级配置。"""
    if isinstance(values, dict):
        values = values.get("学院", [])
    if not isinstance(values, list):
        return []
    colleges: list[dict[str, Any]] = []
    seen_colleges: set[str] = set()
    for item in values:
        if not isinstance(item, dict):
            continue
        college_name = normalize_college_name(item.get("学院名称"))
        if not college_name or college_name in seen_colleges:
            continue
        material_name = normalize_college_name(item.get("材料学院名称") or college_name)
        default_academy = clean(item.get("默认书院"))
        branches: list[dict[str, Any]] = []
        seen_branches: set[str] = set()
        raw_branches = item.get("支部", [])
        if not isinstance(raw_branches, list):
            raw_branches = []
        for raw_branch in raw_branches:
            if isinstance(raw_branch, str):
                raw_branch = {"支部名称": raw_branch, "人员类型": "研究生"}
            if not isinstance(raw_branch, dict):
                continue
            entered_name = normalize_branch_name(raw_branch.get("支部名称"))
            branch_name = qualify_branch_name(college_name, entered_name)
            if not branch_name or branch_name in seen_branches:
                continue
            category = clean(raw_branch.get("人员类型"))
            category = "本科" if category.startswith("本科") else "研究生"
            academy = clean(raw_branch.get("书院")) if category == "本科" else ""
            if category == "本科" and not academy:
                academy = default_academy
            aliases = normalize_alias_values(raw_branch.get("别名", []))
            if entered_name and entered_name != branch_name and entered_name not in aliases:
                aliases.insert(0, entered_name)
            branches.append({
                "支部名称": branch_name,
                "人员类型": category,
                "书院": academy,
                "别名": aliases,
            })
            seen_branches.add(branch_name)
        colleges.append({
            "学院名称": college_name,
            "材料学院名称": material_name,
            "默认书院": default_academy,
            "支部": branches,
        })
        seen_colleges.add(college_name)
    return colleges


def load_college_catalog() -> list[dict[str, Any]]:
    if COLLEGE_SETTINGS_FILE.exists():
        try:
            data = json.loads(COLLEGE_SETTINGS_FILE.read_text(encoding="utf-8-sig"))
            colleges = normalize_college_catalog(data)
            if colleges:
                return colleges
        except (OSError, ValueError, TypeError):
            pass
    return default_college_catalog()


def save_college_catalog(colleges: list[dict[str, Any]]) -> list[dict[str, Any]]:
    normalized = normalize_college_catalog(colleges)
    if not normalized:
        raise ValueError("至少需要保留一个学院。")
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    COLLEGE_SETTINGS_FILE.write_text(
        json.dumps({"版本": 2, "学院": normalized}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return normalized


def configure_college(college: dict[str, Any]) -> None:
    """设置本次生成使用的学院、材料学院全称和默认书院。"""
    global CURRENT_COLLEGE_NAME, MATERIAL_COLLEGE_NAME, CURRENT_ACADEMY_NAME, UNIT_NAME
    CURRENT_COLLEGE_NAME = normalize_college_name(college.get("学院名称")) or "数学学院"
    MATERIAL_COLLEGE_NAME = normalize_college_name(
        college.get("材料学院名称") or CURRENT_COLLEGE_NAME
    )
    CURRENT_ACADEMY_NAME = clean(college.get("默认书院")) or "励志书院"
    UNIT_NAME = CURRENT_ACADEMY_NAME if STUDENT_CATEGORY == "本科" else MATERIAL_COLLEGE_NAME


def college_display_name(college: dict[str, Any]) -> str:
    name = normalize_college_name(college.get("学院名称"))
    material_name = normalize_college_name(college.get("材料学院名称") or name)
    return name if material_name == name else f"{name}（材料中使用：{material_name}）"


def find_branch_record(value: Any, college_name: str | None = None) -> tuple[dict[str, Any], dict[str, Any]] | None:
    """按正式名称或别名查找支部；优先在当前学院中匹配。"""
    normalized = normalize_branch_name(value)
    if not normalized:
        return None
    colleges = load_college_catalog()
    preferred = normalize_college_name(college_name or CURRENT_COLLEGE_NAME)
    colleges.sort(key=lambda college: 0 if college.get("学院名称") == preferred else 1)
    for college in colleges:
        for branch in college.get("支部", []):
            names = {normalize_branch_name(branch.get("支部名称"))}
            names.update(normalize_alias_values(branch.get("别名", [])))
            if normalized in names:
                return college, branch
    return None


def configure_branch_context(branch: dict[str, Any]) -> None:
    """本科支部可以覆盖学院默认书院；研究生始终使用材料学院全称。"""
    global CURRENT_ACADEMY_NAME, UNIT_NAME
    if STUDENT_CATEGORY == "本科":
        CURRENT_ACADEMY_NAME = clean(branch.get("书院")) or CURRENT_ACADEMY_NAME
        UNIT_NAME = CURRENT_ACADEMY_NAME
    else:
        UNIT_NAME = MATERIAL_COLLEGE_NAME


def committee_suffix_name(committee_name: str) -> str:
    """去掉本科或研究生培养单位前缀，只保留支部简称。"""
    result = committee_name
    prefixes = (
        CURRENT_COLLEGE_NAME + CURRENT_ACADEMY_NAME,
        MATERIAL_COLLEGE_NAME,
        CURRENT_COLLEGE_NAME,
        CURRENT_ACADEMY_NAME,
        "数学学院励志书院",
        "数学与统计学院",
    )
    for prefix in prefixes:
        if result.startswith(prefix):
            result = result[len(prefix):]
            break
    return result.replace("支部委员会", "", 1)


def is_undergraduate_branch(branch_name: str) -> bool:
    """按学院—支部目录判断支部属于本科还是研究生。"""
    record = find_branch_record(branch_name)
    if record is not None:
        return record[1].get("人员类型") == "本科"
    normalized = normalize_branch_name(branch_name)
    undergraduate_names = {normalize_branch_name(name) for name in BRANCHES}
    undergraduate_names.update(normalize_branch_name(name) for name in BRANCH_ALIASES.values())
    return normalized in undergraduate_names


def load_branch_settings() -> tuple[list[str], set[str]]:
    """读取有序研究生支部目录和从支委表中隐藏的支部。"""
    settings_file = BRANCH_SETTINGS_FILE if BRANCH_SETTINGS_FILE.exists() else LEGACY_BRANCH_SETTINGS_FILE
    if not settings_file.exists():
        return [], set()
    try:
        data = json.loads(settings_file.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError, TypeError):
        return [], set()
    if isinstance(data, dict) and isinstance(data.get("支部"), list):
        names = data["支部"]
        hidden_values = data.get("隐藏支部", [])
    elif isinstance(data, list):
        names = data
        hidden_values = []
    else:
        names = []
        hidden_values = []
    result: list[str] = []
    seen: set[str] = set()
    for value in names:
        name = normalize_branch_name(value)
        if name and not is_undergraduate_branch(name) and name not in seen:
            result.append(name)
            seen.add(name)
    hidden = {
        normalize_branch_name(value) for value in hidden_values
        if normalize_branch_name(value) and not is_undergraduate_branch(value)
    }
    return result, hidden


def discover_other_branches() -> list[str]:
    """读取支委信息表中除数一、数二、数试外的支部，保持表格首次出现顺序。"""
    if not BRANCH_INFO_FILE.exists():
        return []
    try:
        rows = read_rows(BRANCH_INFO_FILE)
    except Exception:
        return []
    result: list[str] = []
    seen: set[str] = set()
    for row in rows:
        name = normalize_branch_name(row.get("支部名称"))
        if name and not is_undergraduate_branch(name) and name not in seen:
            result.append(name)
            seen.add(name)
    return result


def load_other_branch_catalog() -> list[str]:
    """兼容旧调用：返回当前学院的研究生支部正式名称。"""
    for college in load_college_catalog():
        if college.get("学院名称") == CURRENT_COLLEGE_NAME:
            return [
                branch["支部名称"] for branch in college.get("支部", [])
                if branch.get("人员类型") == "研究生"
            ]
    return []


def save_other_branch_catalog(branch_names: list[str]) -> list[str]:
    """保存研究生支部目录顺序；删除支委表支部时记录为隐藏，避免再次自动出现。"""
    normalized: list[str] = []
    seen: set[str] = set()
    for value in branch_names:
        name = normalize_branch_name(value)
        if not name or is_undergraduate_branch(name) or name in seen:
            continue
        normalized.append(name)
        seen.add(name)
    _configured, previous_hidden = load_branch_settings()
    hidden = {name for name in previous_hidden if name not in seen}
    hidden.update(name for name in discover_other_branches() if name not in seen)
    payload = {"支部": normalized, "隐藏支部": sorted(hidden)}
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    BRANCH_SETTINGS_FILE.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return normalized


def load_custom_branches() -> dict[str, str]:
    """兼容旧调用：以有序字典形式返回研究生支部目录。"""
    return {name: committee_name_for_branch(name) for name in load_other_branch_catalog()}


def save_custom_branches(branches: dict[str, str]) -> None:
    save_other_branch_catalog(list(branches))


def add_branch(branch_name: str, category: str | None = None,
               academy: str = "", aliases: Any = None) -> tuple[str, str]:
    """向当前学院新增党支部，返回正式支部名称和完整支委会名称。"""
    name = qualify_branch_name(CURRENT_COLLEGE_NAME, branch_name)
    if not name:
        raise ValueError("党支部名称不能为空。")
    colleges = load_college_catalog()
    for college in colleges:
        if college.get("学院名称") != CURRENT_COLLEGE_NAME:
            continue
        if not any(branch.get("支部名称") == name for branch in college.get("支部", [])):
            college.setdefault("支部", []).append({
                "支部名称": name,
                "人员类型": category or STUDENT_CATEGORY,
                "书院": clean(academy) if (category or STUDENT_CATEGORY) == "本科" else "",
                "别名": normalize_alias_values(aliases),
            })
        save_college_catalog(colleges)
        break
    return name, full_committee_name(name)


def available_branches() -> dict[str, str]:
    """返回当前学院中与本次人员类型一致的支部。"""
    for college in load_college_catalog():
        if college.get("学院名称") != CURRENT_COLLEGE_NAME:
            continue
        return {
            branch["支部名称"]: committee_name_for_branch(branch["支部名称"])
            for branch in college.get("支部", [])
            if branch.get("人员类型") == STUDENT_CATEGORY
        }
    return {}


def branch_lookup_candidates(branch_name: str) -> set[str]:
    normalized = normalize_branch_name(branch_name)
    candidates = {normalized}
    record = find_branch_record(normalized)
    if record is not None:
        _college, branch = record
        candidates.add(normalize_branch_name(branch.get("支部名称")))
        candidates.update(normalize_alias_values(branch.get("别名", [])))
    return candidates


def is_member_data_file(path: Path) -> bool:
    """支委任期表只作为配置来源，不出现在党员信息文件选择列表中。"""
    try:
        return path.resolve() != BRANCH_INFO_FILE.resolve()
    except OSError:
        return path.name != BRANCH_INFO_FILE.name


def _worksheet_rows(sheet) -> list[dict[str, Any]]:
    values = list(sheet.iter_rows(values_only=True))
    if not values:
        return []
    headers = normalize_contact_headers(normalize_history_headers(values[0]))
    return [dict(zip(headers, row)) for row in values[1:] if any(clean(v) for v in row)]


def read_rows(path: Path, sheet_name: str | None = None) -> list[dict[str, Any]]:
    if path.suffix.lower() in {".xlsx", ".xls"}:
        try:
            import openpyxl
        except ImportError:
            print("读取 Excel 需要 openpyxl。请执行：python -m pip install openpyxl")
            raise SystemExit(1)
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            if sheet_name:
                if sheet_name not in workbook.sheetnames:
                    raise ValueError(f"Excel 中未找到工作表：{sheet_name}")
                sheet = workbook[sheet_name]
            else:
                sheet = workbook.active
            return _worksheet_rows(sheet)
        finally:
            workbook.close()
    if path.suffix.lower() == ".csv":
        for encoding in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                with path.open("r", encoding=encoding, newline="") as file:
                    reader = csv.reader(file)
                    headers = normalize_contact_headers(normalize_history_headers(next(reader, [])))
                    return [dict(zip(headers, values)) for values in reader
                            if any(clean(value) for value in values)]
            except UnicodeDecodeError:
                continue
    raise ValueError("仅支持 .xlsx、.xls 或 .csv 文件")


def _find_sheet_name(sheet_names: list[str], candidates: tuple[str, ...]) -> str | None:
    for candidate in candidates:
        if candidate in sheet_names:
            return candidate
    for sheet_name in sheet_names:
        if any(candidate in sheet_name for candidate in candidates):
            return sheet_name
    return None


def _merge_person_rows(base_rows: list[dict[str, Any]], detail_rows: list[dict[str, Any]]) -> None:
    """按姓名把个人补充表字段填入主表；主表已有值不被覆盖。"""
    detail_by_name: dict[str, dict[str, Any]] = {}
    for detail in detail_rows:
        name = clean(column_value(detail, "姓名"))
        if name and name not in detail_by_name:
            detail_by_name[name] = detail
    for row in base_rows:
        detail = detail_by_name.get(clean(column_value(row, "姓名")))
        if not detail:
            continue
        for header, value in detail.items():
            if header and clean(value) and not clean(row.get(header)):
                row[header] = value


def _apply_batch_timeline(
    rows: list[dict[str, Any]],
    flow_rows: list[dict[str, Any]],
    batch_field: str,
    field_map: dict[str, str],
) -> None:
    """把流程梳理表中的批次级日期写入该批次每名人员。"""
    flow_by_batch = {
        clean(flow.get("批次")): flow
        for flow in flow_rows
        if clean(flow.get("批次"))
    }
    for row in rows:
        batch = clean(column_value(row, batch_field))
        flow = flow_by_batch.get(batch)
        if not flow:
            continue
        for source_header, target_field in field_map.items():
            value = flow.get(source_header)
            if clean(value):
                row[target_field] = value


def read_party_member_rows(path: Path) -> list[dict[str, Any]]:
    """读取新版多工作表党员信息，并合并个人字段与两类批次时间流程。"""
    if path.suffix.lower() == ".csv":
        return read_rows(path)
    try:
        import openpyxl
    except ImportError:
        print("读取 Excel 需要 openpyxl。请执行：python -m pip install openpyxl")
        raise SystemExit(1)

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return _read_member_workbook(workbook)
    finally:
        workbook.close()


def _read_member_workbook(workbook) -> list[dict[str, Any]]:
    sheet_names = list(workbook.sheetnames)
    base_sheet_name = find_main_sheet(sheet_names)
    if base_sheet_name is None:
        return []

    base_sheet = workbook[base_sheet_name]
    rows = [
        row for row in _worksheet_rows(base_sheet)
        if clean(column_value(row, "姓名"))
    ]
    if not rows:
        return []

    detail_name = _find_sheet_name(sheet_names, ("党员信息收集表",))
    if detail_name and detail_name != base_sheet.title:
        _merge_person_rows(rows, _worksheet_rows(workbook[detail_name]))

    active_flow_name = _find_sheet_name(
        sheet_names, ("积极分子时间流程梳理", "积极分子时间流程整理")
    )
    if active_flow_name:
        _apply_batch_timeline(
            rows,
            _worksheet_rows(workbook[active_flow_name]),
            ACTIVE_BATCH_COLUMN,
            {
                "入党申请书时间": "递交入党申请书时间",
                "谈话记录时间": "谈话时间",
                "推荐登记表时间": "推荐登记表时间",
                "积极分子会议记录时间": "积极分子会议时间",
                "积极分子备案报告时间": "积极分子备案报告时间",
                "积极分子批复时间": "积极分子批复时间",
            },
        )
    else:
        print("提醒：未找到‘积极分子时间流程梳理’工作表，将使用个人补充表中已有日期。")

    development_flow_name = _find_sheet_name(
        sheet_names, ("党员发展时间流程梳理", "党员发展时间流程整理")
    )
    if development_flow_name:
        _apply_batch_timeline(
            rows,
            _worksheet_rows(workbook[development_flow_name]),
            DEVELOPMENT_BATCH_COLUMN,
            {
                "发展对象会议时间": "发展对象会议时间",
                **{alias: "发展对象公示时间" for alias in DATE_ALIASES},
                "发展对象备案报告时间": "发展对象备案报告时间",
                "发展对象批复": "发展对象批复时间",
                "集中培训开始时间": "短期集中培训开始时间",
                "集中培训结束时间": "短期集中培训结束时间",
                "政审报告时间": "政审报告时间",
                "预审请示时间": "预审请示时间",
                "预审批复时间": "预审批复时间",
                "转预备会议时间": "转预备会议时间",
                "转预备请示时间": "转预备请示时间",
                "转预备党委批复时间": "转预备党委批复时间",
                "转正时间": "转正时间",
                "群众意见表时间": "群众意见表时间",
                "转正会议时间": "转正会议时间",
                "转正请示时间": "转正请示时间",
                "转正公示时间": "转正公示时间",
                "转正党委批复时间": "转正党委批复时间",
            },
        )
    else:
        print("提醒：未找到‘党员发展时间流程梳理/整理’工作表，将使用个人补充表中已有日期。")

    print(
        f"\n已读取人员主表‘{base_sheet.title}’共 {len(rows)} 人；"
        f"批次时间已从流程梳理工作表合并。"
    )
    return rows


def column_value(row: dict[str, Any], field: str) -> Any:
    aliases = FIELDS.get(field, [field])
    for alias in aliases:
        if alias in row:
            return row[alias]
    # 历任联系人必须按日期选择，旧列名不可模糊命中“1-1”或“2-1”。
    if field in {"培养联系人1", "培养联系人2", "发展对象公示时间"}:
        return ""
    for header, value in row.items():
        if field == "班级" and ("原班级" in clean(header) or "截止" in clean(header)):
            continue
        if any(alias in clean(header) for alias in aliases):
            return value
    return ""


def material_class(row: dict[str, Any], when: Any, material: str, issues: list[str]) -> str:
    """各份材料以其对应日期取班级；历史数据有歧义时保留待补充。"""
    value, warnings = resolve_class(row, when, column_value(row, "班级"), parse_date)
    name = clean(column_value(row, "姓名")) or MISSING
    issues.extend(f"{name}（{material}，班级）：{warning}" for warning in warnings)
    return value or MISSING


def material_contacts(row: dict[str, Any], when: Any, material: str,
                      issues: list[str]) -> tuple[str, str]:
    contacts, warnings = resolve_contacts(row, when, parse_date)
    name = clean(column_value(row, "姓名")) or MISSING
    issues.extend(f"{name}（{material}，培养联系人）：{warning}" for warning in warnings)
    return tuple(value or MISSING for value in contacts)


def infer_enrollment(row: dict[str, Any]) -> str:
    direct = clean(column_value(row, "入学年份"))
    if direct:
        match = re.search(r"(20\d{2})", direct)
        return match.group(1) if match else direct
    for field in ("年级", "学号", "班级"):
        match = re.search(r"(20\d{2})", clean(column_value(row, field)))
        if match:
            return match.group(1)
    return MISSING


def choose(options: list[str], title: str) -> str:
    print(f"\n{title}")
    for number, option in enumerate(options, 1):
        print(f"  {number}. {option}")
    while True:
        value = input("请输入序号（0 取消）：").strip()
        if value == "0":
            raise KeyboardInterrupt
        if value.isdigit() and 1 <= int(value) <= len(options):
            return options[int(value) - 1]
        print("输入无效，请重新输入。")


def required_input(label: str) -> str:
    while True:
        value = input(label).strip()
        if value:
            return value
        print("此项不能为空；如暂未明确，请输入“待补充”。")


def choose_college() -> dict[str, Any]:
    colleges = load_college_catalog()
    if not colleges:
        raise ValueError("学院与支部目录为空，请先在主界面中增加学院。")
    display_map = {college_display_name(college): college for college in colleges}
    selected = choose(list(display_map), "请选择本次办理学院：")
    college = display_map[selected]
    configure_college(college)
    return college


def choose_branch() -> tuple[str, str]:
    """从当前学院中选择与人员类型一致的支部，也允许临时新增。"""
    add_option = "＋ 新增党支部"
    while True:
        branches = available_branches()
        options = list(branches)
        options.append(add_option)
        selected = choose(options, "请选择党支部名称：")
        if selected != add_option:
            record = find_branch_record(selected, CURRENT_COLLEGE_NAME)
            if record is not None:
                configure_branch_context(record[1])
            return selected, branches[selected]
        while True:
            raw_name = required_input("请输入党支部名称：")
            branch_name = qualify_branch_name(CURRENT_COLLEGE_NAME, raw_name)
            committee_full = full_committee_name(branch_name)
            confirmation = choose(
                ["确认并保存", "重新填写"],
                f"请确认名称：\n学院：{CURRENT_COLLEGE_NAME}\n党支部：{branch_name}\n支部委员会：{committee_full}",
            )
            if confirmation == "确认并保存":
                add_branch(
                    branch_name,
                    category=STUDENT_CATEGORY,
                    academy=CURRENT_ACADEMY_NAME if STUDENT_CATEGORY == "本科" else "",
                )
                record = find_branch_record(branch_name, CURRENT_COLLEGE_NAME)
                if record is not None:
                    configure_branch_context(record[1])
                print(f"已保存党支部：{branch_name}\n对应支部委员会：{committee_full}")
                break


def canonical_branch_name(value: Any) -> str:
    """把党员信息表中的支部简称转换成当前学院的正式党支部名称。"""
    normalized = normalize_branch_name(value)
    if not normalized:
        return ""
    record = find_branch_record(normalized, CURRENT_COLLEGE_NAME)
    if record is not None:
        return normalize_branch_name(record[1].get("支部名称"))
    return normalized


def group_rows_by_person_branch(rows: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    """按每个人的“支部”字段分组；仅对缺失支部的人员询问一次备用支部。"""
    groups: dict[str, list[dict[str, Any]]] = {}
    missing: list[dict[str, Any]] = []
    mismatched: list[str] = []
    for row in rows:
        branch_name = canonical_branch_name(column_value(row, "支部"))
        if not branch_name:
            missing.append(row)
            continue
        undergraduate = is_undergraduate_branch(branch_name)
        if STUDENT_CATEGORY == "本科" and not undergraduate:
            mismatched.append(f"{clean(column_value(row, '姓名'))}（{branch_name}）")
            continue
        if STUDENT_CATEGORY == "研究生" and undergraduate:
            mismatched.append(f"{clean(column_value(row, '姓名'))}（{branch_name}）")
            continue
        groups.setdefault(branch_name, []).append(row)

    if mismatched:
        category = "本科生固定三支部" if STUDENT_CATEGORY == "本科" else "研究生其他支部"
        raise ValueError(
            f"以下人员的支部与当前选择的人员类型不一致（当前应为{category}）："
            + "、".join(mismatched)
        )

    if missing:
        names = "、".join(clean(column_value(row, "姓名")) or "未命名" for row in missing)
        print(f"\n以下人员的“支部”字段为空：{names}")
        branch_name, _committee_name = choose_branch()
        print(f"上述人员本次临时按“{branch_name}”生成；请随后在 Excel 中补齐“支部”字段。")
        groups.setdefault(branch_name, []).extend(missing)

    return groups


def filter_rows_for_selected_branch(
    rows: list[dict[str, Any]], selected_branch: str
) -> list[dict[str, Any]]:
    """按用户选定支部筛选党员；Excel 的支部列用于筛选和校验。"""
    selected_name = canonical_branch_name(selected_branch)
    matched: list[dict[str, Any]] = []
    missing_names: list[str] = []
    branches_in_file: list[str] = []
    seen_branches: set[str] = set()

    for row in rows:
        name = clean(column_value(row, "姓名"))
        if not name:
            continue
        person_branch = canonical_branch_name(column_value(row, "支部"))
        if not person_branch:
            missing_names.append(name)
            continue
        if person_branch not in seen_branches:
            branches_in_file.append(person_branch)
            seen_branches.add(person_branch)
        if person_branch == selected_name:
            matched.append(row)

    if not branches_in_file:
        print(
            "\n党员信息表中没有可识别的‘支部’信息，本次将全部人员临时按所选支部生成；"
            "请尽快补齐 Excel 的‘支部’列。"
        )
        return [row for row in rows if clean(column_value(row, "姓名"))]

    if missing_names:
        print(
            "\n以下人员因‘支部’字段为空，本次不会生成："
            + "、".join(missing_names)
            + "。请补齐后重新运行。"
        )

    if matched:
        print(f"\n已按所选支部筛选：{selected_name}（{len(matched)}人）。")
    else:
        available = "、".join(branches_in_file)
        print(f"\n党员信息表中没有属于‘{selected_name}’的人员。表内现有支部：{available}")
    return matched


def read_branch_committee_roster(branch_name: str) -> list[dict[str, Any]]:
    """从“各支部信息”表读取所选党支部的历届支委；截止时间空白表示在任。"""
    if not BRANCH_INFO_FILE.exists():
        return []
    rows = read_rows(BRANCH_INFO_FILE)
    required_headers = {"支部名称", "书记", "组织委员", "宣传委员", "任期开始时间", "任期结束时间"}
    headers = set(rows[0]) if rows else set()
    missing_headers = sorted(required_headers - headers)
    if missing_headers:
        raise ValueError("支委信息表缺少列：" + "、".join(missing_headers))

    candidates = branch_lookup_candidates(branch_name)
    roster: list[dict[str, Any]] = []
    for row in rows:
        row_branch = normalize_branch_name(row.get("支部名称"))
        if row_branch not in candidates:
            continue
        start = parse_date(row.get("任期开始时间"))
        if not start:
            continue
        organization = clean(row.get("组织委员")) or MISSING
        other = clean(row.get("副书记/纪检委员"))
        if other == organization:
            other = ""
        roster.append({
            "开始": start,
            "截止": parse_date(row.get("任期结束时间")),
            "书记": clean(row.get("书记")) or MISSING,
            "组织委员": organization,
            "宣传委员": clean(row.get("宣传委员")) or MISSING,
            "其他委员": other,
        })
    # 新一届优先，解决源表中“上一届截止日=下一届开始日”的交界日期。
    roster.sort(key=lambda item: item["开始"], reverse=True)
    return roster


def load_or_ask_committee_roster(branch_name: str, first_material_date: date) -> list[dict[str, Any]]:
    """优先使用支委信息表；未找到所选支部时才退回人工录入。"""
    try:
        roster = read_branch_committee_roster(branch_name)
    except Exception as exc:
        print(f"\n读取支委信息表失败：{exc}\n将改为人工录入支委任期。")
        roster = []
    if not roster:
        print(f"\n支委信息表中未找到“{branch_name}”，将改为人工录入支委任期。")
        return ask_committee_roster(first_material_date)

    print(f"\n已从 {BRANCH_INFO_FILE.name} 读取 {len(roster)} 届支委：")
    for item in sorted(roster, key=lambda value: value["开始"]):
        period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
        print(
            f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；"
            f"组织委员 {item['组织委员']}；宣传委员 {item['宣传委员']}；"
            f"其他委员 {item['其他委员'] or '无'}"
        )
    return roster


def ask_committee_roster(first_talk_date: date) -> list[dict[str, Any]]:
    """从本批次最早材料日期起录入每届支委，下一届从上届截止日的次日生效。"""
    roster: list[dict[str, Any]] = []
    start = first_talk_date
    print("\n支委任期信息")
    print(f"本批次最早材料日期：{date_cn(first_talk_date)}。请录入该日有效的支委。")
    while True:
        print(f"\n任期开始：{date_cn(start)}")
        committee = {
            "开始": start,
            "书记": required_input("支部书记："),
            "组织委员": required_input("组织委员："),
            "宣传委员": required_input("宣传委员："),
            "其他委员": input("其他委员（多个姓名/职务以顿号或逗号分隔；可直接回车）：").strip(),
        }
        while True:
            end_text = input("该届任期截止（YYYY-MM-DD；如仍在任，输入“至今”）：").strip()
            if end_text == "至今":
                committee["截止"] = None
                roster.append(committee)
                return roster
            end = parse_date(end_text)
            if end and end >= start:
                committee["截止"] = end
                roster.append(committee)
                start = end + timedelta(days=1)
                break
            print("日期格式不正确，或早于本届任期开始日，请重新输入。")


def committee_at(roster: list[dict[str, Any]], when: date | None) -> dict[str, Any] | None:
    if when is None:
        return None
    for committee in roster:
        end = committee["截止"]
        if committee["开始"] <= when and (end is None or when <= end):
            return committee
    return None


def committee_member_names(committee: dict[str, Any]) -> list[str]:
    """按书记、组织委员、宣传委员、其他委员顺序返回去重后的当届支委。"""
    candidates = [
        clean(committee.get("书记")),
        clean(committee.get("组织委员")),
        clean(committee.get("宣传委员")),
    ]
    candidates.extend(
        name.strip()
        for name in re.split(r"[、,，;；/]+", clean(committee.get("其他委员")))
        if name.strip()
    )
    result = []
    for name in candidates:
        if name and name not in result:
            result.append(name)
    return result


def set_paragraph(paragraph, text: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def remove_paragraph(paragraph) -> None:
    parent = paragraph._element.getparent()
    if parent is not None:
        parent.remove(paragraph._element)


def template_usable(path: Path) -> bool:
    return path.exists() and path.is_file() and path.stat().st_size > 0


def find_paragraph(document, marker: str):
    """在原模板中按固定文字定位段落，而不是依赖会变动的段落序号。"""
    for paragraph in document.paragraphs:
        if marker in paragraph.text:
            return paragraph
    raise ValueError(f"模板中未找到“{marker}”对应段落。")


def replace_across_runs(paragraph, old: str, new: str) -> bool:
    """跨 Word 多个文字运行替换内容，保留段落、制表位和其余运行格式。"""
    combined = "".join(run.text for run in paragraph.runs)
    start = combined.find(old)
    if start < 0:
        return False
    end = start + len(old)
    offset = 0
    start_run = end_run = None
    for index, run in enumerate(paragraph.runs):
        next_offset = offset + len(run.text)
        if start_run is None and offset <= start < next_offset:
            start_run = index
        if offset < end <= next_offset:
            end_run = index
            break
        offset = next_offset
    if start_run is None or end_run is None:
        return False
    before = combined[:start]
    after = combined[end:]
    # 计算替换边界在首、尾运行中的位置；中间运行清空但不删除，避免改变版式。
    cursor = 0
    for index, run in enumerate(paragraph.runs):
        length = len(run.text)
        if index == start_run:
            left = start - cursor
            if start_run == end_run:
                right = end - cursor
                run.text = run.text[:left] + new + run.text[right:]
            else:
                run.text = run.text[:left] + new
        elif start_run < index < end_run:
            run.text = ""
        elif index == end_run and start_run != end_run:
            right = end - cursor
            run.text = run.text[right:]
        cursor += length
    return True


def remove_instruction_paragraphs(document) -> None:
    """删除仅供填表人阅读的模板说明，不影响生成材料的正文。"""
    exact_markers = (
        "党员推荐一栏不填",
        "群团组织推荐的团支部书记签名需要",
        "时间由组织部统一规定",
        "其他方式、备注栏不填",
        "参加会议人员为当届",
        "(时间在会议记录之后)",
        "（时间在会议记录之后）",
        "（此处日期大写）",
        "※该材料由党支部留存",
    )
    for paragraph in list(document.paragraphs):
        text = paragraph.text.strip()
        if text.startswith(("要求：", "注：")) or text.startswith(exact_markers):
            paragraph._element.getparent().remove(paragraph._element)


def reserve_signature_space(document) -> None:
    """整理打印签字区：删除框注、缩短留白，并移除签字位置边框。"""
    instruction_markers = (
        "（签名）", "(签名)", "（书记签名）", "(书记签名)",
        "（当时书记签名）", "(当时书记签名)",
        "（当时团支书签字）", "(当时团支书签字)",
    )

    def remove_border(paragraph) -> None:
        p_pr = paragraph._p.get_or_add_pPr()
        p_borders = p_pr.find(qn("w:pBdr"))
        if p_borders is not None:
            p_pr.remove(p_borders)
        parent = paragraph._p.getparent()
        if parent is not None and parent.tag == qn("w:tc"):
            tc_pr = parent.get_or_add_tcPr()
            tc_borders = tc_pr.find(qn("w:tcBorders"))
            if tc_borders is not None:
                tc_pr.remove(tc_borders)

    def trim_trailing_space(paragraph) -> None:
        for run in reversed(paragraph.runs):
            stripped = run.text.rstrip(" \t　")
            if stripped != run.text:
                run.text = stripped
            if run.text:
                break

    def visit(paragraphs, tables) -> None:
        for paragraph in paragraphs:
            for marker in instruction_markers:
                while replace_across_runs(paragraph, marker, ""):
                    pass
            text = paragraph.text.strip()
            if any(label in text for label in ("签名", "谈话人：", "谈话人:", "书记：", "书记:")):
                trim_trailing_space(paragraph)
                if paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                    paragraph.paragraph_format.right_indent = Cm(2)
                else:
                    paragraph.paragraph_format.right_indent = Cm(0)
                remove_border(paragraph)
        for table in tables:
            seen_cells = set()
            for row in table.rows:
                for cell in row.cells:
                    # lxml 单元格元素本身可哈希。不能使用 id(cell._tc)，因为属性代理对象
                    # 可能很快被回收并复用 id，导致后续真实单元格被误判为已处理。
                    key = cell._tc
                    if key in seen_cells:
                        continue
                    seen_cells.add(key)
                    visit(cell.paragraphs, cell.tables)

    for section in document.sections:
        visit(section.header.paragraphs, section.header.tables)
        visit(section.footer.paragraphs, section.footer.tables)
    visit(document.paragraphs, document.tables)


def organization_text_replacements() -> tuple[tuple[str, str], ...]:
    """把数学学院模板中的组织名称映射到本次选择的学院、书院。"""
    if STUDENT_CATEGORY == "研究生":
        raw = (
            ("数学学院励志书院", MATERIAL_COLLEGE_NAME),
            ("西安交通大学励志书院", f"西安交通大学{MATERIAL_COLLEGE_NAME}"),
            ("数学与统计学院", MATERIAL_COLLEGE_NAME),
            ("数学学院", CURRENT_COLLEGE_NAME),
            ("励志书院", MATERIAL_COLLEGE_NAME),
            ("书院", "学院"),
        )
    else:
        raw = (
            ("数学学院励志书院", CURRENT_COLLEGE_NAME + CURRENT_ACADEMY_NAME),
            ("数学与统计学院", MATERIAL_COLLEGE_NAME),
            ("数学学院", CURRENT_COLLEGE_NAME),
            ("励志书院", CURRENT_ACADEMY_NAME),
        )
    return tuple((old, new) for old, new in raw if old != new)


def replace_organization_text(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    for old, new in organization_text_replacements():
        value = value.replace(old, new)
    return value


def replace_student_unit_text(document) -> None:
    """按本次学院、人员类型和书院统一替换模板中的组织称谓。"""
    replacements = organization_text_replacements()

    def visit(paragraphs, tables) -> None:
        for paragraph in paragraphs:
            for old, new in replacements:
                while replace_across_runs(paragraph, old, new):
                    pass
        for table in tables:
            seen_cells = set()
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    visit(cell.paragraphs, cell.tables)

    visit(document.paragraphs, document.tables)
    for section in document.sections:
        for part in (section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header,
                     section.even_page_footer):
            visit(part.paragraphs, part.tables)


def replace_workbook_organization_text(workbook) -> None:
    """替换 Excel 模板中残留的数学学院、数学与统计学院和励志书院称谓。"""
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = replace_organization_text(cell.value)


def set_all_text_black(document) -> None:
    replace_student_unit_text(document)

    def color_paragraphs(paragraphs) -> None:
        for paragraph in paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor(0, 0, 0)

    def color_tables(tables) -> None:
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    color_paragraphs(cell.paragraphs)
                    color_tables(cell.tables)

    color_paragraphs(document.paragraphs)
    color_tables(document.tables)
    for section in document.sections:
        for part in (section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header,
                     section.even_page_footer):
            color_paragraphs(part.paragraphs)
            color_tables(part.tables)


def build_talk_record(row: dict[str, Any], committee: dict[str, Any], committee_name: str,
                      destination: Path) -> list[str]:
    document = Document(TALK_TEMPLATE)
    name = clean(column_value(row, "姓名"))
    talk_date = date_cn(column_value(row, "谈话时间"))
    application_date = date_cn(column_value(row, "递交入党申请书时间"))
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    native = clean(column_value(row, "籍贯")) or MISSING
    born = date_cn(column_value(row, "出生日期"))
    enrollment = infer_enrollment(row)
    secretary = committee["书记"]

    # 当前模板的标题、日期和正文被拆为多个运行，必须按固定文字定点替换。
    title = find_paragraph(document, "同入党申请人")
    branch_suffix = committee_suffix_name(committee_name)
    if not replace_across_runs(title, "xxx", branch_suffix):
        raise ValueError("谈话记录标题中未找到支部名称占位符。")
    if not replace_across_runs(title, "xxx", name):
        raise ValueError("谈话记录标题中未找到姓名占位符。")

    time_line = find_paragraph(document, "谈话时间：")
    replace_across_runs(time_line, "xxxx年xx月xx日", talk_date)
    interviewer_line = find_paragraph(document, "谈话人姓名：")
    replace_across_runs(interviewer_line, "xxx（谈话时间当时书记）", secretary)
    personal_line = find_paragraph(document, "申请人）")
    set_paragraph(personal_line, (
        f"{name}，{sex}，{nation}，高中学历，{native}人，{born}出生，"
        f"{enrollment}年至今就读于西安交通大学。该同志于{application_date}提出入党申请。"
    ))
    directive = find_paragraph(document, "受党组织指派")
    set_paragraph(directive, f"受党组织指派，{talk_date}本人与{name}同志进行了谈话。")
    signature = find_paragraph(document, "谈话人：")
    set_paragraph(signature, "谈话人：")
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)

    missing = []
    for label, value in (("谈话时间", talk_date), ("递交入党申请书时间", application_date),
                         ("性别", sex), ("民族", nation), ("籍贯", native),
                         ("出生日期", born), ("支部书记", secretary)):
        if value == MISSING:
            missing.append(label)
    return missing


def remove_trailing_blank_paragraphs(document) -> int:
    """只清理正文末尾的空段落；保留正文内留白、节设置及非文字对象。"""
    body = document.element.body
    removed = 0
    for element in reversed(list(body)):
        if element.tag == qn("w:sectPr"):
            continue
        if element.tag != qn("w:p"):
            break
        # 节分隔、编号、书签、图片、域等不能按空白段落删除。
        if element.xpath("./w:pPr/w:sectPr | ./w:pPr/w:numPr"):
            break
        blank = True
        for child in element:
            if child.tag == qn("w:pPr"):
                continue
            if child.tag != qn("w:r"):
                blank = False
                break
            for item in child:
                if item.tag == qn("w:rPr"):
                    continue
                if item.tag not in {qn(tag) for tag in (
                    "w:t", "w:tab", "w:br", "w:cr", "w:lastRenderedPageBreak"
                )} or (item.text or "").strip():
                    blank = False
                    break
            if not blank:
                break
        if not blank:
            break
        body.remove(element)
        removed += 1
    return removed


def build_active_member_meeting(row: dict[str, Any], committee: dict[str, Any],
                                committee_name: str, destination: Path) -> list[str]:
    """为一名入党积极分子生成一份独立的支委会会议记录。"""
    document = Document(ACTIVE_MEETING_TEMPLATE)
    paragraphs = document.paragraphs
    if len(paragraphs) < 26:
        raise ValueError("积极分子会议记录模板结构异常。")
    name = clean(column_value(row, "姓名")) or MISSING
    meeting_date = date_cn(column_value(row, "积极分子会议时间"))
    members = committee_member_names(committee)
    committee_count = len(members)
    set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}关于确定{name}同志为入党积极分子的会议记录")
    set_paragraph(paragraphs[2], f"会议时间：{meeting_date}\t会议地点：{UNIT_NAME}星空间")
    set_paragraph(paragraphs[3], f"应参加人数：{committee_count}人\t实到人数：{committee_count}人")
    set_paragraph(paragraphs[4], "参会人：" + "、".join(members))
    set_paragraph(paragraphs[5], f"会议主持人：{committee['书记']}\t会议记录人：{committee['组织委员']}")
    set_paragraph(paragraphs[17], f"中共西安交通大学{committee_name}")
    set_paragraph(paragraphs[18], meeting_date)

    # 一人一份材料，正文中的“xxx等同志”全部改成本人，不再附批次名单。
    for paragraph in list(document.paragraphs):
        for marker in ("xxx等同志", "xx等同志", "xxx等", "xx等"):
            while replace_across_runs(paragraph, marker, f"{name}同志" if marker.endswith("同志") else name):
                pass
        while replace_across_runs(paragraph, "xxx", name):
            pass

    other_members = [name for name in members if name != clean(committee.get("书记"))]
    speech_paragraphs = paragraphs[11:14]
    for index, paragraph in enumerate(speech_paragraphs):
        if index < len(other_members):
            replace_across_runs(paragraph, f"支委{index + 1}（修改名字）", other_members[index])
        else:
            remove_paragraph(paragraph)

    # 删除正文中的“附名单”提示，以及文末整段积极分子名单和填写要求。
    remove_paragraph(paragraphs[15])
    for paragraph in paragraphs[24:]:
        remove_paragraph(paragraph)
    remove_instruction_paragraphs(document)
    # 原附件名单删除后，日期后仍留有五个空段落，会把空白内容挤到下一页。
    # 仅在这份会议记录中清理文末空段落，不调整字号、行距或签字区。
    remove_trailing_blank_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    warnings = []
    if name == MISSING:
        warnings.append("姓名缺失。")
    if meeting_date == MISSING:
        warnings.append("积极分子会议时间缺失。")
    return warnings


def format_year_month(value: Any) -> str:
    parsed = parse_date(value)
    return f"{parsed.year}年{parsed.month}月" if parsed else MISSING


def unique_cells(row) -> list[Any]:
    seen = set()
    result = []
    for cell in row.cells:
        key = cell._tc.getroottree().getpath(cell._tc)
        if key not in seen:
            seen.add(key)
            result.append(cell)
    return result


def replace_in_cell(cell, old: str, new: str) -> bool:
    changed = False
    for paragraph in cell.paragraphs:
        while replace_across_runs(paragraph, old, new):
            changed = True
    return changed


def build_recommendation_form(row: dict[str, Any], destination: Path) -> list[str]:
    """按原表格版式填写可从党员信息表取得的基本信息，保留签字和盖章栏。"""
    document = Document(RECOMMEND_TEMPLATE)
    if not document.tables:
        raise ValueError("推荐登记表模板中未找到表格。")
    table = document.tables[0]
    name = clean(column_value(row, "姓名"))
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    native = clean(column_value(row, "籍贯")) or MISSING
    born = parse_date(column_value(row, "出生日期"))
    born_text = f"{born.year}.{born.month:02d}" if born else MISSING
    class_issues: list[str] = []
    class_name = material_class(row, column_value(row, "推荐登记表时间"), "推荐登记表", class_issues)
    group_date = date_cn(column_value(row, "推荐登记表时间"))
    league_date = format_year_month(column_value(row, "入团时间"))

    first_row = unique_cells(table.rows[0])
    for cell in first_row:
        if cell.text == "xxx":
            replace_in_cell(cell, "xxx", name)
        replace_in_cell(cell, "男/女", sex)
        replace_in_cell(cell, "xxxx.xx", born_text)
        replace_in_cell(cell, "民族(汉族)", nation)
        replace_in_cell(cell, "xx省xx市", native)
    second_row = unique_cells(table.rows[1])
    for cell in second_row:
        replace_in_cell(cell, "Xxxx年xx月", league_date)
        class_label = class_name if class_name == MISSING or class_name.endswith("班") else f"{class_name}班"
        replace_in_cell(cell, "西安交通大学数学与统计学院xx班学生", f"西安交通大学{MATERIAL_COLLEGE_NAME}{class_label}学生")
    # 推荐日期可由数据表带入；团支书签字和盖章保留人工办理。
    for cell in unique_cells(table.rows[3]):
        replace_in_cell(cell, "xxxx年xx月xx日", group_date)
        replace_in_cell(cell, "（当时团支书签字）", "")
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    missing = list(class_issues)
    for label, value in (("推荐登记表时间", group_date), ("入团时间", league_date),
                         ("班级", class_name), ("性别", sex), ("民族", nation), ("籍贯", native)):
        if value == MISSING:
            missing.append(label)
    return missing


def build_personal_profile(row: dict[str, Any], roster: list[dict[str, Any]], destination: Path,
                           stage: str = "积极分子材料") -> list[str]:
    """按人员实际身份保留流程；原表已填信息照填，空缺不推算。"""
    template = find_template_by_name('数学学院党员个人信息与党员发展流程表.docx')
    if template is None or not template_usable(template):
        raise ValueError('缺少“数学学院党员个人信息与党员发展流程表.docx”模板。')
    values = {field: profile_text(column_value(row, field))
              for field in ('姓名', '性别', '民族', '班级', '籍贯', '学号', '积极分子批次', '发展对象批次')}
    values['现班级'] = values['班级']
    anchor = {'积极分子材料': '积极分子会议时间', '发展对象与预审材料': '发展对象会议时间',
              '预备党员材料': '转预备会议时间', '转正材料': '转正会议时间'}.get(stage, '发展对象会议时间')
    class_issues: list[str] = []
    class_name = material_class(row, column_value(row, anchor), '个人信息与流程表', class_issues)
    values['班级'] = '' if class_name == MISSING else class_name
    student_id = column_value(row, '学号')
    if isinstance(student_id, (float, int)) and not isinstance(student_id, bool):
        if isinstance(student_id, int) or (student_id == student_id and student_id.is_integer()):
            values['学号'] = str(int(student_id))
    for field, formatter in (('入团时间', format_year_month), ('出生日期', profile_date)):
        formatted = formatter(column_value(row, field))
        values[field] = profile_text(formatted)
    details, active_only, detail_issues = profile_details(row)
    values.update(details)
    ordered = sorted(roster, key=lambda item: item['开始'])
    secretaries = [(clean(item.get('书记')) if clean(item.get('书记')) != MISSING else '',
                    date_dot(item['截止']) if item.get('截止') else '至今') for item in ordered]
    histories, history_issues = profile_class_history(row)
    contacts, contact_issues = profile_contacts(row)
    warnings = list(dict.fromkeys(class_issues + history_issues + contact_issues + detail_issues))
    warnings += fill_personal_profile(template, destination, values, secretaries, CURRENT_COLLEGE_NAME,
                                      class_history=histories, contacts=contacts,
                                      active_only=active_only)
    retained = set(values) - set(details) | ACTIVE_WORKFLOW_FIELDS if active_only else set(values)
    missing = [field for field, value in values.items() if not value and field != '班级' and field in retained]
    if missing:
        warnings.append('、'.join(missing) + '未提供或日期无效，已留空。')
    if not secretaries:
        warnings.append('未取得该支部的书记任期信息，书记栏已留空。')
    elif any(not name for name, _end in secretaries):
        warnings.append('部分支委任期缺少书记姓名，相应姓名栏已留空。')
    return warnings


def generate_personal_profile(row: dict[str, Any], roster: list[dict[str, Any]],
                              person_dir: Path, issues: list[str], stage: str = "积极分子材料") -> bool:
    name = safe_name(clean(column_value(row, '姓名')))
    try:
        destination = person_dir / f'0-1-党员个人信息与党员发展流程表_{name}.docx'
        warnings = build_personal_profile(row, roster, destination, stage)
        issues.extend(f'{name}（个人信息与流程表）：{warning}' for warning in warnings)
        return True
    except Exception as exc:
        issues.append(f'{name}：个人信息与党员发展流程表生成失败（{exc}）')
        return False


def generate_contact_change_explanations(row: dict[str, Any], committee_name: str,
                                         person_dir: Path, issues: list[str]) -> int:
    """四阶段均附个人已录入的联系人变更历史；n届对应n−1份说明。"""
    name = safe_name(clean(column_value(row, '姓名')))
    transitions, warnings = contact_transitions(row)
    issues.extend(f'{name}（培养联系人变更情况说明）：{warning}' for warning in warnings)
    if not transitions:
        return 0
    template = find_template_by_name('情况说明.docx')
    if template is None or not template_usable(template):
        issues.append(f'{name}：缺少“情况说明.docx”模板，未生成{len(transitions)}份培养联系人变更说明。')
        return 0
    count = 0
    for transition in transitions:
        label = f"第{transition['from_number']}届至第{transition['to_number']}届"
        destination = person_dir / f'培养联系人变更情况说明_{label}_{name}.docx'
        try:
            fill_contact_change(template, destination, clean(column_value(row, '姓名')),
                                committee_name, transition)
            count += 1
        except Exception as exc:
            issues.append(f'{name}（培养联系人变更情况说明，{label}）：生成失败（{exc}）')
    return count


def active_filing_report_title(row: dict[str, Any]) -> str:
    """备案报告与党委批复共用同一个完整标题，避免书名号内引用不一致。"""
    name = clean(column_value(row, "姓名"))
    return f"关于将{name}同志进行入党积极分子备案的报告"


def set_active_reply_report_reference(paragraph, row: dict[str, Any]) -> None:
    """仅替换批复书名号中的报告标题，保留模板正文及原有字符格式。"""
    references = re.findall(r"《[^《》]*》", paragraph.text)
    if len(references) != 1:
        raise ValueError("积极分子党委批复模板中无法唯一识别备案报告引用标题。")
    if not replace_across_runs(paragraph, references[0], f"《{active_filing_report_title(row)}》"):
        raise ValueError("积极分子党委批复模板的备案报告引用标题无法替换。")


def build_active_filing_report(row: dict[str, Any], committee_name: str, destination: Path) -> list[str]:
    """生成个人积极分子备案报告；培养联系人缺失时仅标为待补充。"""
    document = Document(ACTIVE_FILING_TEMPLATE)
    paragraphs = document.paragraphs
    if len(paragraphs) < 7:
        raise ValueError("积极分子备案报告模板结构异常。")
    name = clean(column_value(row, "姓名"))
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    native = clean(column_value(row, "籍贯")) or MISSING
    born = date_cn(column_value(row, "出生日期"))
    application_date = date_cn(column_value(row, "递交入党申请书时间"))
    meeting_date = date_cn(column_value(row, "积极分子会议时间"))
    report_date = date_cn(column_value(row, "积极分子备案报告时间"))
    contact_issues: list[str] = []
    contact_1, contact_2 = material_contacts(row, column_value(row, "积极分子会议时间"),
                                           "积极分子备案报告（会议指定联系人）", contact_issues)
    set_paragraph(paragraphs[0], active_filing_report_title(row))
    set_paragraph(paragraphs[2], f"按照发展党员有关规定，根据群团组织推优情况，经支委会研究，确定{name}同志为入党积极分子。现将有关情况报告如下：")
    set_paragraph(paragraphs[3], (
        f"{name}，{sex}，{nation}，{native}人，{born}出生，现在西安交通大学{UNIT_NAME}学习。"
        f"该同志于{application_date}提出入党申请，根据群团组织推优情况，经支委会于{meeting_date}研究，"
        f"确定其为入党积极分子，指定培养联系人为{contact_1}同志、{contact_2}同志。"
    ))
    footer = paragraphs[6]
    set_paragraph(footer, f"中共西安交通大学{committee_name}\n{report_date}")
    # 数学试验班支部名称较长：保留模板原有的仿宋字体和字号，只清除缩进并
    # 轻微收紧字符间距，确保“支部委员会”不会被单独挤到下一行。
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.paragraph_format.left_indent = Cm(0)
    footer.paragraph_format.right_indent = Cm(0)
    footer.paragraph_format.first_line_indent = Cm(0)
    footer.paragraph_format.line_spacing = 1.5
    for run in footer.runs:
        if not run.text:
            continue
        properties = run._element.get_or_add_rPr()
        spacing = properties.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            properties.append(spacing)
        spacing.set(qn("w:val"), "-14")
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    missing = list(contact_issues)
    for label, value in (("积极分子会议时间", meeting_date), ("积极分子备案报告时间", report_date),
                         ("培养联系人1", contact_1), ("培养联系人2", contact_2)):
        if value == MISSING:
            missing.append(label)
    return missing


def build_active_reply(row: dict[str, Any], committee_name: str, destination: Path) -> list[str]:
    """按既有模板生成积极分子党委批复。"""
    document = Document(ACTIVE_REPLY_TEMPLATE)
    paragraphs = document.paragraphs
    if len(paragraphs) < 8:
        raise ValueError("积极分子党委批复模板结构异常。")
    name = clean(column_value(row, "姓名"))
    reply_date = date_cn(column_value(row, "积极分子批复时间"))
    set_paragraph(paragraphs[0], f"中共西安交通大学数学与统计学院委员会关于同意{name}同志为入党积极分子的批复")
    set_paragraph(paragraphs[2], f"中共西安交通大学{committee_name}：")
    # 引用与材料5的完整标题一致；其余正文仍保留用户当前模板的修订。
    set_active_reply_report_reference(paragraphs[3], row)
    for _ in range(paragraphs[3].text.count("xxx")):
        if not replace_across_runs(paragraphs[3], "xxx", name):
            break
    set_paragraph(paragraphs[6], "中共西安交通大学数学与统计学院委员会")
    set_paragraph(paragraphs[7], reply_date)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    return ["积极分子批复时间"] if reply_date == MISSING else []


def build_political_review(row: dict[str, Any], branch_name: str, committee_name: str,
                           destination: Path) -> list[str]:
    """按参考件生成政治审查报告；父母情况两段保持模板原文。"""
    document = Document(POLITICAL_REVIEW_TEMPLATE)
    paragraphs = document.paragraphs
    if len(paragraphs) < 20:
        raise ValueError("政治审查报告模板结构异常。")

    parent_paragraphs = (paragraphs[8].text, paragraphs[9].text)
    name = clean(column_value(row, "姓名")) or MISSING
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    if nation != MISSING and not nation.endswith("族"):
        nation += "族"
    native = clean(column_value(row, "籍贯")) or MISSING
    if native != MISSING:
        native = native.removesuffix("人") + "人"
    born = date_cn(column_value(row, "出生日期"))
    enrollment = infer_enrollment(row)
    league_date = format_year_month(column_value(row, "入团时间"))
    grade = clean(column_value(row, "年级")) or MISSING
    class_issues: list[str] = []
    class_name = material_class(row, political_review_date(row), "政治审查报告", class_issues)
    class_display = class_name if class_name == MISSING or class_name.endswith("班") else class_name + "班"
    application_date = date_cn(column_value(row, "递交入党申请书时间"))
    active_date = date_cn(column_value(row, "积极分子会议时间"))
    development_date = date_cn(column_value(row, "发展对象批复时间"))
    review_date = date_cn(political_review_date(row))

    set_paragraph(paragraphs[0], f"关于{name}同志政治审查情况的报告")
    set_paragraph(paragraphs[1], (
        f"{name}，{sex}，{nation}，{native}，{born}出生，{enrollment}年9月入学，"
        f"{league_date}加入中国共产主义青年团，现为西安交通大学{UNIT_NAME}{grade}{class_display}学生。"
    ))
    # 小学、初中、高中经历没有对应表格字段，保留模板占位行并在清单中提醒人工填写。
    set_paragraph(paragraphs[6],
                  f"{enrollment}年9月至今，在西安交通大学数学与统计学院学习，现为{class_display}学生；")
    set_paragraph(paragraphs[11], (
        f"经审查，{name}同志拥护党的路线、方针、政策，认真学习党的创新理论，"
        "能够始终与党中央保持高度一致，政治历史清楚，能够自觉遵纪守法，模范遵守社会公德。"
    ))
    set_paragraph(paragraphs[13], (
        f"该同志于{application_date}向{branch_name}递交了入党申请书，"
        f"{active_date}被确定为入党积极分子，{development_date}被确定为发展对象。"
        "培养教育期间，该同志工作积极主动，学习认真勤奋，能积极向党组织靠拢，思想进步快。"
        "经过党组织的培养教育，该同志明确了党的性质和宗旨，端正了入党动机，"
        "在工作、学习、生活中能以共产党员标准严格要求自己。"
    ))
    set_paragraph(paragraphs[16], (
        f"经过政治审查，没有发现{name}同志在政治上存在问题，也没有发现{name}同志直系亲属和"
        f"现有社会关系存在影响其加入党组织的问题。经过支部委员会认真研究讨论，认为{name}同志"
        "基本具备党员条件，同意提交支部大会讨论表决。"
    ))
    set_paragraph(paragraphs[18], f"中共西安交通大学{committee_name}")
    set_paragraph(paragraphs[19], review_date)

    if (paragraphs[8].text, paragraphs[9].text) != parent_paragraphs:
        raise ValueError("父母情况段落被意外改动。")
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)

    missing = class_issues + ["个人简历（小学、初中、高中）", "父母情况（按模板原文保留，请逐人核对）"]
    for label, value in (
        ("姓名", name), ("性别", sex), ("民族", nation), ("籍贯", native),
        ("出生日期", born), ("入学年份", enrollment), ("入团时间", league_date),
        ("年级", grade), ("班级", class_name), ("递交入党申请书时间", application_date),
        ("积极分子会议时间", active_date), ("发展对象党委批复时间", development_date),
        ("政审报告时间", review_date),
    ):
        if value == MISSING:
            missing.append(label)
    return missing


def batch_names(rows: list[dict[str, Any]]) -> str:
    return "、".join(clean(column_value(row, "姓名")) for row in rows)


def batch_date(rows: list[dict[str, Any]], field: str) -> str:
    return date_cn(column_value(rows[0], field))


def set_branch_addressee(document, branch_name: str) -> None:
    """按所选党支部全称填写批复抬头，不沿用模板的学院前缀或“支部”简称。"""
    addressees = [p for p in document.paragraphs
                  if re.fullmatch(r"[^：:\n]+支部[：:]", p.text.strip())]
    if len(addressees) != 1:
        raise ValueError("预审批复模板的党支部抬头无法唯一识别，请检查模板。")
    paragraph = addressees[0]
    replace_across_runs(paragraph, paragraph.text, branch_name + "：")


def write_letter(template: Path, destination: Path, replacements: dict[str, str],
                 *, recipient_branch: str | None = None) -> None:
    """对通知、请示、批复类模板进行文字替换，保留原有段落和字体样式。"""
    document = Document(template)
    if recipient_branch is not None:
        set_branch_addressee(document, recipient_branch)
    replace_document_placeholders(document, replacements)
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)


def replace_document_placeholders(document, replacements: dict[str, str]) -> None:
    """替换正文、表格、页眉和页脚中的占位符，长占位符优先。"""
    ordered = sorted(replacements.items(), key=lambda item: len(item[0]), reverse=True)

    def replace_paragraphs(paragraphs) -> None:
        for paragraph in paragraphs:
            for old, new in ordered:
                while replace_across_runs(paragraph, old, new):
                    pass

    def replace_tables(tables) -> None:
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    # 合并单元格可能被遍历多次，但替换是幂等的；逐格处理可确保附件
                    # 名单中的 Xxx1、Xxx2……不会被错误的代理对象去重逻辑漏掉。
                    replace_paragraphs(cell.paragraphs)
                    replace_tables(cell.tables)

    replace_paragraphs(document.paragraphs)
    replace_tables(document.tables)
    for section in document.sections:
        replace_paragraphs(section.header.paragraphs)
        replace_tables(section.header.tables)
        replace_paragraphs(section.footer.paragraphs)
        replace_tables(section.footer.tables)


def ordered_batch_replacements(rows: list[dict[str, Any]], committee_name: str) -> dict[str, str]:
    """建立 Excel 行顺序到 xxx1、xxx2……的稳定映射。"""
    people = [clean(column_value(row, "姓名")) for row in rows]
    first, count = people[0], len(people)
    all_names = "、".join(people)
    suffix = committee_suffix_name(committee_name)
    replacements = {
        "（xxx1的入党介绍人，下同）": "",
        "xxx1，xxx2，xxx3（等）x名": f"{all_names}等{count}名",
        "xxx、xxx、xxx、xxx、xxx、xxx、xxx": all_names,
        "xxx，xxx，xxx，xxx，xxx，xxx，xxx": all_names,
        "xxx、xxx、xxx、xxx、xxx": all_names,
        "xxx，xxx，xxx，xxx，xxx": all_names,
        "xxx、xxx、xxx、...": all_names,
        "xxx、xxx、xxx": all_names,
        "xxx等xx名": f"{first}等{count}名",
        "xxx等x名": f"{first}等{count}名",
        "xxx等同志": f"{first}等同志",
        "xxx1等x位": f"{first}等{count}位",
        "xxx1等同志": f"{first}等同志",
        "xxx委员会（支部名称）": f"{suffix}支部委员会",
        "xxx支部委员会": f"{suffix}支部委员会",
        "xxx党支部": f"{suffix}党支部",
        "xxx支部": f"{suffix}支部",
        "张三、李四、王五x名": f"{all_names}等{count}名",
    }
    # 从后往前处理，避免 xxx1 误命中 xxx10；同时兼容模板的大小写写法和 xxx777 笔误。
    for index in range(len(people), 0, -1):
        name = people[index - 1]
        replacements[f"xxx{index}"] = name
        replacements[f"Xxx{index}"] = name
        replacements[f"XXX{index}"] = name
    if len(people) >= 7:
        replacements["xxx777"] = people[6]
    return replacements


PERSON_PLACEHOLDER_RE = re.compile(r"(?i)xxx\s*(777|[1-9]\d*)")


def person_placeholder_number(text: str) -> int | None:
    """返回段落/单元格中的人员序号；模板笔误 xxx777 按第 7 人处理。"""
    match = PERSON_PLACEHOLDER_RE.search(text)
    if not match:
        return None
    value = int(match.group(1))
    return 7 if value == 777 else value


def remove_unused_person_slots(document, people_count: int) -> None:
    """删除材料 10 中超出本批人数的正文、意见表行和附件名单格。"""
    for paragraph in list(document.paragraphs):
        number = person_placeholder_number(paragraph.text)
        if number is not None and number > people_count:
            remove_paragraph(paragraph)

    for table in document.tables:
        for row in list(table.rows):
            cells = list(row.cells)
            invalid_cells = [
                cell for cell in cells
                if (number := person_placeholder_number(cell.text)) is not None and number > people_count
            ]
            if not invalid_cells:
                continue
            nonempty_cells = [cell for cell in cells if cell.text.strip()]
            first_number = person_placeholder_number(cells[0].text) if cells else None
            # 三列表为发展对象意见表，四列表为接收预备党员票决表；超出人数时整行删除。
            # 附件名单中若整行只剩无效占位，也直接删除该行。
            if (
                len(cells) in {3, 4}
                and first_number is not None
                and first_number > people_count
            ) or (
                nonempty_cells and all(cell in invalid_cells for cell in nonempty_cells)
            ):
                table._tbl.remove(row._tr)
                continue
            for cell in invalid_cells:
                for index, paragraph in enumerate(cell.paragraphs):
                    set_paragraph(paragraph, "" if index == 0 else "")
        # 两份会议记录的附件名单表预设 6 列。人数少于 6 时，物理删除末尾空列，
        # 避免打印件仍留下无人员对应的空框。
        if len(table.columns) == 6 and 0 < people_count < 6:
            for column_index in range(5, people_count - 1, -1):
                for table_row in table._tbl.tr_lst:
                    cells_xml = table_row.xpath("./w:tc")
                    if column_index < len(cells_xml):
                        table_row.remove(cells_xml[column_index])
                grid_columns = table._tbl.tblGrid.xpath("./w:gridCol")
                if column_index < len(grid_columns):
                    table._tbl.tblGrid.remove(grid_columns[column_index])


def preserved_development_assessment(template_text: str, name: str) -> str:
    """保留模板中每名积极分子各自不同的培养考察评价正文。"""
    marker = "被确定为入党积极分子。"
    if marker not in template_text:
        return "经培养考察，同意将其列为发展对象。"
    assessment = template_text.split(marker, 1)[1]
    assessment = PERSON_PLACEHOLDER_RE.sub(name, assessment)
    return assessment or "经培养考察，同意将其列为发展对象。"


def with_document_date(replacements: dict[str, str], value: str) -> dict[str, str]:
    """为单份材料同时覆盖模板中大小写两种日期占位符。"""
    return {
        **replacements,
        "xxxx年xx月xx日": value,
        "Xxxx年xx月xx日": value,
    }


def fill_basic_workbook(template: Path, destination: Path, rows: list[dict[str, Any]],
                        branch_name: str, field_dates: dict[str, str]) -> list[str]:
    """填充学生工作表，移除示例标记和黄色底纹，保留正式表格结构。"""
    import openpyxl
    from openpyxl.styles import PatternFill

    workbook = openpyxl.load_workbook(template)
    sheet = workbook["学生"]
    issues: list[str] = []
    header_row, sample_row = 3, 6
    if template == DEV_REPORT_TABLE:
        class_date = field_dates.get('发展对象备案', '')
        official_columns, note_column = 12, 13
        sheet["A2"] = f"备案时间：{field_dates.get('发展对象备案', MISSING)}"
    elif template == PRE_REVIEW_TABLE:
        class_date = field_dates.get('预审请示', '')
        official_columns, note_column = 13, 14
        sheet["A2"] = f"提交预审时间：{field_dates.get('预审请示', MISSING)}"
    else:
        class_date = field_dates.get('转预备请示', '')
        official_columns, note_column = 21, 22
        sheet["A2"] = f"提交审批时间：{field_dates.get('转预备请示', MISSING)}"

    # 示例说明位于正式表格右侧的独立列，生成时整列删除。
    if sheet.max_column >= note_column:
        sheet.delete_cols(note_column, 1)
    headers = {clean(cell.value): cell.column for cell in sheet[header_row] if clean(cell.value)}
    for offset, row in enumerate(rows):
        target = sample_row + offset
        if target != sample_row:
            sheet.row_dimensions[target].height = sheet.row_dimensions[sample_row].height
            for col in range(1, official_columns + 1):
                source = sheet.cell(sample_row, col)
                cell = sheet.cell(target, col)
                if source.has_style:
                    cell._style = copy(source._style)
                if source.number_format:
                    cell.number_format = source.number_format
                if source.alignment:
                    cell.alignment = copy(source.alignment)
                if source.fill:
                    cell.fill = copy(source.fill)
                if source.border:
                    cell.border = copy(source.border)
                if source.font:
                    cell.font = copy(source.font)
        # 模板示例行本身还带有黄色“整行样式”，只清单元格填充会在打印时
        # 从正式表格右侧延伸成黄色长条，因此人员行同时清除行级样式。
        sheet.row_dimensions[target]._style = None
        training_range = date_range_dot(
            column_value(row, "短期集中培训开始时间"),
            column_value(row, "短期集中培训结束时间"),
        )
        values = {
            "所在书院": CURRENT_ACADEMY_NAME if STUDENT_CATEGORY == "本科" else "",
            "所在学院": MATERIAL_COLLEGE_NAME,
            "党支部名称": branch_name, "姓名": clean(column_value(row, "姓名")),
            "性别": clean(column_value(row, "性别")), "民族": clean(column_value(row, "民族")),
            "籍贯": clean(column_value(row, "籍贯")), "出生年月日": date_dot(column_value(row, "出生日期")),
            "年级": clean(column_value(row, "年级")),
            "班级": material_class(row, class_date, destination.name, issues),
            "提交入党申请书时间": date_dot(column_value(row, "递交入党申请书时间")),
            "确定入党积极分子时间": date_dot(column_value(row, "积极分子会议时间")),
            "确定为发展对象时间": date_dot(column_value(row, "发展对象批复时间")),
            "支委会（党员大会）讨论确定为发展对象时间": date_dot(column_value(row, "发展对象会议时间")),
            "参加集中培训时间": training_range,
            "参加短期集中培训时间": training_range,
            "入党介绍人": "、".join(x for x in (clean(column_value(row, "入党介绍人1")), clean(column_value(row, "入党介绍人2"))) if x),
        }
        for header, col in headers.items():
            # 长字段优先，防止会议日期栏被短字段“确定为发展对象时间”抢先匹配。
            for key, value in sorted(values.items(), key=lambda item: len(item[0]), reverse=True):
                if key in header:
                    sheet.cell(target, col).value = value
                    break
        if template == ACCEPT_TABLE:
            introducer_1 = clean(column_value(row, "入党介绍人1")) or MISSING
            introducer_2 = clean(column_value(row, "入党介绍人2")) or MISSING
            sheet.cell(target, 13).value = f"{introducer_1} 西安交通大学学生"
            sheet.cell(target, 14).value = f"{introducer_2} 西安交通大学学生"
            sheet.cell(target, 15).value = training_range
            sheet.cell(target, 16).value = date_dot(column_value(row, "转预备会议时间"))
            # 票数和参会人数仍沿用模板，程序不根据人员数据推断。
            if target != sample_row:
                for col in range(17, 22):
                    sheet.cell(target, col).value = sheet.cell(sample_row, col).value
        # 实际人员数据不使用示例黄色底纹。
        for col in range(1, official_columns + 1):
            cell = sheet.cell(target, col)
            cell.fill = PatternFill(fill_type=None)
            font = copy(cell.font)
            font.color = "000000"
            cell.font = font
    replace_workbook_organization_text(workbook)
    workbook.save(destination)
    workbook.close()
    return issues


def _build_combined_later_batch_materials(rows: list[dict[str, Any]], roster: list[dict[str, Any]],
                                          branch_name: str, committee_name: str, batch_dir: Path,
                                          issues: list[str], output_dir: Path | None = None,
                                          *, stage: str | None = None) -> list[str]:
    """生成发展对象至接收预备党员阶段的批次材料。"""
    include_development = stage != "预备党员材料"
    include_acceptance = stage != "发展对象与预审材料"
    output = output_dir or batch_dir / "后续批次材料"
    output.mkdir(parents=True, exist_ok=True)
    names, count = batch_names(rows), str(len(rows))
    first_name = clean(column_value(rows[0], "姓名"))
    placeholder_map = ordered_batch_replacements(rows, committee_name)
    dates = {
        "发展对象会议": batch_date(rows, "发展对象会议时间"),
        "发展对象备案": batch_date(rows, "发展对象备案报告时间"),
        "发展对象批复": batch_date(rows, "发展对象批复时间"),
        "预审请示": batch_date(rows, "预审请示时间"),
        "预审批复": batch_date(rows, "预审批复时间"),
        "转预备会议": batch_date(rows, "转预备会议时间"),
        "转预备请示": batch_date(rows, "转预备请示时间"),
        "培训": MISSING,
    }
    meeting_day = parse_date(column_value(rows[0], "发展对象会议时间"))
    committee = committee_at(roster, meeting_day)
    if include_development and DEV_MEETING_TEMPLATE.exists() and committee:
        document = Document(DEV_MEETING_TEMPLATE)
        paragraphs = document.paragraphs
        set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}讨论{first_name}等{count}名同志为发展对象的会议记录")
        set_paragraph(paragraphs[2], f"会议时间：{dates['发展对象会议']}\t会议地点：{UNIT_NAME}星空间")
        # 人数和参会名单按约定保留人工填写占位，只删去模板中的操作说明。
        set_paragraph(paragraphs[3], "应参加人数：xx（支部党员）\t实到人数：xx")
        set_paragraph(paragraphs[4], "参会人员：xxx，xxx，xxx...")
        set_paragraph(paragraphs[5], f"会议主持人：{committee['书记']}\t会议记录人：{committee['组织委员']}")
        set_paragraph(paragraphs[6], f"会议主要议题：讨论确定{first_name}等同志为发展对象相关事宜。")
        set_paragraph(paragraphs[7], f"一、主持人：本次支委会的主要内容是确定{first_name}等同志为发展对象，请大家客观、公平、公正地发表意见。")
        set_paragraph(paragraphs[23], f"主持人：中共西安交通大学{committee_name}今日召开支部党员大会，经讨论一致同意确定{first_name}等同志为发展对象。")
        # 模板落款区实际位于 27—29 段；旧代码错写到下一段，造成名称重复、
        # 签字栏继承日期缩进、日期丢失字体，以及附件标题末尾多出一行。
        footer_committee = paragraphs[27]
        footer_signature = paragraphs[28]
        footer_date = paragraphs[29]
        attachment_title = paragraphs[32]
        set_paragraph(footer_committee, f"中共西安交通大学{committee_name}")
        set_paragraph(footer_signature, "党支部书记签名：")
        set_paragraph(footer_date, dates["发展对象会议"])
        set_paragraph(attachment_title, f"{branch_name}讨论确定发展对象名单（{dates['发展对象会议']}）")

        def format_footer(paragraph, alignment, left_cm: float = 0, right_cm: float = 0) -> None:
            paragraph.alignment = alignment
            paragraph.paragraph_format.left_indent = Cm(left_cm)
            paragraph.paragraph_format.right_indent = Cm(right_cm)
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            for run in paragraph.runs:
                run.font.name = "仿宋_GB2312"
                run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "仿宋_GB2312")
                run.font.size = Pt(12)

        format_footer(footer_committee, WD_ALIGN_PARAGRAPH.RIGHT, right_cm=0.8)
        # 签字栏从页面中部偏右开始，冒号后保留约 4 厘米手写空间。
        format_footer(footer_signature, WD_ALIGN_PARAGRAPH.LEFT, left_cm=6.5)
        format_footer(footer_date, WD_ALIGN_PARAGRAPH.RIGHT, right_cm=2.0)
        # 逐人写入培养联系人介绍段落；模板当前最多预留 7 人。
        for index, row in enumerate(rows[:7]):
            intro_paragraph = paragraphs[11 + index]
            name = clean(column_value(row, "姓名"))
            contact, _second_contact = material_contacts(row, dates['发展对象会议'], '发展对象会议记录', issues)
            sex = clean(column_value(row, "性别")) or MISSING
            nation = clean(column_value(row, "民族")) or MISSING
            native = clean(column_value(row, "籍贯")) or MISSING
            born = date_cn(column_value(row, "出生日期"))
            class_name = material_class(row, dates['发展对象会议'], '发展对象会议记录', issues)
            class_display = class_name if class_name == MISSING or class_name.endswith("班") else class_name + "班"
            application = date_cn(column_value(row, "递交入党申请书时间"))
            active_date = date_cn(column_value(row, "积极分子会议时间"))
            assessment = preserved_development_assessment(intro_paragraph.text, name)
            set_paragraph(intro_paragraph, (
                f"{name}同志培养联系人{contact}介绍情况：{name}，{sex}，{nation}，高中学历，{native}人，"
                f"{born}出生，现为西安交通大学{UNIT_NAME}{class_display}学生。该同志于{application}提出入党申请，"
                f"{active_date}被确定为入党积极分子。{assessment}"
            ))
        members = committee_member_names(committee)
        speakers = [name for name in members if name != clean(committee.get("书记"))]
        speech_markers = ("xxx(支委1)", "xxx(支委2)", "Xxx（支委3）")
        for index, (paragraph, marker) in enumerate(zip(paragraphs[19:22], speech_markers)):
            if index < len(speakers):
                replace_across_runs(paragraph, marker, speakers[index])
            else:
                # 一名书记加两名其他支委时只保留两段发言，删除模板最后一段。
                paragraph._element.getparent().remove(paragraph._element)
        replace_document_placeholders(document, placeholder_map)
        remove_unused_person_slots(document, len(rows))
        remove_instruction_paragraphs(document); reserve_signature_space(document); set_all_text_black(document)
        document.save(output / "10-讨论发展对象会议记录.docx")
    elif include_development:
        issues.append("10-讨论发展对象会议记录：缺少模板或会议日期未覆盖支委任期。")
    if include_development:
        if DEV_NOTICE_TEMPLATE.is_file() and DEV_NOTICE_TEMPLATE.stat().st_size:
            try:
                build_notice(
                    DEV_NOTICE_TEMPLATE, output / "11-2-发展对象公示.docx", rows, branch_name,
                    college_name=CURRENT_COLLEGE_NAME, material_college_name=MATERIAL_COLLEGE_NAME,
                    academy_name=CURRENT_ACADEMY_NAME, category=STUDENT_CATEGORY,
                    getter=column_value, class_resolver=material_class, enrollment=infer_enrollment,
                    issues=issues,
                )
            except Exception as exc:
                issues.append(f"11-2-发展对象公示生成失败（{exc}），请检查模板或信息。")
        else:
            issues.append("11-2-发展对象公示：缺少模板，未生成。")
    if include_development and DEV_REPORT_TEMPLATE.exists():
        write_letter(DEV_REPORT_TEMPLATE, output / "11-发展对象备案报告.docx", with_document_date(placeholder_map, dates["发展对象备案"]))
    if include_development and DEV_REPLY_TEMPLATE.exists():
        write_letter(DEV_REPLY_TEMPLATE, output / "12-发展对象批复.docx", with_document_date(placeholder_map, dates["发展对象批复"]))
    if include_development and PRE_REVIEW_TEMPLATE.exists():
        write_letter(PRE_REVIEW_TEMPLATE, output / "15-发展对象预审的请示.docx", with_document_date(placeholder_map, dates["预审请示"]))
    if include_development and PRE_REPLY_TEMPLATE.exists():
        reply_replacements = with_document_date(
            placeholder_map, date_cn_upper(column_value(rows[0], "预审批复时间"))
        )
        # 材料 16 首句书名号内的文件名必须与材料 15 标题逐字一致（含人数）。
        reply_replacements["关于对xxx等同志进行预审的请示"] = (
            f"关于对{first_name}等{count}名同志进行预审的请示"
        )
        write_letter(
            PRE_REPLY_TEMPLATE,
            output / "16-预审批复.docx",
            reply_replacements,
            recipient_branch=branch_name,
        )
    if include_acceptance and ACCEPT_REQUEST_TEMPLATE.exists():
        write_letter(ACCEPT_REQUEST_TEMPLATE, output / "19-接收预备党员的请示.docx", with_document_date(placeholder_map, dates["转预备请示"]))
    accept_day = parse_date(column_value(rows[0], "转预备会议时间"))
    accept_committee = committee_at(roster, accept_day)
    if include_acceptance and ACCEPT_MEETING_TEMPLATE.exists() and accept_committee:
        document = Document(ACCEPT_MEETING_TEMPLATE)
        paragraphs = document.paragraphs
        set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}讨论接收{first_name}等同志为中共预备党员的会议记录")
        # 会议地点和实到人数按新版模板保留 xxx，由使用者根据实际会议补录。
        set_paragraph(paragraphs[2], f"会议时间：{dates['转预备会议']}\t会议地点：xxx")
        set_paragraph(paragraphs[3], "应参加人数：xx（党员和新发展对象）\t实到人数：xxx")
        set_paragraph(paragraphs[5], f"会议主持人：{accept_committee['书记']}\t会议记录人：{accept_committee['组织委员']}")
        set_paragraph(paragraphs[6], f"会议主要议题：讨论接收{first_name}等同志为预备党员相关事宜。")
        set_paragraph(paragraphs[8], f"主持人：中共西安交通大学{committee_name}对{first_name}等发展对象的材料进行了审查，现提请支部党员大会讨论。")
        set_paragraph(paragraphs[31], f"主持人：中共西安交通大学{committee_name}今日召开支部党员大会，经讨论表决，一致通过接收{first_name}等同志为中共预备党员。")
        set_paragraph(paragraphs[35], f"中共西安交通大学{committee_name}")
        set_paragraph(paragraphs[37], dates["转预备会议"])
        # 第40段是“附件：”标签，真正的附件标题在第41段；直接改标题，避免新增重复行。
        set_paragraph(paragraphs[41], f"中共西安交通大学{committee_name}确定的预备党员名单（{dates['转预备会议']}）")
        # 保留模板中组织委员的完整审查说明，只替换人员、人数和发展对象会议时间。
        acceptance_replacements = {
            **placeholder_map,
            "xxxx年xx月xx日（发展对象会议时间）": dates["发展对象会议"],
        }
        replace_document_placeholders(document, acceptance_replacements)
        # 按 Excel 顺序写入对应班级和入党介绍人。
        for index, row in enumerate(rows[:7]):
            class_name = material_class(row, dates['转预备会议'], '接收预备党员会议记录', issues)
            class_display = class_name if class_name == MISSING or class_name.endswith("班") else class_name + "班"
            introducer = clean(column_value(row, "入党介绍人1")) or MISSING
            report_paragraph = paragraphs[10 + index]
            replace_across_runs(report_paragraph, "xxx班", class_display)
            intro_paragraph = paragraphs[18 + index]
            # 逐人模板中的剩余通用 xxx 表示该人的入党介绍人。
            while replace_across_runs(intro_paragraph, "xxx", introducer):
                pass
        remove_unused_person_slots(document, len(rows))
        # 票决表人数较少时保持整表同页，避免表头和人员记录分到两页。
        vote_table = document.tables[0]
        paragraphs[28].paragraph_format.keep_with_next = True
        if len(rows) <= 3:
            paragraphs[28].paragraph_format.page_break_before = True
        for vote_row in vote_table.rows[:-1]:
            for vote_cell in vote_row.cells:
                for vote_paragraph in vote_cell.paragraphs:
                    vote_paragraph.paragraph_format.keep_with_next = True
        remove_instruction_paragraphs(document); reserve_signature_space(document); set_all_text_black(document)
        document.save(output / "18-接收预备党员会议记录.docx")
    elif include_acceptance:
        issues.append("18-接收预备党员会议记录：缺少模板或会议日期未覆盖支委任期。")
    workbook_templates = []
    if include_development:
        workbook_templates.extend(((DEV_REPORT_TABLE, "11-2-发展对象备案表.xlsx"), (PRE_REVIEW_TABLE, "15-2发展对象基本信息表.xlsx")))
    if include_acceptance:
        workbook_templates.append((ACCEPT_TABLE, "19-2接收预备党员基本信息表.xlsx"))
    for template, filename in workbook_templates:
        if template.exists():
            issues.extend(fill_basic_workbook(template, output / filename, rows, branch_name, dates))
        else:
            issues.append(f"缺少模板：{template.name}")
    if include_acceptance:
        issues.append("18-接收预备党员会议记录：候选人个人汇报、入党介绍人意见、政治审查与票决结果须按实际情况人工填写；程序不虚构。")
    return [str(output)]


def build_stage_batch_materials(rows: list[dict[str, Any]], roster: list[dict[str, Any]],
                                branch_name: str, committee_name: str, batch_dir: Path,
                                issues: list[str], stage: str,
                                output_dir: Path | None = None) -> list[str]:
    """只生成所选阶段；不先生成另一阶段再删除，以免被无关模板错误中断。"""
    if stage not in {"发展对象与预审材料", "预备党员材料"}:
        raise ValueError(f"不支持的批次材料阶段：{stage}")
    output = output_dir or batch_dir / "阶段批次材料"
    return _build_combined_later_batch_materials(
        rows, roster, branch_name, committee_name, batch_dir, issues, output_dir=output,
        stage=stage,
    )


def distribute_shared_materials(batch_dir: Path, rows: list[dict[str, Any]],
                                shared_dir: Path | None = None) -> int:
    """将10号讨论发展对象会议记录起的批次材料全部复制到每人文件夹。"""
    shared_dir = shared_dir or batch_dir / "后续批次材料"
    shared_files = sorted(
        (path for path in shared_dir.iterdir() if path.is_file()),
        key=lambda path: path.name,
    ) if shared_dir.exists() else []
    copies = 0
    for row in rows:
        name = safe_name(clean(column_value(row, "姓名")))
        person_dir = batch_dir / name
        person_dir.mkdir(exist_ok=True)
        for source in shared_files:
            shutil.copy2(source, person_dir / source.name)
            copies += 1
    # 10号会议记录是转发展材料的起始文件；如果批次目录已生成该文件，则每人目录都必须有副本。
    development_meeting = shared_dir / "10-讨论发展对象会议记录.docx"
    if development_meeting.exists():
        missing_people = [
            safe_name(clean(column_value(row, "姓名")))
            for row in rows
            if not (batch_dir / safe_name(clean(column_value(row, "姓名"))) / development_meeting.name).exists()
        ]
        if missing_people:
            raise RuntimeError("10-讨论发展对象会议记录未复制到个人文件夹：" + "、".join(missing_people))
    return copies


def distribute_active_meeting(target: Path, batch_dir: Path,
                              rows_in_group: list[dict[str, Any]]) -> int:
    """只向同一积极分子批次的人员文件夹复制对应会议记录。"""
    copies = 0
    for row in rows_in_group:
        person_name = safe_name(clean(column_value(row, "姓名")))
        person_dir = batch_dir / person_name
        person_dir.mkdir(exist_ok=True)
        shutil.copy2(target, person_dir / target.name)
        copies += 1
    return copies


def remove_legacy_batch_folders(batch_dir: Path) -> None:
    """清理旧版程序在批次根目录中遗留的两个中转文件夹。"""
    resolved_batch = batch_dir.resolve()
    for folder_name in ("后续批次材料", "批次会议材料"):
        folder = batch_dir / folder_name
        if not folder.is_dir():
            continue
        resolved_folder = folder.resolve()
        if resolved_folder.parent != resolved_batch:
            raise RuntimeError(f"拒绝清理非批次目录的路径：{resolved_folder}")
        shutil.rmtree(resolved_folder)


def replace_person_marker(paragraph, index: int, name: str) -> None:
    for marker in (f"xxx{index}", f"Xxx{index}", f"XXX{index}"):
        while replace_across_runs(paragraph, marker, name):
            pass


def resize_template_paragraphs(slots: list, count: int) -> list:
    """按人数增减模板人员段落；新增段落复制原有文字和格式。"""
    if not slots or count < 1:
        raise ValueError("人员段落和生成人数不能为空。")
    result = list(slots)
    seed = deepcopy(slots[-1]._p)
    while len(result) < count:
        element = deepcopy(seed)
        result[-1]._p.addnext(element)
        result.append(Paragraph(element, slots[-1]._parent))
    for paragraph in result[count:]:
        remove_paragraph(paragraph)
    return result[:count]


def resize_template_table_rows(table, count: int, header_rows: int = 0) -> None:
    """保留表头及数据行样式，将表格扩展或收缩至指定数据行数。"""
    if count < 1 or len(table.rows) <= header_rows:
        raise ValueError("表格缺少可复制的数据行，或生成人数为空。")
    seed = deepcopy(table.rows[-1]._tr)
    while len(table.rows) < header_rows + count:
        table._tbl.append(deepcopy(seed))
    while len(table.rows) > header_rows + count:
        table._tbl.remove(table.rows[-1]._tr)


def build_formal_opinion(row: dict[str, Any], committee: dict[str, Any],
                         destination: Path) -> list[str]:
    """生成单人的24号群众意见表；群众名单和具体意见保留模板内容。"""
    document = Document(FORMAL_OPINION_TEMPLATE)
    if not document.tables or len(document.tables[0].rows) < 6:
        raise ValueError("24-群众意见表模板结构异常。")
    name = clean(column_value(row, "姓名")) or MISSING
    opinion_day = parse_date(column_value(row, "群众意见表时间"))
    opinion_date = date_cn(opinion_day)
    set_paragraph(document.paragraphs[0], f"{name}同志转正征求党内外群众意见谈话表")
    table = document.tables[0]
    set_paragraph(table.rows[0].cells[1].paragraphs[0], opinion_date)
    secretary = clean(committee.get("书记"))
    organization_member = clean(committee.get("组织委员"))
    publicity_member = clean(committee.get("宣传委员"))
    other_committee_members = [
        item.strip()
        for item in re.split(r"[、,，;；/]+", clean(committee.get("其他委员")))
        if item.strip() and item.strip() not in {"无", "没有", "未填写", "无其他委员"}
    ]
    if other_committee_members:
        committee_names = "、".join(x for x in (secretary, publicity_member) if x) or MISSING
        first_party_representative = other_committee_members[0]
    else:
        committee_names = "、".join(x for x in (secretary, organization_member) if x) or MISSING
        first_party_representative = publicity_member or MISSING
    # 模板中两个“征求意见人”单元格实际为一个横向合并单元格，只写一次以免后写覆盖前写。
    set_paragraph(table.rows[1].cells[1].paragraphs[0], name)
    set_paragraph(table.rows[1].cells[4].paragraphs[0], clean(committee.get("组织委员")) or MISSING)
    set_paragraph(
        table.rows[2].cells[2].paragraphs[0],
        committee_names,
    )
    set_paragraph(
        table.rows[3].cells[2].paragraphs[0],
        f"{first_party_representative}、田静瑶、徐慧",
    )
    for paragraph in table.rows[5].cells[1].paragraphs:
        while replace_across_runs(paragraph, "xxx同志", f"{name}同志"):
            pass
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    missing = []
    if opinion_date == MISSING:
        missing.append("群众意见表时间（未填写或日期无效，不使用转正时间代替）")
    if first_party_representative == MISSING:
        missing.append("宣传委员（无第四名支委时的党员代表首位）")
    return missing


def build_formal_meeting(rows: list[dict[str, Any]], committee: dict[str, Any],
                         committee_name: str, destination: Path) -> list[str]:
    """生成25号转正会议记录，候选人顺序严格采用 Excel 行顺序。"""
    if not rows:
        raise ValueError("25-转正会议记录至少需要1名候选人。")
    document = Document(FORMAL_MEETING_TEMPLATE)
    paragraphs = list(document.paragraphs)
    if len(paragraphs) < 39 or len(document.tables) < 2:
        raise ValueError("25-转正会议记录模板结构异常。")
    names = [clean(column_value(row, "姓名")) for row in rows]
    first_name, count = names[0], len(names)
    meeting_date = date_cn(column_value(rows[0], "转正会议时间"))
    probationary_date = date_cn(column_value(rows[0], "转预备会议时间"))
    opinion_date = date_cn(parse_date(column_value(rows[0], "群众意见表时间")))
    class_issues: list[str] = []

    set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}讨论{first_name}等{count}名同志转为中共正式党员的会议记录")
    set_paragraph(paragraphs[2], f"会议时间：{meeting_date}\t会议地点：{UNIT_NAME}星空间")
    set_paragraph(paragraphs[5], f"会议主持人：{committee['书记']}\t会议记录人：{committee['组织委员']}")
    set_paragraph(paragraphs[6], f"会议主要议题：讨论{first_name}等同志转为正式党员相关事宜。")
    set_paragraph(paragraphs[7], f"1．主持人说明讨论{first_name}等同志转为正式党员相关事宜；")
    set_paragraph(paragraphs[8], (
        f"主持人：中共西安交通大学{committee_name}对{first_name}等转正对象的材料进行了审查，"
        f"各项材料整齐完备，支委会认为{first_name}等同志已经符合党员标准，建议按期转正，"
        "现提请支部党员大会讨论。"
    ))

    report_templates = paragraphs[10:16]
    intro_templates = paragraphs[17:23]
    report_slots = resize_template_paragraphs(report_templates, count)
    intro_slots = resize_template_paragraphs(intro_templates, count)
    for index, row in enumerate(rows, 1):
        name = names[index - 1]
        class_name = material_class(row, meeting_date, '转正会议记录', class_issues)
        class_display = class_name if class_name == MISSING or class_name.endswith('班') else class_name + '班'
        introducer = clean(column_value(row, "入党介绍人1")) or MISSING
        report = report_slots[index - 1]
        report_marker = min(index, len(report_templates))
        while replace_across_runs(report, f"xxx{report_marker}班", class_display):
            pass
        while replace_across_runs(report, "xxx班", class_display):
            pass
        replace_person_marker(report, report_marker, name)
        intro = intro_slots[index - 1]
        replace_person_marker(intro, min(index, len(intro_templates)), name)
        while replace_across_runs(intro, "xxx", introducer):
            pass
    set_paragraph(paragraphs[24], (
        f"组织委员：下面我代表党支部介绍一下{first_name}等{count}位同志的基本情况、现实表现、"
        f"政治审查情况和是否按期转正的意见。{first_name}等{count}位同志自{probationary_date}入党以来，"
        "认真学习理论知识，政治立场坚定，始终与党中央保持高度一致。学习上勤奋努力，力求上进，"
        f"体现了党员的先锋模范作用。支委会于{opinion_date}召开党内外群众意见座谈会征求意见，"
        f"与会同志一致同意{first_name}等同志转为正式党员。综上，支委会建议其按期转正，现提请支部党员大会讨论。"
    ))
    set_paragraph(paragraphs[28], (
        f"中共西安交通大学{committee_name}今日召开支部党员大会，就{first_name}等同志能否转为正式党员"
        "进行了讨论表决，与会同志一致同意其按期转为正式党员。希望以上同志继续以党员标准严格要求自己，"
        "努力做一名优秀的共产党员。"
    ))
    set_paragraph(paragraphs[30], f"附件：中共西安交通大学{committee_name}讨论预备党员转正名单")
    set_paragraph(paragraphs[32], f"中共西安交通大学{committee_name}")
    set_paragraph(paragraphs[33], "党支部书记签名：")
    set_paragraph(paragraphs[34], meeting_date)
    set_paragraph(paragraphs[37], f"中共西安交通大学{committee_name}审查预备党员转正名单（{meeting_date}）")

    vote_table = document.tables[0]
    resize_template_table_rows(vote_table, count, header_rows=2)
    for index, name in enumerate(names, 2):
        set_paragraph(vote_table.rows[index].cells[0].paragraphs[0], name)
    name_table = document.tables[1]
    columns = len(name_table.rows[0].cells)
    resize_template_table_rows(name_table, (count + columns - 1) // columns)
    cells = [cell for row in name_table.rows for cell in row.cells]
    for cell in cells:
        set_paragraph(cell.paragraphs[0], "")
    for index, name in enumerate(names, 1):
        set_paragraph(cells[index - 1].paragraphs[0], f"{index}. {name}")

    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    missing = list(class_issues)
    for label, value in (("转正会议时间", meeting_date), ("入党时间", probationary_date), ("群众意见表时间", opinion_date)):
        if value == MISSING:
            missing.append(label)
    return missing


def formal_person_summary(row: dict[str, Any], index: int) -> tuple[str, list[str]]:
    name = clean(column_value(row, "姓名")) or MISSING
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    if nation != MISSING and not nation.endswith("族"):
        nation += "族"
    native = clean(column_value(row, "籍贯")) or MISSING
    if native != MISSING:
        native = native.removesuffix("人") + "人"
    born = date_cn(column_value(row, "出生日期"))
    enrollment = infer_enrollment(row)
    grade = clean(column_value(row, "年级")) or MISSING
    application = date_cn(column_value(row, "递交入党申请书时间"))
    active = date_cn(column_value(row, "积极分子会议时间"))
    development = date_cn(column_value(row, "发展对象批复时间"))
    probationary = date_cn(column_value(row, "转预备会议时间"))
    text = (
        f"{index}.{name}，{sex}，{nation}，{native}，{born}出生，{enrollment}年9月入学，现为本科{grade}学生。"
        f"该同志于{application}提交入党申请，{active}确定为入党积极分子，{development}被确定为发展对象，"
        f"{probationary}被接收为中共预备党员。"
    )
    missing = []
    for label, value in (("姓名", name), ("性别", sex), ("民族", nation), ("籍贯", native),
                         ("出生日期", born), ("入学年份", enrollment), ("年级", grade),
                         ("递交入党申请书时间", application), ("积极分子会议时间", active),
                         ("发展对象批复时间", development), ("转预备会议时间", probationary)):
        if value == MISSING:
            missing.append(label)
    return text, missing


def build_formal_notice(rows: list[dict[str, Any]], committee_name: str,
                        destination: Path) -> list[str]:
    """生成26号转正公示，公示落款直接使用 Excel 的转正公示时间。"""
    if not rows:
        raise ValueError("26-转正公示至少需要1名人员。")
    document = Document(FORMAL_NOTICE_TEMPLATE)
    paragraphs = list(document.paragraphs)
    if len(paragraphs) < 17:
        raise ValueError("26-转正公示模板结构异常。")
    names = [clean(column_value(row, "姓名")) for row in rows]
    first_name, count = names[0], len(names)
    public_date = date_cn(column_value(rows[0], "转正公示时间"))
    set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}关于拟将{first_name}等{count}名同志转为中共正式党员的公示")
    set_paragraph(paragraphs[1], f"经党支部教育和考察，在听取入党介绍人、党员和群众意见的基础上，支部大会讨论通过，拟将{first_name}等同志转为中共正式党员。")

    # 模板第3、4段均为“1.”，第4段是重复槽；正式人员槽依次采用3、5、6、7、8段。
    slots = [paragraphs[3], paragraphs[5], paragraphs[6], paragraphs[7], paragraphs[8]]
    remove_paragraph(paragraphs[4])
    slots = resize_template_paragraphs(slots, count)
    missing = ["公示结束日期", "支部书记联系电话", "支部书记邮箱"]
    for index, row in enumerate(rows, 1):
        summary, person_missing = formal_person_summary(row, index)
        set_paragraph(slots[index - 1], summary)
        if person_missing:
            missing.append(f"{names[index - 1]}：" + "、".join(person_missing))
    set_paragraph(paragraphs[9], f"经党支部培养教育和考察，以上同志已基本具备党员条件，经支委会讨论，拟确定{first_name}等同志为正式党员。")
    tail = paragraphs[10].text.split("，", 1)[1] if "，" in paragraphs[10].text else "公示期间，党员和群众可据实反映有关情况。"
    set_paragraph(paragraphs[10], f"公示期自{public_date}起，结束日期待补充，{tail}")
    set_paragraph(paragraphs[14], f"中共西安交通大学{committee_name}")
    set_paragraph(paragraphs[15], "书记：")
    set_paragraph(paragraphs[16], public_date)
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)
    if public_date == MISSING:
        missing.append("转正公示时间")
    return missing


def build_formal_request(row: dict[str, Any], committee_name: str,
                         destination: Path) -> list[str]:
    """生成单人的27号转正请示，日期直接读取 Excel 的转正请示时间。"""
    document = Document(FORMAL_REQUEST_TEMPLATE)
    paragraphs = document.paragraphs
    if len(paragraphs) < 10:
        raise ValueError("27-转正请示模板结构异常。")
    name = clean(column_value(row, "姓名")) or MISSING
    sex = clean(column_value(row, "性别")) or MISSING
    nation = clean(column_value(row, "民族")) or MISSING
    if nation != MISSING and not nation.endswith("族"):
        nation += "族"
    native = clean(column_value(row, "籍贯")) or MISSING
    if native != MISSING:
        native = native.removesuffix("人") + "人"
    born = date_cn(column_value(row, "出生日期"))
    class_issues: list[str] = []
    class_name = material_class(row, column_value(row, '转正请示时间'), '转正请示', class_issues)
    class_display = class_name if class_name == MISSING or class_name.endswith('班') else class_name + '班'
    application = date_cn(column_value(row, "递交入党申请书时间"))
    active = date_cn(column_value(row, "积极分子会议时间"))
    development = date_cn(column_value(row, "发展对象批复时间"))
    probationary = date_cn(column_value(row, "转预备会议时间"))
    formal_date = date_cn(column_value(row, "转正时间"))
    meeting_date = date_cn(column_value(row, "转正会议时间"))
    request_date = date_cn(column_value(row, "转正请示时间"))
    introducer_1 = clean(column_value(row, "入党介绍人1")) or MISSING
    introducer_2 = clean(column_value(row, "入党介绍人2")) or MISSING

    set_paragraph(paragraphs[0], f"中共西安交通大学{committee_name}关于审批{name}同志转为中共正式党员的请示")
    set_paragraph(paragraphs[3], (
        f"根据发展党员有关工作规定，经支部大会讨论通过，同意{name}同志按期转为正式党员。{name}，{sex}，"
        f"{nation}，高中文化，{native}，{born}出生，现为西安交通大学{UNIT_NAME}{class_display}学生。该同志于"
        f"{application}提出入党申请，{active}被确定为入党积极分子，{development}被确定为发展对象，"
        f"{probationary}被接收为中共预备党员。预备期一年，截至{formal_date}预备期满。"
        f"入党介绍人是{introducer_1}同志、{introducer_2}同志。{name}同志在预备期间表现良好。"
    ))
    set_paragraph(paragraphs[4], (
        f"{meeting_date}，支部召开党员大会，对{name}同志转为正式党员的问题进行了讨论表决。"
        "大会有表决权的党员x名，实到会党员x名。经支部大会讨论并采取无记名投票方式进行表决。"
        "表决结果：x票赞成，0票反对，0票弃权。根据表决结果，同意其按期转正。"
    ))
    set_paragraph(paragraphs[5], f"现将{name}同志有关情况和入党材料报你们，请审批。")
    set_paragraph(paragraphs[7], f"中共西安交通大学{committee_name}")
    set_paragraph(paragraphs[8], "党支部书记签名：")
    set_paragraph(paragraphs[9], request_date)
    paragraphs[9].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraphs[9].paragraph_format.right_indent = Cm(1.5)
    remove_instruction_paragraphs(document)
    reserve_signature_space(document)
    set_all_text_black(document)
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(destination)

    missing = list(class_issues)
    for label, value in (("姓名", name), ("性别", sex), ("民族", nation), ("籍贯", native),
                         ("出生日期", born), ("班级", class_name), ("递交入党申请书时间", application),
                         ("积极分子会议时间", active), ("发展对象批复时间", development),
                         ("转预备会议时间", probationary), ("转正时间", formal_date),
                         ("转正会议时间", meeting_date), ("转正请示时间", request_date),
                         ("入党介绍人1", introducer_1), ("入党介绍人2", introducer_2)):
        if value == MISSING:
            missing.append(label)
    return missing


def fill_formal_workbook(rows: list[dict[str, Any]], branch_name: str,
                         destination: Path) -> list[str]:
    """填充27-2转正党员信息表，保留A:R正式字段并移除模板样例数据。"""
    import openpyxl
    from openpyxl.styles import PatternFill

    workbook = openpyxl.load_workbook(FORMAL_TABLE_TEMPLATE)
    sheet = workbook[workbook.sheetnames[0]]
    official_columns, header_row, sample_row = 18, 2, 3
    if sheet.max_column > official_columns:
        sheet.delete_cols(official_columns + 1, sheet.max_column - official_columns)
    request_date = date_cn(column_value(rows[0], "转正请示时间"))
    sheet["A1"] = f"{MATERIAL_COLLEGE_NAME}党委转正党员登记表——{request_date}"
    # 模板班级列偏窄，填入真实班级后会被截断；只对受影响列做局部增宽。
    sheet.column_dimensions["E"].width = max(sheet.column_dimensions["E"].width or 0, 13)
    sheet.column_dimensions["M"].width = max(sheet.column_dimensions["M"].width or 0, 18)
    headers = {clean(cell.value): cell.column for cell in sheet[header_row] if clean(cell.value)}
    issues = []
    for offset, row in enumerate(rows):
        target = sample_row + offset
        if target != sample_row:
            sheet.row_dimensions[target].height = sheet.row_dimensions[sample_row].height
            for col in range(1, official_columns + 1):
                source = sheet.cell(sample_row, col)
                cell = sheet.cell(target, col)
                if source.has_style:
                    cell._style = copy(source._style)
                if source.number_format:
                    cell.number_format = source.number_format
                if source.alignment:
                    cell.alignment = copy(source.alignment)
                if source.border:
                    cell.border = copy(source.border)
                if source.font:
                    cell.font = copy(source.font)
        name = clean(column_value(row, "姓名")) or MISSING
        values = {
            "序号": offset + 1,
            "姓名": name,
            "性别": clean(column_value(row, "性别")) or MISSING,
            "出生年月日": date_dot(column_value(row, "出生日期")),
            "班级": material_class(row, column_value(row, '转正请示时间'), '转正党员信息表', issues),
            "民族": clean(column_value(row, "民族")) or MISSING,
            "籍贯": clean(column_value(row, "籍贯")) or MISSING,
            "参加党课时间": date_range_dot(column_value(row, "短期集中培训开始时间"), column_value(row, "短期集中培训结束时间")),
            "确定为积极分子时间": date_dot(column_value(row, "积极分子会议时间")),
            "入党时间": date_dot(column_value(row, "转预备会议时间")),
            "转正时间": date_dot(column_value(row, "转正时间")),
            "情况介绍（要求对发展对象的思想、学习、工作、生活情况进行简单介绍）": MISSING,
            "所在支部": branch_name,
            "导师": clean(column_value(row, "导师")) or MISSING,
            "手机号": clean(column_value(row, "手机号")) or MISSING,
            "家庭地址（精确到门牌号）": clean(column_value(row, "家庭地址")) or MISSING,
            "身份证号": clean(column_value(row, "身份证号")) or MISSING,
            "备注": "",
        }
        for header, col in headers.items():
            sheet.cell(target, col).value = values.get(header, "")
        for col in range(1, official_columns + 1):
            cell = sheet.cell(target, col)
            cell.fill = PatternFill(fill_type=None)
            font = copy(cell.font)
            font.color = "000000"
            cell.font = font
        missing_fields = [header for header, value in values.items() if value == MISSING]
        if missing_fields:
            issues.append(f"{name}（27-2）：" + "、".join(missing_fields))
    last_row = sample_row + len(rows) - 1
    if sheet.max_row > last_row:
        sheet.delete_rows(last_row + 1, sheet.max_row - last_row)
    sheet.print_area = f"A1:R{last_row}"
    replace_workbook_organization_text(workbook)
    workbook.save(destination)
    workbook.close()
    return issues


def fill_formal_request_list(rows: list[dict[str, Any]], branch_name: str,
                             destination: Path) -> list[str]:
    """填写新增的转正请示名单，与原转正党员信息表分别生成。"""
    import openpyxl
    from openpyxl.workbook.properties import CalcProperties

    if not rows:
        raise ValueError("转正请示名单没有可生成的人员。")
    workbook = openpyxl.load_workbook(FORMAL_REQUEST_LIST_TEMPLATE)
    try:
        sheet = workbook.worksheets[0]
        headers = {re.sub(r"\s+", "", str(cell.value)): cell.column
                   for cell in sheet[2] if cell.value is not None}
        expected = ("序号", "姓名", "性别", "出生日期", "班级", "民族", "籍贯",
                    "确定为积极分子时间", "入党时间", "转正时间", "所在支部",
                    "是否按期转正", "书院审查意见")
        if any(header not in headers for header in expected):
            raise ValueError("转正请示名单表头与模板不符，请检查第2行。")
        # 先保存空白样式，扩展到任意人数时不改变模板字号、字体和边框。
        styles = [copy(sheet.cell(3, col)._style) for col in range(1, 14)]
        row_height = sheet.row_dimensions[3].height
        issues: list[str] = []
        for number, row in enumerate(rows, 1):
            target = number + 2
            sheet.row_dimensions[target].height = row_height
            for col, style in enumerate(styles, 1):
                sheet.cell(target, col)._style = copy(style)
            when = (column_value(row, "转正请示时间") or column_value(row, "转正公示时间")
                    or column_value(row, "转正会议时间"))
            class_name = material_class(row, when, "27-2-转正请示名单", issues)
            review = (row.get("书院审查意见") or row.get("学院审查意见") or "")
            values = {
                "序号": number,
                "姓名": clean(column_value(row, "姓名")),
                "性别": clean(column_value(row, "性别")),
                "出生日期": date_dot(column_value(row, "出生日期")),
                "班级": class_name,
                "民族": clean(column_value(row, "民族")),
                "籍贯": clean(column_value(row, "籍贯")),
                "确定为积极分子时间": date_dot(column_value(row, "积极分子会议时间")),
                "入党时间": date_dot(column_value(row, "转预备会议时间")),
                "转正时间": date_dot(column_value(row, "转正时间")),
                "所在支部": branch_name,
                "是否按期转正": clean(row.get("是否按期转正")),
                "书院审查意见": clean(review),
            }
            missing = []
            for header, value in values.items():
                if value == MISSING or value == "":
                    value = ""
                    missing.append(header)
                sheet.cell(target, headers[header]).value = value
            if missing:
                name = values["姓名"] or f"第{number}人"
                issues.append(f"{name}（27-2-转正请示名单，已留空）：" + "、".join(missing))
        last_row = len(rows) + 2
        if sheet.max_row > last_row:
            sheet.delete_rows(last_row + 1, sheet.max_row - last_row)
        sheet.print_area = f"A1:M{last_row}"
        if STUDENT_CATEGORY == "研究生":
            sheet.cell(2, headers["书院审查意见"]).value = "学院审查意见"
        replace_workbook_organization_text(workbook)
        workbook.calculation = CalcProperties(calcMode="autoNoTable", iterate=True,
                                               iterateCount=100, iterateDelta=0.001)
        workbook.save(destination)
        return issues
    finally:
        workbook.close()


def write_formal_unresolved_report(batch_dir: Path, branch_name: str, committee_name: str,
                                   roster: list[dict[str, Any]], issues: list[str]) -> Path:
    lines = [
        "党员转正材料生成——未明确信息与人工核对清单", "",
        f"党支部：{branch_name}", f"支部委员会：{committee_name}", "",
        "一、已录入的支委任期",
    ]
    for item in roster:
        period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
        lines.append(
            f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；组织委员 {item['组织委员']}；"
            f"宣传委员 {item['宣传委员']}；其他委员 {item['其他委员'] or '无/未填写'}"
        )
    lines += ["", "二、人员信息缺失或日期不一致"]
    lines += [f"- {issue}" for issue in issues] or ["- 无"]
    lines += ["", "三、需人工核对或完成的材料"]
    lines += [f"- {item}" for item in FORMAL_REMINDERS]
    report = batch_dir / "未明确信息.txt"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return report


def write_multi_formal_unresolved_report(
    batch_dir: Path,
    contexts: dict[str, tuple[str, list[dict[str, Any]]]],
    issues: list[str],
) -> Path:
    """为同一转正批次中的多个党支部汇总一份人工核对清单。"""
    lines = ["党员转正材料生成——未明确信息与人工核对清单", "", "一、涉及党支部及支委任期"]
    for branch_name, (committee_name, roster) in contexts.items():
        lines += ["", f"党支部：{branch_name}", f"支部委员会：{committee_name}"]
        for item in roster:
            period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
            lines.append(
                f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；组织委员 {item['组织委员']}；"
                f"宣传委员 {item['宣传委员']}；其他委员 {item['其他委员'] or '无/未填写'}"
            )
    lines += ["", "二、人员信息缺失或日期不一致"]
    lines += [f"- {issue}" for issue in issues] or ["- 无"]
    lines += ["", "三、需人工核对或完成的材料"]
    lines += [f"- {item}" for item in FORMAL_REMINDERS]
    report = batch_dir / "未明确信息.txt"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return report


def build_formal_materials(rows: list[dict[str, Any]], roster: list[dict[str, Any]],
                           branch_name: str, committee_name: str, batch_dir: Path,
                           issues: list[str], shared_dir: Path | None = None) -> tuple[dict[str, int], int]:
    stats = {"个人信息与流程表": 0, "培养联系人变更情况说明": 0, "群众意见表": 0, "转正会议记录": 0, "转正公示": 0, "转正请示": 0, "转正党员信息表": 0, "转正请示名单": 0}
    shared_dir = shared_dir or batch_dir / "转正批次材料"
    shared_dir.mkdir(exist_ok=True)
    for row in rows:
        name = safe_name(clean(column_value(row, "姓名")))
        person_dir = batch_dir / name
        person_dir.mkdir(exist_ok=True)
        if template_usable(CHECKLIST_TEMPLATE):
            shutil.copy2(CHECKLIST_TEMPLATE, person_dir / CHECKLIST_TEMPLATE.name)
        stats['个人信息与流程表'] += int(generate_personal_profile(row, roster, person_dir, issues, '转正材料'))
        stats['培养联系人变更情况说明'] += generate_contact_change_explanations(row, committee_name, person_dir, issues)
        opinion_day = parse_date(column_value(row, "群众意见表时间"))
        opinion_committee = committee_at(roster, opinion_day)
        if not template_usable(FORMAL_OPINION_TEMPLATE):
            issues.append(f"{name}：24-群众意见表模板为空或缺失。")
        elif opinion_day is None:
            issues.append(f"{name}（24-群众意见表）：群众意见表时间未填写或日期无效，未生成此表；请补充该列，不使用转正时间代替。")
        elif opinion_committee is None:
            issues.append(f"{name}（24-群众意见表）：群众意见表时间（{date_cn(opinion_day)}）未覆盖支委任期，未生成此表；请补充对应支委信息。")
        else:
            try:
                missing = build_formal_opinion(row, opinion_committee, person_dir / f"24-群众意见表_{name}.docx")
                stats["群众意见表"] += 1
                if missing:
                    issues.append(f"{name}（24-群众意见表）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：24-群众意见表生成失败（{exc}）")
        if template_usable(FORMAL_REQUEST_TEMPLATE):
            try:
                missing = build_formal_request(row, committee_name, person_dir / f"27-转正请示_{name}.docx")
                stats["转正请示"] += 1
                if missing:
                    issues.append(f"{name}（27-转正请示）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：27-转正请示生成失败（{exc}）")
        request_day = parse_date(column_value(row, "转正请示时间"))
        public_day = parse_date(column_value(row, "转正公示时间"))
        if request_day != public_day:
            issues.append(
                f"{name}：转正请示时间（{date_cn(request_day)}）与转正公示时间（{date_cn(public_day)}）不一致；"
                "两份材料仍分别按 Excel 对应列生成。"
            )

    meeting_day = parse_date(column_value(rows[0], "转正会议时间"))
    meeting_committee = committee_at(roster, meeting_day)
    if template_usable(FORMAL_MEETING_TEMPLATE) and meeting_committee:
        try:
            missing = build_formal_meeting(rows, meeting_committee, committee_name, shared_dir / "25-转正会议记录.docx")
            stats["转正会议记录"] += 1
            if missing:
                issues.append("25-转正会议记录：" + "、".join(missing))
        except Exception as exc:
            issues.append(f"25-转正会议记录生成失败（{exc}）")
    else:
        issues.append("25-转正会议记录：模板为空/缺失，或会议时间未覆盖支委任期。")
    if template_usable(FORMAL_NOTICE_TEMPLATE):
        try:
            missing = build_formal_notice(rows, committee_name, shared_dir / "26-转正公示.docx")
            stats["转正公示"] += 1
            issues.extend(f"26-转正公示：{item}" for item in missing)
        except Exception as exc:
            issues.append(f"26-转正公示生成失败（{exc}）")
    else:
        issues.append("26-转正公示模板为空或缺失。")
    if template_usable(FORMAL_TABLE_TEMPLATE):
        try:
            issues.extend(fill_formal_workbook(rows, branch_name, shared_dir / "27-2转正党员信息.xlsx"))
            stats["转正党员信息表"] += 1
        except Exception as exc:
            issues.append(f"27-2转正党员信息表生成失败（{exc}）")
    else:
        issues.append("27-2转正党员信息表模板为空或缺失。")

    if template_usable(FORMAL_REQUEST_LIST_TEMPLATE):
        try:
            issues.extend(fill_formal_request_list(rows, branch_name, shared_dir / "27-2-转正请示名单.xlsx"))
            stats["转正请示名单"] += 1
        except Exception as exc:
            issues.append(f"27-2-转正请示名单生成失败（{exc}）")
    else:
        issues.append("27-2-转正请示名单模板为空或缺失。")

    shared_files = [path for path in shared_dir.iterdir() if path.is_file()]
    copies = 0
    for row in rows:
        person_dir = batch_dir / safe_name(clean(column_value(row, "姓名")))
        for source in shared_files:
            shutil.copy2(source, person_dir / source.name)
            copies += 1
    return stats, copies


def run_formal_workflow(branch_name: str, committee_name: str) -> None:
    print("\n当前模式：转正材料")
    IMPORT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    files = sorted(
        path for path in IMPORT_DIR.iterdir()
        if path.suffix.lower() in {".xlsx", ".xls", ".csv"} and is_member_data_file(path)
    )
    if not files:
        print(f"请先将金山文档导出的 Excel/CSV 放入：\n{IMPORT_DIR}")
        return
    source_name = choose([path.name for path in files], "请选择党员信息导出文件：")
    source = next(path for path in files if path.name == source_name)
    rows = read_party_member_rows(source)
    rows = filter_rows_for_selected_branch(rows, branch_name)
    if not rows:
        print("所选党支部没有可生成的人员。")
        return
    batches = sorted({
        clean(column_value(row, DEVELOPMENT_BATCH_COLUMN))
        for row in rows
        if clean(column_value(row, DEVELOPMENT_BATCH_COLUMN))
    })
    if not batches:
        print("人员主表的“发展对象批次”列没有可选数据。")
        return
    batch = choose(batches, "请选择发展对象批次（转正阶段）：")
    selected = [
        row for row in rows
        if clean(column_value(row, DEVELOPMENT_BATCH_COLUMN)) == batch
        and clean(column_value(row, "姓名"))
    ]
    branch_groups = {branch_name: selected}
    batch_dir = generation_batch_directory(branch_name, "转正材料", batch)
    batch_dir.mkdir(parents=True, exist_ok=True)
    issues: list[str] = []
    total_stats = {"个人信息与流程表": 0, "培养联系人变更情况说明": 0, "群众意见表": 0, "转正会议记录": 0, "转正公示": 0, "转正请示": 0, "转正党员信息表": 0, "转正请示名单": 0}
    total_copies = 0
    contexts: dict[str, tuple[str, list[dict[str, Any]]]] = {}
    with tempfile.TemporaryDirectory(prefix="party_formal_materials_") as temporary_directory:
        staging_root = Path(temporary_directory)
        for index, (branch_name, branch_rows) in enumerate(branch_groups.items(), 1):
            relevant_dates = []
            for row in branch_rows:
                for field in ("群众意见表时间", "转正时间", "转正会议时间", "转正请示时间", "转正公示时间"):
                    value = parse_date(column_value(row, field))
                    if value:
                        relevant_dates.append(value)
            if not relevant_dates:
                issues.append(f"{branch_name}：所选人员没有有效日期，无法确定支委任期。")
                continue
            roster = load_or_ask_committee_roster(branch_name, min(relevant_dates))
            contexts[branch_name] = (committee_name, roster)
            print(f"\n按用户所选党支部生成：{branch_name}（{len(branch_rows)}人）")
            stats, copies = build_formal_materials(
                branch_rows, roster, branch_name, committee_name, batch_dir, issues,
                shared_dir=staging_root / f"支部材料-{index}",
            )
            for key, value in stats.items():
                total_stats[key] += value
            total_copies += copies
    report = write_multi_formal_unresolved_report(batch_dir, contexts, issues)
    print("\n已生成：" + "、".join(f"{value}份{key}" for key, value in total_stats.items()) + "。")
    print(f"材料目录：\n{batch_dir}")
    print(f"已将 {total_copies} 份各支部批次共用材料复制到对应人员文件夹。")
    print(f"未明确信息与人工核对清单：\n{report}")
    print("\n提醒：转正公示和转正请示分别读取 Excel 对应日期；若两列不一致，程序不会擅自覆盖，会在清单中提示。")


def write_unresolved_report(batch_dir: Path, branch_name: str, committee_name: str,
                            roster: list[dict[str, Any]], person_issues: list[str]) -> Path:
    lines = [
        "党员发展材料生成——未明确信息与人工核对清单",
        "",
        f"党支部：{branch_name}",
        f"支部委员会：{committee_name}",
        "",
        "一、已录入的支委任期",
    ]
    for item in roster:
        period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
        others = item["其他委员"] or "无/未填写"
        lines.append(
            f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；"
            f"组织委员 {item['组织委员']}；宣传委员 {item['宣传委员']}；其他委员 {others}"
        )
    lines += ["", "二、人员信息缺失或待核对"]
    lines += [f"- {issue}" for issue in person_issues] or ["- 无"]
    lines += [
        "",
        "三、会议材料需人工核对（积极分子会议记录按当届支委自动填写参会人和人数；其他会议的人数、票数仍按模板保留）",
        "- 主持人应为会议当日支部书记；记录人应为会议当日组织委员。",
        "- 请核对参会党员名单、应到/实到人数、请假情况、表决票数、会议日期与签字。",
        f"- 模板中既有的会议地点“{UNIT_NAME}星空间”或谈话地点“东六舍106室”保持不处理。",
        "",
        "四、需人工完成或外部补齐的材料",
    ]
    lines += [f"- {item}" for item in MANUAL_REMINDERS]
    report = batch_dir / "未明确信息.txt"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return report


def write_multi_unresolved_report(
    batch_dir: Path,
    contexts: dict[str, tuple[str, list[dict[str, Any]]]],
    person_issues: list[str],
) -> Path:
    """为同一发展批次中的多个党支部汇总一份人工核对清单。"""
    lines = ["党员发展材料生成——未明确信息与人工核对清单", "", "一、涉及党支部及支委任期"]
    for branch_name, (committee_name, roster) in contexts.items():
        lines += ["", f"党支部：{branch_name}", f"支部委员会：{committee_name}"]
        for item in roster:
            period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
            others = item["其他委员"] or "无/未填写"
            lines.append(
                f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；"
                f"组织委员 {item['组织委员']}；宣传委员 {item['宣传委员']}；其他委员 {others}"
            )
    lines += ["", "二、人员信息缺失或待核对"]
    lines += [f"- {issue}" for issue in person_issues] or ["- 无"]
    lines += [
        "",
        "三、会议材料需人工核对（积极分子会议记录按本人所属支部和当届支委自动填写；其他会议的人数、票数仍按模板保留）",
        "- 主持人应为会议当日支部书记；记录人应为会议当日组织委员。",
        "- 请核对参会党员名单、应到/实到人数、请假情况、表决票数、会议日期与签字。",
        f"- 模板中既有的会议地点“{UNIT_NAME}星空间”或谈话地点“东六舍106室”保持不处理。",
        "",
        "四、需人工完成或外部补齐的材料",
    ]
    lines += [f"- {item}" for item in MANUAL_REMINDERS]
    report = batch_dir / "未明确信息.txt"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return report


def choose_member_source_rows() -> tuple[Path, list[dict[str, Any]]] | None:
    IMPORT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    files = sorted(
        path for path in IMPORT_DIR.iterdir()
        if path.suffix.lower() in {".xlsx", ".xls", ".csv"} and is_member_data_file(path)
    )
    if not files:
        print(f"请先将党员信息 Excel/CSV 放入：\n{IMPORT_DIR}")
        return None
    source_name = choose([path.name for path in files], "请选择党员信息导出文件：")
    source = next(path for path in files if path.name == source_name)
    return source, read_party_member_rows(source)


def choose_batch_rows(
    rows: list[dict[str, Any]], batch_field: str, prompt: str
) -> tuple[str, list[dict[str, Any]]] | None:
    batches = sorted({
        clean(column_value(row, batch_field))
        for row in rows
        if clean(column_value(row, batch_field))
    })
    if not batches:
        print(f"人员主表的“{batch_field}”列没有可选数据。")
        return None
    batch = choose(batches, prompt)
    selected = [
        row for row in rows
        if clean(column_value(row, batch_field)) == batch
        and clean(column_value(row, "姓名"))
    ]
    if not selected:
        print("该批次没有可生成的人员。")
        return None
    return batch, selected


def stage_roster(
    rows: list[dict[str, Any]], branch_name: str, date_fields: tuple[str, ...],
    issues: list[str], stage: str,
) -> list[dict[str, Any]]:
    relevant_dates = [
        parsed
        for row in rows
        for field in date_fields
        if (parsed := parse_date(column_value(row, field)))
    ]
    if relevant_dates:
        return load_or_ask_committee_roster(branch_name, min(relevant_dates))
    issues.append(f"{stage}：所选批次没有有效时间节点，无法确定支委任期。")
    try:
        return read_branch_committee_roster(branch_name)
    except Exception as exc:
        issues.append(f"支委信息表读取失败：{exc}")
        return []


def append_date_order_warning(
    rows: list[dict[str, Any]], fields: tuple[str, ...], issues: list[str], stage: str
) -> None:
    if not rows:
        return
    dated = [(field, parse_date(column_value(rows[0], field))) for field in fields]
    previous_field = ""
    previous_date: date | None = None
    for field, value in dated:
        if value and previous_date and value < previous_date:
            issues.append(
                f"{stage}：时间顺序异常，“{field}”{date_cn(value)}早于"
                f"“{previous_field}”{date_cn(previous_date)}，请核对流程梳理工作表。"
            )
        if value:
            previous_field, previous_date = field, value


def write_stage_unresolved_report(
    batch_dir: Path, stage: str, batch: str, branch_name: str,
    committee_name: str, roster: list[dict[str, Any]], issues: list[str],
) -> Path:
    lines = [
        f"党员发展材料生成——{stage}未明确信息与人工核对清单", "",
        f"批次：{batch}", f"党支部：{branch_name}", f"支部委员会：{committee_name}", "",
        "一、支委任期",
    ]
    if roster:
        for item in sorted(roster, key=lambda value: value["开始"]):
            period = f"至{date_cn(item['截止'])}" if item["截止"] else "至今"
            lines.append(
                f"- {date_cn(item['开始'])}{period}：书记 {item['书记']}；"
                f"组织委员 {item['组织委员']}；宣传委员 {item['宣传委员']}；"
                f"其他委员 {item['其他委员'] or '无/未填写'}"
            )
    else:
        lines.append("- 未读取到有效支委任期。")
    lines += ["", "二、缺失信息与数据核对"]
    lines += [f"- {item}" for item in issues] or ["- 无"]
    lines += ["", "三、本阶段需人工完成或核对"]
    lines += [f"- {item}" for item in STAGE_REMINDERS[stage]]
    report = batch_dir / "未明确信息.txt"
    report.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return report


def run_active_stage_workflow(branch_name: str, committee_name: str) -> None:
    print("\n当前阶段：积极分子材料（生成2—6；1、7、8不自动生成）")
    source_result = choose_member_source_rows()
    if not source_result:
        return
    _source, rows = source_result
    rows = filter_rows_for_selected_branch(rows, branch_name)
    if not rows:
        print("所选党支部没有可生成的人员。")
        return
    batch_result = choose_batch_rows(rows, ACTIVE_BATCH_COLUMN, "请选择积极分子批次：")
    if not batch_result:
        return
    batch, selected = batch_result
    batch_dir = generation_batch_directory(branch_name, "积极分子材料", batch)
    batch_dir.mkdir(parents=True, exist_ok=True)
    issues: list[str] = []
    append_date_order_warning(
        selected,
        ("递交入党申请书时间", "谈话时间", "推荐登记表时间", "积极分子会议时间", "积极分子备案报告时间", "积极分子批复时间"),
        issues,
        "积极分子材料",
    )
    roster = stage_roster(
        selected, branch_name,
        ("谈话时间", "积极分子会议时间", "积极分子备案报告时间", "积极分子批复时间"),
        issues, "积极分子材料",
    )
    counts = {"个人信息与流程表": 0, "培养联系人变更情况说明": 0, "谈话记录": 0, "推荐登记表": 0, "积极分子会议记录": 0, "备案报告": 0, "党委批复": 0}

    for row in selected:
        name = safe_name(clean(column_value(row, "姓名")))
        person_dir = batch_dir / name
        person_dir.mkdir(exist_ok=True)
        if template_usable(CHECKLIST_TEMPLATE):
            shutil.copy2(CHECKLIST_TEMPLATE, person_dir / "0-党员材料清单.docx")

        counts['个人信息与流程表'] += int(generate_personal_profile(row, roster, person_dir, issues))
        counts['培养联系人变更情况说明'] += generate_contact_change_explanations(row, committee_name, person_dir, issues)

        talk_committee = committee_at(roster, parse_date(column_value(row, "谈话时间")))
        if template_usable(TALK_TEMPLATE) and talk_committee:
            try:
                missing = build_talk_record(row, talk_committee, committee_name, person_dir / f"2-入党申请人谈话记录_{name}.docx")
                counts["谈话记录"] += 1
                if missing:
                    issues.append(f"{name}（谈话记录）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：谈话记录生成失败（{exc}）")
        else:
            issues.append(f"{name}：谈话日期无效、未覆盖支委任期或模板不可用，未生成谈话记录。")

        if template_usable(RECOMMEND_TEMPLATE):
            try:
                missing = build_recommendation_form(row, person_dir / f"3-推荐登记表_{name}.docx")
                counts["推荐登记表"] += 1
                if missing:
                    issues.append(f"{name}（推荐登记表）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：推荐登记表生成失败（{exc}）")

        active_committee = committee_at(roster, parse_date(column_value(row, "积极分子会议时间")))
        if template_usable(ACTIVE_MEETING_TEMPLATE) and active_committee:
            try:
                target = person_dir / f"4-入党积极分子会议记录_{name}.docx"
                for warning in build_active_member_meeting(row, active_committee, committee_name, target):
                    issues.append(f"{name}（积极分子会议记录）：{warning}")
                counts["积极分子会议记录"] += 1
            except Exception as exc:
                issues.append(f"{name}：积极分子会议记录生成失败（{exc}）")
        else:
            issues.append(f"{name}：积极分子会议日期无效、未覆盖支委任期或模板不可用。")

        if template_usable(ACTIVE_FILING_TEMPLATE):
            try:
                missing = build_active_filing_report(row, committee_name, person_dir / f"5-积极分子备案报告_{name}.docx")
                counts["备案报告"] += 1
                if missing:
                    issues.append(f"{name}（备案报告）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：积极分子备案报告生成失败（{exc}）")

        if template_usable(ACTIVE_REPLY_TEMPLATE):
            try:
                missing = build_active_reply(row, committee_name, person_dir / f"6-积极分子党委批复_{name}.docx")
                counts["党委批复"] += 1
                if missing:
                    issues.append(f"{name}（积极分子党委批复）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：积极分子党委批复生成失败（{exc}）")

    report = write_stage_unresolved_report(
        batch_dir, "积极分子材料", batch, branch_name, committee_name, roster, issues
    )
    print("\n已生成：" + "、".join(f"{value}份{key}" for key, value in counts.items()) + "。")
    print(f"材料目录：\n{batch_dir}\n未明确信息与人工核对清单：\n{report}")


def run_development_stage_workflow(
    stage: str, branch_name: str, committee_name: str
) -> None:
    print(f"\n当前阶段：{stage}")
    source_result = choose_member_source_rows()
    if not source_result:
        return
    _source, rows = source_result
    rows = filter_rows_for_selected_branch(rows, branch_name)
    if not rows:
        print("所选党支部没有可生成的人员。")
        return
    batch_result = choose_batch_rows(rows, DEVELOPMENT_BATCH_COLUMN, f"请选择发展对象批次（{stage}）：")
    if not batch_result:
        return
    batch, selected = batch_result
    batch_dir = generation_batch_directory(branch_name, stage, batch)
    batch_dir.mkdir(parents=True, exist_ok=True)
    issues: list[str] = []

    if stage == "发展对象与预审材料":
        date_fields = (
            "发展对象会议时间", "发展对象备案报告时间", "发展对象批复时间",
            "政审报告时间", "预审请示时间", "预审批复时间",
        )
    else:
        date_fields = ("转预备会议时间", "转预备请示时间", "转预备党委批复时间")
    append_date_order_warning(selected, date_fields, issues, stage)
    roster = stage_roster(selected, branch_name, date_fields, issues, stage)

    political_count = 0
    profile_count = 0
    contact_change_count = 0
    for row in selected:
        name = safe_name(clean(column_value(row, "姓名")))
        person_dir = batch_dir / name
        person_dir.mkdir(exist_ok=True)
        if template_usable(CHECKLIST_TEMPLATE):
            shutil.copy2(CHECKLIST_TEMPLATE, person_dir / "0-党员材料清单.docx")
        profile_count += int(generate_personal_profile(row, roster, person_dir, issues, stage))
        contact_change_count += generate_contact_change_explanations(row, committee_name, person_dir, issues)
        if stage == "发展对象与预审材料":
            if template_usable(POLITICAL_REVIEW_TEMPLATE):
                try:
                    missing = build_political_review(
                        row, branch_name, committee_name,
                        person_dir / f"13-政治审查报告_{name}.docx",
                    )
                    political_count += 1
                    if missing:
                        issues.append(f"{name}（政治审查报告）：" + "、".join(missing))
                except Exception as exc:
                    issues.append(f"{name}：政治审查报告生成失败（{exc}）")
            else:
                issues.append(f"{name}：13-政治审查报告模板为空或缺失。")

    with tempfile.TemporaryDirectory(prefix="party_stage_materials_") as temporary_directory:
        stage_dir = Path(temporary_directory) / safe_name(stage)
        build_stage_batch_materials(
            selected, roster, branch_name, committee_name, batch_dir, issues, stage,
            output_dir=stage_dir,
        )
        stage_files = sorted(path.name for path in stage_dir.iterdir() if path.is_file())
        shared_copies = distribute_shared_materials(batch_dir, selected, shared_dir=stage_dir)

    report = write_stage_unresolved_report(
        batch_dir, stage, batch, branch_name, committee_name, roster, issues
    )
    if political_count:
        print(f"\n已生成 {political_count} 份13-政治审查报告。")
    print(f'已生成 {profile_count} 份个人信息与党员发展流程表。')
    print(f'已生成 {contact_change_count} 份培养联系人变更情况说明。')
    print(f"本阶段批次材料：{'、'.join(stage_files) if stage_files else '无'}")
    print(f"已复制 {shared_copies} 份批次共用材料到个人文件夹。")
    print(f"材料目录：\n{batch_dir}\n未明确信息与人工核对清单：\n{report}")


def main() -> None:
    print("党员发展材料生成器")
    ensure_undergraduate_template_names()
    material_stage = choose(MATERIAL_STAGES, "请选择本次生成阶段：")
    student_type = choose(["本科生", "研究生"], "请选择本次办理人员类型：")
    college = choose_college()
    configure_student_category("本科" if student_type == "本科生" else "研究生")
    print(
        f"\n当前学院：{CURRENT_COLLEGE_NAME}；材料学院名称：{MATERIAL_COLLEGE_NAME}；"
        f"培养单位：{UNIT_NAME}；使用“-{STUDENT_CATEGORY}”模板。"
    )
    branch_name, committee_name = choose_branch()
    print(f"\n当前党支部：{branch_name}\n对应支部委员会：{committee_name}")
    if material_stage == "积极分子材料":
        run_active_stage_workflow(branch_name, committee_name)
    elif material_stage in {"发展对象与预审材料", "预备党员材料"}:
        run_development_stage_workflow(material_stage, branch_name, committee_name)
    else:
        run_formal_workflow(branch_name, committee_name)
    return

    # 以下为旧版整段生成流程，保留用于兼容历史版本代码；新版入口不会执行。
    student_type = choose(["本科生", "研究生"], "请选择本次办理人员类型：")
    college = choose_college()
    configure_student_category("本科" if student_type == "本科生" else "研究生")
    print(f"\n当前培养单位：{UNIT_NAME}；使用“-{STUDENT_CATEGORY}”模板。")
    branch_name, committee_name = choose_branch()
    print(f"\n当前党支部：{branch_name}\n对应支部委员会：{committee_name}")
    material_type = choose(["转预备材料", "转正材料"], "请选择本次办理的材料类型：")
    if material_type == "转正材料":
        run_formal_workflow(branch_name, committee_name)
        return
    print("\n当前模式：转预备材料")
    if not TALK_TEMPLATE.exists():
        print(f"未找到谈话记录模板：{TALK_TEMPLATE}")
        return
    IMPORT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    files = sorted(
        path for path in IMPORT_DIR.iterdir()
        if path.suffix.lower() in {".xlsx", ".xls", ".csv"} and is_member_data_file(path)
    )
    if not files:
        print(f"请先将金山文档导出的 Excel/CSV 放入：\n{IMPORT_DIR}")
        return
    source_name = choose([path.name for path in files], "请选择党员信息导出文件：")
    source = next(path for path in files if path.name == source_name)
    rows = read_rows(source)
    rows = filter_rows_for_selected_branch(rows, branch_name)
    if not rows:
        print("所选党支部没有可生成的人员。")
        return
    if not rows or DEVELOPMENT_BATCH_COLUMN not in rows[0]:
        print(f"未找到“{DEVELOPMENT_BATCH_COLUMN}”列，请检查导出表。")
        return
    batches = sorted({clean(row.get(DEVELOPMENT_BATCH_COLUMN, "")) for row in rows if clean(row.get(DEVELOPMENT_BATCH_COLUMN, ""))})
    if not batches:
        print("发展对象批次列没有可选数据。")
        return
    batch = choose(batches, "请选择发展对象批次：")
    selected = [row for row in rows if clean(row.get(DEVELOPMENT_BATCH_COLUMN, "")) == batch and clean(column_value(row, "姓名"))]
    if not selected:
        print("该批次没有可生成的人员。")
        return
    branch_groups = {branch_name: selected}

    batch_dir = generation_batch_directory(branch_name, "旧版转预备材料", batch)
    batch_dir.mkdir(parents=True, exist_ok=True)
    issues: list[str] = []
    contexts: dict[str, tuple[str, list[dict[str, Any]]]] = {}
    row_contexts: dict[int, tuple[str, str, list[dict[str, Any]]]] = {}
    for branch_name, branch_rows in branch_groups.items():
        talk_dates = [parse_date(column_value(row, "谈话时间")) for row in branch_rows]
        valid_talk_dates = [value for value in talk_dates if value]
        committee_name = committee_name_for_branch(branch_name)
        if valid_talk_dates:
            roster = load_or_ask_committee_roster(branch_name, min(valid_talk_dates))
        else:
            roster = []
            issues.append(f"{branch_name}：本支部所选人员没有有效谈话时间，无法确定支委任期。")
        contexts[branch_name] = (committee_name, roster)
        for row in branch_rows:
            row_contexts[id(row)] = (branch_name, committee_name, roster)
        print(f"\n按用户所选党支部生成：{branch_name}（{len(branch_rows)}人）")

    generated_talks = 0
    generated_recommendations = 0
    generated_reports = 0
    generated_replies = 0
    generated_political_reviews = 0
    generated_meetings = 0
    for row in selected:
        branch_name, committee_name, roster = row_contexts[id(row)]
        name = safe_name(clean(column_value(row, "姓名")))
        talk_date = parse_date(column_value(row, "谈话时间"))
        committee = committee_at(roster, talk_date)
        person_dir = batch_dir / name
        person_dir.mkdir(exist_ok=True)
        if CHECKLIST_TEMPLATE.exists():
            shutil.copy2(CHECKLIST_TEMPLATE, person_dir / "0-党员材料清单.docx")
        else:
            issues.append(f"{name}：未找到 0-党员材料清单.docx 模板。")

        if committee is None:
            issues.append(f"{name}：谈话日期无效或未覆盖对应支委任期，未生成谈话记录。")
        else:
            try:
                missing = build_talk_record(row, committee, committee_name, person_dir / f"2-入党申请人谈话记录_{name}.docx")
                generated_talks += 1
                if missing:
                    issues.append(f"{name}（谈话记录）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：谈话记录生成失败（{exc}）")

        if RECOMMEND_TEMPLATE.exists():
            try:
                missing = build_recommendation_form(row, person_dir / f"3-推荐登记表_{name}.docx")
                generated_recommendations += 1
                if missing:
                    issues.append(f"{name}（推荐登记表）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：推荐登记表生成失败（{exc}）")
        else:
            issues.append(f"{name}：未找到 3-推荐登记表.docx 模板。")

        if ACTIVE_FILING_TEMPLATE.exists():
            try:
                missing = build_active_filing_report(row, committee_name, person_dir / f"5-积极分子备案报告_{name}.docx")
                generated_reports += 1
                if missing:
                    issues.append(f"{name}（备案报告）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：备案报告生成失败（{exc}）")
        else:
            issues.append(f"{name}：未找到 5-积极分子备案报告.docx 模板。")

        if ACTIVE_REPLY_TEMPLATE.exists():
            try:
                missing = build_active_reply(row, committee_name, person_dir / f"6-积极分子党委批复_{name}.docx")
                generated_replies += 1
                if missing:
                    issues.append(f"{name}（积极分子党委批复）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：积极分子党委批复生成失败（{exc}）")
        else:
            issues.append(f"{name}：未找到 6-积极分子党委批复.docx 模板。")

        if POLITICAL_REVIEW_TEMPLATE.exists() and POLITICAL_REVIEW_TEMPLATE.stat().st_size > 0:
            try:
                missing = build_political_review(
                    row, branch_name, committee_name,
                    person_dir / f"13-政治审查报告_{name}.docx",
                )
                generated_political_reviews += 1
                if missing:
                    issues.append(f"{name}（政治审查报告）：" + "、".join(missing))
            except Exception as exc:
                issues.append(f"{name}：政治审查报告生成失败（{exc}）")
        else:
            issues.append(f"{name}：未找到非空的 13-政治审查报告.docx 模板。")

        active_meeting_date = parse_date(column_value(row, "积极分子会议时间"))
        active_committee = committee_at(roster, active_meeting_date)
        if active_committee is None:
            issues.append(f"{name}：积极分子会议日期无效或未覆盖对应支委任期，未生成积极分子会议记录。")
        elif not ACTIVE_MEETING_TEMPLATE.exists():
            issues.append(f"{name}：未找到 4-入党积极分子会议记录.docx 模板。")
        else:
            try:
                target = person_dir / f"4-入党积极分子会议记录_{name}.docx"
                for warning in build_active_member_meeting(row, active_committee, committee_name, target):
                    issues.append(f"{name}（积极分子会议记录）：{warning}")
                generated_meetings += 1
            except Exception as exc:
                issues.append(f"{name}：积极分子会议记录生成失败（{exc}）")

    remove_legacy_batch_folders(batch_dir)
    # 后续批次共用文件只在系统临时目录中生成；复制到个人文件夹后自动清理。
    with tempfile.TemporaryDirectory(prefix="party_materials_") as temporary_directory:
        staging_root = Path(temporary_directory)
        shared_copies = 0
        for index, (branch_name, branch_rows) in enumerate(branch_groups.items(), 1):
            committee_name, roster = contexts[branch_name]
            later_dir = staging_root / f"后续批次材料-{index}"
            build_later_batch_materials(
                branch_rows, roster, branch_name, committee_name, batch_dir, issues,
                output_dir=later_dir,
            )
            shared_copies += distribute_shared_materials(batch_dir, branch_rows, shared_dir=later_dir)
    report = write_multi_unresolved_report(batch_dir, contexts, issues)
    print(f"\n已生成：{generated_talks} 份谈话记录、{generated_recommendations} 份推荐登记表、{generated_reports} 份积极分子备案报告、{generated_replies} 份积极分子党委批复、{generated_political_reviews} 份政治审查报告、{generated_meetings} 份积极分子会议记录。")
    print(f"材料目录：\n{batch_dir}")
    print(f"已将 {shared_copies} 份各支部批次共用材料复制到对应人员文件夹（包括10-讨论发展对象会议记录及其后材料）。")
    print(f"未明确信息与人工核对清单：\n{report}")
    print("\n提醒：积极分子会议记录的参会人、应参加人数和实到人数已按当届支委自动填写；其他会议的参会名单、人数和票数仍请按实际人工核对。")
    if issues:
        print("\n以下人员存在待补充信息：")
        for item in issues:
            print("- " + item)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n已取消，未继续生成。")
