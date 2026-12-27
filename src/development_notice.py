"""按批次生成发展对象公示，保留用户模板字体和段落格式。"""
from copy import deepcopy
from datetime import date, datetime, timedelta
import math
import re
import unicodedata

from docx import Document
from docx.text.paragraph import Paragraph
from working_days import notice_end

DATE_ALIASES = (
    "发展对象公示时间", "发展对象公示日期", "发展对象公示开始时间",
    "发展对象公示起始时间", "发展对象公示开始日期", "发展对象公示起始日期",
    "发展对象公式时间",
)


def text(value):
    if value is None or isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).strip()


def key(value):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value)))


def exact_values(row, aliases):
    """不模糊匹配，避免把结束时间或个人联系电话当作公示起始日/支部联系方式。"""
    keys = {key(alias) for alias in aliases}
    return [value for header, value in row.items() if key(header) in keys and text(value)]


def precise_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isfinite(value) and 20000 <= value <= 100000:
            return (datetime(1899, 12, 30) + timedelta(days=value)).date()
        return None
    match = re.fullmatch(
        r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[T\s]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?",
        unicodedata.normalize("NFKC", text(value)),
    )
    if match:
        try:
            return date(*map(int, match.groups()))
        except ValueError:
            pass
    return None


def date_text(day):
    return f"{day.year}年{day.month}月{day.day}日" if day else ""


def common_date(rows, aliases, label, issues):
    values = []
    missing = False
    for row in rows:
        raw = exact_values(row, aliases)
        parsed = [precise_date(value) for value in raw]
        if not raw or any(day is None for day in parsed):
            missing = True
        values.extend(day for day in parsed if day is not None)
    if missing:
        issues.append(f"发展对象公示：{label}缺失或不是有效的完整年月日；相应日期留空，请补充。")
    if len(set(values)) > 1:
        issues.append(f"发展对象公示：同批人员的{label}不一致；相应日期留空，请核对。")
    return values[0] if values and not missing and len(set(values)) == 1 else None


def shared_text(rows, aliases, label, issues):
    values = {text(value) for row in rows for value in exact_values(row, aliases)}
    if len(values) == 1:
        return next(iter(values))
    issues.append(f"发展对象公示：{label}{'存在多个值' if values else '未填写'}；已保留模板联系方式，请核对。")
    return ""


def set_text(paragraph, value):
    # 只改文本，继承模板第一处非空文字的字体，不更改段落缩进、对齐和字号。
    runs = paragraph.runs
    first = next((run for run in runs if run.text.strip()), runs[0] if runs else None)
    if first is None:
        paragraph.add_run(value)
    else:
        for run in runs:
            run.text = value if run is first else ""


def build_notice(template, output, rows, branch_name, *, college_name,
                 material_college_name, academy_name, category, getter,
                 class_resolver, enrollment, issues):
    if not rows:
        raise ValueError("发展对象公示没有选中人员")
    document = Document(template)
    paragraphs = document.paragraphs

    def locate(predicate, label):
        matches = [p for p in paragraphs if predicate(re.sub(r"\s+", "", p.text))]
        if len(matches) != 1:
            raise ValueError(f"发展对象公示模板的{label}无法唯一识别，请检查模板")
        return matches[0]

    title = locate(lambda t: t.startswith("关于将") and t.endswith("公示"), "标题")
    lead = locate(lambda t: t.startswith("经") and "支部委员会讨论" in t, "正文首段")
    prototype = locate(lambda t: "提交入党申请" in t and "出生" in t, "个人介绍段")
    period = locate(lambda t: t.startswith("公示时间"), "公示日期")
    address = locate(lambda t: t.startswith("地址："), "地址")
    phone = locate(lambda t: t.startswith("电话："), "电话")
    email = locate(lambda t: t.startswith("邮箱："), "邮箱")
    signature = locate(lambda t: t.startswith("中共西安交通大学") and t.endswith("党支部"), "支部落款")
    # python-docx 每次访问 paragraphs 都会包装新对象，以底层节点定位。
    signature_index = next(i for i, p in enumerate(paragraphs) if p._p is signature._p)
    closing = next((p for p in paragraphs[signature_index + 1:] if p.text.strip()), None)
    if closing is None or not all(part in closing.text for part in ("年", "月", "日")):
        raise ValueError("发展对象公示模板缺少落款日期")

    start = common_date(rows, DATE_ALIASES, "发展对象公示时间", issues)
    meeting = common_date(rows, ("发展对象会议时间",), "发展对象会议时间", issues)
    end = None
    if start:
        try:
            end = notice_end(start)
        except ValueError as exc:
            issues.append(f"发展对象公示：{exc}。")
    first = text(getter(rows[0], "姓名"))
    subjects = f"{first}同志" if len(rows) == 1 else f"{first}等{len(rows)}名同志"
    set_text(title, f"关于将{subjects}列为发展对象的公示")
    set_text(lead, f"经{date_text(meeting)}支部委员会讨论并报西安交通大学{college_name}党委同意，"
             f"确定{subjects}为发展对象。现将其有关情况公示如下：")

    for index, row in enumerate(rows, 1):
        name = text(getter(row, "姓名"))
        missing = []

        def value(field):
            result = text(getter(row, field))
            if not result:
                missing.append(field)
            return result

        def day_value(field):
            result = precise_date(getter(row, field))
            if not result:
                missing.append(field)
            return date_text(result)

        sex, nation, native = value("性别"), value("民族"), value("籍贯")
        nation = nation if not nation or nation.endswith("族") else nation + "族"
        native = native if not native or native.endswith("人") else native + "人"
        born = day_value("出生日期")
        entry_raw = value("入学年份") or text(enrollment(row))
        entry_date = precise_date(entry_raw)
        if entry_date:
            entry = f"{entry_date.year}年{entry_date.month}月"
        else:
            entry_match = re.fullmatch(r"(\d{4})(?:年|[-/.])?(?:(\d{1,2})月?)?", entry_raw)
            entry = ""
            if entry_match:
                year, month = entry_match.groups()
                if not month or 1 <= int(month) <= 12:
                    entry = f"{year}年" + (f"{int(month)}月" if month else "")
        if entry:
            missing = [field for field in missing if field != "入学年份"]
        else:
            missing.append("入学年份/时间")
        class_name = class_resolver(row, start, "发展对象公示", issues)
        if class_name == "待补充":
            class_name = ""
        if class_name and not class_name.endswith("班"):
            class_name += "班"
        school = f"西安交通大学{material_college_name}" + (academy_name if category == "本科" else "")
        application = day_value("递交入党申请书时间")
        active = day_value("积极分子会议时间")
        new = Paragraph(deepcopy(prototype._p), prototype._parent)
        prototype._p.addprevious(new._p)
        set_text(new, f"{name}，{sex}，{nation}，{native}，{born}出生，{entry}入学，"
                 f"现为{school}{class_name}学生。该同志于{application}提交入党申请，"
                 f"{active}确定其为入党积极分子。")
        if missing:
            issues.append(f"发展对象公示第{index}人（{name}）：以下信息缺失或无效，已留空：{'、'.join(dict.fromkeys(missing))}。")
    prototype._p.getparent().remove(prototype._p)
    set_text(period, f"公示时间：从{date_text(start)}起至{date_text(end)}止。")
    supplied_address = {text(v) for row in rows for v in exact_values(row, ("公示地址", "发展对象公示地址"))}
    set_text(address, "地    址：" + (next(iter(supplied_address)) if len(supplied_address) == 1 else "西安交通大学"))
    phone_value = shared_text(rows, ("公示联系电话", "发展对象公示联系电话", "支部书记联系电话"), "支部书记/公示联系电话", issues)
    email_value = shared_text(rows, ("公示邮箱", "发展对象公示邮箱", "支部书记邮箱"), "支部书记/公示邮箱", issues)
    # Excel 未提供明确的支部联系方式时保留模板，不能将原有电话、邮箱清空。
    if phone_value:
        set_text(phone, "电    话：" + phone_value)
    if email_value:
        set_text(email, "邮    箱：" + email_value)
    full_branch = branch_name if branch_name.startswith("中共西安交通大学") else "中共西安交通大学" + branch_name.removeprefix("西安交通大学")
    set_text(signature, full_branch)
    set_text(closing, date_text(start))
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    return output
