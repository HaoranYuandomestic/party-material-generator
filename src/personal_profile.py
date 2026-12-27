"""按标签填写个人信息与完整流程；仅实际身份为积极分子时裁剪后续流程。"""
from copy import deepcopy
from datetime import date, datetime, timedelta
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile

from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
PROFILE_LABELS = (
    ('姓名', '性别'), ('民族', '班级'), ('入团时间', '出生日期'),
    ('籍贯', '学号'), ('积极分子批次', '发展对象批次'),
)

# 只匹配明确的列名，不把“转正会议时间”等相似字段当作空缺日期的替代值。
WORKFLOW_FIELDS = {
    '入党申请时间': ('递交入党申请书时间', '入党申请时间', '入党申请书时间', '提交入党申请书时间', '申请书提交时间'),
    '谈话记录时间': ('谈话时间', '谈话记录时间', '申请人谈话时间'),
    '推荐登记时间': ('推荐登记表时间', '推荐登记时间'),
    '积极分子会议时间': ('积极分子会议时间', '积极分子会议记录时间'),
    '积极分子备案时间': ('积极分子备案报告时间', '积极分子备案时间'),
    '积极分子批复时间': ('积极分子批复时间', '积极分子批复'),
    '发展对象会议时间': ('发展对象会议时间',),
    '发展对象备案时间': ('发展对象备案报告时间', '发展对象备案时间'),
    '发展对象批复时间': ('发展对象批复时间', '发展对象批复'),
    '政审报告时间': ('政审报告时间', '政治审查报告时间', '政审时间'),
    '预审请示时间': ('预审请示时间',),
    '预审批复时间': ('预审批复时间',),
    '转预备会议时间': ('转预备会议时间', '入党时间'),
    '转预备请示时间': ('转预备请示时间',),
    '转预备批复时间': ('转预备党委批复时间', '转预备批复时间'),
    '转正时间': ('转正时间',),
    '转正会议时间': ('转正会议时间',),
    '群众意见表时间': ('群众意见表时间', '转正群众意见表时间'),
    '转正请示时间': ('转正请示时间',),
    '转正公示时间': ('转正公示时间',),
    '转正批复时间': ('转正党委批复时间', '转正批复时间'),
}
ACTIVE_WORKFLOW_FIELDS = set(list(WORKFLOW_FIELDS)[:6])


def profile_text(value):
    """汇总表空项留白，不输出程序占位文字或空值字符串。"""
    text = '' if value is None else str(value).strip()
    return '' if text.lower() in ('', 'none', 'nan', 'nat', '待补充') else text


def _key(value):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', profile_text(value)))


def profile_source_value(row, *aliases):
    normalized = {_key(key): value for key, value in row.items()}
    for alias in aliases:
        value = normalized.get(_key(alias))
        if profile_text(value):
            return value
    return ''


def profile_date(value):
    """只格式化源表日期；年月/年份保留精度，不补造月或日。"""
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.strftime('%Y.%m.%d')
    text = _key(value)
    if not text:
        return ''
    if re.fullmatch(r'\d{4}(?:年|\.0)?', text):
        year = int(re.match(r'\d{4}', text)[0])
        return str(year) if 1900 <= year <= 9999 else ''
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # 未被 Excel 库转成 datetime 的日期序列值；不接受无效或无穷数。
        try:
            return (date(1899, 12, 30) + timedelta(days=int(value))).strftime('%Y.%m.%d') if 20000 <= value < 2958466 else ''
        except (ValueError, OverflowError):
            return ''
    match = re.fullmatch(r'(\d{4})[-/.年](\d{1,2})(?:月)?', text)
    if match:
        try:
            return date(int(match[1]), int(match[2]), 1).strftime('%Y.%m')
        except ValueError:
            return ''
    match = re.fullmatch(r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})(?:日)?(?:T?\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?', text)
    if match:
        try:
            return date(*map(int, match.groups())).strftime('%Y.%m.%d')
        except ValueError:
            return ''
    return ''


def profile_details(row):
    """返回流程数据和实际身份判定；不依赖本次选择的材料阶段。"""
    status = _key(profile_source_value(row, '发展阶段', '人员身份', '当前身份', '政治面貌'))
    active_only = status in ('积极分子', '入党积极分子')
    warnings = []
    if status not in ('积极分子', '入党积极分子', '发展对象', '预备党员', '正式党员',
                       '中共预备党员', '中共党员', '党员', '中国共产党党员'):
        warnings.append('发展阶段未填写或无法识别，已保留完整流程表，请核对人员身份。')
    values = {f'入党介绍人{i}': profile_text(profile_source_value(row, f'入党介绍人{i}'))
              for i in (1, 2)}
    for label, aliases in WORKFLOW_FIELDS.items():
        raw = profile_source_value(row, *aliases)
        values[label] = profile_date(raw)
        if profile_text(raw) and not values[label] and (not active_only or label in ACTIVE_WORKFLOW_FIELDS):
            warnings.append(f'{label}日期无效，已留空。')
    start = profile_source_value(row, '短期集中培训开始时间', '集中培训开始时间')
    end = profile_source_value(row, '短期集中培训结束时间', '集中培训结束时间')
    start_text, end_text = profile_date(start), profile_date(end)
    # 一端缺失时保留已填的一端并标明开始/结束，不推算另一端。
    values['短期培训时间'] = (f'{start_text}—{end_text}' if start_text and end_text else
                              f'{start_text}（开始）' if start_text else
                              f'{end_text}（结束）' if end_text else '')
    if not active_only and ((profile_text(start) and not start_text) or (profile_text(end) and not end_text)):
        warnings.append('短期培训开始或结束日期无效，无效部分已留空。')
    return values, active_only, warnings


def _text(element):
    return ''.join(node.text or '' for node in element.findall('.//' + W + 't'))


def _fill_cell(cell, value):
    """Keep the existing paragraph/cell format; inherit the template's typing format."""
    nodes = cell.findall('.//' + W + 't')
    if nodes:
        nodes[0].text = value
        for node in nodes[1:]:
            node.text = ''
        return
    if not value:
        return
    paragraph = cell.find(W + 'p')
    if paragraph is None:
        raise ValueError('模板填写单元格中未找到段落。')
    run = etree.SubElement(paragraph, W + 'r')
    properties = paragraph.find(W + 'pPr/' + W + 'rPr')
    if properties is not None:
        properties = deepcopy(properties)
        run.append(properties)
        color = properties.find(W + 'color')
        if color is None:
            color = etree.SubElement(properties, W + 'color')
        color.set(W + 'val', '000000')
    etree.SubElement(run, W + 't').text = value


def _label(cell):
    return re.sub(r'\s+', '', _text(cell))


def _expandable(row):
    # 延续模板字号和列宽，允许长姓名/年份换行，不用固定行高裁切。
    for height in row.findall(W + 'trPr/' + W + 'trHeight'):
        height.set(W + 'hRule', 'atLeast')
    properties = row.find(W + 'trPr')
    if properties is None:
        properties = etree.Element(W + 'trPr')
        row.insert(0, properties)
    if properties.find(W + 'cantSplit') is None:
        etree.SubElement(properties, W + 'cantSplit')


def _dynamic_rows(table, pattern, data, fallback, before=None):
    """复用实际模板行样式，按数据行数增删。data 为四列的文本。"""
    originals = [r for r in table.findall(W + 'tr')
                 if len(r.findall(W + 'tc')) == 4
                 and re.fullmatch(pattern, _label(r.findall(W + 'tc')[0]))]
    prototype = originals[0] if originals else fallback
    index = table.index(originals[0]) if originals else (table.index(before) if before is not None else len(table))
    for row in originals:
        table.remove(row)
    for offset, texts in enumerate(data):
        row = deepcopy(prototype)
        for tag in ('bookmarkStart', 'bookmarkEnd'):
            for node in row.findall('.//' + W + tag):
                node.getparent().remove(node)
        for cell, value in zip(row.findall(W + 'tc'), texts):
            _fill_cell(cell, value)
        _expandable(row)
        table.insert(index + offset, row)


def _trim_active_profile(table):
    """仅实际身份为积极分子者不保留入党介绍人和后续流程。"""
    rows = table.findall(W + 'tr')
    workflow = next((i for i, row in enumerate(rows)
                     if any(_label(cell) == '发展时间流程登记'
                            for cell in row.findall(W + 'tc')[::2])), None)
    cutoff = next((i for i, row in enumerate(rows)
                   if workflow is not None and i > workflow
                   and any(_label(cell) == '发展对象会议时间'
                           for cell in row.findall(W + 'tc')[::2])), None)
    if cutoff is None:
        raise ValueError('个人信息与流程表模板中未找到“发展对象会议时间”流程行，无法裁剪积极分子阶段。')
    for row in rows[:workflow]:
        if any(re.fullmatch(r'入党介绍人\d*', _label(cell))
               for cell in row.findall(W + 'tc')[::2]):
            table.remove(row)
    for row in rows[cutoff:]:
        table.remove(row)
    # 历史记录较多时，让每个保留的流程行完整换页，不改变模板字体或行高。
    for row in rows[workflow:cutoff]:
        properties = row.find(W + 'trPr')
        if properties is None:
            properties = etree.Element(W + 'trPr')
            row.insert(0, properties)
        if properties.find(W + 'cantSplit') is None:
            etree.SubElement(properties, W + 'cantSplit')


def fill_personal_profile(template: Path, destination: Path, values: dict[str, str],
                          secretaries: list[tuple[str, str]], college_name: str,
                          class_history: list[tuple[int, str, str]] | None = None,
                          contacts: list[tuple[int, str, str]] | None = None,
                          *, active_only: bool = False) -> list[str]:
    """Patch document.xml only; preserve all other package parts byte-for-byte."""
    if template.resolve() == destination.resolve():
        raise ValueError('生成文件不得覆盖共享模板。')
    warnings = []
    with ZipFile(template) as source:
        document = etree.fromstring(source.read('word/document.xml'))
        body = document.find(W + 'body')
        table = body.find(W + 'tbl')
        if table is None:
            raise ValueError('个人信息与流程表模板中未找到表格。')
        rows = table.findall(W + 'tr')
        in_workflow = False
        for row in rows:
            cells = row.findall(W + 'tc')
            if '发展时间流程登记' in _text(row):
                in_workflow = True
                continue
            if not in_workflow:
                continue
            # 模板既有四格两组字段行，也有两格合并字段行。
            for column in range(0, len(cells) - 1, 2):
                label = re.split(r'[（(]', _label(cells[column]), maxsplit=1)[0]
                if label in WORKFLOW_FIELDS or label == '短期培训时间':
                    _fill_cell(cells[column + 1], profile_text(values.get(label)))
        # 用户可在个人信息区插入新行；用标签匹配，不能依赖“前五行”。
        found = set()
        personal_rows = []
        for row in rows:
            cells = row.findall(W + 'tc')
            if '发展时间流程登记' in _text(row):
                break
            personal_rows.append(row)
            if len(cells) != 4:
                continue
            for column in (0, 2):
                label = _label(cells[column])
                if label in values or label in ('入党介绍人1', '入党介绍人2'):
                    _fill_cell(cells[column + 1], profile_text(values.get(label)))
                    found.add(label)
        expected = {label for pair in PROFILE_LABELS for label in pair} - {'班级'}
        absent = expected - found
        if not ({'现班级', '班级'} & found):
            absent.add('现班级或班级')
        if absent:
            raise ValueError('个人信息表未找到标签：' + '、'.join(sorted(absent)))

        secretary_rows = []
        for row in personal_rows:
            cells = row.findall(W + 'tc')
            if len(cells) == 4 and re.fullmatch(r'书记\d+', re.sub(r'\s+', '', _text(cells[0]))):
                if re.sub(r'\s+', '', _text(cells[2])) != '任期结束时间':
                    raise ValueError('书记信息行缺少“任期结束时间”标签。')
                secretary_rows.append(cells)
        if secretaries and not secretary_rows:
            warnings.append('模板未设置书记信息栏，未填写历任书记。')
        if secretary_rows:
            shown = secretaries[-len(secretary_rows):]
            if len(shown) < len(secretaries):
                warnings.append(f'模板只有{len(secretary_rows)}个书记栏，已填写最近{len(shown)}任；'
                                '更早任期未列入，请扩充模板。')
            for index, cells in enumerate(secretary_rows):
                name, end = shown[index] if index < len(shown) else ('', '')
                _fill_cell(cells[1], name)
                _fill_cell(cells[3], end)

        # 与日期相关的旧班级单独列出；无历史记录时删除模板空行。
        fallback = next(row for row in personal_rows if len(row.findall(W + 'tc')) == 4)
        if class_history is not None:
            anchor = next((r for r in personal_rows if len(r.findall(W + 'tc')) == 4
                           and _label(r.findall(W + 'tc')[0]) == '入团时间'), None)
            _dynamic_rows(table, r'原班级\d*',
                          [(f'原班级{n}', name, '截止时间', end) for n, name, end in class_history],
                          fallback, anchor)
        if contacts is not None:
            current_rows = table.findall(W + 'tr')
            anchor = next((r for r in current_rows if '入党介绍人1' in _text(r)), None)
            if anchor is None:
                anchor = next((r for r in current_rows if '发展时间流程登记' in _text(r)), None)
            shown = contacts or [(1, '', '')]
            _dynamic_rows(table, r'培养联系人\d+-1',
                          [(f'培养联系人{n}-1', first, f'培养联系人{n}-2', second)
                           for n, first, second in shown], fallback, anchor)

        if active_only:
            _trim_active_profile(table)

        # Only the school-name prefix in the existing title changes for other colleges.
        for paragraph in body.findall(W + 'p'):
            if '党员个人信息与党员发展流程表' in _text(paragraph):
                for node in paragraph.findall('.//' + W + 't'):
                    if node.text:
                        node.text = node.text.replace('数学学院', college_name)
                break
        patched = etree.tostring(document, xml_declaration=True, encoding='UTF-8', standalone=True)
        destination.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(destination, 'w') as output:
            output.comment = source.comment
            for item in source.infolist():
                output.writestr(item, patched if item.filename == 'word/document.xml' else source.read(item.filename))
    return warnings
