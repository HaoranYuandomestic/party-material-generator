"""培养联系人相邻届次变更说明；只替换模板槽位，不重排版式。"""
from __future__ import annotations

import re
from datetime import date
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from contact_history import contact_periods

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def contact_transitions(row: dict) -> tuple[list[dict], list[str]]:
    """每两届有数据的相邻联系人生成一次交接；不凭年份推测毕业月份。"""
    periods, issues = contact_periods(row)
    if len(periods) < 2:
        return [], []
    if any('重复' in issue for issue in issues):
        return [], issues + ['联系人列存在重复，无法安全生成变更说明，请先核对信息表。']
    transitions = []
    invalid_order = any('必须晚于' in issue for issue in issues)
    for outgoing, incoming in zip(periods, periods[1:]):
        end = outgoing['high']
        signature = None
        label = f"培养联系人第{outgoing['number']}届→第{incoming['number']}届"
        if incoming['number'] != outgoing['number'] + 1:
            issues.append(f'{label}：届次编号不连续，请核对是否漏填；按已有相邻届次生成。')
        if not invalid_order and end is not None and outgoing['low'] == end:
            try:
                signature = date(end.year + (end.month == 12), end.month % 12 + 1, 5)
            except ValueError:
                pass
        if signature is None:
            issues.append(f'{label}：毕业月份缺失、无效或时间顺序异常，情况说明落款日期已留空，请补充核对。')
        transitions.append({'from_number': outgoing['number'], 'to_number': incoming['number'],
                            'outgoing': outgoing['names'], 'incoming': incoming['names'],
                            'signature': signature})
    return transitions, issues


def _text(paragraph) -> str:
    return ''.join(node.text or '' for node in paragraph.iter(W + 't'))


def _replace_range(paragraph, start: int, end: int, replacement: str) -> None:
    """跨 run 替换文字；保留每个 run 的字号字体及段落缩进。"""
    position, inserted = 0, False
    for node in paragraph.iter(W + 't'):
        text = node.text or ''
        stop = position + len(text)
        if stop > start and position < end:
            left, right = max(0, start - position), min(len(text), end - position)
            node.text = text[:left] + (replacement if not inserted else '') + text[right:]
            node.set(XML_SPACE, 'preserve')
            inserted = True
        position = stop


def fill_contact_change(template: Path, destination: Path, name: str,
                        committee_name: str, transition: dict) -> None:
    """按用户的情况说明模板填写姓名、旧/新联系人、支委会与日期。"""
    with ZipFile(template) as source:
        root = etree.fromstring(source.read('word/document.xml'),
                                etree.XMLParser(resolve_entities=False, no_network=True))
        paragraphs = list(root.iter(W + 'p'))
        body = [p for p in paragraphs if '培养联系人' in _text(p) and '重新指定' in _text(p)]
        committee = [p for p in paragraphs if '中共西安交通大学' in _text(p) and '支部委员会' in _text(p)]
        dates = [p for p in paragraphs if re.fullmatch(r'\s*[xX]+年[xX]+月[xX]+日\s*', _text(p))]
        if len(body) != 1 or len(committee) != 1 or len(dates) != 1:
            raise ValueError('情况说明模板的正文、支委会或落款日期槽位不唯一，请核对模板。')
        slots = list(re.finditer(r'[xX]{2,}', _text(body[0])))
        if len(slots) != 6:
            raise ValueError('情况说明正文应有6个姓名槽位（本人、原两人、新两人、本人）。')
        names = (name, *transition['outgoing'], *transition['incoming'], name)
        for slot, value in reversed(list(zip(slots, names))):
            _replace_range(body[0], slot.start(), slot.end(), value or '    ')
        full_committee = committee_name.strip()
        if full_committee and not full_committee.startswith('中共西安交通大学'):
            full_committee = '中共西安交通大学' + full_committee
        _replace_range(committee[0], 0, len(_text(committee[0])), full_committee)
        day = transition['signature']
        stamp = f'{day.year}年{day.month}月{day.day}日' if day else ''
        _replace_range(dates[0], 0, len(_text(dates[0])), stamp)
        xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        # 其他包内容逐字节保留，样式、页边距、字体与模板完全一致。
        with ZipFile(destination, 'w') as target:
            for entry in source.infolist():
                target.writestr(entry, xml if entry.filename == 'word/document.xml' else source.read(entry.filename))
