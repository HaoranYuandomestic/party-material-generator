"""测试只使用临时工作簿，不读取本地支部名单。"""

import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

from main import generator


class RosterTest(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / generator.BRANCH_INFO_FILE.name
        self.enterContext(patch.object(generator, "BRANCH_INFO_FILE", self.path))
        self.enterContext(patch.object(generator, "load_college_catalog", return_value=[]))

    def write(self, *rows):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(self.path)
        book.close()

    def test_handover_day_belongs_to_new_committee(self):
        self.write(
            ["支部名称", "书记", "组织委员", "宣传委员", "任期开始时间", "任期结束时间"],
            ["示例党支部", "上届", "甲", "乙", date(2025, 1, 1), date(2026, 1, 1)],
            ["示例党支部", "本届", "丙", "丁", date(2026, 1, 1), None],
            ["其他党支部", "无关", "戊", "己", date(2026, 1, 1), None],
        )
        roster = generator.read_branch_committee_roster("示例党支部")
        self.assertEqual(len(roster), 2)
        self.assertEqual(generator.committee_at(roster, date(2025, 12, 31))["书记"], "上届")
        self.assertEqual(generator.committee_at(roster, date(2026, 1, 1))["书记"], "本届")
        self.assertEqual(generator.committee_at(roster, date(2027, 5, 1))["书记"], "本届")
        self.assertFalse(generator.is_member_data_file(self.path))

    def test_incomplete_headers(self):
        self.write(["支部名称", "书记"], ["示例党支部", "示例"])
        with self.assertRaisesRegex(ValueError, "缺少列.*任期开始时间"):
            generator.read_branch_committee_roster("示例党支部")
