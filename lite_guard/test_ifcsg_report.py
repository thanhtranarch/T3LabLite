# -*- coding: utf-8 -*-
"""Services/ifcsg_report.py written with the real xlsx writer and read back.

Run: python3 lite_guard/test_ifcsg_report.py
"""
import datetime
import os
import sys
import tempfile
import unittest
from types import SimpleNamespace as NS

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                'lib'))
from Services.ifcsg_report import report_sheets             # noqa: E402
from Snippets.schedule_data import write_xlsx               # noqa: E402
from Snippets.xlsx_table import Workbook                    # noqa: E402

CONFIG = NS(name='CORENET X', source='BCA')


def check(param, status, total=0, missing=0, ids=()):
    return NS(discipline='ARC', category='Walls', param_name=param, status=status,
              total_elements=total, missing_count=missing, element_ids=list(ids))


class Report(unittest.TestCase):
    def book(self, results):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'r.xlsx')
            write_xlsx(path, report_sheets(CONFIG, results, '', datetime.datetime(2026, 1, 2)))
            with Workbook(path) as wb:
                self.assertEqual(wb.sheet_names(),
                                 ['Summary', 'Detailed Results', 'Failed Parameters'])
                return [wb.text_rows(n) for n in wb.sheet_names()], wb.read_table('Detailed Results')

    def test_three_sheets(self):
        (summary, detail, failed), table = self.book([
            check('Mark', 'pass', 3), check('Fire', 'fail', 2, 2, range(100, 130)),
            check('Agency', 'warning', 4, 1, [7]), check('Other', 'no_elements')])
        self.assertEqual(summary[1], ['Project', 'N/A'])
        self.assertEqual([row[1] for row in summary[5:]], ['4', '1', '1', '1', '1'])
        self.assertEqual(detail[2][3:6], ['FAIL', '2', '2'])
        self.assertEqual(len(detail[2][6].split(', ')), 20)
        self.assertEqual([row[2] for row in failed[1:]], ['Fire', 'Agency'])
        self.assertEqual([table.cells[i][3].fill for i in (1, 2)],
                         [(0xC8, 0xE6, 0xC9), (0xFF, 0xCD, 0xD2)])

    def test_all_passed(self):
        sheets, _table = self.book([check('Mark', 'pass', 3)])
        self.assertEqual(sheets[2][1], ['All parameters passed!'])


if __name__ == '__main__':
    unittest.main()
