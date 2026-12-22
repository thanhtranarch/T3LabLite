# -*- coding: utf-8 -*-
"""Snippets/requirement_table.py on real files, and GUI/ExcelColumnMapDialog.py
with fake controls: the one import used by Parameter Manager and IFC-SG.

Run: python3 lite_guard/test_requirement_table.py
"""
import os
import shutil
import sys
import tempfile
import types
import unittest
from unittest import mock

DEV = os.path.dirname(os.path.abspath(__file__))
LIB = os.path.join(os.path.dirname(DEV), 'lib')
sys.path[:0] = [LIB, DEV]

from Snippets import requirement_table as rt        # noqa: E402
from Snippets import xlsx_table as xt               # noqa: E402
from Snippets.schedule_data import write_xlsx       # noqa: E402

XML = u"""<MCSettings Name="SG" Description="demo">
  <Heading HeadingText="ARC" IsChecked="True">
    <Section SectionName="Walls" IsChecked="True"><Check CheckName="Mark"/><Check CheckName="Fire"/></Section>
    <Section SectionName="Doors" IsChecked="False"><Check CheckName="Mark"/><Check CheckName=""/></Section>
    <Section SectionName="Empty"/>
  </Heading>
  <Heading HeadingText="MEP" IsChecked="False"><Section SectionName="Pipes"><Check CheckName="Mark"/></Section></Heading>
</MCSettings>"""


class Files(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir)

    def book(self, *sheets):
        path = os.path.join(self.dir, 'book.xlsx')
        write_xlsx(path, [{'name': n, 'headers': h, 'rows': r, 'locked': set()}
                          for n, h, r in sheets])
        return path


class Read(Files):
    def test_both_tools_read_the_same_xml(self):
        path = os.path.join(self.dir, 'c.xml')
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write(XML)
        name, description, checks = rt.checks_from_xml(path)
        self.assertEqual((name, description, len(checks)), ('SG', 'demo', 4))
        self.assertEqual(rt.by_parameter(checks), [
            ('Fire', ['Walls'], {'ARC'}), ('Mark', ['Doors', 'Pipes', 'Walls'], {'ARC', 'MEP'})])
        tree = rt.by_discipline(checks)
        self.assertEqual(tree['ARC']['categories']['Walls'],
                         {'enabled': True, 'params': ['Fire', 'Mark']})
        self.assertFalse(tree['ARC']['categories']['Doors']['enabled'])
        self.assertFalse(tree['MEP']['enabled'])
        self.assertNotIn('Empty', tree['ARC']['categories'])

    def test_text_rows_start_at_a1_and_match_the_styled_reader(self):
        path = self.book(('S', ['A', 'B', 'C'], [['x', '', 'z'], ['', '', ''], ['1', '2', '3']]))
        rows = rt.read_sheets(path)['S']
        self.assertEqual([r + [''] * (3 - len(r)) for r in rows],
                         xt.read_table(path).value_rows())

    def test_a_workbook_without_data_says_so(self):
        with self.assertRaisesRegex(xt.XlsxError, 'has no data'):
            rt.read_sheets(self.book(('S', [], [])))

    def test_old_xls_is_converted_by_excel_and_excel_is_closed(self):
        source, log = self.book(('S', ['Parameter'], [['Mark']])), []

        class Book(object):
            def SaveAs(self, path, fmt):
                log.append(fmt)
                shutil.copy(source, path)

            def Close(self, save):
                log.append('closed')

        app = types.SimpleNamespace(Workbooks=types.SimpleNamespace(Open=lambda path: Book()),
                                    Quit=lambda: log.append('quit'))
        excel = types.SimpleNamespace(ApplicationClass=lambda: app)
        with mock.patch('Services.office_interop.require_excel', lambda: excel):
            self.assertEqual(rt.read_sheets('old.xls'), {'S': [['Parameter'], ['Mark']]})
        self.assertEqual(log, [51, 'closed', 'quit'])


class Map(unittest.TestCase):
    def test_guess(self):
        fields = rt.requirement_fields(True)
        self.assertEqual(rt.guess_columns(['Discipline', 'Revit Category', 'Parameter Name'], fields),
                         {'parameter': 2, 'category': 1, 'discipline': 0, 'required': None})
        # one column is never given to two fields
        guess = rt.guess_columns(['Identified Component', 'IFC4 Entity', 'Suggested Revit Representation'],
                                 rt.SUBTYPE_FIELDS)
        self.assertEqual((guess['component'], guess['entity'], guess['revit'], guess['subtype']),
                         (0, 1, 2, None))
        self.assertEqual(rt.guess_sheet({'Notes': [['a']], 'Pilot Mapping': [['b']]}, ('pilot',)),
                         'Pilot Mapping')
        self.assertEqual(rt.guess_sheet({'Cover': [], 'Data': [['b']]}), 'Data')

    def test_rows_of_a_parameter_list(self):
        rows = [['Title'], ['Disc', 'Cat', 'Param', 'Req'], ['ARC', 'Walls', 'Mark', 'Yes'],
                ['ARC', 'Walls', 'Skip', 'No'], [], ['ARC', '', 'Loose']]
        found = rt.records(rows, {'discipline': 0, 'category': 1, 'parameter': 2, 'required': 3}, 2)
        checks = rt.checks_from_records(found)
        self.assertEqual([c.parameter for c in checks], ['Mark', 'Loose'])
        self.assertEqual(list(rt.by_discipline(checks)['ARC']['categories']), ['Walls'])

    def test_subtype_mapping(self):
        rows = [dict(component='Wall', entity='IfcWall', subtype='A, N.A., B', revit='Walls', agency='BCA'),
                dict(component='Wall', entity='IfcWall', subtype='N.A', revit='N.A.', agency='SCDF'),
                dict(component='', entity='IfcDoor')]
        self.assertEqual(rt.subtype_mapping(rows), {'Wall': {
            'ifc_entities': ['IfcWall'], 'subtypes': ['A', 'B'],
            'revit_categories': ['Walls'], 'agencies': ['BCA', 'SCDF']}})


class Event(list):
    def __iadd__(self, handler):
        self.append(handler)
        return self


class Items(list):
    Add = list.append

    def Clear(self):
        del self[:]


class Control(object):
    def __init__(self, text=''):
        self._text, self._index, self.Items, self.Visibility = text, -1, Items(), None
        self.SelectionChanged, self.TextChanged = Event(), Event()

    @property
    def Text(self):
        return self._text

    @Text.setter
    def Text(self, value):
        self._text = value
        for handler in self.TextChanged:
            handler(self, None)

    @property
    def SelectedIndex(self):
        return self._index

    @SelectedIndex.setter
    def SelectedIndex(self, value):
        self._index = value
        for handler in self.SelectionChanged:
            handler(self, None)

    @property
    def SelectedItem(self):
        return self.Items[self._index] if self._index >= 0 else None


class Window(object):
    def __init__(self, xaml):
        self.closed = False
        for name in ['cmb_sheet', 'txt_subtitle', 'txt_file', 'txt_preview', 'txt_status'] + [
                part.format(i) for i in range(1, 6)
                for part in ('cmb_field_{}', 'lbl_field_{}', 'row_field_{}')]:
            setattr(self, name, Control())
        self.txt_header_row = Control('1')

    def Close(self):
        self.closed = True


SAID = []


def load_dialog():
    def module(name, **names):
        out = types.ModuleType(name)
        out.__dict__.update(names)
        return out
    fakes = {
        'clr': module('clr', AddReference=lambda name: None),
        'System': module('System'),
        'System.Windows': module('System.Windows',
                                 Visibility=types.SimpleNamespace(Visible='V', Collapsed='C')),
        'GUI': module('GUI', __path__=[os.path.join(LIB, 'GUI')]),
        'GUI.T3Dialog': module('GUI.T3Dialog', show_warning=lambda text, **kw: SAID.append(text)),
        'GUI.WPF_Base': module('GUI.WPF_Base', T3WPFWindow=Window)}
    with mock.patch.dict(sys.modules, fakes):
        import GUI.ExcelColumnMapDialog as dialog
        return dialog


class Dialog(unittest.TestCase):
    SHEETS = {'Cover': [], 'List': [['My list'], ['Parameter', 'Category'], ['Mark', 'Walls'],
                                    ['Fire', 'Doors']]}

    def setUp(self):
        del SAID[:]

    def open(self, **kw):
        return load_dialog().ExcelColumnMapDialog('a/b.xlsx', self.SHEETS,
                                                  rt.requirement_fields(False), 'purpose', **kw)

    def test_header_row_drives_the_guess_and_the_import(self):
        win = self.open()
        self.assertEqual((win.cmb_sheet.SelectedItem, win.row_field_4.Visibility,
                          win.row_field_5.Visibility), ('List', 'V', 'C'))
        win.ok_clicked(None, None)                              # row 1 is a title
        self.assertEqual((SAID, win.closed), (['Choose a column for: Parameter.'], False))
        win.txt_header_row.Text = '2'
        self.assertEqual([win.cmb_field_1.SelectedIndex, win.cmb_field_2.SelectedIndex], [1, 2])
        self.assertIn('2 row(s)', win.txt_status.Text)
        win.ok_clicked(None, None)
        self.assertTrue(win.closed)
        self.assertEqual([(r['parameter'], r['category']) for r in win.records],
                         [('Mark', 'Walls'), ('Fire', 'Doors')])

    def test_a_bad_header_row_is_refused_and_cancel_returns_nothing(self):
        win = self.open()
        for text in ('', 'x', '0', '9'):
            win.txt_header_row.Text = text
            win.ok_clicked(None, None)
        self.assertEqual((len(SAID), win.closed), (4, False))
        self.assertIn('1 to 4', SAID[0])
        win.cancel_clicked(None, None)
        self.assertEqual((win.records, win.closed), (None, True))

    def test_every_field_list_fits_the_window(self):
        for fields in (rt.SUBTYPE_FIELDS, rt.requirement_fields(True)):
            self.assertLessEqual(len(fields), rt.MAX_FIELDS)


if __name__ == '__main__':
    unittest.main()
