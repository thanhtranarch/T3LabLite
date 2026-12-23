# -*- coding: utf-8 -*-
"""PDF Import: the PAGE column always shows the page that will be imported.

The dialog needs WPF, so its two classes are lifted from the source and run on
fakes. Run: python3 lite_guard/test_pdf_import.py
"""
import ast
import io
import os
import sys
import tempfile
import unittest
from types import SimpleNamespace as NS

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from Intelligence.knowledge.pdf_text import page_count  # noqa: E402


def lift():
    with io.open(os.path.join(LIB, 'GUI', 'PDFImportDialog.py'), encoding='utf-8') as fh:
        tree = ast.parse(fh.read())
    body = [n for n in tree.body if isinstance(n, ast.ClassDef)]
    commit = NS(Commit='commit', Cancel='cancel')
    scope = {'T3WPFWindow': object, '_Reactive': object, '_MODE_SEQUENTIAL': 0,
             '_MODE_ALL_IN_ONE': 1, 'DataGridEditAction': commit,
             'DataGridEditingUnit': NS(Row='row'),
             'VisualTreeHelper': NS(GetChild=lambda e, i: e.box)}
    exec(compile(ast.Module(body=body, type_ignores=[]), 'PDFImportDialog', 'exec'), scope)
    return scope


S = lift()


class Grid(object):
    """Shows what the last Refresh() read, like WPF with rows that cannot notify."""

    def __init__(self, dialog):
        self.dialog = dialog
        self.Columns = ['check', 'page']
        self.Items = NS(Refresh=self.refresh)
        self.shown = []

    def CommitEdit(self, unit, exit_editing):
        return True

    def refresh(self):
        self.shown = [(i.IsSelected, i.PageDisplay) for i in self.dialog._items]


def dialog(count=3, ticked=True):
    d = object.__new__(S['PDFImportDialog'])
    d._loading, d._mode, d._doc, d._pdf_path = False, 0, object(), 'a.pdf'
    d._doc_err = None
    for name in ('txt_view_count', 'txt_selected_count', 'txt_status', 'btn_import'):
        setattr(d, name, NS(Text='', IsEnabled=False))
    d._items = [S['ViewItem']('V%d' % i, 'Section', i, d._on_item_toggle) for i in range(count)]
    d._all_items = d._items
    d.grid_views = Grid(d)
    for item in d._items:
        item._is_selected = ticked
    d._assign_pages()
    d.grid_views.refresh()
    return d


def edit(d, row, text):
    box = NS(Text=text, ApplyTemplate=lambda: None)
    d.cell_edit_ending(None, NS(Column='page', EditAction='commit', Row=NS(Item=d._items[row]),
                                EditingElement=NS(ApplyTemplate=lambda: None, box=box)))


class PageNumbers(unittest.TestCase):

    def test_unticking_a_view_repaints_the_later_pages(self):
        d = dialog()
        d._items[0].IsSelected = False
        self.assertEqual([i.PageNumber for i in d._items[1:]], [1, 2])
        self.assertEqual(d.grid_views.shown, [(False, u'–'), (True, '1'), (True, '2')])

    def test_all_in_one_unticks_the_other_boxes(self):
        d = dialog(ticked=False)
        d._mode = 1
        d._items[0].IsSelected = True
        d._items[2].IsSelected = True
        self.assertEqual([r[0] for r in d.grid_views.shown], [False, False, True])

    def test_a_typed_page_is_kept(self):
        d = dialog()
        edit(d, 1, ' 7 ')
        self.assertEqual((d._items[1].PageNumber, d._items[1].PageDisplay), (7, '7'))
        d._items[1].IsSelected = False
        d._items[1].IsSelected = True
        self.assertEqual(d._items[1].PageDisplay, '7')
        edit(d, 0, 'x')
        self.assertEqual(d._items[0].PageNumber, 1)

    def test_no_view_starts_ticked(self):
        self.assertFalse(S['ViewItem']('A', 'Sheet', 1).IsSelected)


class PageCount(unittest.TestCase):

    def test_counts_pages(self):
        raw = (b'%PDF-1.4\n1 0 obj <</Type /Pages /Kids [2 0 R 3 0 R] /Count 2>> endobj\n'
               b'2 0 obj <</Type /Page /Parent 1 0 R>> endobj\n'
               b'3 0 obj <</Type /Page /Parent 1 0 R>> endobj\n')
        path = os.path.join(tempfile.mkdtemp(), 'a.pdf')
        with open(path, 'wb') as fh:
            fh.write(raw)
        self.assertEqual(page_count(path), 2)
        self.assertEqual(page_count(path + 'x'), 0)


if __name__ == '__main__':
    unittest.main()
