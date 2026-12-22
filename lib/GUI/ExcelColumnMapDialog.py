# -*- coding: utf-8 -*-
"""
Excel column map
================
Asks which worksheet and columns hold what, then returns the rows. Used by
Parameter Manager > Loader and by both imports of IFC-SG.

Author: T3Lab
"""
import os

import clr
clr.AddReference("PresentationFramework")

from System.Windows import Visibility

from GUI.T3Dialog import show_warning
from GUI.WPF_Base import T3WPFWindow
from Snippets import requirement_table as rt

XAML_FILE = os.path.join(os.path.dirname(__file__), 'Tools', 'ExcelColumnMap.xaml')
NOT_MAPPED = "(not mapped)"
PREVIEW_ROWS = 5


class ExcelColumnMapDialog(T3WPFWindow):
    """`records` holds the mapped rows after OK, None after Cancel."""

    def __init__(self, path, sheets, fields, purpose, sheet_words=()):
        T3WPFWindow.__init__(self, XAML_FILE)
        self.records = None
        self._sheets, self._fields = sheets, fields
        self._combos = [getattr(self, "cmb_field_{}".format(i + 1)) for i in range(len(fields))]
        self.txt_subtitle.Text = purpose
        self.txt_file.Text = os.path.basename(path)
        for i in range(rt.MAX_FIELDS):
            used = i < len(fields)
            getattr(self, "row_field_{}".format(i + 1)).Visibility = \
                Visibility.Visible if used else Visibility.Collapsed
            if used:
                getattr(self, "lbl_field_{}".format(i + 1)).Text = \
                    fields[i].label + (" *" if fields[i].required else "")
        names = list(sheets)
        for name in names:
            self.cmb_sheet.Items.Add(name)
        self.cmb_sheet.SelectionChanged += self._sheet_or_row_changed
        self.txt_header_row.TextChanged += self._sheet_or_row_changed
        self.cmb_sheet.SelectedIndex = names.index(rt.guess_sheet(sheets, sheet_words))

    @property
    def _rows(self):
        return self._sheets.get(str(self.cmb_sheet.SelectedItem or ""), [])

    @property
    def _header_row(self):
        """1-based header row, or None when the box holds no usable number."""
        try:
            row = int((self.txt_header_row.Text or "").strip())
        except ValueError:
            return None
        return row if 1 <= row <= len(self._rows) else None

    def _sheet_or_row_changed(self, sender, e):
        rows, header_row = self._rows, self._header_row
        names = rt.headers(rows, header_row) if header_row else []
        guess = rt.guess_columns(names, self._fields)
        for field, combo in zip(self._fields, self._combos):
            combo.Items.Clear()
            combo.Items.Add(NOT_MAPPED)
            for i, name in enumerate(names):
                combo.Items.Add(u"{}: {}".format(i + 1, name or "(empty)"))
            found = guess[field.key]
            combo.SelectedIndex = 0 if found is None else found + 1
        shown = rows[header_row - 1:header_row + PREVIEW_ROWS] if header_row else []
        self.txt_preview.Text = u"\n".join(
            u" | ".join(u"{:<16}".format(u" ".join(text.split())[:16]) for text in row[:8])
            for row in shown)
        self.txt_status.Text = "{} row(s) under the header".format(len(rows) - header_row) \
            if header_row else "Header row: type a number from 1 to {}".format(max(len(rows), 1))

    def ok_clicked(self, sender, e):
        if self._header_row is None:
            show_warning(self.txt_status.Text, title="Map Columns", owner=self)
            return
        columns = dict((field.key, combo.SelectedIndex - 1 if combo.SelectedIndex > 0 else None)
                       for field, combo in zip(self._fields, self._combos))
        missing = [f.label for f in self._fields if f.required and columns[f.key] is None]
        if missing:
            show_warning("Choose a column for: {}.".format(", ".join(missing)),
                         title="Map Columns", owner=self)
            return
        self.records = rt.records(self._rows, columns, self._header_row)
        self.Close()

    def cancel_clicked(self, sender, e):
        self.Close()


def read_records(path, fields, purpose, owner=None, sheet_words=()):
    """[{field key: text}] of the worksheet the user maps, or None on Cancel.
    Raises an error whose text is for the user when the file cannot be read."""
    dialog = ExcelColumnMapDialog(path, rt.read_sheets(path), fields, purpose, sheet_words)
    if owner is not None:
        dialog.Owner = owner
    dialog.ShowDialog()
    return dialog.records
