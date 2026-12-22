# -*- coding: utf-8 -*-
"""The one batch rename window: rules on top, every old and new name below.

    new_names = ask_rename(names, "view", scopes=types, taken=others, owner=self)

It only asks; the caller writes the names. Test: dev/test_rename_dialog.py.
"""
import os

from GUI.T3Dialog import show_warning
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Snippets import rename_rules

XAML_FILE = os.path.join(os.path.dirname(__file__), 'Tools', 'BatchRename.xaml')
TITLE = 'Batch Rename'


class PreviewRow(object):
    def __init__(self, old_name, new_name, problem):
        self.old_name = old_name
        self.new_name = new_name
        # StatusText / Severity: the T3.StatusPill template
        self.StatusText = problem or ("Will rename" if new_name != old_name else "Unchanged")
        self.Severity = "Danger" if problem else ("Success" if new_name != old_name else "")


class RenameDialog(T3WPFWindow):
    _loading = True         # XAML loading already fires TextChanged

    def __init__(self, names, what, scopes=None, taken=()):
        T3WPFWindow.__init__(self, XAML_FILE)
        self.names = list(names)
        self.what = what
        self.scopes = scopes
        self.taken = list(taken)
        self.result = None          # the new names, one per row, after Rename
        self.title_text.Text = "Rename {}".format(self._count(len(self.names)))
        for mode in rename_rules.CASE_MODES:
            self.case_combo.Items.Add(mode)
        self.case_combo.SelectedIndex = 0
        self._loading = False
        self._update()

    def _count(self, n):
        return "{} {}{}".format(n, self.what, "" if n == 1 else "s")

    def _update(self):
        rules = dict(find=self.find_box.Text or "", replace=self.replace_box.Text or "",
                     match_case=bool(self.chk_match_case.IsChecked),
                     prefix=self.prefix_box.Text or "", suffix=self.suffix_box.Text or "",
                     case_mode=str(self.case_combo.SelectedItem or rename_rules.CASE_KEEP),
                     cleanup=bool(self.chk_cleanup.IsChecked))
        self.new_names = [rename_rules.build_new_name(name, **rules) for name in self.names]
        self.problems = rename_rules.rename_problems(self.names, self.new_names, self.scopes,
                                                     self.taken)
        self.preview_grid.ItemsSource = to_items_source(
            [PreviewRow(*row) for row in zip(self.names, self.new_names, self.problems)])
        changed = sum(1 for old, new in zip(self.names, self.new_names) if old != new)
        bad = sum(1 for p in self.problems if p)
        text = "{} of {} will change".format(changed, self._count(len(self.names)))
        if bad:
            text += " · {} to fix".format(bad)
        self.status_text.Text = text
        self.changed, self.bad = changed, bad

    def rule_changed(self, sender, e):
        if not self._loading:
            self._update()

    def apply_clicked(self, sender, e):
        if self.bad:
            first = next(i for i, p in enumerate(self.problems) if p)
            show_warning("{} cannot be written. Change the rules until every row is fine.".format(
                self._count(self.bad)), title=TITLE,
                details="First: '{}' → '{}' ({}).".format(
                    self.names[first], self.new_names[first], self.problems[first]), owner=self)
            return
        if not self.changed:
            show_warning("The rules change no name. Fill in Find, Prefix, Suffix or Case.",
                         title=TITLE, owner=self)
            return
        self.result = list(self.new_names)
        self.Close()

    def close_button_clicked(self, sender, e):
        self.Close()


def ask_rename(names, what, scopes=None, taken=(), owner=None):
    """The new names in the order of `names`, or None when the user closed the window."""
    win = RenameDialog(names, what, scopes, taken)
    if owner is not None:
        win.Owner = owner
    win.ShowDialog()
    return win.result
