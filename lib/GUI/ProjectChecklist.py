# -*- coding: utf-8 -*-
"""
ProjectChecklist
================
Tick-box list of open projects — the TO PROJECTS of a transfer tool (Family
Transfer, View Template Transfer). One CheckBox per project is built in code
into a StackPanel of the tool XAML; `checked` holds the ticked documents in
list order.

Composition, not a mixin: a window class may not inherit from a Python class
besides T3WPFWindow (pythonnet, CLAUDE.md rule 6).

Author: T3Lab
"""
from Snippets import doc_transfer as dt


def _path(doc):
    try:
        return doc.PathName or doc.Title
    except Exception:
        return u""


class ProjectChecklist(object):

    def __init__(self, window, panel, empty, on_change, label_of=None):
        """panel: StackPanel that receives the boxes · empty: TextBlock shown
        when no project can be a target · on_change(): after every tick ·
        label_of(doc): text instead of the project title, or None."""
        self._window = window
        self._panel = panel
        self._empty = empty
        self._on_change = on_change
        self._label_of = label_of or (lambda doc: None)
        self._boxes = []
        self.candidates = []
        self.checked = []

    def fill(self, candidates, prefer=None):
        """Rebuild the boxes for `candidates`, keeping the ticks that still apply
        (doc_transfer.pick_targets). `prefer` gets ticked too."""
        from System.Windows import Visibility, TextTrimming
        from System.Windows.Controls import CheckBox, TextBlock

        self.candidates = list(candidates)
        self.checked = dt.pick_targets(self.candidates, self.checked, prefer)
        style = self._style()
        self._panel.Children.Clear()
        self._boxes = []
        for doc in self.candidates:
            box = CheckBox()
            if style is not None:
                box.Style = style
            # A TextBlock, not a plain string: CheckBox content treats the first
            # "_" as an access key and hides it — project names are full of "_".
            label = TextBlock()
            label.Text = self._label_of(doc) or doc.Title
            label.TextTrimming = TextTrimming.CharacterEllipsis
            box.Content = label
            box.ToolTip = _path(doc)
            box.IsChecked = any(dt.same_doc(doc, d) for d in self.checked)
            box.Click += self._clicked
            self._panel.Children.Add(box)
            self._boxes.append((doc, box))
        self._empty.Visibility = (Visibility.Collapsed if self.candidates
                                  else Visibility.Visible)

    def _clicked(self, sender, args):
        self.checked = [d for d, box in self._boxes if box.IsChecked]
        self._on_change()

    def _style(self):
        try:
            return self._window.FindResource("T3.Filter.Item")
        except Exception:
            return None
