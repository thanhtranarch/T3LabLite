# -*- coding: utf-8 -*-
"""
ViewTemplateTransferDialog
==========================
View Template Transfer: copy view templates from an open project or a loaded
Revit link into one or more open projects.

Window behaviour: GUI/TransferShell.py. Revit logic:
Snippets/view_template_transfer.py.

Author: T3Lab
"""
import os

from GUI.TransferShell import TransferRow, TransferWindow, open_transfer
from Snippets import view_template_transfer as vt


def _plan_parts(actions):
    """['copy 5', 'replace 2', 'skip 1']."""
    parts = []
    for kind, word in ((vt.COPY_KIND, u"copy"), (vt.OVERWRITE_KIND, u"replace"),
                       (vt.SKIP_KIND, u"skip")):
        n = sum(1 for a in actions if a.kind == kind)
        if n:
            parts.append(u"{} {}".format(word, n))
    return parts


class TemplateRow(TransferRow):
    """One view template of the source."""

    def __init__(self, info):
        TransferRow.__init__(self, info)
        self.view_type = info.view_type
        self.filters_label = str(info.filters)

    def set_targets(self, present):
        """present: one bool per ticked target project — does it have this template?"""
        self.set_presence(sum(1 for p in present if p), len(present))


class ViewTemplateTransferDialog(TransferWindow):
    TITLE = "View Template Transfer"
    XAML_FILE = os.path.join(os.path.dirname(__file__), "Tools", "ViewTemplateTransfer.xaml")
    ENGINE = vt
    ITEM = "template"
    ONE, MANY = u"view template", u"view templates"
    KIND, ALL_KINDS, OTHER_KIND = "view_type", "All view types", u"view type"
    NONE_IN_SOURCE = u"'{}' has no view templates."
    REPLACE_NOTE = (u"Replace swaps the target's template for the source version; "
                    u"views that use it keep using it.")

    def _collect_rows(self, doc):
        return [TemplateRow(info) for info in vt.collect_templates(doc)]

    def _present(self, row, indexes):
        row.set_targets([row.info.key in index for index in indexes])

    def _plan(self, rows, index):
        return vt.plan_transfer([r.info for r in rows], index, self._mode())

    def _plan_parts(self, actions):
        return _plan_parts(actions)

    def _worth_listing(self, result):
        return result.status != "ok" or result.detail != u"copied"


def show_view_template_transfer(doc=None):
    open_transfer(ViewTemplateTransferDialog, doc)
