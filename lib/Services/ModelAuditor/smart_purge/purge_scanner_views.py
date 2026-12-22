# -*- coding: utf-8 -*-
"""
Views & Sheets Scanners (Phase 4)
Scanners for views and sheets: empty sheets, unused schedules, legend views, temp/working views

Copyright (c) 2025 T3Lab
"""

__author__ = "T3Lab"

import re

from Autodesk.Revit.DB import (
    BuiltInCategory,
    FilteredElementCollector,
    ScheduleSheetInstance,
    View,
    ViewSchedule,
    ViewSheet,
    ViewType,
    Viewport
)

from .purge_scanner import BasePurgeScanner
from .revit_utils import _eid_int

NOT_ON_SHEET = 'Not on any sheet; may still be read or exported as it is'


class _PlacementScanner(BasePurgeScanner):
    """What is on the sheets. A schedule on a sheet is a ScheduleSheetInstance, never
    a Viewport: GetAllViewports does not list it."""

    def views_on_sheets(self):
        return set(_eid_int(vp.ViewId) for vp in self.elements_of(Viewport))

    def schedule_instances(self):
        """Placed schedules, without the revision table a title block carries."""
        return [i for i in self.elements_of(ScheduleSheetInstance)
                if not i.IsTitleblockRevisionSchedule]


class EmptySheetsScanner(_PlacementScanner):
    """Sheets with nothing on them but the title block."""

    # Elements Revit keeps on a sheet nobody has drawn on.
    FURNITURE = ('OST_TitleBlocks', 'OST_Viewers', 'OST_Sheets')

    def scan(self):
        used = set(_eid_int(vp.SheetId) for vp in self.elements_of(Viewport))
        used.update(_eid_int(i.OwnerViewId) for i in self.schedule_instances())
        furniture = set(int(getattr(BuiltInCategory, name)) for name in self.FURNITURE)
        sheets = []
        for sheet in self.elements_of(ViewSheet):
            # A placeholder is a row of the sheet list, empty by nature.
            if sheet.IsTemplate or sheet.IsPlaceholder or _eid_int(sheet.Id) in used:
                continue
            if not self._has_content(sheet, furniture):
                sheets.append(sheet)
        return self.collect_unused(
            sheets, (),
            lambda s: {'type': 'Empty Sheet', 'name': '{} - {}'.format(s.SheetNumber, s.Name),
                       'sheet_number': s.SheetNumber, 'sheet_name': s.Name,
                       'viewport_count': 0},
            "empty sheets")

    def _has_content(self, sheet, furniture):
        """Notes, detail lines, images, symbols... drawn on the sheet itself."""
        for element in FilteredElementCollector(self.doc).OwnedByView(sheet.Id):
            if isinstance(element, ScheduleSheetInstance):
                continue                    # the title block's own revision table
            category = element.Category
            if category is not None and _eid_int(category.Id) not in furniture:
                return True
        return False


class UnusedSchedulesScanner(_PlacementScanner):
    """Schedules not placed on any sheet."""

    def scan(self):
        revisions = int(BuiltInCategory.OST_Revisions)
        schedules = []
        for schedule in self.elements_of(ViewSchedule):
            if schedule.IsTemplate or schedule.IsTitleblockRevisionSchedule:
                continue
            definition = schedule.Definition
            # Deleting a key schedule deletes the keys the elements read their values from.
            if definition.IsKeySchedule or _eid_int(definition.CategoryId) == revisions:
                continue
            schedules.append(schedule)
        placed = set(_eid_int(i.ScheduleId) for i in self.elements_of(ScheduleSheetInstance))
        return self.collect_unused(
            schedules, placed,
            lambda s: {'type': 'Schedule', 'status': 'Not on any sheet', 'warning': NOT_ON_SHEET},
            "schedules")


class LegendViewsScanner(_PlacementScanner):
    """Legend views not placed on any sheet."""

    def scan(self):
        return self.collect_unused(
            [v for v in self.elements_of(View)
             if v.ViewType == ViewType.Legend and not v.IsTemplate],
            self.views_on_sheets(),
            lambda v: {'type': 'Legend View', 'status': 'Not on any sheet'}, "legend views")


class TempWorkingViewsScanner(_PlacementScanner):
    """Unplaced views whose name says temporary."""

    WORDS = ('temp', 'test', 'working', 'copy', 'old', 'backup', 'draft', 'wip', 'tmp',
             'delete', 'unused', 'archive', 'obsolete')
    # Whole words, a number may follow ("Temp1"): "Threshold Plan" is not an old view.
    PATTERN = re.compile(r'(?<![^\W_])({})\d*(?![^\W_])'.format('|'.join(WORDS)),
                         re.IGNORECASE | re.UNICODE)

    def scan(self):
        placed = self.views_on_sheets()
        found = {}
        views = []
        for view in self.elements_of(View):
            if (view.IsTemplate or view.ViewType == ViewType.DrawingSheet
                    or isinstance(view, ViewSchedule)):
                continue
            match = self.PATTERN.search(view.Name or '')
            if not match or self._is_placed(view, placed):
                continue
            found[_eid_int(view.Id)] = match.group(1).lower()
            views.append(view)
        return self.collect_unused(
            views, (),
            lambda v: {'type': '{}'.format(v.ViewType), 'pattern': found[_eid_int(v.Id)],
                       'reason': 'Temp/working view pattern',
                       'warning': 'The name contains "{}"; not on any sheet'.format(
                           found[_eid_int(v.Id)])},
            "temp/working views")

    def _is_placed(self, view, placed):
        """On a sheet itself, or through a dependent view that goes when it is deleted."""
        ids = [view.Id]
        ids.extend(view.GetDependentViewIds())
        return any(_eid_int(i) in placed for i in ids)
