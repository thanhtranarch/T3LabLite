# -*- coding: utf-8 -*-
"""
System Cleanup Scanners (Phase 3)
Scanners for system cleanup: imports, CAD, groups, design options, separators, orphaned rooms

Compatible with Revit 2024, 2025, 2026, 2027

Copyright (c) 2025 T3Lab

"""

__author__ = "T3Lab"

import os
import sys

from Autodesk.Revit.DB import (
    FilteredElementCollector,
    ImportInstance,
    Group,
    DesignOption,
    ModelCurve,
    SpatialElement,
    Area,
    BuiltInCategory,
    ElementId,
    Transaction
)
from Autodesk.Revit.DB.Architecture import Room
from Autodesk.Revit import DB
from Snippets import usage
from Snippets._compat import elem_name as _elem_name   # IronPython hides ElementType.Name

# Import compatibility helper
try:
    from .revit_utils import _eid_int
except:
    # Fallback if revit_utils not available
    def _eid_int(element_id):
        """Get ElementId integer value - works for Revit 2024-2027"""
        if element_id is None:
            return -1
        try:
            # Revit 2026+ uses .Value
            if hasattr(element_id, 'Value'):
                return element_id.Value
        except:
            pass
        try:
            # Revit 2024/2025 uses .IntegerValue
            if hasattr(element_id, 'IntegerValue'):
                return element_id.IntegerValue
        except:
            pass
        return -1

try:
    from .purge_scanner import BasePurgeScanner
except:
    # Fallback for testing
    class BasePurgeScanner:
        def __init__(self, doc):
            self.doc = doc


class ImportSymbolsScanner(BasePurgeScanner):
    """Every imported CAD file, in use or not: Revit cannot tell, so each row says so.
    Linked CAD is left out - Manage Links is where a link is removed."""

    def scan(self):
        return self.collect_unused(
            [i for i in self.elements_of(ImportInstance) if not i.IsLinked], (),
            lambda i: {'type': 'Import Instance', 'import_type': 'DWG/DXF Import',
                       'name': self._get_import_name(i), 'view_info': self._get_view_info(i),
                       'warning': 'Placed in the model ({}); may be in use'.format(
                           self._get_view_info(i))},
            "CAD imports")

    def _get_import_name(self, imp):
        import_type = self.doc.GetElement(imp.GetTypeId())
        return (_elem_name(import_type) if import_type else '') \
            or "Import #{}".format(_eid_int(imp.Id))

    def _get_view_info(self, imp):
        view = self.doc.GetElement(imp.OwnerViewId)
        return "in view {}".format(view.Name) if view else "in every view"


class CADLinksScanner(BasePurgeScanner):
    """CAD types (link or import) without a placed instance."""

    def scan(self):
        return self.collect_unused(
            self.elements_of(DB.CADLinkType), usage.type_counts(self.doc, ImportInstance),
            lambda t: {'type': 'CAD Link Type', 'file_type': 'DWG/DXF/DGN'}, "CAD links")


class UnusedGroupsScanner(BasePurgeScanner):
    """Model and detail group types without an instance."""

    def scan(self):
        def info(group_type):
            name = group_type.Category.Name if group_type.Category else ''
            return {'type': 'Detail Group' if 'Detail' in name else 'Model Group', 'instances': 0}

        # An attached detail group is offered by its model group, placed or not.
        attached = int(BuiltInCategory.OST_IOSAttachedDetailGroups)
        group_types = [g for g in self.elements_of(DB.GroupType)
                       if not (g.Category and _eid_int(g.Category.Id) == attached)]
        return self.collect_unused(group_types,
                                   usage.type_counts(self.doc, Group), info, "group types")


class DesignOptionsScanner(BasePurgeScanner):
    """Scanner for unused design options"""
    
    def scan(self):
        """Scan for design options with no elements"""
        unused_items = []
        
        collector = FilteredElementCollector(self.doc)
        design_options = collector.OfClass(DesignOption).ToElements()
        
        for option in design_options:
            try:
                # Skip if null
                if not option or not option.IsValidObject:
                    continue
                
                if option.IsPrimary:
                    continue
                
                opt_filter = DB.ElementDesignOptionFilter(option.Id)
                elements_in_option = FilteredElementCollector(self.doc)\
                    .WherePasses(opt_filter)\
                    .ToElements()
                
                # Count real elements (exclude design option itself)
                element_count = 0
                for elem in elements_in_option:
                    if elem.Id != option.Id:
                        element_count += 1
                
                # If no elements, option is unused
                if element_count == 0:
                    opt_set_name = "Unknown Set"
                    try:
                        opt_set = self.doc.GetElement(option.get_Parameter(
                            DB.BuiltInParameter.OPTION_SET_ID).AsElementId())
                        if opt_set:
                            opt_set_name = opt_set.Name
                    except:
                        pass
                    
                    item = self.create_item_dict(option, {
                        'type': 'Design Option',
                        'option_set': opt_set_name,
                        'elements': 0
                    })
                    unused_items.append(item)
            
            except Exception as e:
                # Skip problematic options
                continue
        
        return unused_items


class UnplacedSeparatorsScanner(BasePurgeScanner):
    """Room and space separation lines without a curve."""

    CATEGORIES = (('OST_RoomSeparationLines', 'Room Separator'),
                  ('OST_MEPSpaceSeparationLines', 'Space Separator'))

    def scan(self):
        items = []
        for name, label in self.CATEGORIES:
            lines = FilteredElementCollector(self.doc)\
                .OfCategory(getattr(BuiltInCategory, name))\
                .WhereElementIsNotElementType()\
                .ToElements()
            items.extend(self.collect_unused(
                [line for line in lines if self._has_no_curve(line)], (),
                lambda line, label=label: {'type': label, 'status': 'Unplaced'}, "separators"))
        return items

    @staticmethod
    def _has_no_curve(line):
        """Only when Revit answers "no curve"; a line it cannot read is left alone.
        (get_Geometry is no test: it is empty for a line hidden in the default options.)"""
        try:
            return line.GeometryCurve is None
        except Exception:
            return False


OPEN_BOUNDARY = ('Placed in the model: only its boundary is open, for example because a link is '
                 'unloaded. Fix the boundary, or delete it by hand')


class OrphanedRoomsScanner(BasePurgeScanner):
    """Rooms and areas that are not placed. Those placed but not enclosed are listed
    and never deleted: they come back with their boundary, their data would not."""

    def _keep_placed(self, item):
        if item['status'] != 'Not placed':
            item['can_delete'], item['warning'] = False, OPEN_BOUNDARY
        return item

    
    def scan(self):
        """Scan for rooms and areas that are not enclosed or placed"""
        unused_items = []
        
        rooms = FilteredElementCollector(self.doc)\
            .OfCategory(BuiltInCategory.OST_Rooms)\
            .WhereElementIsNotElementType()\
            .ToElements()
        
        for room in rooms:
            try:
                # Skip if null
                if not room or not room.IsValidObject:
                    continue
                
                is_orphaned = False
                reason = ""
                
                # Check if room is not placed
                try:
                    location = room.Location
                    if location is None:
                        is_orphaned = True
                        reason = "Not placed"
                except Exception:
                    pass                # unreadable is not unplaced
                
                # Check if room has no area (not enclosed)
                if not is_orphaned:
                    try:
                        area = room.Area
                        if area is None or area <= 0:
                            is_orphaned = True
                            reason = "Not enclosed (no area)"
                    except Exception:
                        pass                # unreadable is not unplaced
                
                if not is_orphaned:
                    try:
                        height = room.UnboundedHeight
                        if height is None or height <= 0:
                            is_orphaned = True
                            reason = "Invalid height"
                    except:
                        pass
                
                # If orphaned, add to list
                if is_orphaned:
                    item = self.create_item_dict(room, {
                        'type': 'Room',
                        'status': reason,
                        'number': room.Number if hasattr(room, 'Number') else 'N/A'
                    })
                    unused_items.append(self._keep_placed(item))
            
            except Exception as e:
                # Skip problematic rooms
                continue
        
        areas = FilteredElementCollector(self.doc)\
            .OfCategory(BuiltInCategory.OST_Areas)\
            .WhereElementIsNotElementType()\
            .ToElements()
        
        for area in areas:
            try:
                # Skip if null
                if not area or not area.IsValidObject:
                    continue
                
                is_orphaned = False
                reason = ""
                
                # Check if area is not placed
                try:
                    location = area.Location
                    if location is None:
                        is_orphaned = True
                        reason = "Not placed"
                except Exception:
                    pass                # unreadable is not unplaced
                
                # Check if area has no area value (not enclosed)
                if not is_orphaned:
                    try:
                        area_value = area.Area
                        if area_value is None or area_value <= 0:
                            is_orphaned = True
                            reason = "Not enclosed (no area)"
                    except Exception:
                        pass                # unreadable is not unplaced
                
                # If orphaned, add to list
                if is_orphaned:
                    item = self.create_item_dict(area, {
                        'type': 'Area',
                        'status': reason,
                        'number': area.Number if hasattr(area, 'Number') else 'N/A'
                    })
                    unused_items.append(self._keep_placed(item))
            
            except Exception as e:
                continue
        
        return unused_items
