# -*- coding: utf-8 -*-
"""
Purge Scanners
Scan document for unused elements
Copyright (c) 2025 T3Lab
"""

__author__ = "T3Lab"

from Autodesk.Revit.DB import *
from Snippets import usage
from Snippets._compat import elem_name as _elem_name   # IronPython hides ElementType.Name

try:
    from .revit_utils import _eid_int
except:
    # Fallback if revit_utils not available
    def _eid_int(element_id):
        """Get ElementId integer value - works for Revit 2024-2027"""
        if element_id is None:
            return -1
        try:
            if hasattr(element_id, 'Value'):
                return element_id.Value
        except:
            pass
        try:
            if hasattr(element_id, 'IntegerValue'):
                return element_id.IntegerValue
        except:
            pass
        return -1


class BasePurgeScanner(object):
    """Base scanner class for all purge scanners"""
    
    def __init__(self, doc):
        """
        Initialize scanner
        
        Args:
            doc: Revit document
        """
        self.doc = doc
        self.unused_items = []
        self.total_items = 0
        self.progress_callback = None
        self.cancel_callback = None
    
    def scan(self):
        """
        Scan for unused items
        Must be implemented by subclass
        
        Returns:
            List of unused item dictionaries
        """
        raise NotImplementedError("Subclass must implement scan()")
    
    def report_progress(self, current, total, message):
        """
        Report progress to UI
        
        Args:
            current: Current item number
            total: Total items
            message: Progress message
        """
        if self.progress_callback:
            try:
                self.progress_callback(current, total, message)
            except:
                pass
    
    def is_cancelled(self):
        """Check if scan was cancelled"""
        if self.cancel_callback:
            try:
                return self.cancel_callback()
            except:
                return False
        return False
    
    def is_system_element(self, element):
        """
        Check if element is system/built-in
        
        Args:
            element: Element to check
            
        Returns:
            True if system element
        """
        try:
            # Check if element has Name property
            if hasattr(element, 'Name'):
                name = element.Name
                
                # System elements often have names like <By Category>
                if name.startswith('<') and name.endswith('>'):
                    return True
                
                # Check for empty or null names
                if not name or name.strip() == "":
                    return True
            
            # Check if read-only
            if hasattr(element, 'IsReadOnly'):
                try:
                    if element.IsReadOnly:
                        return True
                except:
                    pass
            
            # Check element ID - very low IDs are usually system
            if _eid_int(element.Id) < 100:
                return True
            
            return False
            
        except Exception as e:
            # If we can't determine, assume it's system for safety
            return True
    
    def can_delete_element(self, element):
        """
        Check if element can be safely deleted
        
        Args:
            element: Element to check
            
        Returns:
            Tuple of (can_delete: bool, reason: str)
        """
        # Check if system element
        if self.is_system_element(element):
            return (False, "System element")
        
        # Check if element can be deleted
        try:
            if not self.doc.GetElement(element.Id):
                return (False, "Element not found")
        except:
            return (False, "Invalid element")
        
        return (True, None)
    
    def create_item_dict(self, element, additional_info=None):
        """
        Create dictionary for unused item
        
        Args:
            element: The element
            additional_info: Additional information dictionary
            
        Returns:
            Item dictionary
        """
        can_delete, reason = self.can_delete_element(element)
        
        # Get name with multiple fallback methods
        name = "Unknown"
        
        # Check if this is a loadable family (has Family property, not just FamilyName)
        is_loadable_family = False
        try:
            if hasattr(element, 'Family') and element.Family:
                # This is a FamilySymbol (loadable family type)
                is_loadable_family = True
        except:
            pass
        
        # For loadable families, show "FamilyName: TypeName"
        if is_loadable_family and hasattr(element, 'FamilyName'):
            try:
                family = element.FamilyName
                type_name = (_elem_name(element) or "")
                if family and type_name:
                    # Show as "Family: TypeName" (e.g. "Window-Fixed: 600x900mm")
                    name = "{}: {}".format(family, type_name)
                elif family:
                    name = family
                elif type_name:
                    name = type_name
            except:
                pass
        
        # For system families (Wall, Floor, Roof) or if above failed, use Name directly
        if not name or name == "Unknown":
            base_name = _elem_name(element)
            
            # Check if this is a system type (WallType, FloorType, etc.) with generic name
            try:
                elem_type_name = element.GetType().Name
                
                # For system element types, check if name is generic
                if "Type" in elem_type_name and hasattr(element, 'FamilyName'):
                    family_name = element.FamilyName
                    
                    # If Name equals FamilyName (like "Basic Wall" == "Basic Wall"), it's generic
                    # Add ID to make it unique
                    if base_name == family_name:
                        # Generic name - add ID for uniqueness
                        name = "{} [ID:{}]".format(base_name, _eid_int(element.Id))
                    else:
                        # Name is already specific (like "Exterior - Brick on CMU")
                        name = base_name
                else:
                    # Not a type or no FamilyName - just use base name
                    name = base_name
                    
            except:
                # If anything fails, just use the base name
                name = base_name
        
        # Fallback: Try get_Name() method
        if (not name or name == "Unknown") and hasattr(element, 'get_Name'):
            try:
                name = element.get_Name()
            except:
                pass
        
        # Fallback: Use element type + ID
        if not name or name == "Unknown" or name.strip() == "":
            try:
                type_name = element.GetType().Name
                name = "{} ({})".format(type_name, _eid_int(element.Id))
            except:
                name = "Element {}".format(_eid_int(element.Id))
        
        # Get category with fallback to element type
        category = "No Category"
        if element.Category:
            category = element.Category.Name
        else:
            # For elements without category, use their class type
            try:
                type_name = element.GetType().Name
                # Make it more readable
                if "Type" in type_name:
                    category = type_name  # e.g. "DimensionType", "TextNoteType"
                else:
                    category = "{} Type".format(type_name)
            except:
                category = "No Category"
        
        item = {
            'element': element,
            'name': name,
            'id': _eid_int(element.Id),
            'category': category,
            'can_delete': can_delete,
            'warning': reason if not can_delete else None
        }
        
        # Add additional info if provided
        if additional_info:
            item.update(additional_info)
        
        return item

    def collect_unused(self, elements, used, info, what, id_of=None):
        """Items of the `elements` whose id is not in `used`; [] when cancelled.

        info(element) gives the extra item fields; id_of(element) the id looked up
        in `used` when it is not the element's own. An error is raised, not turned
        into an empty list: "nothing unused" must be a result, not a crash.
        """
        elements = list(elements)
        self.total_items = len(elements)
        self.unused_items = []
        for i, element in enumerate(elements):
            if self.is_cancelled():
                return []
            self.report_progress(i, self.total_items,
                                 "Analyzing {} ({}/{})...".format(what, i + 1, self.total_items))
            if self.is_system_element(element):
                continue
            if _eid_int(id_of(element) if id_of else element.Id) in used:
                continue
            fields = info(element)
            warning = fields.pop('warning', None)
            item = self.create_item_dict(element, fields)
            if warning and not item.get('warning'):
                item['warning'] = warning
            self.unused_items.append(item)
        self.report_progress(self.total_items, self.total_items,
                             "Scan complete. Found {} unused {}.".format(
                                 len(self.unused_items), what))
        return self.unused_items

    def elements_of(self, cls):
        return FilteredElementCollector(self.doc).OfClass(cls).ToElements()


class MaterialScanner(BasePurgeScanner):
    """Materials no type, object style, element or painted face uses."""

    def scan(self):
        self.report_progress(0, 0, "Collecting materials...")
        used = usage.materials_in_use(self.doc, lambda i, n: self.report_progress(
            i, n, "Scanning elements ({}/{})...".format(i, n)))
        return self.collect_unused(
            self.elements_of(Material), used,
            lambda m: {'type': 'Material', 'class': getattr(m, 'MaterialClass', 'Unknown')},
            "materials")


class LinePatternScanner(BasePurgeScanner):
    """Line patterns no object style, type or view override uses."""

    def scan(self):
        self.report_progress(0, 0, "Scanning object styles and views...")
        return self.collect_unused(
            self.elements_of(LinePatternElement), usage.line_patterns_in_use(self.doc),
            lambda p: {'type': 'Line Pattern', 'warning': usage.NOT_CHECKED},
            "line patterns")


class FillPatternScanner(BasePurgeScanner):
    """Fill patterns no material, type or view override uses."""

    def scan(self):
        def info(pattern):
            drafting = pattern.GetFillPattern().Target == FillPatternTarget.Drafting
            return {'type': 'Fill Pattern', 'pattern_target': 'Drafting' if drafting else 'Model',
                    'warning': usage.NOT_CHECKED}

        self.report_progress(0, 0, "Scanning materials and views...")
        return self.collect_unused(self.elements_of(FillPatternElement),
                                   usage.fill_patterns_in_use(self.doc), info, "fill patterns")


class TextTypeScanner(BasePurgeScanner):
    """Text note types without a text note."""

    def scan(self):
        return self.collect_unused(self.elements_of(TextNoteType),
                                   usage.type_counts(self.doc, TextNote),
                                   lambda t: {'type': 'Text Note Type'}, "text types")


class DimensionTypeScanner(BasePurgeScanner):
    """Dimension types without a dimension."""

    def scan(self):
        return self.collect_unused(
            self.elements_of(DimensionType), usage.type_counts(self.doc, Dimension),
            lambda t: {'type': 'Dimension Type',
                       'style_type': '{}'.format(getattr(t, 'StyleType', 'Unknown'))},
            "dimension types")


class LineStyleScanner(BasePurgeScanner):
    """Line styles (subcategories of Lines) without a line."""

    def scan(self):
        lines = self.doc.Settings.Categories.get_Item(BuiltInCategory.OST_Lines)
        styles = []
        for sub in (lines.SubCategories if lines else ()):
            style = sub.GetGraphicsStyle(GraphicsStyleType.Projection)
            if style:
                styles.append(style)
        return self.collect_unused(
            styles, usage.line_style_counts(self.doc),
            lambda g: {'type': 'Line Style', 'category': g.GraphicsStyleCategory.Name},
            "line styles", id_of=lambda g: g.GraphicsStyleCategory.Id)


class ViewTemplateScanner(BasePurgeScanner):
    """View templates no view uses."""

    def scan(self):
        return self.collect_unused(
            [v for v in self.elements_of(View) if v.IsTemplate], usage.template_views(self.doc),
            lambda t: {'type': 'View Template', 'view_type': '{}'.format(t.ViewType),
                       'warning': 'May be used for future views'},
            "view templates")


class FilterScanner(BasePurgeScanner):
    """Scanner for unused filters"""
    
    def scan(self):
        """Scan for unused filters"""
        self.unused_items = []
        
        try:
            # Get all filters
            collector = FilteredElementCollector(self.doc)
            all_filters = collector.OfClass(FilterElement).ToElements()
            
            # Separate ParameterFilterElement from other filters
            param_filters = []
            for f in all_filters:
                try:
                    if isinstance(f, ParameterFilterElement):
                        param_filters.append(f)
                except:
                    pass
            
            self.total_items = len(param_filters)
            self.report_progress(0, self.total_items, "Collecting filters...")
            
            # Build usage dictionary from views
            usage_dict = {}
            
            all_views = FilteredElementCollector(self.doc).OfClass(View).ToElements()
            views_and_templates = list(all_views)
            
            for i, view in enumerate(views_and_templates):
                if self.is_cancelled():
                    return []
                
                if i % 50 == 0:
                    self.report_progress(i, len(views_and_templates), 
                                       "Scanning views/templates ({}/{})...".format(i, len(views_and_templates)))
                
                try:
                    # Get filters applied to view
                    filter_ids = view.GetFilters()
                    for fid in filter_ids:
                        if fid and _eid_int(fid) > 0:
                            usage_dict[_eid_int(fid)] = True
                except:
                    pass
            
            # Check which filters are unused
            for i, filter_elem in enumerate(param_filters):
                if self.is_cancelled():
                    return []
                
                self.report_progress(i, self.total_items, 
                                   "Analyzing filters ({}/{})...".format(i + 1, self.total_items))
                
                # Skip system filters
                if self.is_system_element(filter_elem):
                    continue
                
                # Check if used
                if _eid_int(filter_elem.Id) not in usage_dict:
                    # Get filter categories
                    try:
                        cats = filter_elem.GetCategories()
                        cat_names = []
                        for cat_id in cats:
                            try:
                                cat = self.doc.Settings.Categories.get_Item(cat_id)
                                if cat:
                                    cat_names.append(cat.Name)
                            except:
                                pass
                        
                        item = self.create_item_dict(filter_elem, {
                            'type': 'Filter',
                            'categories': ', '.join(cat_names[:3]) if cat_names else 'None'
                        })
                        item['warning'] = 'Check before deleting'
                        self.unused_items.append(item)
                    except:
                        pass
            
            self.report_progress(self.total_items, self.total_items, 
                               "Scan complete. Found {} unused filters.".format(len(self.unused_items)))
            
            return self.unused_items
            
        except Exception as e:
            self.report_progress(0, 0, "Error scanning filters: {}".format(str(e)))
            return []


# SCANNER FACTORY
def create_scanner(scanner_class_name, doc):
    """
    Create scanner instance by class name
    
    Args:
        scanner_class_name: Name of scanner class
        doc: Revit document
        
    Returns:
        Scanner instance or None
    """
    if scanner_class_name == 'MaterialScanner':
        return MaterialScanner(doc)
    elif scanner_class_name == 'LinePatternScanner':
        return LinePatternScanner(doc)
    elif scanner_class_name == 'FillPatternScanner':
        return FillPatternScanner(doc)
    elif scanner_class_name == 'TextTypeScanner':
        return TextTypeScanner(doc)
    elif scanner_class_name == 'DimensionTypeScanner':
        return DimensionTypeScanner(doc)
    elif scanner_class_name == 'LineStyleScanner':
        return LineStyleScanner(doc)
    elif scanner_class_name == 'ViewTemplateScanner':
        return ViewTemplateScanner(doc)
    elif scanner_class_name == 'FilterScanner':
        return FilterScanner(doc)
    # Phase 2: Element Type Scanners
    elif scanner_class_name == 'WallTypeScanner':
        from .purge_scanner_elements import WallTypeScanner
        return WallTypeScanner(doc)
    elif scanner_class_name == 'FloorTypeScanner':
        from .purge_scanner_elements import FloorTypeScanner
        return FloorTypeScanner(doc)
    elif scanner_class_name == 'RoofTypeScanner':
        from .purge_scanner_elements import RoofTypeScanner
        return RoofTypeScanner(doc)
    # Phase 3: System Cleanup Scanners
    elif scanner_class_name == 'ImportSymbolsScanner':
        from .purge_scanner_system import ImportSymbolsScanner
        return ImportSymbolsScanner(doc)
    elif scanner_class_name == 'CADLinksScanner':
        from .purge_scanner_system import CADLinksScanner
        return CADLinksScanner(doc)
    elif scanner_class_name == 'UnusedGroupsScanner':
        from .purge_scanner_system import UnusedGroupsScanner
        return UnusedGroupsScanner(doc)
    elif scanner_class_name == 'DesignOptionsScanner':
        from .purge_scanner_system import DesignOptionsScanner
        return DesignOptionsScanner(doc)
    elif scanner_class_name == 'UnplacedSeparatorsScanner':
        from .purge_scanner_system import UnplacedSeparatorsScanner
        return UnplacedSeparatorsScanner(doc)
    elif scanner_class_name == 'OrphanedRoomsScanner':
        from .purge_scanner_system import OrphanedRoomsScanner
        return OrphanedRoomsScanner(doc)
    # Phase 4: Views & Sheets Scanners
    elif scanner_class_name == 'EmptySheetsScanner':
        from .purge_scanner_views import EmptySheetsScanner
        return EmptySheetsScanner(doc)
    elif scanner_class_name == 'UnusedSchedulesScanner':
        from .purge_scanner_views import UnusedSchedulesScanner
        return UnusedSchedulesScanner(doc)
    elif scanner_class_name == 'LegendViewsScanner':
        from .purge_scanner_views import LegendViewsScanner
        return LegendViewsScanner(doc)
    elif scanner_class_name == 'TempWorkingViewsScanner':
        from .purge_scanner_views import TempWorkingViewsScanner
        return TempWorkingViewsScanner(doc)
    # Phase 5: Families Scanners
    elif scanner_class_name == 'DetailComponentsScanner':
        from .purge_scanner_families import DetailComponentsScanner
        return DetailComponentsScanner(doc)
    elif scanner_class_name == 'UnusedFamiliesScanner':
        from .purge_scanner_families import UnusedFamiliesScanner
        return UnusedFamiliesScanner(doc)
    elif scanner_class_name == 'UnusedFamilyTypesScanner':
        from .purge_scanner_families import UnusedFamilyTypesScanner
        return UnusedFamilyTypesScanner(doc)
    elif scanner_class_name == 'AnnotationFamiliesScanner':
        from .purge_scanner_families import AnnotationFamiliesScanner
        return AnnotationFamiliesScanner(doc)
    elif scanner_class_name == 'ProfileFamiliesScanner':
        from .purge_scanner_families import ProfileFamiliesScanner
        return ProfileFamiliesScanner(doc)
    else:
        return None