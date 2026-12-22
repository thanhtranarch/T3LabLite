# -*- coding: utf-8 -*-
"""IFC-SG Suite — event handling and Revit API logic for the unified IFC-SG Suite tool."""

import os
import io
import sys
import json
import re
import codecs
import datetime
import traceback
import clr
import builtins as __builtin__

# Add required assemblies
clr.AddReference("System")
clr.AddReference("System.Windows.Forms")
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
clr.AddReference("System.Xml")

import System
from System.IO import MemoryStream, StringReader
from System.Text import Encoding
from System.Windows import Window, Thickness, Visibility, WindowState
from System.Windows.Markup import XamlReader
from System.Windows.Controls import (
    DataGridTextColumn, ComboBox, TreeViewItem, StackPanel, TextBlock,
    CheckBox, Button, Grid, ColumnDefinition, RowDefinition,
    ListBoxItem, Border, Orientation, DockPanel, ProgressBar
)
from System.Windows.Shapes import Ellipse
from System.Windows.Data import Binding
from System.Windows.Forms import OpenFileDialog, SaveFileDialog, DialogResult as WFDialogResult
from System.Xml import XmlReader

import Autodesk.Revit.DB as DB
from Autodesk.Revit.DB import (
    FilteredElementCollector, BuiltInParameter, BuiltInCategory,
    Transaction, ElementId, StorageType
)
from pyrevit import script, forms
from Services.ifcsg_report import report_sheets
from Snippets.schedule_data import write_xlsx
from GUI.WPF_Base import T3WPFWindow
from GUI.ProgressPauseMixin import ProgressPauseMixin
from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from GUI.ExcelColumnMapDialog import read_records
from Snippets import requirement_table as rt
from Snippets._compat import committed, make_eid, eid_value

# Dynamically find the XAML layout
_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'IFCSG.xaml')

# Global variables for Revit session (initialized when showing the dialog)
doc = None
uidoc = None
output = None


# ==============================================================================
# Category Maps & Forge API Helpers
# ==============================================================================

# Toposolid replaced the topography surface in Revit 2024; older models keep both.
_TOPO_CATS = [bic for bic in (getattr(BuiltInCategory, 'OST_Toposolid', None),
                              BuiltInCategory.OST_Topography) if bic is not None]

# Subtype Category Map
REVIT_CAT_MAP = {
    "Areas": [BuiltInCategory.OST_Areas],
    "Ceilings": [BuiltInCategory.OST_Ceilings],
    "Columns": [BuiltInCategory.OST_Columns],
    "Curtain Systems": [BuiltInCategory.OST_CurtainWallPanels],
    "Curtain Wall Panels": [BuiltInCategory.OST_CurtainWallPanels],
    "Doors": [BuiltInCategory.OST_Doors],
    "Duct Accessories": [BuiltInCategory.OST_DuctAccessory],
    "Duct Fittings": [BuiltInCategory.OST_DuctFitting],
    "Ducts": [BuiltInCategory.OST_DuctCurves],
    "Electrical Equipment": [BuiltInCategory.OST_ElectricalEquipment],
    "Fire Alarm Devices": [BuiltInCategory.OST_FireAlarmDevices],
    "Floors": [BuiltInCategory.OST_Floors],
    "Furniture": [BuiltInCategory.OST_Furniture],
    "Generic Models": [BuiltInCategory.OST_GenericModel],
    "Levels": [BuiltInCategory.OST_Levels],
    "Lighting Fixtures": [BuiltInCategory.OST_LightingFixtures],
    "Mechanical Equipment": [BuiltInCategory.OST_MechanicalEquipment],
    "Parking": [BuiltInCategory.OST_Parking],
    "Pipe Accessories": [BuiltInCategory.OST_PipeAccessory],
    "Pipe Fittings": [BuiltInCategory.OST_PipeFitting],
    "Pipes": [BuiltInCategory.OST_PipeCurves],
    "Planting": [BuiltInCategory.OST_Planting],
    "Plumbing Fixtures": [BuiltInCategory.OST_PlumbingFixtures],
    "Railings": [BuiltInCategory.OST_StairsRailing],
    "Ramps": [BuiltInCategory.OST_Ramps],
    "Roofs": [BuiltInCategory.OST_Roofs],
    "Rooms": [BuiltInCategory.OST_Rooms],
    "Shaft Openings": [BuiltInCategory.OST_ShaftOpening],
    "Specialty Equipment": [BuiltInCategory.OST_SpecialityEquipment],
    "Sprinklers": [BuiltInCategory.OST_Sprinklers],
    "Stairs": [BuiltInCategory.OST_Stairs],
    "Structural Columns": [BuiltInCategory.OST_StructuralColumns],
    "Structural Foundations": [BuiltInCategory.OST_StructuralFoundation],
    "Structural Framing": [BuiltInCategory.OST_StructuralFraming],
    "Toposolid": _TOPO_CATS,
    "Walls": [BuiltInCategory.OST_Walls],
    "Windows": [BuiltInCategory.OST_Windows],
}

# Checker Category Map
CATEGORY_MAP = {
    "Areas": BuiltInCategory.OST_Areas,
    "Generic Models": BuiltInCategory.OST_GenericModel,
    "Plumbing Fixtures": BuiltInCategory.OST_PlumbingFixtures,
    "Project Information": None,
    "Ceilings": BuiltInCategory.OST_Ceilings,
    "Doors": BuiltInCategory.OST_Doors,
    "Toposolid": _TOPO_CATS,
    "Floors": BuiltInCategory.OST_Floors,
    "Shaft Openings": BuiltInCategory.OST_ShaftOpening,
    "Windows": BuiltInCategory.OST_Windows,
    "Planting": BuiltInCategory.OST_Planting,
    "Specialty Equipment": BuiltInCategory.OST_SpecialityEquipment,
    "Parking": BuiltInCategory.OST_Parking,
    "Rooms": BuiltInCategory.OST_Rooms,
    "Walls": BuiltInCategory.OST_Walls,
    "Railings": BuiltInCategory.OST_StairsRailing,
    "Ramps": BuiltInCategory.OST_Ramps,
    "Model Groups": BuiltInCategory.OST_IOSModelGroups,
    "Roofs": BuiltInCategory.OST_Roofs,
    "Furniture": BuiltInCategory.OST_Furniture,
    "Stairs": BuiltInCategory.OST_Stairs,
    "Structural Framing": BuiltInCategory.OST_StructuralFraming,
    "Structural Columns": BuiltInCategory.OST_StructuralColumns,
    "Columns": BuiltInCategory.OST_Columns,
    "Structural Foundations": BuiltInCategory.OST_StructuralFoundation,
    "Electrical Equipment": BuiltInCategory.OST_ElectricalEquipment,
    "Duct Accessories": BuiltInCategory.OST_DuctAccessory,
    "Mechanical Equipment": BuiltInCategory.OST_MechanicalEquipment,
    "Pipes": BuiltInCategory.OST_PipeCurves,
    "Pipe Fittings": BuiltInCategory.OST_PipeFitting,
    "Ducts": BuiltInCategory.OST_DuctCurves,
    "Duct Fittings": BuiltInCategory.OST_DuctFitting,
    "Pipe Accessories": BuiltInCategory.OST_PipeAccessory,
}
# Every category the assigner knows can be checked too.
for _name, _bics in REVIT_CAT_MAP.items():
    CATEGORY_MAP.setdefault(_name, _bics)


def _eid_int(eid):
    """Get integer value from ElementId - compatible with Revit 2024-2026+"""
    try:
        return eid.Value  # Revit 2026+
    except:
        return eid.IntegerValue  # Revit 2024/2025


# ==============================================================================
# IFC Parameter Read/Write Helpers
# ==============================================================================

def _try_bip_get(elem, bip_name):
    try:
        bip = getattr(BuiltInParameter, bip_name, None)
        if bip is not None:
            p = elem.get_Parameter(bip)
            if p and p.HasValue:
                v = p.AsString()
                if v:
                    return v
    except:
        pass
    return None


def _try_lookup_get(elem, name):
    try:
        p = elem.LookupParameter(name)
        if p and p.HasValue:
            v = p.AsString()
            if v:
                return v
    except:
        pass
    return None


def _try_bip_set(elem, bip_name, value):
    try:
        bip = getattr(BuiltInParameter, bip_name, None)
        if bip is not None:
            p = elem.get_Parameter(bip)
            if p and not p.IsReadOnly:
                p.Set(value)
                return True
    except:
        pass
    return False


def _try_lookup_set(elem, name, value):
    try:
        p = elem.LookupParameter(name)
        if p and not p.IsReadOnly:
            p.Set(value)
            return True
    except:
        pass
    return False


def get_ifc_export_as(elem):
    return (_try_bip_get(elem, "IFC_EXPORT_ELEMENT_TYPE_AS")
            or _try_bip_get(elem, "IFC_EXPORT_ELEMENT_AS")
            or _try_lookup_get(elem, "IfcExportAs")
            or _try_lookup_get(elem, "Export to IFC As")
            or "")


def get_ifc_predefined_type(elem):
    return (_try_bip_get(elem, "IFC_EXPORT_PREDEFINEDTYPE_TYPE")
            or _try_bip_get(elem, "IFC_EXPORT_PREDEFINEDTYPE")
            or _try_lookup_get(elem, "IfcExportType")
            or _try_lookup_get(elem, "IFC Predefined Type")
            or "")


def set_ifc_export_as(elem, value, use_type=True):
    if _try_bip_set(elem, "IFC_EXPORT_ELEMENT_TYPE_AS", value):
        return True
    if _try_bip_set(elem, "IFC_EXPORT_ELEMENT_AS", value):
        return True
    for name in ["Export to IFC As", "Export Type to IFC As",
                 "IfcExportAs", "IFCExportAs"]:
        if _try_lookup_set(elem, name, value):
            return True
    return False


def set_ifc_predefined_type(elem, value, use_type=True):
    if _try_bip_set(elem, "IFC_EXPORT_PREDEFINEDTYPE_TYPE", value):
        return True
    if _try_bip_set(elem, "IFC_EXPORT_PREDEFINEDTYPE", value):
        return True
    for name in ["IFC Predefined Type", "Type IFC Predefined Type",
                 "IfcExportType", "IFCExportType"]:
        if _try_lookup_set(elem, name, value):
            return True
    return False


def set_ifc_object_type(elem, value, use_type=True):
    for name in ["IfcObjectType", "IFCObjectType", "ObjectType"]:
        if _try_lookup_set(elem, name, value):
            return True
    return False


class TypeRow(object):
    """Represent one type row in the Subtype Assigner DataGrid."""
    def __init__(self, family, type_name, count, cur_entity, cur_subtype,
                 status, type_elem, items):
        self.Family = family
        self.TypeName = type_name
        self.Count = count
        self.CurEntity = cur_entity
        self.CurSubtype = cur_subtype
        self.Status = status
        self._type_elem = type_elem
        self._items = items


def collect_elements_for_bics(bic_list):
    elems = []
    for bic in bic_list:
        try:
            found = FilteredElementCollector(doc).OfCategory(bic) \
                .WhereElementIsNotElementType().ToElements()
            for e in found:
                elems.append(e)
        except:
            pass
    return elems


def build_type_rows(elems):
    type_groups = {}
    for e in elems:
        type_id = e.GetTypeId()
        type_elem = doc.GetElement(type_id) if type_id != ElementId.InvalidElementId else None
        fam_name = "N/A"
        type_name = "N/A"
        if type_elem:
            try:
                fam_name = type_elem.get_Parameter(
                    BuiltInParameter.ALL_MODEL_FAMILY_NAME).AsString() or "N/A"
            except:
                pass
            try:
                type_name = type_elem.get_Parameter(
                    BuiltInParameter.ALL_MODEL_TYPE_NAME).AsString() or "N/A"
            except:
                pass

        cur_entity = ""
        cur_subtype = ""
        if type_elem:
            cur_entity = get_ifc_export_as(type_elem)
            cur_subtype = get_ifc_predefined_type(type_elem)
        if not cur_entity:
            cur_entity = get_ifc_export_as(e)
        if not cur_subtype:
            cur_subtype = get_ifc_predefined_type(e)

        key = (fam_name, type_name)
        if key not in type_groups:
            type_groups[key] = {
                "family": fam_name, "type": type_name,
                "count": 0, "cur_entity": cur_entity,
                "cur_subtype": cur_subtype,
                "type_elem": type_elem, "items": [],
            }
        # The row shows what EVERY instance has: one without it makes the row unset.
        if not cur_entity:
            type_groups[key]["cur_entity"] = ""
        if not cur_subtype:
            type_groups[key]["cur_subtype"] = ""
        type_groups[key]["count"] += 1
        type_groups[key]["items"].append({"elem": e, "type_elem": type_elem})

    rows = []
    for key in sorted(type_groups.keys()):
        g = type_groups[key]
        if g["cur_entity"] and g["cur_subtype"]:
            status = "OK"
        elif g["cur_entity"]:
            status = "No Sub"
        else:
            status = "Not Set"
        rows.append(TypeRow(
            family=g["family"],
            type_name=g["type"],
            count=g["count"],
            cur_entity=g["cur_entity"] or "(default)",
            cur_subtype=g["cur_subtype"] or "(none)",
            status=status,
            type_elem=g["type_elem"],
            items=g["items"],
        ))
    return rows


def _write_ifc_target(target, entity, pdt_value, obj_value, keep_existing):
    if entity and not (keep_existing and get_ifc_export_as(target)):
        if not set_ifc_export_as(target, entity):
            return False
    if pdt_value and not (keep_existing and get_ifc_predefined_type(target)):
        if not set_ifc_predefined_type(target, pdt_value):
            return False
        if obj_value:
            set_ifc_object_type(target, obj_value)
    return True


def write_ifc_row(row, entity, pdt_value, obj_value, use_type, keep_existing=False):
    """Write one type row: on its type when asked and possible, else on EVERY
    instance. Returns (ok, where). `keep_existing` fills only empty fields."""
    if use_type and row._type_elem and _write_ifc_target(
            row._type_elem, entity, pdt_value, obj_value, keep_existing):
        return True, "Type"
    done = sum(1 for it in row._items if _write_ifc_target(
        it["elem"], entity, pdt_value, obj_value, keep_existing))
    return (bool(row._items) and done == len(row._items),
            "{} of {} instance(s)".format(done, len(row._items)))


def _same_entity(a, b):
    """IfcWall == IfcWallType == ifcwall.SOLIDWALL (entity.predefined type)."""
    def key(name):
        name = name.strip().split(".")[0].lower()
        return name[:-4] if name.endswith("type") else name
    return key(a) == key(b)


def plan_auto_rows(comp_rows):
    """Which unset rows Auto-Assign may write. `comp_rows`: [(component, entity,
    rows)]. Returns ({component: rows}, shared, other): `shared` rows belong to
    several components (same Revit category, nothing tells which one is right),
    `other` rows already carry a different entity than the component's."""
    claims = {}
    for comp, _entity, rows in comp_rows:
        for row in rows:
            for it in row._items:
                claims.setdefault(_eid_int(it["elem"].Id), set()).add(comp)
    plan, shared, other = {}, set(), 0
    for comp, entity, rows in comp_rows:
        for row in rows:
            if row.Status == "OK" or not row._items:
                continue
            if any(len(claims[_eid_int(it["elem"].Id)]) > 1 for it in row._items):
                shared.add((row.Family, row.TypeName))
            elif row.Status == "No Sub" and not _same_entity(row.CurEntity, entity):
                other += 1
            else:
                plan.setdefault(comp, []).append(row)
    return plan, len(shared), other


# ==============================================================================
# Compliance Checker Configuration Parser & Checker Engine
# ==============================================================================

class ParamCheckConfig:
    """Config structure to represent XML, Excel or JSON compliance check rules."""
    def __init__(self):
        self.name = ""
        self.source = ""
        self.description = ""
        self.disciplines = {}

    @staticmethod
    def from_xml(filepath):
        """Parse Autodesk Model Checker XML configuration."""
        config = ParamCheckConfig()
        config.source = "XML"
        name, config.description, checks = rt.checks_from_xml(filepath)
        config.name = name or "Imported XML Config"
        config.disciplines = rt.by_discipline(checks)
        return config

    @staticmethod
    def from_excel(filepath, owner=None):
        """Config of the worksheet the user maps, or None on Cancel."""
        rows = read_records(filepath, rt.requirement_fields(places_required=True),
                            "Which columns hold the parameters to check", owner=owner)
        if rows is None:
            return None
        config = ParamCheckConfig()
        config.source = "Excel"
        config.name = os.path.splitext(os.path.basename(filepath))[0]
        config.disciplines = rt.by_discipline(rt.checks_from_records(rows))
        if not config.disciplines:
            raise ValueError("No row has a parameter, a category and a discipline. "
                             "Check the worksheet, the header row and the columns.")
        return config

    @staticmethod
    def from_json(filepath):
        """Load from saved JSON config."""
        config = ParamCheckConfig()
        with codecs.open(filepath, 'r', 'utf-8') as f:
            data = json.load(f)
        config.name = data.get("name", "")
        config.source = data.get("source", "JSON")
        config.description = data.get("description", "")
        config.disciplines = data.get("disciplines", {})
        return config

    def to_json(self, filepath):
        """Save config as JSON."""
        data = {
            "name": self.name,
            "source": self.source,
            "description": self.description,
            "disciplines": self.disciplines
        }
        with codecs.open(filepath, 'w', 'utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)

    def get_total_stats(self):
        """Return counts of total disciplines, categories, and parameters."""
        total_disc = len(self.disciplines)
        total_cat = 0
        total_param = 0
        for d in self.disciplines.values():
            cats = d.get("categories", {})
            total_cat += len(cats)
            for c in cats.values():
                total_param += len(c.get("params", []))
        return total_disc, total_cat, total_param


class CheckResult:
    """Store audit results for one parameter check inside a category."""
    def __init__(self, discipline, category, param_name, status, 
                 total_elements=0, missing_count=0, element_ids=None):
        self.discipline = discipline
        self.category = category
        self.param_name = param_name
        self.status = status  # "pass", "fail", "warning", "no_elements", "unsupported"
        self.total_elements = total_elements
        self.missing_count = missing_count
        self.element_ids = element_ids or []


class ParamChecker:
    """Run parameter compliance audits against elements in the current Revit doc."""
    def __init__(self, document):
        self.doc = document
        self._element_cache = {}
        self._type_values = {}

    def _get_elements(self, category_name):
        if category_name in self._element_cache:
            return self._element_cache[category_name]
        
        bic = CATEGORY_MAP.get(category_name)
        elements = []
        
        if category_name == "Project Information":
            elements = [self.doc.ProjectInformation]
        elif bic is not None:
            for one in (bic if isinstance(bic, list) else [bic]):
                try:
                    elements.extend(FilteredElementCollector(self.doc)
                                    .OfCategory(one)
                                    .WhereElementIsNotElementType())
                except Exception:
                    pass
        
        self._element_cache[category_name] = elements
        return elements

    def _check_param_has_value(self, element, param_name):
        """Read on the element; a parameter bound to the type is read there."""
        found = self._own_param_has_value(element, param_name)
        if found is not None:
            return found
        type_id = element.GetTypeId()
        if type_id is None or type_id == ElementId.InvalidElementId:
            return False
        key = (_eid_int(type_id), param_name)
        if key not in self._type_values:
            elem_type = self.doc.GetElement(type_id)
            self._type_values[key] = bool(
                elem_type is not None and self._own_param_has_value(elem_type, param_name))
        return self._type_values[key]

    @staticmethod
    def _own_param_has_value(element, param_name):
        """True / False, or None when the element has no such parameter."""
        for p in element.Parameters:
            if p.Definition.Name == param_name:
                if not p.HasValue:
                    return False
                if p.StorageType == StorageType.String:
                    val = p.AsString()
                    return val is not None and val.strip() != ""
                elif p.StorageType == StorageType.Integer:
                    return True
                elif p.StorageType == StorageType.Double:
                    return True
                elif p.StorageType == StorageType.ElementId:
                    return p.AsElementId() != ElementId.InvalidElementId
                return True
        return None

    def run_check(self, config, progress_callback=None, cancel_check=None):
        results = []
        self._element_cache = {}
        self._type_values = {}

        total_checks = 0
        for d_data in config.disciplines.values():
            if not d_data.get("enabled", True):
                continue
            for c_data in d_data.get("categories", {}).values():
                if not c_data.get("enabled", True):
                    continue
                total_checks += len(c_data.get("params", []))

        current = 0

        for disc_name, disc_data in config.disciplines.items():
            if not disc_data.get("enabled", True):
                continue
            if cancel_check and cancel_check():
                break

            for cat_name, cat_data in disc_data.get("categories", {}).items():
                if not cat_data.get("enabled", True):
                    continue
                if cancel_check and cancel_check():
                    break

                elements = self._get_elements(cat_name)
                
                if not elements:
                    empty_status = "no_elements" if cat_name in CATEGORY_MAP else "unsupported"
                    for param_name in cat_data.get("params", []):
                        results.append(CheckResult(
                            disc_name, cat_name, param_name,
                            empty_status, 0, 0))
                        current += 1
                        if progress_callback:
                            progress_callback(current, total_checks)
                    continue
                
                for param_name in cat_data.get("params", []):
                    missing_ids = []
                    total = len(elements)
                    
                    for el in elements:
                        try:
                            has_value = self._check_param_has_value(el, param_name)
                        except Exception:
                            has_value = False       # unreadable is not a pass
                        if not has_value:
                            missing_ids.append(_eid_int(el.Id))
                    
                    missing = len(missing_ids)
                    
                    if missing == 0:
                        status = "pass"
                    elif missing == total:
                        status = "fail"
                    else:
                        status = "warning"
                    
                    results.append(CheckResult(
                        disc_name, cat_name, param_name,
                        status, total, missing, missing_ids))
                    
                    current += 1
                    if progress_callback:
                        progress_callback(current, total_checks)
        
        return results


# ==============================================================================
# Config & report storage
# ==============================================================================
# Compliance configs come from two folders. The ones shipped with the tool
# (IFC-SG.pushbutton/configs) are read-only: the extension is a shared git
# clone, and every open used to create configs/ and reports/ inside it and
# save imported configs there. What the user imports or saves goes to
# %APPDATA%\T3LabAI\ifcsg\configs. Deleting a shipped config only hides it for
# this user (ifcsg\hidden_configs.json); importing one with the same name shows
# it again.

_HIDDEN_CONFIGS_FILE = 'hidden_configs.json'


def _hidden_configs_file(user_dir):
    # Next to the configs folder, not in it: it is not a config.
    return os.path.join(os.path.dirname(os.path.abspath(user_dir)),
                        _HIDDEN_CONFIGS_FILE)


def _user_configs_dir():
    """%APPDATA%\\T3LabAI\\ifcsg\\configs, created on first use."""
    from core.paths import user_data_path
    folder = user_data_path('ifcsg', 'configs')
    if not os.path.isdir(folder):
        try:
            os.makedirs(folder)
        except OSError:
            pass
    return folder


def _config_names(folder):
    names = set()
    try:
        for f in os.listdir(folder):
            if f.lower().endswith('.json'):
                names.add(os.path.splitext(f)[0])
    except OSError:
        pass
    return names


def _hidden_configs(user_dir):
    try:
        with io.open(_hidden_configs_file(user_dir), 'r', encoding='utf-8') as f:
            data = json.load(f)
        return set(data) if isinstance(data, list) else set()
    except Exception:
        return set()


def _save_hidden_configs(user_dir, hidden):
    try:
        with io.open(_hidden_configs_file(user_dir), 'w', encoding='utf-8') as f:
            f.write(json.dumps(sorted(hidden)))
    except Exception:
        pass


def list_config_names(builtin_dir, user_dir):
    """Sorted config names: the user's, plus the shipped ones not hidden."""
    builtin = _config_names(builtin_dir) - _hidden_configs(user_dir)
    return sorted(builtin | _config_names(user_dir))


def config_path(builtin_dir, user_dir, name):
    """The user's copy of a config when there is one, else the shipped one."""
    user_path = os.path.join(user_dir, name + '.json')
    if os.path.isfile(user_path):
        return user_path
    return os.path.join(builtin_dir, name + '.json')


def unhide_config(user_dir, name):
    """A config imported under a hidden shipped name is visible again."""
    hidden = _hidden_configs(user_dir)
    if name in hidden:
        hidden.discard(name)
        _save_hidden_configs(user_dir, hidden)


def delete_config(builtin_dir, user_dir, name):
    """Remove a config from the user's list. The user's file is deleted; a
    shipped config is hidden for this user, never deleted from the extension."""
    user_path = os.path.join(user_dir, name + '.json')
    if os.path.isfile(user_path):
        os.remove(user_path)
    if os.path.isfile(os.path.join(builtin_dir, name + '.json')):
        hidden = _hidden_configs(user_dir)
        hidden.add(name)
        _save_hidden_configs(user_dir, hidden)


def _default_report_dir(document=None):
    """Where the Export Report dialog opens: the user's Documents, else the
    model's folder. Never the extension folder."""
    try:
        from System import Environment
        docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        if docs and os.path.isdir(docs):
            return docs
    except Exception:
        pass
    try:
        folder = os.path.dirname(document.PathName) if document is not None else ''
        if folder and os.path.isdir(folder):
            return folder
    except Exception:
        pass
    return ''


# ==============================================================================
# Unified IFC-SG Suite Window
# ==============================================================================

class IFCSGSuiteWindow(T3WPFWindow):
    AI_TOOL = "IFCSG"


    # ProgressPauseMixin — IFCSG.xaml progress panel element names
    PP_PANEL      = "ifc_progress_panel"
    PP_BAR        = "ifc_pb"
    PP_PAUSE      = "ifc_btn_pause"
    PP_STOP       = "ifc_btn_stop"
    PP_PAUSE_ICON = "ifc_btn_pause_icon"
    PP_PAUSE_TEXT = "ifc_btn_pause_label"
    PP_STATUS     = "txtStatus"
    PP_STOP_MSG   = u"Stopping… finishing current check"

    def __init__(self, script_dir, revit):
        T3WPFWindow.__init__(self, _XAML)
        self._script_dir = script_dir
        self._revit = revit
        self.doc = doc
        self.uidoc = uidoc

        # --- TAB CONTROLS ---
        self.main_tab_control = self.FindName("main_tab_control")
        self.btn_tab_assigner = self.FindName("btn_tab_assigner")
        self.btn_tab_checker = self.FindName("btn_tab_checker")
        
        self.btn_tab_assigner.Checked += self._on_tab_changed
        self.btn_tab_checker.Checked += self._on_tab_changed

        # Chrome Window controls
        self.btn_minimize = self.FindName("btn_minimize")
        self.btn_maximize = self.FindName("btn_maximize")
        self.btn_close_chrome = self.FindName("btn_close_chrome")
        
        self.btn_minimize.Click += self._minimize
        self.btn_maximize.Click += self._maximize
        self.btn_close_chrome.Click += self._close_chrome

        # --- TAB 1: SUBTYPE ASSIGNER INITIALIZATION ---
        self.txtHeader = self.FindName("txtHeader") # Excel filename/status text block
        self.btnLoadExcel = self.FindName("btnLoadExcel")
        self.btnAutoAssign = self.FindName("btnAutoAssign")
        
        self.txtFilter = self.FindName("txtFilter")
        self.lstComponents = self.FindName("lstComponents")
        self.txtSummary = self.FindName("txtSummary")
        self.txtCompName = self.FindName("txtCompName")
        self.txtCompInfo = self.FindName("txtCompInfo")
        self.txtAgencies = self.FindName("txtAgencies")
        self.cmbSubtype = self.FindName("cmbSubtype")
        self.btnApply = self.FindName("btnApply")
        self.btnApplyAll = self.FindName("btnApplyAll")
        self.btn_ai_auto_match = self.FindName("btn_ai_auto_match")
        self.dgTypes = self.FindName("dgTypes")
        self.chkApplyType = self.FindName("chkApplyType")
        self.chkApplyEntity = self.FindName("chkApplyEntity")
        self.chkSetObjectType = self.FindName("chkSetObjectType")

        self._setup_assigner_columns()

        # Event Handlers for Tab 1
        self.lstComponents.SelectionChanged += self._on_comp_selected
        self.btnLoadExcel.Click += self._on_load_excel
        self.btnAutoAssign.Click += self._on_auto_assign
        if self.btn_ai_auto_match is not None:
            self.btn_ai_auto_match.Click += self._on_ai_auto_match
        self.btnApply.Click += self._on_apply_selected
        self.btnApplyAll.Click += self._on_apply_all
        self.txtFilter.TextChanged += self._on_filter_changed
        self._update_ai_status()

        # State variables for Tab 1
        self.mapping = {}
        self.current_comp = ""
        self.current_rows = []
        self._comp_names = []
        self._all_entries = []
        self._all_comp_names_list = []

        # --- TAB 2: COMPLIANCE CHECKER INITIALIZATION ---
        self.cmbConfig = self.FindName("cmbConfig")
        self.btnImportXML = self.FindName("btnImportXML")
        self.btnImportExcel = self.FindName("btnImportExcel")
        self.btnSaveConfig = self.FindName("btnSaveConfig")
        self.btnDeleteConfig = self.FindName("btnDeleteConfig")
        
        self.txtTotalParams = self.FindName("txtTotalParams")
        self.txtCategories = self.FindName("txtCategories")
        self.txtPassed = self.FindName("txtPassed")
        self.txtFailed = self.FindName("txtFailed")
        self.txtWarning = self.FindName("txtWarning")
        self.txtNoElem = self.FindName("txtNoElem")
        
        self.tvCategories = self.FindName("tvCategories")
        self.btnExpandAll = self.FindName("btnExpandAll")
        self.btnCollapseAll = self.FindName("btnCollapseAll")
        
        self.txtResultHeader = self.FindName("txtResultHeader")
        self.spResults = self.FindName("spResults")
        
        self.btnFilterAll = self.FindName("btnFilterAll")
        self.btnFilterFail = self.FindName("btnFilterFail")
        self.btnFilterWarn = self.FindName("btnFilterWarn")
        self.btnFilterPass = self.FindName("btnFilterPass")
        self.btnSelectAllFailed = self.FindName("btnSelectAllFailed")
        self.txtSearch = self.FindName("txtSearch")
        
        self.txtStatus = self.FindName("txtStatus")
        self.btnRunCheck = self.FindName("btnRunCheck")
        self.btnExportExcel = self.FindName("btnExportExcel")

        # Shared page shell (IFCSG.xaml): footer status dot, count strips and the
        # results empty state. All optional — every use below is None-guarded.
        self.status_dot = self.FindName("status_dot")
        self._dot_kind = "idle"
        self.txtTypesCount = self.FindName("txtTypesCount")
        self.dgTypes_empty = self.FindName("dgTypes_empty")
        self.txtTreeCount = self.FindName("txtTreeCount")
        self.txtResultsCount = self.FindName("txtResultsCount")
        self.spResults_empty = self.FindName("spResults_empty")

        # Event Handlers for Tab 2
        self.btnImportXML.Click += self._on_import_xml
        self.btnImportExcel.Click += self._on_import_excel
        self.btnSaveConfig.Click += self._on_save_config
        self.btnDeleteConfig.Click += self._on_delete_config
        self.cmbConfig.SelectionChanged += self._on_config_changed
        self.btnExpandAll.Click += self._on_expand_all
        self.btnCollapseAll.Click += self._on_collapse_all
        self.btnFilterAll.Click += lambda s, e: self._apply_filter("all")
        self.btnFilterFail.Click += lambda s, e: self._apply_filter("fail")
        self.btnFilterWarn.Click += lambda s, e: self._apply_filter("warning")
        self.btnFilterPass.Click += lambda s, e: self._apply_filter("pass")
        self.txtSearch.TextChanged += lambda s, e: self._apply_filter(self._current_filter)
        self.btnSelectAllFailed.Click += self._on_select_all_failed
        self.btnRunCheck.Click += self._on_run_check
        self.btnExportExcel.Click += self._on_export_excel

        # Progress + Pause/Stop (ProgressPauseMixin) for the Run Check batch
        self.ifc_progress_panel = self.FindName("ifc_progress_panel")
        self.ifc_pb             = self.FindName("ifc_pb")
        self.ifc_btn_pause      = self.FindName("ifc_btn_pause")
        self.ifc_btn_pause_icon = self.FindName("ifc_btn_pause_icon")
        self.ifc_btn_pause_label = self.FindName("ifc_btn_pause_label")
        self.ifc_btn_stop       = self.FindName("ifc_btn_stop")
        if self.ifc_btn_pause is not None:
            self.ifc_btn_pause.Click += self.pause_resume_clicked
        if self.ifc_btn_stop is not None:
            self.ifc_btn_stop.Click += self.stop_clicked

        # State variables for Tab 2
        self.config = None
        self.results = None
        self.all_results = []
        self._current_filter = "all"
        
        self.checker = ParamChecker(self.doc)

        # Load saved compliance configurations. The configs shipped with the
        # tool (IFC-SG.pushbutton/configs) are read-only; everything the user
        # imports or saves lives in %APPDATA%\T3LabAI\ifcsg\configs. Nothing
        # is ever created inside the extension folder (shared git clone).
        self.builtin_configs_dir = os.path.join(self._script_dir, "configs")
        self.configs_dir = _user_configs_dir()
        # The Checker's own opening status; _on_config_changed overwrites it
        # when a saved config loads (or fails to).
        self.txtStatus.Text = "Import an XML or Excel config to start"
        self._load_saved_configs()

        # One footer, two pages: remember each page's status line so the
        # Checker's "Config loaded…" does not show on the Assigner at open.
        self._current_page = 0
        self._page_status = {
            0: ("Load a mapping Excel to start", "idle"),
            1: (self.txtStatus.Text, self._dot_kind),
        }
        self.txtStatus.Text = self._page_status[0][0]
        self._set_status_dot(self._page_status[0][1])

        # Force initial tab content to render: btn_tab_assigner.IsChecked was already
        # True when the XAML was parsed, so its Checked event fired before the
        # += wiring above and main_tab_control.SelectedIndex was never explicitly
        # set (same fix as ManaSheets/ManaViews/ManaAnno/ManaPara/ManaContains).
        self.main_tab_control.SelectedIndex = 0

    # ==============================================================================
    # Window Chrome Handlers
    # ==============================================================================

    def _minimize(self, sender, e):
        self.WindowState = WindowState.Minimized

    def _maximize(self, sender, e):
        if self.WindowState == WindowState.Maximized:
            self.WindowState = WindowState.Normal
        else:
            self.WindowState = WindowState.Maximized

    def _close_chrome(self, sender, e):
        self.Close()

    def _on_tab_changed(self, sender, e):
        if self.btn_tab_assigner.IsChecked:
            new_page = 0
        elif self.btn_tab_checker.IsChecked:
            new_page = 1
        else:
            return
        # Save the page we leave, restore the page we enter (status text + dot).
        old_page = getattr(self, "_current_page", None)
        pages = getattr(self, "_page_status", None)
        if pages is not None and old_page is not None and old_page != new_page:
            pages[old_page] = (self.txtStatus.Text, self._dot_kind)
            text, kind = pages.get(new_page, ("Ready", "idle"))
            self.txtStatus.Text = text
            self._set_status_dot(kind)
        self._current_page = new_page
        self.main_tab_control.SelectedIndex = new_page

    # Footer status dot: colour always sits next to the status sentence, never alone.
    _DOT_KEYS = {
        "idle": "T3.TextDisabled",
        "running": "T3.Progress.Fill",
        "ok": "T3.Success.Accent",
        "warning": "T3.Warning.Accent",
        "error": "T3.Danger.Accent",
    }

    def _set_status_dot(self, kind):
        self._dot_kind = kind
        dot = getattr(self, "status_dot", None)
        if dot is None:
            return
        try:
            dot.Fill = self.FindResource(self._DOT_KEYS.get(kind, "T3.TextDisabled"))
        except Exception:
            pass

    # T3 resources for the visuals built in Python (component rows, category tree,
    # results list). Colours, font sizes and weights come only from these keys,
    # never from hex or raw numbers, so the Python-built rows match the XAML.
    def _t3(self, key, fallback=None):
        """`T3.*` resource by its dot-notation key (rule 21). Looked up once per
        window and cached; a missing key returns `fallback`, never raises."""
        cache = getattr(self, "_t3_cache", None)
        if cache is None:
            cache = {}
            self._t3_cache = cache
        if key in cache:
            return cache[key]
        try:
            value = self.FindResource(key)
        except Exception:
            value = None
        if value is None:
            value = fallback
        cache[key] = value
        return value

    def _t3_style(self, element, key):
        """Apply the `T3.*` style `key` to `element` if the resource exists."""
        style = self._t3(key)
        if style is not None:
            element.Style = style
        return element

    # ==============================================================================
    # Tab 1: Subtype Assigner Logic
    # ==============================================================================

    def _setup_assigner_columns(self):
        from System.Windows.Controls import DataGridLength, DataGridLengthUnitType
        # T3 layout rule 3: one * column (TYPE) so the grid always reaches the right
        # edge; every other column is fixed. Header look comes from T3.DataGrid.
        # Fixed columns total 640 px; the window MinWidth (1200, IFCSG.xaml) keeps
        # TYPE at >= ~160 px — at 1000 the pane is 619 px and TYPE collapsed.
        cols = [
            ("FAMILY", "Family", 140),
            ("TYPE", "TypeName", None),
            ("QTY", "Count", 70),
            ("IFC ENTITY", "CurEntity", 140),
            ("SUBTYPE", "CurSubtype", 140),
            ("STATUS", "Status", 150),
        ]
        number_style = self._t3("T3.Cell.Number")  # Consolas, right-aligned
        for header, binding_path, width in cols:
            col = DataGridTextColumn()
            col.Header = header
            col.Binding = Binding(binding_path)
            if width is None:
                col.Width = DataGridLength(1.0, DataGridLengthUnitType.Star)
            else:
                col.Width = DataGridLength(width)
            if binding_path == "Count" and number_style is not None:
                col.ElementStyle = number_style
            self.dgTypes.Columns.Add(col)

    def _populate_datagrid(self, rows):
        clr.AddReference("System.Data")
        from System.Data import DataTable

        dt = DataTable()
        dt.Columns.Add("Family")
        dt.Columns.Add("TypeName")
        dt.Columns.Add("Count", System.Type.GetType("System.Int32"))
        dt.Columns.Add("CurEntity")
        dt.Columns.Add("CurSubtype")
        dt.Columns.Add("Status")

        for r in rows:
            row = dt.NewRow()
            row["Family"] = r.Family
            row["TypeName"] = r.TypeName
            row["Count"] = r.Count
            row["CurEntity"] = r.CurEntity
            row["CurSubtype"] = r.CurSubtype
            row["Status"] = r.Status
            dt.Rows.Add(row)

        self._types_table = dt
        self.dgTypes.ItemsSource = dt.DefaultView

        # Count strip + empty-state wording (the overlay itself follows HasItems in XAML)
        n = len(rows)
        if self.dgTypes_empty is not None and self.current_comp:
            self.dgTypes_empty.Text = ("No Revit types in this model belong to "
                                       "this component's Revit categories.")
        if self.txtTypesCount is not None:
            if not self.current_comp:
                self.txtTypesCount.Text = "Ctrl+Click or Shift+Click to select several types"
            elif not n:
                self.txtTypesCount.Text = "0 types"
            else:
                assigned = len([r for r in rows if r.Status == "OK"])
                self.txtTypesCount.Text = "{} type{} | {} assigned | Ctrl+Click or Shift+Click to select several".format(
                    n, "" if n == 1 else "s", assigned)

    def _on_load_excel(self, sender, args):
        dlg = OpenFileDialog()
        dlg.Title = "Select IFC-SG Industry Mapping Excel"
        dlg.Filter = "Excel Files (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls"
        if dlg.ShowDialog() != WFDialogResult.OK:
            return

        # txtHeader is the MAPPING line of the toolbar: on a failed load it goes
        # back to whatever mapping is still in use ("No mapping loaded" at first).
        prev_header = self.txtHeader.Text
        self.txtHeader.Text = "Reading Excel headers..."
        self.UpdateLayout()

        try:
            rows = read_records(dlg.FileName, rt.SUBTYPE_FIELDS,
                                "Which columns hold the IFC-SG components and sub types",
                                owner=self, sheet_words=("pilot", "mapping"))
            mapping = rt.subtype_mapping(rows or [])
            if rows is not None and not mapping:
                show_warning("No component found under the chosen header row.",
                             title="Load Mapping", owner=self)
        except Exception as ex:
            mapping = None
            show_error("Error loading the mapping:\n{}".format(ex), title="Load Mapping",
                       owner=self)
        if not mapping:
            self.txtHeader.Text = prev_header
            return

        self.mapping = mapping
        import System.IO
        fname = System.IO.Path.GetFileName(dlg.FileName)
        self.txtHeader.Text = "Loaded: {} ({} components)".format(fname, len(mapping))
        self._populate_component_list()
        self.txtStatus.Text = "{} components loaded. Select one to list its Revit types.".format(len(mapping))

    def _populate_component_list(self):
        self._comp_names = []
        total_elems = 0
        entries = []

        for comp_name in sorted(self.mapping.keys()):
            m = self.mapping[comp_name]
            bics = []
            for rc in m["revit_categories"]:
                if rc in REVIT_CAT_MAP:
                    bics.extend(REVIT_CAT_MAP[rc])
            elems = collect_elements_for_bics(bics) if bics else []
            count = len(elems)
            total_elems += count
            m["_bics"] = bics
            m["_elements"] = elems

            entity_str = ", ".join(m["ifc_entities"][:2])
            if len(m["ifc_entities"]) > 2:
                entity_str += "..."
            sub_count = len(m["subtypes"])

            entries.append((comp_name, count, entity_str, sub_count))

        self.lstComponents.Items.Clear()
        self._comp_names = []
        self._all_entries = entries
        self._all_comp_names_list = [e[0] for e in entries]

        for comp_name, count, entity_str, sub_count in entries:
            item = self._make_comp_listitem(comp_name, count, entity_str, sub_count)
            self.lstComponents.Items.Add(item)
            self._comp_names.append(comp_name)

        self.txtSummary.Text = "{} components | {} elements in model".format(
            len(self.mapping), total_elems)

    def _make_comp_listitem(self, comp_name, count, entity_str, sub_count):
        """Two-line component row: name + element count, then IFC entities and
        subtype count. lstComponents uses T3.ListBoxItem.Multiline (IFCSG.xaml),
        so the second line is not clipped. Styles are cached by _t3()."""
        sp = StackPanel()
        sp.Margin = Thickness(0, 4, 0, 4)

        row1 = DockPanel()

        # Element count: a number, so Consolas and right-aligned (T3 layout rule 5)
        count_tb = self._t3_style(TextBlock(), "T3.Mono")
        count_tb.Text = str(count)
        count_tb.Margin = Thickness(8, 0, 0, 0)
        DockPanel.SetDock(count_tb, System.Windows.Controls.Dock.Right)
        row1.Children.Add(count_tb)

        name_tb = self._t3_style(TextBlock(), "T3.BodyStrong")  # 13 SemiBold
        name_tb.Text = comp_name
        name_tb.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        row1.Children.Add(name_tb)

        sp.Children.Add(row1)

        info_parts = []
        if entity_str:
            info_parts.append(entity_str)
        if sub_count:
            info_parts.append("{} subtypes".format(sub_count))
        if info_parts:
            info_tb = self._t3_style(TextBlock(), "T3.Caption")  # 11.5 muted
            info_tb.Text = " | ".join(info_parts)
            info_tb.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
            sp.Children.Add(info_tb)

        return sp

    def _on_filter_changed(self, sender, args):
        txt = self.txtFilter.Text.strip().lower()
        self.lstComponents.Items.Clear()
        self._comp_names = []

        for comp_name, count, entity_str, sub_count in self._all_entries:
            search_str = "{} {} {}".format(comp_name, entity_str, sub_count).lower()
            if txt and txt not in search_str:
                continue
            item = self._make_comp_listitem(comp_name, count, entity_str, sub_count)
            self.lstComponents.Items.Add(item)
            self._comp_names.append(comp_name)

    def _on_comp_selected(self, sender, args):
        idx = self.lstComponents.SelectedIndex
        if idx < 0 or idx >= len(self._comp_names):
            return

        comp_name = self._comp_names[idx]
        self.current_comp = comp_name
        m = self.mapping.get(comp_name, {})

        entities = ", ".join(m.get("ifc_entities", []))
        revit_cats = ", ".join(m.get("revit_categories", []))
        self.txtCompName.Text = comp_name
        self.txtCompInfo.Text = "IFC: {}  |  Revit: {}".format(entities, revit_cats)
        self.txtAgencies.Text = "Agencies: {}".format(", ".join(m.get("agencies", [])))

        self.cmbSubtype.Items.Clear()
        subtypes = m.get("subtypes", [])
        userdefined = sorted(s for s in subtypes if s.startswith("*"))
        standard = sorted(s for s in subtypes if not s.startswith("*"))
        for st in userdefined:
            self.cmbSubtype.Items.Add("[SG] " + st)
        for st in standard:
            self.cmbSubtype.Items.Add(st)
        if self.cmbSubtype.Items.Count > 0:
            self.cmbSubtype.SelectedIndex = 0

        elems = m.get("_elements", [])
        rows = build_type_rows(elems)
        self.current_rows = rows
        self._populate_datagrid(rows)

    def _get_subtype_info(self):
        sel = self.cmbSubtype.SelectedItem
        if not sel:
            return "", False
        sel_str = str(sel)
        if sel_str.startswith("[SG] "):
            sel_str = sel_str[5:]
        is_ud = sel_str.startswith("*")
        return sel_str, is_ud

    def _update_ai_status(self):
        self.init_ai_badge()

    def _on_ai_auto_match(self, sender=None, args=None):
        """Predict best matching IFC-SG Subtype for selected types using AI Mode."""
        if not self.ai_require():
            return

        if not self.cmbSubtype or not self.cmbSubtype.Items or self.cmbSubtype.Items.Count == 0:
            show_warning("No subtypes available for the selected component.",
                         title="No Subtypes", owner=self)
            return

        candidates = [str(item) for item in self.cmbSubtype.Items if str(item).strip()]
        if not candidates:
            return

        sel_items = []
        if self.dgTypes and self.dgTypes.SelectedItems and self.dgTypes.SelectedItems.Count > 0:
            sel_items = list(self.dgTypes.SelectedItems)
        elif self.current_rows:
            sel_items = self.current_rows[:1]

        if not sel_items:
            show_warning("Please select at least one type in the grid to predict subtype.",
                         title="Selection Required", owner=self)
            return

        target_row = sel_items[0]
        type_name = getattr(target_row, "TypeName", "") or getattr(target_row, "Type", "") or str(target_row)
        comp_name = getattr(self, "current_comp", "") or "BIM Component"

        btn = getattr(self, 'btn_ai_auto_match', None)

        def _restore_btn():
            self.ai_busy(btn, False)

        self.ai_busy(btn, True)

        # Backup current selection for undo/safety
        self._prev_subtype_idx = self.cmbSubtype.SelectedIndex

        # Smart candidate pre-filter if candidate list is very long
        filtered_candidates = candidates
        if len(candidates) > 35:
            tokens = set(re.findall(r'\w+', (type_name + " " + comp_name).lower()))
            scored = []
            for c in candidates:
                c_tokens = set(re.findall(r'\w+', c.lower()))
                common = len(tokens.intersection(c_tokens))
                scored.append((common, c))
            scored.sort(key=lambda x: x[0], reverse=True)
            filtered_candidates = [c for _, c in scored[:30]]

        def _bg():
            b = self.ai_bridge
            if not b:
                return None
            return b.classify(
                input_text="Revit Type: {} | Component: {}".format(type_name, comp_name),
                candidate_categories=filtered_candidates,
                context="Singapore BCA CORENET X IFC-SG classification"
            )

        def _on_done(res):
            try:
                if res and isinstance(res, dict) and "selected_category" in res:
                    pred = res["selected_category"]
                    conf = res.get("confidence", 0.9)
                    ratio = res.get("rationale", "")

                    matched_idx = -1
                    for i in range(self.cmbSubtype.Items.Count):
                        if str(self.cmbSubtype.Items[i]).strip().lower() == pred.strip().lower():
                            matched_idx = i
                            break

                    if matched_idx >= 0:
                        self.cmbSubtype.SelectedIndex = matched_idx
                        show_info("Predicted Subtype: {}\nConfidence: {:.0%}\n\nRationale:\n{}".format(pred, float(conf), ratio),
                                  title="AI Subtype Prediction", owner=self)
                    else:
                        show_warning("AI predicted: {}, but not in current subtype list.".format(pred),
                                     title="Prediction Note", owner=self)
                else:
                    show_warning("Could not determine a matching subtype. Please select manually.",
                                 title="Prediction Inconclusive", owner=self)
            finally:
                _restore_btn()

        def _on_err(err):
            _restore_btn()
            show_error("AI Error:\n" + str(err), title="AI Error", owner=self)

        self.run_ai_async(_bg, _on_done, _on_err)

    def _on_apply_selected(self, sender, args):
        sel_indices = set()
        table = getattr(self, '_types_table', None)
        for item in self.dgTypes.SelectedItems:
            try:
                # The row's place in the DataTable, which follows current_rows.
                # Items.IndexOf is the place in the SORTED view: after a click on
                # a column header it pointed at other types.
                idx = table.Rows.IndexOf(item.Row) if table is not None else -1
                if idx >= 0:
                    sel_indices.add(idx)
            except:
                pass
        if not sel_indices:
            show_warning("Select types in the grid (Ctrl+Click for multi).",
                         title="No Selection", owner=self)
            return
        selected_rows = [self.current_rows[i] for i in sel_indices
                         if i < len(self.current_rows)]
        if not selected_rows:
            return
        self._apply_to_rows(selected_rows)

    def _on_apply_all(self, sender, args):
        if not self.current_rows:
            return
        subtype_str, _ = self._get_subtype_info()
        result = confirm("Apply '{}' to ALL {} types in '{}'?".format(
                subtype_str, len(self.current_rows), self.current_comp),
                         title="Confirm", ok_text="Apply", owner=self)
        if result:
            self._apply_to_rows(self.current_rows)

    def _apply_to_rows(self, rows):
        subtype_str, is_ud = self._get_subtype_info()
        if not subtype_str:
            show_warning("Select a subtype first.", title="No Subtype", owner=self)
            return

        use_type = self.chkApplyType.IsChecked == True
        also_entity = self.chkApplyEntity.IsChecked == True
        set_obj = self.chkSetObjectType.IsChecked == True

        m = self.mapping.get(self.current_comp, {})
        primary_entity = m["ifc_entities"][0] if m.get("ifc_entities") else ""

        if is_ud:
            pdt_value = "USERDEFINED"
            obj_value = subtype_str.lstrip("*")
        else:
            pdt_value = subtype_str
            obj_value = ""

        ok = 0
        fail = 0
        debug_lines = []

        t = Transaction(self.doc, "T3Lab - Set IFC-SG Subtypes")
        t.Start()
        try:
            for row in rows:
                row_ok, where = write_ifc_row(
                    row, primary_entity if also_entity else "", pdt_value,
                    obj_value if is_ud and set_obj else "", use_type)
                debug_lines.append("[{}] '{}' -> {} on {}".format(
                    "OK" if row_ok else "FAIL", row.Family + ":" + row.TypeName,
                    pdt_value, where))
                if row_ok:
                    ok += 1
                else:
                    fail += 1

            if not committed(t):
                raise RuntimeError("Revit rolled the change back")
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            show_error("Error: " + str(ex), title="Failed", owner=self)
            return

        self._refresh()

        msg = "Applied '{}' -> PredefinedType='{}'\n".format(subtype_str, pdt_value)
        if is_ud and obj_value:
            msg += "ObjectType = '{}'\n".format(obj_value)
        msg += "\nTypes written: {}  |  Failed: {}\n".format(ok, fail)

        if debug_lines and output:
            output.print_md("### IFC-SG Subtype Apply Log")
            for line in debug_lines:
                output.print_md("- " + line)

        if fail > 0:
            msg += "\nCheck pyRevit output for detailed log."

        show_info(msg, title="Done", owner=self)

    def _on_auto_assign(self, sender, args):
        """Auto-assign IFC entity + first subtype to all elements missing subtypes."""
        if not self.mapping:
            show_warning("Load a mapping Excel first.", title="No Mapping", owner=self)
            return

        preview_lines = []
        auto_plan = []
        comps = [(name, self.mapping[name]["ifc_entities"][0],
                  build_type_rows(self.mapping[name]["_elements"]))
                 for name in sorted(self.mapping.keys())
                 if self.mapping[name].get("ifc_entities")
                 and self.mapping[name].get("_elements")]
        planned, shared, other = plan_auto_rows(comps)
        skipped = ""
        if shared:
            skipped += ("\n{} type(s) skipped: their Revit category is used by several "
                        "components. Pick the component and assign them there.".format(shared))
        if other:
            skipped += ("\n{} type(s) skipped: they already have a different "
                        "IFC entity.".format(other))

        for comp_name in sorted(self.mapping.keys()):
            m = self.mapping[comp_name]
            unset = planned.get(comp_name)
            if not unset:
                continue

            entity = m["ifc_entities"][0]
            subtypes = m.get("subtypes", [])
            if not subtypes:
                subtype_str = ""
                is_ud = False
            else:
                ud = sorted(s for s in subtypes if s.startswith("*"))
                std = sorted(s for s in subtypes if not s.startswith("*"))
                subtype_str = (ud + std)[0] if (ud + std) else ""
                is_ud = subtype_str.startswith("*")

            total_instances = sum(r.Count for r in unset)
            pdt = "USERDEFINED" if is_ud else subtype_str
            obj = subtype_str.lstrip("*") if is_ud else ""

            line = "{}: {} types ({} instances) -> {} / {}".format(
                comp_name, len(unset), total_instances, entity, pdt)
            if obj:
                line += " [ObjectType={}]".format(obj)
            preview_lines.append(line)
            auto_plan.append((comp_name, unset, entity, subtype_str, is_ud))

        if not auto_plan:
            show_info("Nothing can be assigned automatically." + skipped if skipped else
                      "All elements already have IFC Entity + Subtype assigned!",
                      title="Nothing to Auto-Assign", owner=self)
            return

        preview_text = "Auto-Assign will update {} components:\n\n".format(len(auto_plan))
        preview_text += "\n".join(preview_lines)
        preview_text += "\n\nOnly elements with Status != 'OK' will be updated."
        preview_text += "\nOnly empty fields are written; existing values stay."
        preview_text += skipped
        preview_text += "\n\nProceed?"

        result = confirm(preview_text, title="Auto-Assign Preview", ok_text="Assign", owner=self)
        if not result:
            return

        use_type = self.chkApplyType.IsChecked == True
        set_obj = self.chkSetObjectType.IsChecked == True
        total_ok = 0
        total_fail = 0

        t = Transaction(self.doc, "T3Lab - Auto-Assign IFC-SG Subtypes")
        t.Start()
        try:
            for comp_name, rows, entity, subtype_str, is_ud in auto_plan:
                if is_ud:
                    pdt_value = "USERDEFINED"
                    obj_value = subtype_str.lstrip("*")
                else:
                    pdt_value = subtype_str
                    obj_value = ""

                for row in rows:
                    row_ok, _where = write_ifc_row(
                        row, entity, pdt_value, obj_value if set_obj else "",
                        use_type, keep_existing=True)
                    if row_ok:
                        total_ok += 1
                    else:
                        total_fail += 1

            if not committed(t):
                raise RuntimeError("Revit rolled the change back")
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            show_error("Error: " + str(ex), title="Failed", owner=self)
            return

        self._populate_component_list()

        msg = "Auto-Assign complete!\n{} types updated successfully.".format(total_ok)
        if total_fail:
            msg += "\n{} failed (read-only or missing parameter).".format(total_fail)
        msg += skipped
        show_info(msg, title="Auto-Assign Done", owner=self)

    def _refresh(self):
        if not self.current_comp:
            return
        m = self.mapping.get(self.current_comp, {})
        m["_elements"] = collect_elements_for_bics(m.get("_bics", []))
        rows = build_type_rows(m["_elements"])
        self.current_rows = rows
        self._populate_datagrid(rows)

    # ==============================================================================
    # Tab 2: Compliance Checker Logic
    # ==============================================================================

    def _load_saved_configs(self):
        self.cmbConfig.Items.Clear()
        for name in list_config_names(self.builtin_configs_dir, self.configs_dir):
            self.cmbConfig.Items.Add(name)
        if self.cmbConfig.Items.Count > 0:
            self.cmbConfig.SelectedIndex = 0

    def _on_config_changed(self, sender, args):
        sel = self.cmbConfig.SelectedItem
        if not sel:
            # Nothing selected (last config deleted): nothing left to run.
            self._clear_config()
            return
        path = config_path(self.builtin_configs_dir, self.configs_dir, str(sel))
        try:
            self.config = ParamCheckConfig.from_json(path)
            self._refresh_tree()
            self._update_config_stats()
            self._update_action_states()
            self.txtStatus.Text = "Config loaded: {} ({})".format(
                self.config.name, self.config.source)
            self._set_status_dot("idle")
        except Exception as e:
            # Don't keep running the previous config under this one's name.
            self._clear_config()
            self.txtStatus.Text = "Error loading config: {}".format(str(e))
            self._set_status_dot("error")

    def _clear_config(self):
        """No usable config: Run Check off, tree and config KPIs empty."""
        self.config = None
        self._update_action_states()
        self._refresh_tree()
        self._update_config_stats()

    def _on_import_xml(self, sender, args):
        dlg = OpenFileDialog()
        dlg.Filter = "XML Files (*.xml)|*.xml|All Files (*.*)|*.*"
        dlg.Title = "Import Autodesk Model Checker XML"
        
        if dlg.ShowDialog() == WFDialogResult.OK:
            try:
                self.config = ParamCheckConfig.from_xml(dlg.FileName)
                name = os.path.splitext(os.path.basename(dlg.FileName))[0]
                save_path = os.path.join(self.configs_dir, name + ".json")
                self.config.to_json(save_path)
                unhide_config(self.configs_dir, name)
                
                self._load_saved_configs()
                for i in range(self.cmbConfig.Items.Count):
                    if str(self.cmbConfig.Items[i]) == name:
                        self.cmbConfig.SelectedIndex = i
                        break
                
                d, c, p = self.config.get_total_stats()
                self.txtStatus.Text = "Imported XML: {} disciplines, {} categories, {} params".format(d, c, p)
            except Exception as e:
                show_error("Error importing XML:\n{}".format(str(e)),
                           title="Import Error", owner=self)

    def _on_import_excel(self, sender, args):
        dlg = OpenFileDialog()
        dlg.Filter = "Excel Files (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls"
        dlg.Title = "Import Excel Parameter Mapping"
        
        if dlg.ShowDialog() == WFDialogResult.OK:
            try:
                config = ParamCheckConfig.from_excel(dlg.FileName, owner=self)
                if config is None:
                    return
                self.config = config
                name = os.path.splitext(os.path.basename(dlg.FileName))[0]
                save_path = os.path.join(self.configs_dir, name + ".json")
                self.config.to_json(save_path)
                unhide_config(self.configs_dir, name)
                
                self._load_saved_configs()
                for i in range(self.cmbConfig.Items.Count):
                    if str(self.cmbConfig.Items[i]) == name:
                        self.cmbConfig.SelectedIndex = i
                        break
                
                d, c, p = self.config.get_total_stats()
                self.txtStatus.Text = "Imported Excel: {} disciplines, {} categories, {} params".format(d, c, p)
            except Exception as e:
                show_error("Error importing Excel:\n{}".format(str(e)),
                           title="Import Error", owner=self)

    def _on_save_config(self, sender, args):
        if not self.config:
            return
        dlg = SaveFileDialog()
        dlg.Filter = "JSON Files (*.json)|*.json"
        dlg.Title = "Save Config"
        dlg.InitialDirectory = self.configs_dir
        if dlg.ShowDialog() == WFDialogResult.OK:
            self.config.to_json(dlg.FileName)
            self.txtStatus.Text = "Config saved: {}".format(dlg.FileName)

    def _on_delete_config(self, sender, args):
        sel = self.cmbConfig.SelectedItem
        if not sel:
            return
        # Destructive: the safe answer (No) is the default, so Enter cancels.
        result = confirm("Delete config '{}'?\n\nThis removes {}.json from your saved configs "
            "and cannot be undone.".format(sel, sel),
                         title="Delete Config", ok_text="Delete", danger=True, owner=self)
        if result:
            delete_config(self.builtin_configs_dir, self.configs_dir, str(sel))
            self._load_saved_configs()

    def _refresh_tree(self):
        self.tvCategories.Items.Clear()
        if self.txtTreeCount is not None:
            if self.config:
                d, c, _p = self.config.get_total_stats()
                self.txtTreeCount.Text = "{} discipline{}, {} categor{}".format(
                    d, "" if d == 1 else "s", c, "y" if c == 1 else "ies")
            else:
                self.txtTreeCount.Text = "0 categories"
        if not self.config:
            return

        # Only the header content is built here: the TreeViewItem containers get
        # T3.TreeViewItem from the implicit style in IFCSG.xaml (tvCategories).
        # The checkbox carries no label of its own (the TextBlock next to it is the
        # label, so a click on the name still selects the row, not the checkbox):
        # T3.CheckBox.Cell is the label-less T3.CheckBox, with an explicit 8px gap.
        chk_style = self._t3("T3.CheckBox.Cell")
        if chk_style is None:
            chk_style = self._t3("T3.CheckBox")
        disc_style = self._t3("T3.BodyStrong")   # 13 SemiBold
        cat_style = self._t3("T3.Body")          # 13 Regular

        for disc_name, disc_data in self.config.disciplines.items():
            disc_item = TreeViewItem()
            disc_item.IsExpanded = True

            disc_sp = StackPanel()
            disc_sp.Orientation = Orientation.Horizontal

            chk_disc = CheckBox()
            if chk_style is not None:
                chk_disc.Style = chk_style
            chk_disc.IsChecked = System.Nullable[System.Boolean](bool(disc_data.get("enabled", True)))
            chk_disc.Margin = Thickness(0, 0, 8, 0)
            chk_disc.Tag = disc_name
            chk_disc.Checked += self._on_disc_toggled
            chk_disc.Unchecked += self._on_disc_toggled

            lbl_disc = TextBlock()
            if disc_style is not None:
                lbl_disc.Style = disc_style
            lbl_disc.Text = u"{} ({} categories)".format(disc_name, len(disc_data.get("categories", {})))

            disc_sp.Children.Add(chk_disc)
            disc_sp.Children.Add(lbl_disc)
            disc_item.Header = disc_sp

            for cat_name, cat_data in disc_data.get("categories", {}).items():
                cat_item = TreeViewItem()

                cat_sp = StackPanel()
                cat_sp.Orientation = Orientation.Horizontal

                chk_cat = CheckBox()
                if chk_style is not None:
                    chk_cat.Style = chk_style
                chk_cat.IsChecked = System.Nullable[System.Boolean](bool(cat_data.get("enabled", True)))
                chk_cat.Margin = Thickness(0, 0, 8, 0)
                chk_cat.Tag = "{}|{}".format(disc_name, cat_name)
                chk_cat.Checked += self._on_cat_toggled
                chk_cat.Unchecked += self._on_cat_toggled

                param_count = len(cat_data.get("params", []))
                lbl_cat = TextBlock()
                if cat_style is not None:
                    lbl_cat.Style = cat_style
                lbl_cat.Text = u"{} ({} params)".format(cat_name, param_count)

                cat_sp.Children.Add(chk_cat)
                cat_sp.Children.Add(lbl_cat)
                cat_item.Header = cat_sp
                
                disc_item.Items.Add(cat_item)
            
            self.tvCategories.Items.Add(disc_item)

    def _on_disc_toggled(self, sender, args):
        disc_name = str(sender.Tag)
        if disc_name in self.config.disciplines:
            self.config.disciplines[disc_name]["enabled"] = bool(sender.IsChecked)

    def _on_cat_toggled(self, sender, args):
        tag = str(sender.Tag)
        parts = tag.split("|")
        if len(parts) == 2:
            disc, cat = parts
            if disc in self.config.disciplines:
                cats = self.config.disciplines[disc].get("categories", {})
                if cat in cats:
                    cats[cat]["enabled"] = bool(sender.IsChecked)

    def _on_expand_all(self, sender, args):
        for item in self.tvCategories.Items:
            item.IsExpanded = True

    def _on_collapse_all(self, sender, args):
        for item in self.tvCategories.Items:
            item.IsExpanded = False

    def _update_config_stats(self):
        if self.config:
            d, c, p = self.config.get_total_stats()
            self.txtTotalParams.Text = str(p)
            self.txtCategories.Text = str(c)
        else:
            self.txtTotalParams.Text = "0"
            self.txtCategories.Text = "0"

    def _update_action_states(self):
        """Run Check needs a config; Export needs results and the config behind them."""
        has_config = self.config is not None
        if self.btnRunCheck is not None:
            self.btnRunCheck.IsEnabled = has_config
        if self.btnExportExcel is not None:
            self.btnExportExcel.IsEnabled = has_config and bool(self.all_results)

    def _on_run_check(self, sender, args):
        if not self.config:
            self.txtStatus.Text = "Choose or import a configuration first"
            return
        cfg = self.config

        self.txtStatus.Text = "Running IFC-SG parameter checks..."
        self._set_status_dot("running")
        self.Cursor = System.Windows.Input.Cursors.Wait
        self.UpdateLayout()

        # Show progress bar + Pause/Stop. _do_events pumps input during the run, so
        # also lock the page rail and the config controls: switching page or config
        # mid-run would leave the footer, tree and results out of step.
        busy = [self.btnRunCheck, self.btnExportExcel,
                self.btn_tab_assigner, self.btn_tab_checker,
                self.cmbConfig, self.btnSaveConfig, self.btnDeleteConfig,
                self.btnImportXML, self.btnImportExcel]
        self.begin_progress(100, disable=[c for c in busy if c is not None])

        def progress_cb(current, total):
            pct = int(float(current) / float(total) * 100) if total > 0 else 0
            self.step_progress(pct, "Checking parameters... {}/{}".format(current, total))

        try:
            self.results = self.checker.run_check(
                cfg,
                progress_callback=progress_cb,
                cancel_check=lambda: self.is_cancelled)
            self.all_results = list(self.results)

            passed = len([r for r in self.results if r.status == "pass"])
            failed = len([r for r in self.results if r.status == "fail"])
            warning = len([r for r in self.results if r.status == "warning"])
            no_elem = len([r for r in self.results if r.status in ("no_elements", "unsupported")])

            self.txtPassed.Text = str(passed)
            self.txtFailed.Text = str(failed)
            self.txtWarning.Text = str(warning)
            self.txtNoElem.Text = str(no_elem)

            # A re-run shows everything again: reset the chip with the filter
            self._current_filter = "all"
            if self.btnFilterAll is not None:
                self.btnFilterAll.IsChecked = True
            self._render_results(self.results)

            self.btnSelectAllFailed.IsEnabled = True
            self.txtResultHeader.Text = "Check results: {} ({} checks)".format(
                cfg.name, len(self.results))

            # Read cancel flag BEFORE end_progress() resets it
            cancelled = self.is_cancelled
            if cancelled:
                self.txtStatus.Text = "Cancelled — partial results: {} checks".format(len(self.results))
                self._set_status_dot("warning")
            else:
                self.txtStatus.Text = "Done: {} passed, {} failed, {} partial, {} no elements".format(
                    passed, failed, warning, no_elem)
                self._set_status_dot("ok")

        except Exception as e:
            self.txtStatus.Text = "Error: {}".format(str(e))
            self._set_status_dot("error")
            show_error("Error:\n{}".format(traceback.format_exc()), owner=self)
        finally:
            self.end_progress()
            self.Cursor = System.Windows.Input.Cursors.Arrow
            # end_progress re-enabled what it disabled; now keep only what can work
            self._update_action_states()

    def _apply_filter(self, filter_type):
        self._current_filter = filter_type
        if not self.all_results:
            return
        
        search_text = self.txtSearch.Text.strip().lower() if self.txtSearch.Text else ""
        
        filtered = []
        for r in self.all_results:
            if filter_type == "fail" and r.status not in ("fail",):
                continue
            if filter_type == "warning" and r.status not in ("warning",):
                continue
            if filter_type == "pass" and r.status not in ("pass",):
                continue
            
            if search_text:
                searchable = "{}{}{}".format(r.discipline, r.category, r.param_name).lower()
                if search_text not in searchable:
                    continue
            
            filtered.append(r)
        
        self._render_results(filtered)

    def _on_select_all_failed(self, sender, args):
        if not self.all_results:
            return
        all_ids = []
        for r in self.all_results:
            if r.status in ("fail", "warning"):
                all_ids.extend(r.element_ids)
        unique_ids = list(set(all_ids))
        if unique_ids:
            self._select_elements_in_revit(unique_ids)
        else:
            self.txtStatus.Text = "No failed elements to select"

    def _select_elements_in_revit(self, element_ids):
        try:
            ids = System.Collections.Generic.List[ElementId]()
            for eid in element_ids:
                try:
                    eid_obj = make_eid(int(eid))
                    if eid_obj and eid_value(eid_obj) != -1:
                        ids.Add(eid_obj)
                except:
                    pass
            if ids.Count > 0:
                self.uidoc.Selection.SetElementIds(ids)
                self.txtStatus.Text = "Selected {} elements in Revit".format(ids.Count)
        except Exception as e:
            self.txtStatus.Text = "Select error: {}".format(str(e))

    def _compute_category_stats(self, results):
        stats = {}
        for r in results:
            key = "{}|{}".format(r.discipline, r.category)
            if key not in stats:
                stats[key] = {"total": 0, "pass": 0, "fail": 0, "warning": 0, "no_elements": 0}
            stats[key]["total"] += 1
            stats[key][r.status] = stats[key].get(r.status, 0) + 1
        
        for key, s in stats.items():
            checkable = s["total"] - s.get("no_elements", 0) - s.get("unsupported", 0)
            if checkable > 0:
                s["pct"] = int(round(s["pass"] / float(checkable) * 100))
            else:
                s["pct"] = -1
        return stats

    # Result status → (word, dot brush key, word brush key). The word always sits
    # next to the dot: a status is never shown by colour alone.
    _RESULT_STATUS = {
        "pass": ("Passed", "T3.Success.Accent", "T3.Success.Text"),
        "fail": ("Failed", "T3.Danger.Accent", "T3.Danger.Text"),
        "warning": ("Partial", "T3.Warning.Accent", "T3.Warning.Text"),
        "no_elements": ("No elements", "T3.TextDisabled", "T3.TextMuted"),
        "unsupported": ("Not supported", "T3.TextDisabled", "T3.TextMuted"),
    }

    # Fixed widths of the results list (px). Only the name column is *, so the
    # counts, meters and Select buttons line up from row to row.
    _RES_STATUS_W = 96    # dot + status word
    _RES_COUNT_W = 128    # "123/456 missing" in Consolas
    _RES_SELECT_W = 88    # Ghost "Select" button
    _RES_METER_W = 160    # pass-rate meter
    _RES_PCT_W = 56       # "100%"

    def _results_theme(self):
        """Every style and brush the results list needs, looked up once per render
        (results can run to hundreds of rows). _t3() caches across renders too."""
        t = {}
        for key in ("T3.ListHeader", "T3.ListHeader.Label", "T3.BodyStrong", "T3.Body",
                    "T3.Caption", "T3.Mono", "T3.Cell.Number", "T3.Cell.Muted",
                    "T3.Meter", "T3.Dot", "T3.Button.Ghost", "T3.Icon.Lead",
                    "T3.Border", "T3.RowRule"):
            t[key] = self._t3(key)
        t["status"] = {}
        for status, (word, dot_key, text_key) in self._RESULT_STATUS.items():
            t["status"][status] = (word, self._t3(dot_key), self._t3(text_key))
        t["status_other"] = (self._t3("T3.TextDisabled"), self._t3("T3.TextMuted"))
        try:
            t["row_h"] = float(self._t3("T3.H.Row", 26.0))
        except Exception:
            t["row_h"] = 26.0
        GridLength = System.Windows.GridLength
        t["star"] = GridLength(1, System.Windows.GridUnitType.Star)
        t["w_status"] = GridLength(self._RES_STATUS_W)
        t["w_count"] = GridLength(self._RES_COUNT_W)
        t["w_select"] = GridLength(self._RES_SELECT_W)
        t["w_meter"] = GridLength(self._RES_METER_W)
        t["w_pct"] = GridLength(self._RES_PCT_W)
        return t

    def _res_grid(self, widths):
        grid = Grid()
        for w in widths:
            cd = ColumnDefinition()
            cd.Width = w
            grid.ColumnDefinitions.Add(cd)
        return grid

    def _res_text(self, t, style_key, text):
        tb = TextBlock()
        style = t.get(style_key)
        if style is not None:
            tb.Style = style
        tb.Text = text
        return tb

    def _res_select_button(self, t, ids, tooltip):
        """Ghost "Select" button (Pick icon + label) that selects `ids` in Revit."""
        btn = Button()
        if t["T3.Button.Ghost"] is not None:
            btn.Style = t["T3.Button.Ghost"]
        # In-row size: a 30px action button would make these rows taller than the rest
        btn.Height = 24
        btn.MinWidth = 0
        btn.Padding = Thickness(8, 0, 8, 0)
        btn.HorizontalAlignment = System.Windows.HorizontalAlignment.Right
        btn.VerticalAlignment = System.Windows.VerticalAlignment.Center
        btn.ToolTip = tooltip

        content = StackPanel()
        content.Orientation = Orientation.Horizontal
        icon = self._res_text(t, "T3.Icon.Lead", u"\uE7C9")   # E7C9 Pick
        label = TextBlock()
        label.Text = "Select"
        label.VerticalAlignment = System.Windows.VerticalAlignment.Center
        content.Children.Add(icon)
        content.Children.Add(label)
        btn.Content = content

        btn.Tag = ids
        btn.Click += self._on_select_btn_click
        return btn

    def _res_discipline_strip(self, t, discipline, first):
        """Discipline group header: a T3.ListHeader label strip."""
        strip = Border()
        if t["T3.ListHeader"] is not None:
            strip.Style = t["T3.ListHeader"]
        # The ScrollViewer already insets the list 16px; 8 more aligns the label
        # with the category names and the status dots below it.
        strip.Padding = Thickness(8, 0, 8, 0)
        strip.Margin = Thickness(0, 0 if first else 16, 0, 0)
        label = self._res_text(t, "T3.ListHeader.Label", (discipline or "").upper())
        label.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        strip.Child = label
        return strip

    def _res_category_header(self, t, r, stat, fail_ids):
        """Category: name + tally | pass-rate meter | % | Select (failed + partial)."""
        pct = stat.get("pct", 0)
        cat_pass = stat.get("pass", 0)
        cat_fail = stat.get("fail", 0)
        cat_warn = stat.get("warning", 0)
        cat_no_elem = stat.get("no_elements", 0)

        hdr = Border()
        hdr.Padding = Thickness(8, 8, 8, 4)
        hdr.BorderThickness = Thickness(0, 0, 0, 1)
        if t["T3.Border"] is not None:
            hdr.BorderBrush = t["T3.Border"]

        grid = self._res_grid((t["star"], t["w_meter"], t["w_pct"], t["w_select"]))

        info = StackPanel()
        info.VerticalAlignment = System.Windows.VerticalAlignment.Center
        name_tb = self._res_text(t, "T3.BodyStrong", r.category)
        name_tb.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        info.Children.Add(name_tb)

        sub_parts = []
        if cat_pass > 0:
            sub_parts.append("{} passed".format(cat_pass))
        if cat_fail > 0:
            sub_parts.append("{} failed".format(cat_fail))
        if cat_warn > 0:
            sub_parts.append("{} partial".format(cat_warn))
        if cat_no_elem > 0:
            sub_parts.append("{} no elements".format(cat_no_elem))
        if sub_parts:
            sub_tb = self._res_text(t, "T3.Caption", " | ".join(sub_parts))
            sub_tb.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
            info.Children.Add(sub_tb)
        Grid.SetColumn(info, 0)
        grid.Children.Add(info)

        if pct >= 0:
            # Static ratio, nothing is running: T3.Meter, not the orange progress bar
            meter = ProgressBar()
            if t["T3.Meter"] is not None:
                meter.Style = t["T3.Meter"]
            meter.Minimum = 0.0
            meter.Maximum = 100.0
            meter.Value = float(pct)
            meter.VerticalAlignment = System.Windows.VerticalAlignment.Center
            meter.Margin = Thickness(8, 0, 0, 0)
            meter.ToolTip = "{}% of the checkable parameters pass".format(pct)
            Grid.SetColumn(meter, 1)
            grid.Children.Add(meter)
            pct_tb = self._res_text(t, "T3.Cell.Number", "{}%".format(pct))
        else:
            pct_tb = self._res_text(t, "T3.Cell.Muted", "n/a")
            pct_tb.HorizontalAlignment = System.Windows.HorizontalAlignment.Right
            pct_tb.ToolTip = "No elements of this category in the model"
        Grid.SetColumn(pct_tb, 2)
        grid.Children.Add(pct_tb)

        if (cat_fail > 0 or cat_warn > 0) and fail_ids:
            btn = self._res_select_button(
                t, list(set(fail_ids)),
                "Select the failed and partial elements of this category in Revit")
            Grid.SetColumn(btn, 3)
            grid.Children.Add(btn)

        hdr.Child = grid
        return hdr

    def _res_row(self, t, r):
        """One parameter check: dot + status word | parameter | count | Select."""
        entry = t["status"].get(r.status)
        if entry is None:
            word, dot_brush, word_brush = (str(r.status),) + t["status_other"]
        else:
            word, dot_brush, word_brush = entry

        row = Border()
        row.MinHeight = t["row_h"]
        row.Padding = Thickness(8, 0, 8, 0)
        row.BorderThickness = Thickness(0, 0, 0, 1)
        if t["T3.RowRule"] is not None:
            row.BorderBrush = t["T3.RowRule"]

        grid = self._res_grid((t["w_status"], t["star"], t["w_count"], t["w_select"]))

        status_sp = StackPanel()
        status_sp.Orientation = Orientation.Horizontal
        status_sp.VerticalAlignment = System.Windows.VerticalAlignment.Center
        dot = Ellipse()
        if t["T3.Dot"] is not None:
            dot.Style = t["T3.Dot"]
        if dot_brush is not None:
            dot.Fill = dot_brush
        word_tb = self._res_text(t, "T3.Caption", word)
        if word_brush is not None:
            word_tb.Foreground = word_brush
        status_sp.Children.Add(dot)
        status_sp.Children.Add(word_tb)
        Grid.SetColumn(status_sp, 0)
        grid.Children.Add(status_sp)

        name_tb = self._res_text(t, "T3.Body", r.param_name)
        name_tb.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        name_tb.ToolTip = r.param_name
        Grid.SetColumn(name_tb, 1)
        grid.Children.Add(name_tb)

        if r.status == "no_elements":
            count_text = "0 elements"
        elif r.status == "unsupported":
            count_text = "Unknown category"
        elif r.status == "pass":
            count_text = "{} OK".format(r.total_elements)
        else:
            count_text = "{}/{} missing".format(r.missing_count, r.total_elements)
        count_tb = self._res_text(t, "T3.Mono", count_text)
        count_tb.HorizontalAlignment = System.Windows.HorizontalAlignment.Right
        count_tb.Margin = Thickness(8, 0, 8, 0)
        Grid.SetColumn(count_tb, 2)
        grid.Children.Add(count_tb)

        if r.status in ("fail", "warning") and r.element_ids:
            btn = self._res_select_button(
                t, list(r.element_ids),
                "Select the elements missing this parameter in Revit")
            Grid.SetColumn(btn, 3)
            grid.Children.Add(btn)

        row.Child = grid
        return row

    def _render_results(self, results):
        self.spResults.Children.Clear()

        t = self._results_theme()
        cat_stats = self._compute_category_stats(self.all_results)

        current_disc = ""
        current_cat = ""

        for r in results:
            # Discipline header
            if r.discipline != current_disc:
                current_disc = r.discipline
                current_cat = ""
                self.spResults.Children.Add(self._res_discipline_strip(
                    t, r.discipline, self.spResults.Children.Count == 0))

            # Category header with pass-rate meter
            if r.category != current_cat:
                current_cat = r.category
                stat_key = "{}|{}".format(r.discipline, r.category)
                stat = cat_stats.get(stat_key, {})

                all_fail_ids = []
                if stat.get("fail", 0) > 0 or stat.get("warning", 0) > 0:
                    for ar in self.all_results:
                        if ar.discipline == r.discipline and ar.category == r.category:
                            if ar.status in ("fail", "warning"):
                                all_fail_ids.extend(ar.element_ids)

                self.spResults.Children.Add(
                    self._res_category_header(t, r, stat, all_fail_ids))

            # Parameter row
            self.spResults.Children.Add(self._res_row(t, r))

        self._update_results_state(len(results))

    def _update_results_state(self, shown):
        """Results empty state + count strip. spResults is a StackPanel (no HasItems),
        so its overlay is toggled here rather than by a DataTrigger."""
        total = len(self.all_results or [])
        if self.spResults_empty is not None:
            if shown:
                self.spResults_empty.Visibility = Visibility.Collapsed
            else:
                if self.results is None:
                    msg = "No results yet. Choose a configuration and click Run Check."
                elif not total:
                    msg = ("The check returned no results.\n"
                           "Enable at least one category in the tree, then run it again.")
                else:
                    msg = "No checks match this filter."
                self.spResults_empty.Text = msg
                self.spResults_empty.Visibility = Visibility.Visible
        if self.txtResultsCount is not None:
            if shown == total:
                self.txtResultsCount.Text = "{} check{}".format(total, "" if total == 1 else "s")
            else:
                self.txtResultsCount.Text = "Showing {} of {} checks".format(shown, total)

    def _on_select_btn_click(self, sender, args):
        ids = sender.Tag
        if ids:
            self._select_elements_in_revit(ids)

    def _on_export_excel(self, sender, args):
        if not self.results or not self.config:
            return
        
        dlg = SaveFileDialog()
        dlg.Filter = "Excel Files (*.xlsx)|*.xlsx"
        dlg.Title = "Export Compliance Report"
        report_dir = _default_report_dir(doc)
        if report_dir:
            dlg.InitialDirectory = report_dir
        
        import System.IO
        dlg.FileName = "IFC-SG_Check_{}_{}".format(
            doc.ProjectInformation.Name or "Project",
            datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
            
        if dlg.ShowDialog() == WFDialogResult.OK:
            self.txtStatus.Text = "Exporting Report..."
            self.Cursor = System.Windows.Input.Cursors.Wait
            self.UpdateLayout()
            try:
                write_xlsx(dlg.FileName, report_sheets(
                    self.config, self.all_results, doc.ProjectInformation.Name))
                self.txtStatus.Text = "Exported: {}".format(System.IO.Path.GetFileName(dlg.FileName))
                result = confirm("Report exported successfully!\nOpen file now?",
                                 title="Success", ok_text="Open File", cancel_text="Not Now", owner=self)
                if result:
                    os.startfile(dlg.FileName)
            except Exception as e:
                show_error("Export error:\n{}".format(str(e)), owner=self)
            finally:
                self.Cursor = System.Windows.Input.Cursors.Arrow


# ==============================================================================
# Entry Point function
# ==============================================================================

def show_ifcsg_suite(script_dir, revit):
    global doc, uidoc, output
    uidoc = revit.ActiveUIDocument
    doc = uidoc.Document
    # CPython has no ScriptOutput.GetDefault; safe_output()
    # returns a no-op window instead of killing the tool.
    try:
        from _cpython_bootstrap import safe_output
        output = safe_output()
    except Exception:
        output = script.get_output()

    try:
        win = IFCSGSuiteWindow(script_dir, revit)
        win.ShowDialog()
    except Exception as ex:
        if output:
            output.print_md("## Error Launching IFC-SG Suite")
            output.print_md("```\n{}\n```".format(traceback.format_exc()))
        else:
            show_error("Error launching IFC-SG Suite:\n" + str(ex))
