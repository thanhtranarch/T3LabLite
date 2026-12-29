# -*- coding: utf-8 -*-
"""
Contains Manager Dialog
Unified Contains Manager including spatial elements checks and room data collector inside a Lumina UI.
"""

import os
import sys
import datetime
import io
import clr
clr.AddReference('System')
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')

import System
from System.Collections.Generic import List
from System.Windows import (Window, Thickness, CornerRadius, WindowStartupLocation, ResizeMode, FontWeights, WindowState, GridLength, GridUnitType)
from System.Windows.Controls import (RowDefinition, ColumnDefinition, StackPanel, DockPanel, Border, TextBlock, TextBox, Button,
                                      ComboBox, ComboBoxItem, CheckBox, RadioButton, Orientation,
                                      Dock, ScrollViewer, ScrollBarVisibility, SelectionMode, ListBox, Grid as WPFGrid)
from System.Windows.Media import BrushConverter
import System.Windows

from pyrevit import revit, DB, forms
from GUI.WPF_Base import T3WPFWindow
from Services.workset_naming import natural_sort_key
from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from Snippets import param_values
from Snippets._compat import committed
from Autodesk.Revit.DB import FilteredElementCollector, BuiltInCategory, BuiltInParameter
from Autodesk.Revit.DB import Transaction, StorageType, XYZ, SpatialElementBoundaryOptions, ElementId
from Autodesk.Revit.DB import SpatialElementBoundaryLocation, CurveLoop, AreaVolumeSettings

# ── Paths ─────────────────────────────────────────────────────────────────────
GUI_DIR = os.path.dirname(os.path.abspath(__file__))
XAML_FILE = os.path.join(GUI_DIR, 'Tools', 'ManaContains.xaml')

# `revit.doc` / `revit.uidoc` RAISE AttributeError (not return None) when no
# UIDocument is active. At module scope that kills the import outright, so the
# tool dies before it can explain itself. Resolve defensively and let the entry
# point report the real problem.
try:
    doc = revit.doc
except Exception:
    doc = None
# `__revit__` members are unavailable when no UIDocument is active, and at
# module scope that kills the import outright. Resolve defensively; the entry
# point reports the real problem (see Snippets._host.resolve_doc()).
try:
    uidoc = __revit__.ActiveUIDocument
except Exception:
    uidoc = None

# ── Constants & Helpers ────────────────────────────────────────────────────────
_conv = BrushConverter()
def brush(c): return _conv.ConvertFromString(c)

# T3 v2 tokens (GUI/t3_code_ui.TOKENS) for the few brushes built in code.
PRIMARY = "#0A0A0A"
SECONDARY = "#FAFAFA"
WHITE = "#FFFFFF"
BORDER = "#14000000"
TEXT_DARK = "#0A0A0A"
TEXT_GRAY = "#52525B"
TEXT_MUTED = "#5F5F69"
SUCCESS = "#2E9A41"
WARNING_CLR = "#B08F00"
ERROR_CLR = "#D93A2B"
ACCENT = "#0B9DB8"

ROOMS = "Rooms"
AREAS = "Areas"
SPACES = "Spaces"
ZONES = "Zones"
MASSES = "Masses"
SCOPEBOXES = "Scope Boxes"

AGG_COUNT = "Count"
AGG_SUM = "Sum"
AGG_AVERAGE = "Average"
AGG_MIN = "Min"
AGG_MAX = "Max"
AGG_FIRST = "First"
AGG_LAST = "Last"
AGG_LIST = "List (Comma)"
AGG_UNIQUE = "Unique List"

ALL_AGG = [AGG_COUNT, AGG_SUM, AGG_AVERAGE, AGG_MIN, AGG_MAX,
           AGG_FIRST, AGG_LAST, AGG_LIST, AGG_UNIQUE]

# Revit compatibility
def _eid_int(eid):
    try:
        return eid.Value
    except:
        try:
            return eid.IntegerValue
        except:
            return -1

def _safe_call(fn, label=""):
    """Run fn(); on failure, continue so the window still opens with blank data."""
    try:
        fn()
    except Exception:
        pass

def get_room_parameters(elem):
    params = []
    if not elem:
        return params
    try:
        for p in elem.Parameters:
            if p.HasValue:
                name = p.Definition.Name
                if name and name not in params:
                    params.append(name)
    except:
        pass
    return sorted(params)

def confirm_overwrite(pairs, param_name, owner):
    """Ask before existing values are replaced. `pairs`: [(element, new value)]."""
    replaced = cleared = 0
    for elem, value in pairs:
        old = get_param_value(elem, param_name)
        if old and old != value:
            replaced += 1
            if not value:
                cleared += 1
    if not replaced:
        return True
    text = "'{}' already holds a value on {} of {} element(s). Replace {}?".format(
        param_name, replaced, len(pairs), "it" if replaced == 1 else "them")
    if cleared:
        text += "\n\n{} of them will be CLEARED: the new value is empty.".format(cleared)
    return confirm(text, title="Replace Values", ok_text="Replace", danger=True, owner=owner)

def get_param_value(elem, param_name):
    return param_values.read_text(param_values.lookup(elem, param_name))

def get_boundary_elements(spatial_elem):
    boundary_ids = set()
    try:
        opt = SpatialElementBoundaryOptions()
        opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
        calculator = DB.SpatialElementGeometryCalculator(doc)
        results = calculator.CalculateSpatialElementGeometry(spatial_elem)
        # Floors and ceilings only show up here, never in GetBoundarySegments.
        for face in results.GetGeometry().Faces:
            for info in results.GetBoundaryFaceInfo(face):
                host_id = _eid_int(info.SpatialBoundaryElement.HostElementId)
                # The slab overhead is the floor of the storey above.
                overhead = (info.SubfaceType == DB.SubfaceType.Top and isinstance(
                    doc.GetElement(info.SpatialBoundaryElement.HostElementId), DB.Floor))
                if host_id != -1 and not overhead:
                    boundary_ids.add(host_id)
    except:
        try:
            opt = SpatialElementBoundaryOptions()
            opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
            for loops in spatial_elem.GetBoundarySegments(opt):
                for seg in loops:
                    try:
                        eid = seg.ElementId
                        if eid and _eid_int(eid) != -1:
                            boundary_ids.add(_eid_int(eid))
                    except:
                        pass
        except:
            pass
    return boundary_ids

def get_area_polygon(area):
    polygons = []
    try:
        opt = SpatialElementBoundaryOptions()
        for loops in area.GetBoundarySegments(opt):
            polygon = []
            for seg in loops:
                try:
                    # Tessellate follows arcs; the last point starts the next segment.
                    for pt in list(seg.GetCurve().Tessellate())[:-1]:
                        polygon.append((pt.X, pt.Y))
                except:
                    pass
            if polygon:
                polygons.append(polygon)
    except:
        pass
    return polygons

def get_level_range(area):
    """(level id, z from, z to) of an area: from its level up to the next one."""
    try:
        level_id = _eid_int(area.LevelId)
        heights = sorted((lv.Elevation, _eid_int(lv.Id)) for lv in
                         FilteredElementCollector(doc).OfClass(DB.Level))
        low = [z for z, lid in heights if lid == level_id][0]
        above = [z for z, _ in heights if z > low + 0.01]
        return level_id, low, above[0] if above else float('inf')
    except Exception:
        return None

def get_elem_level_id(elem):
    """Id of the level an element belongs to, or None when it carries none."""
    try:
        value = _eid_int(elem.LevelId)
        if value != -1:
            return value
    except Exception:
        pass
    for name in ("FAMILY_LEVEL_PARAM", "INSTANCE_REFERENCE_LEVEL_PARAM", "SCHEDULE_LEVEL_PARAM"):
        try:
            value = _eid_int(elem.get_Parameter(getattr(BuiltInParameter, name)).AsElementId())
            if value != -1:
                return value
        except Exception:
            pass
    return None

def on_area_level(probe, level_range):
    """An area is a flat outline: only elements of its own storey can be in it."""
    if level_range is None:
        return True
    level_id, low, high = level_range
    own = probe.level_id
    if own is not None:
        return own == level_id
    bb = probe.bbox
    if bb is None:
        return True
    return low - 0.1 <= (bb.Min.Z + bb.Max.Z) * 0.5 < high

def get_elem_bbox(elem):
    try:
        return elem.get_BoundingBox(None)
    except:
        return None

def flat_box(bb):
    """((min x, y, z), (max x, y, z)) of a BoundingBoxXYZ; None rules nothing out."""
    try:
        return (bb.Min.X, bb.Min.Y, bb.Min.Z), (bb.Max.X, bb.Max.Y, bb.Max.Z)
    except Exception:
        return None

def near_box(pt, box, tolerance=2.0):
    """Cheap test before the Revit call; pt is (x, y) or (x, y, z)."""
    return box is None or all(low - tolerance <= v <= high + tolerance
                              for v, low, high in zip(pt, box[0], box[1]))


class Probe(object):
    """What the checks need of one element, read from Revit once: a run tests
    every element against every ticked item."""

    def __init__(self, elem):
        self.elem = elem
        self.eid = _eid_int(elem.Id)
        self._facts = {}

    def _once(self, key, read):
        if key not in self._facts:
            self._facts[key] = read(self.elem)
        return self._facts[key]

    @property
    def points_2d(self):
        return self._once('2d', get_check_points_2d)

    @property
    def points_3d(self):
        """[((x, y, z), XYZ)]"""
        return self._once('3d', lambda e: [((p.X, p.Y, p.Z), p) for p in get_check_points_3d(e)])

    @property
    def opens_to(self):
        return self._once('rooms', rooms_served)

    @property
    def level_id(self):
        return self._once('level', get_elem_level_id)

    @property
    def bbox(self):
        return self._once('box', get_elem_bbox)

def get_check_points_2d(elem):
    pts = []
    try:
        loc = elem.Location
        if loc:
            try:
                pt = loc.Point
                pts.append((pt.X, pt.Y))
                return pts
            except:
                try:
                    crv = loc.Curve
                    pt1 = crv.GetEndPoint(0)
                    pt2 = crv.GetEndPoint(1)
                    pts.append((pt1.X, pt1.Y))
                    pts.append((pt2.X, pt2.Y))
                    pts.append(((pt1.X + pt2.X) * 0.5, (pt1.Y + pt2.Y) * 0.5))
                    return pts
                except:
                    pass
    except:
        pass
    try:
        bb = elem.get_BoundingBox(None)
        if bb:
            mn, mx = bb.Min, bb.Max
            pts.append((mn.X, mn.Y))
            pts.append((mx.X, mx.Y))
            pts.append(((mn.X + mx.X) * 0.5, (mn.Y + mx.Y) * 0.5))
    except:
        pass
    return pts

def get_check_points_3d(elem):
    pts = []
    try:
        loc = elem.Location
        if loc:
            try:
                pts.append(loc.Point)
                return pts
            except:
                try:
                    crv = loc.Curve
                    pt1 = crv.GetEndPoint(0)
                    pt2 = crv.GetEndPoint(1)
                    pts.append(pt1)
                    pts.append(pt2)
                    pts.append(XYZ((pt1.X + pt2.X) * 0.5, (pt1.Y + pt2.Y) * 0.5, (pt1.Z + pt2.Z) * 0.5))
                    return pts
                except:
                    pass
    except:
        pass
    try:
        bb = elem.get_BoundingBox(None)
        if bb:
            mn, mx = bb.Min, bb.Max
            pts.append(mn)
            pts.append(mx)
            pts.append(XYZ((mn.X + mx.X) * 0.5, (mn.Y + mx.Y) * 0.5, (mn.Z + mx.Z) * 0.5))
    except:
        pass
    return pts


def in_room(r, pt):
    try: return r.IsPointInRoom(pt)
    except: return False

def in_space(s, pt):
    try: return s.IsPointInSpace(pt)
    except: return False

def pt_in_poly(pt_2d, poly):
    x, y = pt_2d
    inside = False
    try:
        n = len(poly)
        p1x, p1y = poly[0]
        for i in range(n + 1):
            p2x, p2y = poly[i % n]
            if y > min(p1y, p2y):
                if y <= max(p1y, p2y):
                    if x <= max(p1x, p2x):
                        if p1y != p2y:
                            xinters = (y - p1y) * (p2x - p1x) / (p2y - p1y) + p1x
                        if p1x == p2x or x <= xinters:
                            inside = not inside
            p1x, p1y = p2x, p2y
    except:
        pass
    return inside

def in_area_2d(pt_2d, polygons):
    """Even-odd over all loops: a point inside a hole is outside the area."""
    return sum(1 for poly in polygons if pt_in_poly(pt_2d, poly)) % 2 == 1

def rooms_served(elem):
    """Ids of the rooms a door or window opens to: it sits in the wall, outside both."""
    ids = set()
    for name in ("FromRoom", "ToRoom"):
        try:
            room = getattr(elem, name)
            if room is not None:
                ids.add(_eid_int(room.Id))
        except Exception:
            pass
    return ids

def check_element_in_room(probe, room_elem, room_id, box, boundary_ids=()):
    if probe.eid in boundary_ids or room_id in probe.opens_to:
        return True
    return any(near_box(flat, box) and in_room(room_elem, pt) for flat, pt in probe.points_3d)

def check_element_in_area(probe, polygons, box, level_range=None):
    if not on_area_level(probe, level_range):
        return False
    return any(near_box(pt, box) and in_area_2d(pt, polygons) for pt in probe.points_2d)

def check_element_in_space(probe, space_elem, box):
    return any(near_box(flat, box) and in_space(space_elem, pt) for flat, pt in probe.points_3d)

def check_element_in_spatial(probe, sp_item):
    """Whether the element (a Probe) belongs to a ticked item of either tab."""
    try:
        stype = sp_item.spatial_type
        if stype == ROOMS:
            return check_element_in_room(probe, sp_item.element, sp_item.element_id, sp_item.box,
                                         sp_item.boundary_ids)
        if stype == AREAS:
            return check_element_in_area(probe, sp_item.polygons, sp_item.box, sp_item.level_range)
        if stype == SPACES:
            return check_element_in_space(probe, sp_item.element, sp_item.box)
        if stype == ZONES:
            return any(check_element_in_space(probe, space, box)
                       for space, box in sp_item.space_boxes)
        if stype == MASSES:
            return bool(sp_item.solid) and any(
                near_box(flat, sp_item.box) and point_in_solid(pt, sp_item.solid)
                for flat, pt in probe.points_3d)
        if stype == SCOPEBOXES:
            return bool(sp_item.bbox) and any(
                near_box(flat, sp_item.box) and (
                    point_in_frame(pt, sp_item.box_frame) if sp_item.box_frame
                    else point_in_bbox(pt, sp_item.bbox))
                for flat, pt in probe.points_3d)
    except Exception:
        pass
    return False


def get_rooms(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType() if e.Area > 0]

def get_areas(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_Areas).WhereElementIsNotElementType() if e.Area > 0]

def get_spaces(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_MEPSpaces).WhereElementIsNotElementType() if e.Area > 0]

def get_zones(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_HVAC_Zones).WhereElementIsNotElementType()]

def get_masses(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_Mass).WhereElementIsNotElementType()]

def get_scopeboxes(vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return [e for e in c.OfCategory(BuiltInCategory.OST_VolumeOfInterest).WhereElementIsNotElementType()]

def get_mass_solid(mass):
    try:
        opt = DB.Options()
        geom = mass.get_Geometry(opt)
        for obj in geom:
            if isinstance(obj, DB.Solid) and obj.Volume > 0:
                return obj
            elif isinstance(obj, DB.GeometryInstance):
                inst_geom = obj.GetInstanceGeometry()
                for inst_obj in inst_geom:
                    if isinstance(inst_obj, DB.Solid) and inst_obj.Volume > 0:
                        return inst_obj
    except:
        pass
    return None

def get_scopebox_bbox(scopebox):
    try:
        # Scope Box lacks get_BoundingBox, use its geometry lines
        opt = DB.Options()
        geom = scopebox.get_Geometry(opt)
        pts = []
        for obj in geom:
            if isinstance(obj, DB.Line):
                pts.append(obj.GetEndPoint(0))
                pts.append(obj.GetEndPoint(1))
        if pts:
            min_x = min([p.X for p in pts])
            min_y = min([p.Y for p in pts])
            min_z = min([p.Z for p in pts])
            max_x = max([p.X for p in pts])
            max_y = max([p.Y for p in pts])
            max_z = max([p.Z for p in pts])
            bbox = DB.BoundingBoxXYZ()
            bbox.Min = XYZ(min_x, min_y, min_z)
            bbox.Max = XYZ(max_x, max_y, max_z)
            return bbox
    except:
        pass
    return None

def get_scopebox_frame(scopebox):
    """(corner, three edge vectors) of a scope box, which may be rotated; None
    when its lines cannot be read."""
    try:
        lines = [(o.GetEndPoint(0), o.GetEndPoint(1))
                 for o in scopebox.get_Geometry(DB.Options()) if isinstance(o, DB.Line)]
        corner = lines[0][0]
        edges = []
        for start, end in lines:
            if start.DistanceTo(corner) < 0.01:
                edges.append(end - start)
            elif end.DistanceTo(corner) < 0.01:
                edges.append(start - end)
        return (corner, edges) if len(edges) == 3 else None
    except Exception:
        return None

def point_in_frame(pt, frame, tolerance=0.1):
    corner, edges = frame
    offset = pt - corner
    for edge in edges:
        length = edge.GetLength()
        along = offset.DotProduct(edge) / length
        if along < -tolerance or along > length + tolerance:
            return False
    return True

def get_solid_bbox(solid):
    """World-aligned box. Solid.GetBoundingBox() is local to its Transform
    (centred on the solid)."""
    try:
        box = solid.GetBoundingBox()
        corners = [box.Transform.OfPoint(XYZ(x, y, z)) for x in (box.Min.X, box.Max.X)
                   for y in (box.Min.Y, box.Max.Y) for z in (box.Min.Z, box.Max.Z)]
        out = DB.BoundingBoxXYZ()
        out.Min = XYZ(min(p.X for p in corners), min(p.Y for p in corners),
                      min(p.Z for p in corners))
        out.Max = XYZ(max(p.X for p in corners), max(p.Y for p in corners),
                      max(p.Z for p in corners))
        return out
    except Exception:
        return None

def point_in_bbox(pt, bbox, tolerance=0.1):
    if not bbox: return False
    mn, mx = bbox.Min, bbox.Max
    return (mn.X - tolerance <= pt.X <= mx.X + tolerance and
            mn.Y - tolerance <= pt.Y <= mx.Y + tolerance and
            mn.Z - tolerance <= pt.Z <= mx.Z + tolerance)

def point_in_solid(pt, solid):
    if not solid: return False
    try:
        # The segments are the parts of the ray INSIDE the solid: the point is
        # inside only when one of them starts at it (a ray from below the mass
        # also gives one segment).
        val = solid.IntersectWithCurve(
            DB.Line.CreateBound(pt, pt + XYZ(0,0,1000)),
            DB.SolidCurveIntersectionOptions()
        )
        return any(val.GetCurveSegment(i).GetEndPoint(0).DistanceTo(pt) < 0.01
                   for i in range(val.SegmentCount))
    except:
        try:
            # Fallback to Bounding Box
            return point_in_bbox(pt, get_solid_bbox(solid))
        except:
            return False

def get_cats():
    # OST categories to query
    cats = [
        ("Walls", BuiltInCategory.OST_Walls),
        ("Floors", BuiltInCategory.OST_Floors),
        ("Ceilings", BuiltInCategory.OST_Ceilings),
        ("Doors", BuiltInCategory.OST_Doors),
        ("Windows", BuiltInCategory.OST_Windows),
        ("Furniture", BuiltInCategory.OST_Furniture),
        ("Furniture Systems", BuiltInCategory.OST_FurnitureSystems),
        ("Generic Models", BuiltInCategory.OST_GenericModel),
        ("Lighting Fixtures", BuiltInCategory.OST_LightingFixtures),
        ("Mechanical Equipment", BuiltInCategory.OST_MechanicalEquipment),
        ("Plumbing Fixtures", BuiltInCategory.OST_PlumbingFixtures),
        ("Electrical Equipment", BuiltInCategory.OST_ElectricalEquipment),
        ("Electrical Fixtures", BuiltInCategory.OST_ElectricalFixtures),
        ("Specialty Equipment", BuiltInCategory.OST_SpecialityEquipment),
        ("Columns", BuiltInCategory.OST_Columns),
        ("Structural Columns", BuiltInCategory.OST_StructuralColumns),
        ("Structural Framing", BuiltInCategory.OST_StructuralFraming),
        ("Curtain Wall Panels", BuiltInCategory.OST_CurtainWallPanels),
        ("Railings", BuiltInCategory.OST_StairsRailing),
        ("Stairs", BuiltInCategory.OST_Stairs),
        ("Casework", BuiltInCategory.OST_Casework),
        ("Air Terminals", BuiltInCategory.OST_DuctTerminal),
        ("Communication Devices", BuiltInCategory.OST_CommunicationDevices),
        ("Data Devices", BuiltInCategory.OST_DataDevices),
        ("Fire Alarm Devices", BuiltInCategory.OST_FireAlarmDevices),
        ("Lighting Devices", BuiltInCategory.OST_LightingDevices),
        ("Nurse Call Devices", BuiltInCategory.OST_NurseCallDevices),
        ("Security Devices", BuiltInCategory.OST_SecurityDevices),
        ("Telephone Devices", BuiltInCategory.OST_TelephoneDevices),
        ("Pipe Accessories", BuiltInCategory.OST_PipeAccessory),
        ("Pipe Fittings", BuiltInCategory.OST_PipeFitting),
        ("Duct Accessories", BuiltInCategory.OST_DuctAccessory),
        ("Duct Fittings", BuiltInCategory.OST_DuctFitting),
        ("Sprinklers", BuiltInCategory.OST_Sprinklers),
    ]
    return sorted(cats, key=lambda x: x[0])

def get_elems(bic, vo=False):
    c = FilteredElementCollector(doc)
    if vo: c = FilteredElementCollector(doc, doc.ActiveView.Id)
    return c.OfCategory(bic).WhereElementIsNotElementType().ToElements()

def get_str_params(elem):
    params = []
    if not elem: return params
    try:
        for p in elem.Parameters:
            if not p.IsReadOnly and p.StorageType == StorageType.String:
                name = p.Definition.Name
                if name and name not in params:
                    params.append(name)
    except: pass
    return sorted(params)

def get_family_type_name(elem):
    fname = ""
    tname = ""
    try:
        # Try FamilyInstance Family name
        fname = elem.Symbol.Family.Name
    except:
        try:
            # Fallback to category / element type name
            type_id = elem.GetTypeId()
            if type_id and _eid_int(type_id) != -1:
                et = doc.GetElement(type_id)
                if et:
                    fname = et.FamilyName
        except:
            pass
    try:
        tname = elem.Name
    except:
        try:
            type_id = elem.GetTypeId()
            if type_id and _eid_int(type_id) != -1:
                et = doc.GetElement(type_id)
                if et:
                    tname = et.Name
        except:
            pass
    
    if not fname:
        try:
            # Category Name
            fname = elem.Category.Name
        except:
            fname = "Unknown Family"
            
    if not tname:
        tname = "Unknown Type"
        
    return fname, tname


# ── Tab 2 Helpers ─────────────────────────────────────────────────────────────
def get_categories():
    cats = []
    # OST categories to query for Tab 2
    bics = [
        BuiltInCategory.OST_Walls, BuiltInCategory.OST_Floors, BuiltInCategory.OST_Ceilings,
        BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows, BuiltInCategory.OST_Furniture,
        BuiltInCategory.OST_FurnitureSystems, BuiltInCategory.OST_GenericModel, BuiltInCategory.OST_LightingFixtures,
        BuiltInCategory.OST_MechanicalEquipment, BuiltInCategory.OST_PlumbingFixtures, BuiltInCategory.OST_ElectricalEquipment,
        BuiltInCategory.OST_ElectricalFixtures, BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_Columns,
        BuiltInCategory.OST_StructuralColumns, BuiltInCategory.OST_StructuralFraming, BuiltInCategory.OST_CurtainWallPanels,
        BuiltInCategory.OST_StairsRailing, BuiltInCategory.OST_Stairs, BuiltInCategory.OST_Casework,
        BuiltInCategory.OST_DuctTerminal, BuiltInCategory.OST_CommunicationDevices, BuiltInCategory.OST_DataDevices,
        BuiltInCategory.OST_FireAlarmDevices, BuiltInCategory.OST_LightingDevices, BuiltInCategory.OST_NurseCallDevices,
        BuiltInCategory.OST_SecurityDevices, BuiltInCategory.OST_TelephoneDevices, BuiltInCategory.OST_PipeAccessory,
        BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_DuctAccessory, BuiltInCategory.OST_DuctFitting,
        BuiltInCategory.OST_Sprinklers,
    ]
    for bic in bics:
        try:
            name = DB.Category.GetCategory(doc, bic).Name
            cats.append((name, int(bic)))
        except:
            pass
    return sorted(cats, key=lambda x: x[0])

def get_element_params(elements):
    params = set()
    for elem in elements:
        try:
            for p in elem.Parameters:
                if p.HasValue:
                    params.add(p.Definition.Name)
        except:
            pass
    return sorted(list(params))

def get_param_value_numeric(elem, param_name):
    try:
        p = elem.LookupParameter(param_name)
        if p and p.HasValue:
            if p.StorageType == StorageType.Integer:
                return float(p.AsInteger())
            elif p.StorageType == StorageType.Double:
                return p.AsDouble()
    except:
        pass
    return None

def aggregate_values(elements, param_name, agg_type):
    if not param_name:
        return ""
    if agg_type == AGG_COUNT:
        return str(len(elements))

    # Read values. Numbers are summed in internal units, then shown in the project's.
    vals_str = []
    vals_num = []

    def shown(number):
        for elem in elements:
            p = param_values.lookup(elem, param_name)
            if p is not None and p.StorageType == StorageType.Double:
                return param_values.format_number(doc, p, number)
        return str(round(number, 2)).replace(".0", "") if number == int(number) \
            else str(round(number, 2))

    for elem in elements:
        v_str = get_param_value(elem, param_name)
        if v_str:
            vals_str.append(v_str)
        v_num = get_param_value_numeric(elem, param_name)
        if v_num is not None:
            vals_num.append(v_num)

    if agg_type == AGG_SUM:
        return shown(sum(vals_num)) if vals_num else "0"
    elif agg_type == AGG_AVERAGE:
        return shown(sum(vals_num) / len(vals_num)) if vals_num else "0"
    elif agg_type == AGG_MIN:
        if vals_num: return shown(min(vals_num))
        return str(min(vals_str)) if vals_str else ""
    elif agg_type == AGG_MAX:
        if vals_num: return shown(max(vals_num))
        return str(max(vals_str)) if vals_str else ""
    elif agg_type == AGG_FIRST:
        return get_param_value(elements[0], param_name) if elements else ""
    elif agg_type == AGG_LAST:
        return get_param_value(elements[-1], param_name) if elements else ""
    elif agg_type == AGG_LIST:
        return ", ".join(vals_str)
    elif agg_type == AGG_UNIQUE:
        return ", ".join(sorted(list(set(vals_str))))
    return ""

def get_writable_spatial_params(spatial_elem):
    params = []
    if not spatial_elem:
        return params
    try:
        for p in spatial_elem.Parameters:
            if not p.IsReadOnly:
                name = p.Definition.Name
                if name and name not in params:
                    params.append(name)
    except:
        pass
    return sorted(params)

def get_spatial_info(elem, stype):
    number = ""
    name = ""
    level = ""
    try:
        if stype == ROOMS:
            number = elem.Number or ""
            p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
            if p: name = p.AsString() or ""
        elif stype == AREAS:
            p = elem.get_Parameter(BuiltInParameter.ROOM_NUMBER)
            if p: number = p.AsString() or ""
            p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
            if p: name = p.AsString() or ""
        elif stype == SPACES:
            number = elem.Number or ""
            p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
            if p: name = p.AsString() or ""

        lp = elem.get_Parameter(BuiltInParameter.ROOM_LEVEL_ID)
        if lp:
            lid = lp.AsElementId()
            if lid and _eid_int(lid) != -1:
                le = doc.GetElement(lid)
                if le: level = le.Name
    except:
        pass
    return number, name, level


class LazyGeometry(object):
    """The slow reads of a spatial item, done when a run first needs them: the
    geometry calculator on every room at open froze large models."""

    @property
    def boundary_ids(self):
        if not hasattr(self, '_boundary_ids'):
            self._boundary_ids = get_boundary_elements(self.element)
        return self._boundary_ids

    @property
    def box(self):
        """flat_box() of the item, None when it has none."""
        if not hasattr(self, '_box'):
            if self.spatial_type == AREAS:
                pts = [p for poly in self.polygons for p in poly]
                self._box = ((min(p[0] for p in pts), min(p[1] for p in pts)),
                             (max(p[0] for p in pts), max(p[1] for p in pts))) if pts else None
            elif self.spatial_type == MASSES:
                self._box = flat_box(get_solid_bbox(self.solid))
            elif self.spatial_type == SCOPEBOXES:
                self._box = flat_box(self.bbox)
            else:
                self._box = flat_box(get_elem_bbox(self.element))
        return self._box

    @property
    def space_boxes(self):
        """[(space, flat_box)] of a zone."""
        if not hasattr(self, '_space_boxes'):
            self._space_boxes = [(s, flat_box(get_elem_bbox(s))) for s in self.spaces]
        return self._space_boxes


# ── Tab 1 Classes ─────────────────────────────────────────────────────────────
class Tab1SpatialItem(LazyGeometry):
    def __init__(self, elem, stype):
        self.element = elem
        self.element_id = _eid_int(elem.Id)
        self.spatial_type = stype
        self.is_selected = False
        self.number = ""
        self.name = ""
        self.level = ""
        self.polygons = []
        self.level_range = None
        self.solid = None
        self.bbox = None
        self.box_frame = None
        self.spaces = []
        
        try:
            if stype == ROOMS:
                self.number = elem.Number or ""
                p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
                if p: self.name = p.AsString() or ""
            elif stype == AREAS:
                p = elem.get_Parameter(BuiltInParameter.ROOM_NUMBER)
                if p: self.number = p.AsString() or ""
                p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
                if p: self.name = p.AsString() or ""
                self.polygons = get_area_polygon(elem)
                self.level_range = get_level_range(elem)
            elif stype == SPACES:
                self.number = elem.Number or ""
                p = elem.get_Parameter(BuiltInParameter.ROOM_NAME)
                if p: self.name = p.AsString() or ""
            elif stype == ZONES:
                self.name = elem.Name or ""
                self.spaces = []
                try:
                    zone_spaces = elem.Spaces
                    if zone_spaces:
                        for space in zone_spaces:
                            if space and space.Area > 0:
                                self.spaces.append(space)
                except: pass
                if not self.name:
                    self.number = str(_eid_int(elem.Id))
            elif stype == MASSES:
                self.name = elem.Name or ""
                self.solid = get_mass_solid(elem)
            elif stype == SCOPEBOXES:
                self.name = elem.Name or ""
                self.bbox = get_scopebox_bbox(elem)
                self.box_frame = get_scopebox_frame(elem)
            
            # Level ID
            lp = elem.get_Parameter(BuiltInParameter.ROOM_LEVEL_ID)
            if lp:
                lid = lp.AsElementId()
                if lid and _eid_int(lid) != -1:
                    le = doc.GetElement(lid)
                    if le: self.level = le.Name
            
            if not self.level and stype == SCOPEBOXES:
                self.number = str(_eid_int(elem.Id))
        except: pass

    @property
    def display_name(self):
        parts = []
        if self.number:
            parts.append(self.number)
        if self.name:
            parts.append(self.name)
        if not parts:
            return "ID: " + str(self.element_id)
        return " - ".join(parts)


class Tab1CatItem:
    def __init__(self, name, bic, count):
        self.name = name
        self.bic = bic
        self.count = count
        self.is_selected = False


class Tab1ResultGroup:
    def __init__(self, cat_name, family_name, type_name, spatial_item):
        self.category_name = cat_name
        self.family_name = family_name
        self.type_name = type_name
        self.spatial_item = spatial_item
        self.elements = []
        self.is_selected = True
    
    @property
    def count(self):
        return len(self.elements)
    
    def add_element(self, elem):
        self.elements.append(elem)
        
    def get_define_value(self, params, separator="_"):
        vals = []
        for p in params:
            if p == "Category":
                vals.append(self.category_name)
            elif p == "Family Name":
                vals.append(self.family_name)
            elif p == "Type Name":
                vals.append(self.type_name)
            else:
                vals.append(get_param_value(self.spatial_item.element, p))
        return separator.join([v for v in vals if v])


# DefineValueDialog (for Tab 1 configure defined values)
# Hai dialog con dùng XAML chuẩn T3 — bản dựng tay cũ chết ngay khi mở:
# Application.Current là None trong Revit và DockPanel không có Padding.
DEFINE_XAML = os.path.join(GUI_DIR, 'Tools', 'ContainsDefineValue.xaml')
SETPARAM_XAML = os.path.join(GUI_DIR, 'Tools', 'ContainsSetParam.xaml')


def _list_items(listbox):
    return [str(listbox.Items[i]) for i in range(listbox.Items.Count)]


class DefineValueDialog(T3WPFWindow):
    def __init__(self, available_params, current_selected, current_separator):
        T3WPFWindow.__init__(self, DEFINE_XAML)
        self.available_params = ["Category", "Family Name", "Type Name"] + list(available_params)
        self.selected_params = list(current_selected)
        self.result = None
        self.txt_sep.Text = current_separator or ""
        self._load()

    def _load(self):
        for p in self.available_params:
            if p not in self.selected_params:
                self.avail_list.Items.Add(p)
        for p in self.selected_params:
            self.selected_list.Items.Add(p)
        self._refresh()

    def _refresh(self):
        vis = System.Windows.Visibility
        self.empty_avail.Visibility = vis.Visible if self.avail_list.Items.Count == 0 else vis.Collapsed
        self.empty_selected.Visibility = vis.Visible if self.selected_list.Items.Count == 0 else vis.Collapsed
        self.lbl_prev.Text = "Preview: " + (self.txt_sep.Text or "").join(_list_items(self.selected_list))

    def _move(self, src, dst):
        for item in list(src.SelectedItems):
            dst.Items.Add(item)
            src.Items.Remove(item)
        self._refresh()

    def move_right_clicked(self, sender, e):
        self._move(self.avail_list, self.selected_list)

    def move_left_clicked(self, sender, e):
        self._move(self.selected_list, self.avail_list)

    def _shift(self, step):
        lst = self.selected_list
        idx = lst.SelectedIndex
        new = idx + step
        if idx < 0 or new < 0 or new >= lst.Items.Count:
            return
        val = lst.Items[idx]
        lst.Items.RemoveAt(idx)
        lst.Items.Insert(new, val)
        lst.SelectedIndex = new
        self._refresh()

    def move_up_clicked(self, sender, e):
        self._shift(-1)

    def move_down_clicked(self, sender, e):
        self._shift(1)

    def separator_changed(self, sender, e):
        if hasattr(self, 'selected_list'):
            self._refresh()

    def ok_clicked(self, sender, e):
        params = _list_items(self.selected_list)
        if not params:
            show_warning("No parameter selected. Add at least one parameter to build the value.",
                         title="Configure Defined Value", owner=self)
            return
        self.result = {"params": params, "separator": self.txt_sep.Text}
        self.DialogResult = True
        self.Close()

    def cancel_clicked(self, sender, e):
        self.Close()


# SetParamDialog (for Tab 1 Set Parameter Value Dialog)
class SetParamDialog(T3WPFWindow):
    # T3Lab_* first; the legacy DQT_* name stays so models that already carry
    # it keep their default.
    _DEFAULT_PARAMS = ("T3Lab_Contain_SpatialID", "DQT_Contain_SpatialID",
                       "IFC-SG_RoomNumber", "Comments", "Mark")

    def __init__(self, selected_groups, spatial_type, define_params, define_separator):
        T3WPFWindow.__init__(self, SETPARAM_XAML)
        self.selected_groups = selected_groups
        self.spatial_type = spatial_type
        self.define_params = define_params
        self.define_separator = define_separator
        self.result = None
        self._load()

    def _load(self):
        params = []
        for g in self.selected_groups:
            if g.elements:
                params = get_str_params(g.elements[0])
                break
        for p in params:
            self.param_cb.Items.Add(p)
        for p in self._DEFAULT_PARAMS:
            if p in params:
                self.param_cb.Text = p
                break
        count = sum(g.count for g in self.selected_groups)
        sample = self.selected_groups[0].get_define_value(self.define_params, self.define_separator) \
            if self.selected_groups else ""
        self.lbl_value.Text = "{} element(s) in {} group(s). Example value: {}".format(
            count, len(self.selected_groups), sample or "(empty)")

    def ok_clicked(self, sender, e):
        param = (self.param_cb.Text or "").strip()
        if not param:
            show_warning("No target parameter. Pick or type a parameter name.",
                         title="Set Parameter", owner=self)
            return
        self.result = {"mode": "custom", "param": param}
        self.DialogResult = True
        self.Close()

    def cancel_clicked(self, sender, e):
        self.Close()


# ── Tab 2 Classes ─────────────────────────────────────────────────────────────
class Tab2SpatialData(LazyGeometry):
    def __init__(self, elem, stype):
        self.element = elem
        self.element_id = _eid_int(elem.Id)
        self.spatial_type = stype
        self.is_selected = False
        self.number, self.name, self.level = get_spatial_info(elem, stype)
        self.polygons = []
        self.level_range = None
        if stype == AREAS:
            self.polygons = get_area_polygon(elem)
            self.level_range = get_level_range(elem)
        self.contained_elements = []
        self.aggregated_value = ""

    @property
    def display_name(self):
        parts = []
        if self.number:
            parts.append(self.number)
        if self.name:
            parts.append(self.name)
        if not parts:
            return "ID: " + str(self.element_id)
        return " - ".join(parts)


class Tab2CatItem:
    def __init__(self, name, cat_id, count):
        self.name = name
        self.cat_id = cat_id
        self.count = count
        self.is_selected = False


class Tab2CollectResult:
    def __init__(self, spatial, elements, param_name, agg_type):
        self.spatial = spatial
        self.elements = elements
        self.element_count = len(elements)
        self.param_name = param_name
        self.agg_type = agg_type
        self.agg_value = aggregate_values(elements, param_name, agg_type) if param_name else str(len(elements))
        self.is_selected = False


# ═══ MAIN WINDOW CONTROLLER ═══
class ManaContainsWindow(T3WPFWindow):
    PP_STATUS = 'txt_status_bar'

    def __init__(self):
        T3WPFWindow.__init__(self, XAML_FILE)
        
        # Chrome controls
        self.btn_minimize.Click += self._minimize
        self.btn_maximize.Click += self._maximize
        self.btn_close.Click += self._close_chrome
        
        # Tab Control Event
        self.nav_contains.Checked += self._on_tab_changed
        self.nav_collector.Checked += self._on_tab_changed
        
        # ── INITIALIZE TAB 1 VARIABLES ──
        self.t1_spatial_items = []
        self.t1_cat_items = []
        self.t1_result_groups = []
        self.t1_all_groups = []
        self.t1_spatial_type = ROOMS
        self.t1_define_params = ["Number", "Name"]
        self.t1_define_separator = "_"
        self.t1_available_params = []
        self.t1_sort_key = None
        self.t1_sort_ascending = True
        
        # Bind Tab 1 events
        self.tab1_rb_whole.Checked += self._t1_scope
        self.tab1_rb_view.Checked += self._t1_scope
        # NOTE: tab1_type_cb.SelectionChanged is wired after _t1_init_combo() below
        self.tab1_sp_search.TextChanged += self._t1_sp_ss
        self.tab1_sp_all_btn.Click += self._t1_sp_all
        self.tab1_sp_clr_btn.Click += self._t1_sp_clr
        self.tab1_sp_hide.Checked += self._t1_sp_h
        self.tab1_sp_hide.Unchecked += self._t1_sp_h
        
        self.tab1_cat_search.TextChanged += self._t1_cat_ss
        self.tab1_cat_all_btn.Click += self._t1_cat_all
        self.tab1_cat_clr_btn.Click += self._t1_cat_clr
        self.tab1_cat_hide.Checked += self._t1_cat_h
        self.tab1_cat_hide.Unchecked += self._t1_cat_h
        
        self.tab1_res_search.TextChanged += self._t1_res_ss
        self.tab1_btn_cfg.Click += self._t1_cfg_define
        self.tab1_res_all_cb.Checked += self._t1_res_all_ck
        self.tab1_res_all_cb.Unchecked += self._t1_res_all_uck
        
        # Sorting Buttons
        self.tab1_sort_cat.Click += self._t1_sort_click
        self.tab1_sort_fam.Click += self._t1_sort_click
        self.tab1_sort_type.Click += self._t1_sort_click
        self.tab1_sort_val.Click += self._t1_sort_click
        self.tab1_sort_cnt.Click += self._t1_sort_click
        
        self.tab1_sort_cat.Tag = "category"
        self.tab1_sort_fam.Tag = "family"
        self.tab1_sort_type.Tag = "type"
        self.tab1_sort_val.Tag = "define"
        self.tab1_sort_cnt.Tag = "count"
        
        # Action Buttons Tab 1
        self.tab1_btn_reset.Click += self._t1_reset
        self.tab1_btn_viz.Click += self._t1_viz
        self.tab1_btn_find.Click += self._t1_find
        self.tab1_btn_set.Click += self._t1_set
        self.tab1_btn_sel.Click += self._t1_sel
        
        # ── INITIALIZE TAB 2 VARIABLES ──
        self.t2_spatial_type = ROOMS
        self.t2_spatial_items = []
        self.t2_cat_items = []
        self.t2_results = []
        self.t2_all_results = []
        self.t2_elem_params = []
        
        # Bind Tab 2 events
        self.tab2_rb_rooms.Checked += self._t2_on_type_changed
        self.tab2_rb_areas.Checked += self._t2_on_type_changed
        self.tab2_rb_spaces.Checked += self._t2_on_type_changed
        self.tab2_cb_view_only.Checked += self._t2_on_scope_changed
        self.tab2_cb_view_only.Unchecked += self._t2_on_scope_changed
        
        self.tab2_sp_all_btn.Click += self._t2_sel_all_spatial
        self.tab2_sp_none_btn.Click += self._t2_sel_none_spatial
        self.tab2_sp_invert_btn.Click += self._t2_sel_invert_spatial
        self.tab2_spatial_search.TextChanged += self._t2_on_spatial_search
        
        self.tab2_cat_all_btn.Click += self._t2_sel_all_cats
        self.tab2_cat_none_btn.Click += self._t2_sel_none_cats
        self.tab2_cat_search.TextChanged += self._t2_on_cat_search
        
        self.tab2_result_search.TextChanged += self._t2_on_result_search
        self.tab2_res_all_btn.Click += self._t2_sel_all_results
        self.tab2_res_none_btn.Click += self._t2_sel_none_results
        
        self.tab2_btn_collect.Click += self._t2_on_collect
        self.tab2_btn_apply.Click += self._t2_on_apply
        self.tab2_btn_select.Click += self._t2_on_select
        
        # Load Initial Data
        self._t1_init_combo()
        # Wire type combobox AFTER init so first Items.Add doesn't trigger early load
        self.tab1_type_cb.SelectionChanged += self._t1_type
        self._t1_load()
        self._t2_load_data()

        # Force initial tab content to render: nav_contains.IsChecked was already
        # True when the XAML was parsed, so its Checked event fired before the
        # += wiring above and tab_control.SelectedIndex was never explicitly set
        # (same fix as ManaSheets/ManaViews/ManaAnno/ManaPara).
        self.tab_control.SelectedIndex = 0

    # ── Chrome Event Handlers ────────────────────────────────────
    def _minimize(self, sender, e):
        self.WindowState = WindowState.Minimized

    def _maximize(self, sender, e):
        if self.WindowState == WindowState.Maximized:
            self.WindowState = WindowState.Normal
            self.btn_maximize.ToolTip = "Maximize"
        else:
            self.WindowState = WindowState.Maximized
            self.btn_maximize.ToolTip = "Restore"

    def _close_chrome(self, sender, e):
        self.Close()
        
    def _on_tab_changed(self, sender, e):
        if not hasattr(self, 'tab_control'):
            return
        if self.nav_contains.IsChecked:
            self.tab_control.SelectedIndex = 0
        elif self.nav_collector.IsChecked:
            self.tab_control.SelectedIndex = 1

    # =====================================================================
    # TAB 1 LOGIC (Contains Manager)
    # =====================================================================
    def _t1_init_combo(self):
        self.tab1_type_cb.Items.Clear()
        self.tab1_type_cb.Items.Add(ROOMS)
        self.tab1_type_cb.Items.Add(AREAS)
        self.tab1_type_cb.Items.Add(SPACES)
        self.tab1_type_cb.Items.Add(ZONES)
        self.tab1_type_cb.Items.Add(MASSES)
        self.tab1_type_cb.Items.Add(SCOPEBOXES)
        self.tab1_type_cb.SelectedIndex = 0

    def _t1_load(self):
        _safe_call(self._t1_load_sp, "spatial elements")
        _safe_call(self._t1_load_cat, "categories")
        _safe_call(self._t1_ucards, "summary cards")
        _safe_call(self._t1_update_available_params, "available params")
        
    def _t1_update_available_params(self):
        self.t1_available_params = []
        if self.t1_spatial_items:
            self.t1_available_params = get_room_parameters(
                self.t1_spatial_items[0].element)

    def _t1_load_sp(self):
        self.t1_spatial_items = []
        vo = bool(self.tab1_rb_view.IsChecked)
        st = self.t1_spatial_type
        
        elems = []
        if st == ROOMS: elems = get_rooms(vo)
        elif st == AREAS: elems = get_areas(vo)
        elif st == SPACES: elems = get_spaces(vo)
        elif st == ZONES: elems = get_zones(vo)
        elif st == MASSES: elems = get_masses(vo)
        elif st == SCOPEBOXES: elems = get_scopeboxes(vo)
        
        for e in elems:
            try:
                self.t1_spatial_items.append(Tab1SpatialItem(e, st))
            except Exception:
                pass
        self._t1_ref_sp()

    def _t1_load_cat(self):
        self.t1_cat_items = []
        vo = bool(self.tab1_rb_view.IsChecked)
        cats = get_cats()
        for name, bic in cats:
            try:
                col = FilteredElementCollector(doc)
                if vo: col = FilteredElementCollector(doc, doc.ActiveView.Id)
                count = col.OfCategory(bic).WhereElementIsNotElementType().GetElementCount()
                if count > 0:
                    self.t1_cat_items.append(Tab1CatItem(name, bic, count))
            except: pass
        self._t1_ref_cat()

    def _t1_ref_sp(self):
        self.tab1_sp_list.Items.Clear()
        ft = self.tab1_sp_search.Text.lower() if self.tab1_sp_search.Text else ""
        hide = bool(self.tab1_sp_hide.IsChecked)
        
        # Sorted for display only: Find gives an element that sits in two rooms to
        # the first one of t1_spatial_items.
        for item in sorted(self.t1_spatial_items,
                           key=lambda i: natural_sort_key(i.display_name)):
            if hide and not item.is_selected: continue
            if ft and ft not in item.display_name.lower(): continue
            
            cb = CheckBox()
            cb.Content = item.display_name
            cb.IsChecked = item.is_selected
            cb.Tag = item
            cb.Checked += self._t1_sp_ck
            cb.Unchecked += self._t1_sp_ck
            self.tab1_sp_list.Items.Add(cb)

    def _t1_ref_cat(self):
        self.tab1_cat_list.Items.Clear()
        ft = self.tab1_cat_search.Text.lower() if self.tab1_cat_search.Text else ""
        hide = bool(self.tab1_cat_hide.IsChecked)
        
        for item in self.t1_cat_items:
            if hide and not item.is_selected: continue
            if ft and ft not in item.name.lower(): continue
            
            cb = CheckBox()
            cb.Content = item.name + " (" + str(item.count) + ")"
            cb.IsChecked = item.is_selected
            cb.Tag = item
            cb.Checked += self._t1_cat_ck
            cb.Unchecked += self._t1_cat_ck
            self.tab1_cat_list.Items.Add(cb)

    def _t1_ref_res(self):
        self.tab1_res_list.Items.Clear()
        ft = self.tab1_res_search.Text.lower() if self.tab1_res_search.Text else ""
        
        for grp in self.t1_result_groups:
            match = True
            if ft:
                val = grp.get_define_value(self.t1_define_params, self.t1_define_separator).lower()
                if ft not in grp.category_name.lower() and ft not in grp.family_name.lower() and ft not in grp.type_name.lower() and ft not in val:
                    match = False
            if match:
                row = self._t1_res_row(grp)
                self.tab1_res_list.Items.Add(row)
        self._t1_ustatus()

    def _t1_res_row(self, grp):
        bd = Border()
        bd.Padding = Thickness(2)
        bd.BorderBrush = brush(BORDER)
        bd.BorderThickness = Thickness(0,0,0,1)
        
        gp = WPFGrid()
        _star = GridLength(1, GridUnitType.Star)
        for w in (30, 150, 180, 180, None, 65):
            cd = ColumnDefinition()
            cd.Width = _star if w is None else GridLength(w)
            gp.ColumnDefinitions.Add(cd)
        
        cb = CheckBox()
        cb.IsChecked = grp.is_selected
        cb.Tag = grp
        cb.Checked += self._t1_res_ck
        cb.Unchecked += self._t1_res_ck
        cb.HorizontalAlignment = System.Windows.HorizontalAlignment.Center
        cb.VerticalAlignment = System.Windows.VerticalAlignment.Center
        WPFGrid.SetColumn(cb, 0)
        gp.Children.Add(cb)
        
        c_lbl = TextBlock()
        c_lbl.Text = grp.category_name
        c_lbl.VerticalAlignment = System.Windows.VerticalAlignment.Center
        c_lbl.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        c_lbl.Margin = Thickness(4,0,0,0)
        WPFGrid.SetColumn(c_lbl, 1)
        gp.Children.Add(c_lbl)

        f_lbl = TextBlock()
        f_lbl.Text = grp.family_name
        f_lbl.VerticalAlignment = System.Windows.VerticalAlignment.Center
        f_lbl.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        f_lbl.Margin = Thickness(4,0,0,0)
        WPFGrid.SetColumn(f_lbl, 2)
        gp.Children.Add(f_lbl)

        t_lbl = TextBlock()
        t_lbl.Text = grp.type_name
        t_lbl.VerticalAlignment = System.Windows.VerticalAlignment.Center
        t_lbl.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        t_lbl.Margin = Thickness(4,0,0,0)
        WPFGrid.SetColumn(t_lbl, 3)
        gp.Children.Add(t_lbl)

        v_lbl = TextBlock()
        v_lbl.Text = grp.get_define_value(self.t1_define_params, self.t1_define_separator)
        v_lbl.VerticalAlignment = System.Windows.VerticalAlignment.Center
        v_lbl.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        v_lbl.Margin = Thickness(4,0,0,0)
        WPFGrid.SetColumn(v_lbl, 4)
        gp.Children.Add(v_lbl)

        cnt = TextBlock()
        cnt.Text = str(grp.count)
        cnt.VerticalAlignment = System.Windows.VerticalAlignment.Center
        cnt.HorizontalAlignment = System.Windows.HorizontalAlignment.Center
        WPFGrid.SetColumn(cnt, 5)
        gp.Children.Add(cnt)
        
        bd.Child = gp
        return bd

    def _t1_sp_ck(self, s, e):
        s.Tag.is_selected = bool(s.IsChecked)
        self._t1_update_available_params()

    def _t1_cat_ck(self, s, e):
        s.Tag.is_selected = bool(s.IsChecked)

    def _t1_res_ck(self, s, e):
        s.Tag.is_selected = bool(s.IsChecked)
        self._t1_ustatus()

    def _t1_sp_all(self, s, e):
        for item in self.t1_spatial_items: item.is_selected = True
        self._t1_ref_sp()
        self._t1_update_available_params()

    def _t1_sp_clr(self, s, e):
        for item in self.t1_spatial_items: item.is_selected = False
        self._t1_ref_sp()

    def _t1_cat_all(self, s, e):
        for item in self.t1_cat_items: item.is_selected = True
        self._t1_ref_cat()

    def _t1_cat_clr(self, s, e):
        for item in self.t1_cat_items: item.is_selected = False
        self._t1_ref_cat()

    def _t1_sp_h(self, s, e):
        self._t1_ref_sp()

    def _t1_cat_h(self, s, e):
        self._t1_ref_cat()

    def _t1_scope(self, s, e):
        if not hasattr(self, 'tab1_type_cb') or self.tab1_type_cb.SelectedIndex == -1: return
        self._t1_load()

    def _t1_type(self, s, e):
        if not hasattr(self, 'tab1_type_cb') or self.tab1_type_cb.SelectedIndex == -1: return
        st = str(self.tab1_type_cb.SelectedItem)
        self.t1_spatial_type = st
        self._t1_load_sp()
        self._t1_update_available_params()
        self._t1_ucards()

    def _t1_sp_ss(self, s, e):
        self._t1_ref_sp()

    def _t1_cat_ss(self, s, e):
        self._t1_ref_cat()

    def _t1_res_ss(self, s, e):
        self._t1_ref_res()

    def _t1_res_all_ck(self, s, e):
        for grp in self.t1_result_groups: grp.is_selected = True
        self._t1_ref_res()

    def _t1_res_all_uck(self, s, e):
        for grp in self.t1_result_groups: grp.is_selected = False
        self._t1_ref_res()

    def _t1_ucards(self):
        vo = bool(self.tab1_rb_view.IsChecked)
        st = self.t1_spatial_type
        
        rooms = len(get_rooms(vo))
        areas = len(get_areas(vo))
        spaces = len(get_spaces(vo))
        zones = len(get_zones(vo))
        masses = len(get_masses(vo))
        scopebox = len(get_scopeboxes(vo))
        
        self.tab1_card_rooms.Text = str(rooms)
        self.tab1_card_areas.Text = str(areas)
        self.tab1_card_spaces.Text = str(spaces)
        self.tab1_card_zones.Text = str(zones)
        self.tab1_card_masses.Text = str(masses)
        self.tab1_card_scopeboxes.Text = str(scopebox)
        
        found = sum([g.count for g in self.t1_all_groups])
        self.tab1_card_found.Text = str(found)

    def _t1_ustatus(self):
        total = sum([g.count for g in self.t1_result_groups])
        sel = sum([g.count for g in self.t1_result_groups if g.is_selected])
        self.tab1_status.Text = "Total number of elements found " + str(total) + " | Selected " + str(sel)

    def _t1_sort_click(self, s, e):
        key = s.Tag
        if self.t1_sort_key == key:
            self.t1_sort_ascending = not self.t1_sort_ascending
        else:
            self.t1_sort_key = key
            self.t1_sort_ascending = True
            
        self._t1_sort_groups()
        self._t1_ref_res()

    def _t1_sort_groups(self):
        """Category, family, type, room; then the column whose header was clicked."""
        define = lambda g: natural_sort_key(
            g.get_define_value(self.t1_define_params, self.t1_define_separator))
        self.t1_result_groups.sort(key=lambda g: (
            natural_sort_key(g.category_name), natural_sort_key(g.family_name),
            natural_sort_key(g.type_name), natural_sort_key(g.spatial_item.display_name)))
        key = {"category": lambda g: natural_sort_key(g.category_name),
               "family": lambda g: natural_sort_key(g.family_name),
               "type": lambda g: natural_sort_key(g.type_name),
               "define": define,
               "count": lambda g: g.count}.get(self.t1_sort_key)
        if key is not None:
            self.t1_result_groups.sort(key=key, reverse=not self.t1_sort_ascending)

    def _t1_reset(self, s, e):
        for item in self.t1_spatial_items: item.is_selected = False
        for item in self.t1_cat_items: item.is_selected = False
        self.t1_result_groups = []
        self.t1_all_groups = []
        self.tab1_sp_search.Text = ""
        self.tab1_cat_search.Text = ""
        self.tab1_res_search.Text = ""
        self.tab1_sp_hide.IsChecked = False
        self.tab1_cat_hide.IsChecked = False
        self._t1_ref_sp()
        self._t1_ref_cat()
        self._t1_ref_res()
        self._t1_ucards()

    def _t1_viz(self, s, e):
        sel = [i for i in self.t1_spatial_items if i.is_selected]
        if not sel:
            show_warning("Please select spatial element(s) first.", title="Visualize", owner=self)
            return
        ids = List[ElementId]()
        for i in sel: ids.Add(i.element.Id)
        uidoc.Selection.SetElementIds(ids)
        show_info("Selected " + str(len(sel)) + " element(s).", title="Visualize", owner=self)

    def _t1_cfg_define(self, s, e):
        dlg = DefineValueDialog(self.t1_available_params, self.t1_define_params, self.t1_define_separator)
        dlg.Owner = self
        result = dlg.ShowDialog()
        if result and dlg.result:
            self.t1_define_params = dlg.result["params"]
            self.t1_define_separator = dlg.result["separator"]
            self._t1_ref_res()

    def _t1_find(self, s, e):
        sel_sp = [i for i in self.t1_spatial_items if i.is_selected]
        if not sel_sp:
            show_warning("Please select spatial element(s) first.", title="Find", owner=self)
            return
        sel_cat = [i for i in self.t1_cat_items if i.is_selected]
        if not sel_cat:
            show_warning("Please select category(ies) first.", title="Find", owner=self)
            return
        
        groups = {}
        shared = 0
        vo = bool(self.tab1_rb_view.IsChecked)
        
        self.begin_progress(len(sel_sp), disable=[self.tab_control])
        try:
            if not self._read_geometry(sel_sp):
                return
            work = [(cat, elem) for cat in sel_cat for elem in get_elems(cat.bic, vo)]
            self._update_progress(0, max(1, len(work)))
            for index, (cat, elem) in enumerate(work):
                if not self._step_elements(index, len(work)):
                    break
                try:
                    probe = Probe(elem)
                    placed = False
                    for sp_item in sel_sp:
                        if not check_element_in_spatial(probe, sp_item):
                            continue
                        if placed:      # one parameter holds one value
                            shared += 1
                            break
                        placed = True
                        fname, tname = get_family_type_name(elem)
                        key = (cat.name, fname, tname, sp_item.element_id)
                        if key not in groups:
                            groups[key] = Tab1ResultGroup(cat.name, fname, tname, sp_item)
                        groups[key].add_element(elem)
                except Exception:
                    continue
            
            self.t1_all_groups = list(groups.values())
            self.t1_result_groups = list(groups.values())
            self._t1_sort_groups()
            self._t1_ref_res()
            self._t1_ucards()
            
            total = sum([g.count for g in self.t1_all_groups])
            text = ("Stopped: only part of the elements was checked.\n\n"
                    if self.is_cancelled else "")
            self.end_progress()
            self._pp_set_status("Found {} element(s)".format(total))
            text += "Found " + str(total) + " element(s) in " + str(len(self.t1_all_groups)) + " groups."
            if shared:
                text += ("\n\n{} element(s) lie in more than one of the ticked items. Each is "
                         "listed once, under the first.".format(shared))
            show_info(text, title="Find Results", owner=self)
        except Exception as ex:
            show_error("Error during find: " + str(ex), owner=self)
        finally:
            self.end_progress()

    def _read_geometry(self, items):
        """Boundaries of the ticked items, one step each; False when stopped."""
        for index, item in enumerate(items):
            if not self.step_progress(index, "Reading {} of {}: {}...".format(
                    index + 1, len(items), item.display_name)):
                self._pp_set_status("Stopped")
                return False
            if item.spatial_type == ROOMS:
                item.boundary_ids
        return True

    def _step_elements(self, index, total):
        """Bar and Stop for a loop over elements; repaints every 50th only."""
        return index % 50 != 0 or self.step_progress(
            index, "Checking element {} of {}...".format(index + 1, total))

    def _t1_set(self, s, e):
        sel_groups = [g for g in self.t1_result_groups if g.is_selected]
        if not sel_groups:
            show_warning("No elements selected.", title="Set Parameter", owner=self)
            return
        dlg = SetParamDialog(sel_groups, self.t1_spatial_type, self.t1_define_params, self.t1_define_separator)
        dlg.Owner = self
        result = dlg.ShowDialog()
        if not result or not dlg.result: return
        mode = dlg.result["mode"]
        param = dlg.result["param"]
        if mode == "none": return
        pairs = []
        for grp in sel_groups:
            val = grp.get_define_value(self.t1_define_params, self.t1_define_separator)
            pairs.extend((elem, val) for elem in grp.elements)
        if not confirm_overwrite(pairs, param, self):
            return
        t = Transaction(doc, "Set Parameters - Contains Manager")
        t.Start()
        try:
            tally = param_values.Tally()
            for elem, val in pairs:
                tally.add(param_values.set_named(elem, param, val))
            if not committed(t):
                raise RuntimeError("Revit rolled the change back; nothing was written.")
            (show_warning if tally.failed else show_info)(
                tally.message, title="Set Parameter", details=tally.details or None, owner=self)
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            show_error(str(ex), owner=self)

    def _t1_sel(self, s, e):
        sel_groups = [g for g in self.t1_result_groups if g.is_selected]
        if not sel_groups:
            show_warning("No elements selected.", title="Select", owner=self)
            return
        ids = List[ElementId]()
        for grp in sel_groups:
            for elem in grp.elements: ids.Add(elem.Id)
        uidoc.Selection.SetElementIds(ids)
        show_info("Selected " + str(ids.Count) + " element(s).", title="Select", owner=self)


    # =====================================================================
    # TAB 2 LOGIC (Room Data Collector)
    # =====================================================================
    def _t2_load_data(self):
        # Load Aggregation Types
        self.tab2_cmb_agg_type.Items.Clear()
        for agg in ALL_AGG:
            item = ComboBoxItem()
            item.Content = agg
            self.tab2_cmb_agg_type.Items.Add(item)
        self.tab2_cmb_agg_type.SelectedIndex = 0

        _safe_call(self._t2_load_spatial, "spatial elements (collector)")
        _safe_call(self._t2_load_cats, "categories (collector)")
        _safe_call(self._t2_load_target_params, "target params")
        _safe_call(self._t2_update_cards, "summary cards (collector)")

    def _t2_load_spatial(self):
        self.t2_spatial_items = []
        vo = bool(self.tab2_cb_view_only.IsChecked)
        stype = self.t2_spatial_type
        
        elems = []
        if stype == ROOMS: elems = get_rooms(vo)
        elif stype == AREAS: elems = get_areas(vo)
        elif stype == SPACES: elems = get_spaces(vo)
        
        for e in elems:
            try:
                self.t2_spatial_items.append(Tab2SpatialData(e, stype))
            except Exception:
                pass
        self._t2_refresh_spatial_list()

    def _t2_load_cats(self):
        self.t2_cat_items = []
        vo = bool(self.tab2_cb_view_only.IsChecked)
        cats = get_categories()
        for name, cid in cats:
            try:
                col = FilteredElementCollector(doc)
                if vo: col = FilteredElementCollector(doc, doc.ActiveView.Id)
                bic = System.Enum.ToObject(BuiltInCategory, cid)
                count = col.OfCategory(bic).WhereElementIsNotElementType().GetElementCount()
                if count > 0:
                    self.t2_cat_items.append(Tab2CatItem(name, cid, count))
            except:
                pass
        self._t2_refresh_cat_list()

    def _t2_load_target_params(self):
        self.tab2_cmb_target_param.Items.Clear()
        if self.t2_spatial_items:
            params = get_writable_spatial_params(self.t2_spatial_items[0].element)
            for p in params:
                item = ComboBoxItem()
                item.Content = p
                self.tab2_cmb_target_param.Items.Add(item)
            
            # Select default if exists
            defaults = ["T3Lab_Room_Elements", "DQT_Room_Elements", "Comments", "Description"]
            for d in defaults:
                if d in params:
                    self.tab2_cmb_target_param.Text = d
                    break

    def _t2_refresh_spatial_list(self, filter_text=""):
        self.tab2_spatial_panel.Children.Clear()
        ft = filter_text.lower() if filter_text else ""
        for si in self.t2_spatial_items:
            if ft and ft not in si.display_name.lower():
                continue
            row = self._t2_make_check_row(si.display_name, si, "spatial")
            self.tab2_spatial_panel.Children.Add(row)

    def _t2_refresh_cat_list(self, filter_text=""):
        self.tab2_cat_panel.Children.Clear()
        ft = filter_text.lower() if filter_text else ""
        for ci in self.t2_cat_items:
            if ft and ft not in ci.name.lower():
                continue
            row = self._t2_make_check_row(ci.name + " (" + str(ci.count) + ")", ci, "cat")
            self.tab2_cat_panel.Children.Add(row)

    def _t2_make_check_row(self, text, data_item, tag):
        cb = CheckBox()
        cb.Content = text
        cb.Style = self.FindResource("T3.CheckBox")
        cb.Margin = Thickness(4, 0, 4, 4)
        cb.IsChecked = data_item.is_selected
        cb.Tag = data_item
        cb.Checked += self._t2_on_check_changed
        cb.Unchecked += self._t2_on_check_changed
        return cb

    def _t2_on_check_changed(self, sender, e):
        if sender.Tag:
            sender.Tag.is_selected = bool(sender.IsChecked)
            if isinstance(sender.Tag, Tab2CatItem):
                self._t2_update_source_params()

    def _t2_update_source_params(self):
        sel_cats = [ci for ci in self.t2_cat_items if ci.is_selected]
        if not sel_cats:
            self.tab2_cmb_source_param.Items.Clear()
            return
        
        old_text = ""
        if self.tab2_cmb_source_param.SelectedItem:
            old_text = self.tab2_cmb_source_param.SelectedItem.Content
        elif self.tab2_cmb_source_param.Text:
            old_text = self.tab2_cmb_source_param.Text
            
        sample_elems = []
        for ci in sel_cats:
            try:
                bic = System.Enum.ToObject(BuiltInCategory, ci.cat_id)
                col = FilteredElementCollector(doc).OfCategory(bic).WhereElementIsNotElementType()
                count = 0
                for elem in col:
                    sample_elems.append(elem)
                    count += 1
                    if count >= 5:
                        break
            except:
                pass
                
        if sample_elems:
            self.t2_elem_params = get_element_params(sample_elems)
            self.tab2_cmb_source_param.Items.Clear()
            for pn in self.t2_elem_params:
                item = ComboBoxItem()
                item.Content = pn
                self.tab2_cmb_source_param.Items.Add(item)
            if old_text:
                self.tab2_cmb_source_param.Text = old_text

    def _t2_update_cards(self):
        vo = bool(self.tab2_cb_view_only.IsChecked)
        rooms = len(get_rooms(vo))
        areas = len(get_areas(vo))
        spaces = len(get_spaces(vo))
        
        self.tab2_card_rooms.Text = str(rooms)
        self.tab2_card_areas.Text = str(areas)
        self.tab2_card_spaces.Text = str(spaces)
        self.tab2_card_found.Text = str(len(self.t2_results))

    def _t2_on_type_changed(self, s, e):
        if not hasattr(self, 'tab2_rb_rooms'): return
        if self.tab2_rb_rooms.IsChecked: self.t2_spatial_type = ROOMS
        elif self.tab2_rb_areas.IsChecked: self.t2_spatial_type = AREAS
        elif self.tab2_rb_spaces.IsChecked: self.t2_spatial_type = SPACES
        self._t2_load_spatial()
        self._t2_load_target_params()
        self._t2_update_cards()

    def _t2_on_scope_changed(self, s, e):
        self._t2_load_spatial()
        self._t2_load_cats()
        self._t2_update_cards()

    def _t2_sel_all_spatial(self, s, e):
        for si in self.t2_spatial_items: si.is_selected = True
        self._t2_refresh_spatial_list()

    def _t2_sel_none_spatial(self, s, e):
        for si in self.t2_spatial_items: si.is_selected = False
        self._t2_refresh_spatial_list()

    def _t2_sel_invert_spatial(self, s, e):
        for si in self.t2_spatial_items: si.is_selected = not si.is_selected
        self._t2_refresh_spatial_list()

    def _t2_on_spatial_search(self, s, e):
        self._t2_refresh_spatial_list(s.Text)

    def _t2_sel_all_cats(self, s, e):
        for ci in self.t2_cat_items: ci.is_selected = True
        self._t2_refresh_cat_list()
        self._t2_update_source_params()

    def _t2_sel_none_cats(self, s, e):
        for ci in self.t2_cat_items: ci.is_selected = False
        self._t2_refresh_cat_list()
        self._t2_update_source_params()

    def _t2_on_cat_search(self, s, e):
        self._t2_refresh_cat_list(s.Text)

    def _t2_on_result_search(self, s, e):
        self._t2_refresh_results(s.Text)

    def _t2_sel_all_results(self, s, e):
        for r in self.t2_results: r.is_selected = True
        self._t2_refresh_results()

    def _t2_sel_none_results(self, s, e):
        for r in self.t2_results: r.is_selected = False
        self._t2_refresh_results()

    def _t2_on_collect(self, s, e):
        sel_spatial = [si for si in self.t2_spatial_items if si.is_selected]
        sel_cats = [ci for ci in self.t2_cat_items if ci.is_selected]
        if not sel_spatial:
            show_warning("Please select at least one spatial element.",
                         title="Room Data Collector", owner=self)
            return
        if not sel_cats:
            show_warning("Please select at least one element category.",
                         title="Room Data Collector", owner=self)
            return
            
        src_param = ""
        if self.tab2_cmb_source_param.SelectedItem:
            src_param = self.tab2_cmb_source_param.SelectedItem.Content
        elif self.tab2_cmb_source_param.Text:
            src_param = self.tab2_cmb_source_param.Text
            
        agg_idx = self.tab2_cmb_agg_type.SelectedIndex
        agg_type = ALL_AGG[agg_idx] if agg_idx >= 0 else AGG_COUNT
        
        all_elements = []
        vo = bool(self.tab2_cb_view_only.IsChecked)
        for ci in sel_cats:
            try:
                bic = System.Enum.ToObject(BuiltInCategory, ci.cat_id)
                col = FilteredElementCollector(doc)
                if vo: col = FilteredElementCollector(doc, doc.ActiveView.Id)
                col = col.OfCategory(bic).WhereElementIsNotElementType().ToElements()
                for elem in col:
                    all_elements.append(elem)
            except: pass
            
        contained = [[] for _ in sel_spatial]
        self.begin_progress(len(sel_spatial), disable=[self.tab_control])
        try:
            done = self._read_geometry(sel_spatial)
            if done:
                self._update_progress(0, max(1, len(all_elements)))
                for index, elem in enumerate(all_elements):
                    if not self._step_elements(index, len(all_elements)):
                        done = False
                        break
                    probe = Probe(elem)
                    for found, si in zip(contained, sel_spatial):
                        if check_element_in_spatial(probe, si):
                            found.append(elem)
        finally:
            self.end_progress()
        if not done:            # half a count written to a room would be a wrong value
            self._pp_set_status("Stopped. The results were not changed.")
            return

        self._pp_set_status("Checked {} element(s)".format(len(all_elements)))
        self.t2_results = []
        self.t2_all_results = []
        total_found = 0
        for si, elems in zip(sel_spatial, contained):
            si.contained_elements = elems
            result = Tab2CollectResult(si, elems, src_param, agg_type)
            self.t2_results.append(result)
            self.t2_all_results.append(result)
            total_found += len(elems)

        # Update source param
        found_elems = []
        for r in self.t2_results:
            found_elems.extend(r.elements)
        if found_elems:
            self.t2_elem_params = get_element_params(found_elems)
            self.tab2_cmb_source_param.Items.Clear()
            for pn in self.t2_elem_params:
                item = ComboBoxItem()
                item.Content = pn
                self.tab2_cmb_source_param.Items.Add(item)
            if src_param:
                self.tab2_cmb_source_param.Text = src_param
                
        self._t2_refresh_results()
        self._t2_update_cards()
        show_info("Collected data for " + str(len(sel_spatial)) + " spatial elements.\nTotal elements found: " + str(total_found),
                  title="Room Data Collector", owner=self)

    def _t2_refresh_results(self, filter_text=""):
        self.tab2_result_panel.Children.Clear()
        ft = filter_text.lower() if filter_text else ""
        
        # Header Row
        header = self._t2_make_result_header()
        self.tab2_result_panel.Children.Add(header)
        
        visible = 0
        for r in self.t2_results:
            display = r.spatial.display_name
            if ft and ft not in display.lower() and ft not in r.agg_value.lower():
                continue
            row = self._t2_make_result_row(r)
            self.tab2_result_panel.Children.Add(row)
            visible += 1
        self.tab2_lbl_info.Text = str(visible) + " of " + str(len(self.t2_results)) + " results"

    def _t2_make_result_header(self):
        bd = Border()
        bd.Background = self.FindResource("T3.SurfaceSunken")
        bd.Padding = Thickness(4)

        sp = StackPanel()
        sp.Orientation = Orientation.Horizontal

        # Header checkbox acts as select all/none
        cb_all = CheckBox()
        cb_all.Style = self.FindResource("T3.CheckBox.Cell")
        cb_all.Width = 28
        cb_all.Margin = Thickness(4, 0, 0, 0)
        cb_all.Checked += self._t2_sel_all_results
        cb_all.Unchecked += self._t2_sel_none_results
        sp.Children.Add(cb_all)

        cols = [("Spatial Element", 200), ("Level", 100), ("Elements", 70),
                ("Source Param", 150), ("Agg. Method", 110), ("Result Value", 200)]
        for label, w in cols:
            t = TextBlock()
            t.Text = label
            t.Width = w
            t.Style = self.FindResource("T3.Body")
            t.FontWeight = FontWeights.SemiBold
            t.Foreground = self.FindResource("T3.TextMuted")
            t.Margin = Thickness(4, 0, 0, 0)
            sp.Children.Add(t)

        bd.Child = sp
        return bd

    def _t2_make_result_row(self, result):
        bd = Border()
        bd.Padding = Thickness(4)
        bd.BorderBrush = self.FindResource("T3.Border")
        bd.BorderThickness = Thickness(0, 0, 0, 1)
        
        sp = StackPanel()
        sp.Orientation = Orientation.Horizontal
        
        cb = CheckBox()
        cb.Style = self.FindResource("T3.CheckBox.Cell")
        cb.Width = 28
        cb.Margin = Thickness(4, 0, 0, 0)
        cb.IsChecked = result.is_selected
        cb.Tag = result
        cb.Checked += self._t2_on_result_row_check
        cb.Unchecked += self._t2_on_result_row_check
        sp.Children.Add(cb)
        
        cols = [
            (result.spatial.display_name, 200),
            (result.spatial.level or "N/A", 100),
            (str(result.element_count), 70),
            (result.param_name or "Count Only", 150),
            (result.agg_type, 110),
            (result.agg_value, 200)
        ]
        for val, w in cols:
            t = TextBlock()
            t.Text = val
            t.Width = w
            t.Style = self.FindResource("T3.Body")
            t.Foreground = self.FindResource("T3.Text")
            t.Margin = Thickness(4, 0, 0, 0)
            sp.Children.Add(t)
            
        bd.Child = sp
        return bd

    def _t2_on_result_row_check(self, s, e):
        s.Tag.is_selected = bool(s.IsChecked)

    def _t2_on_apply(self, s, e):
        sel_res = [r for r in self.t2_results if r.is_selected]
        if not sel_res:
            show_warning("No results selected.", title="Apply Data", owner=self)
            return
            
        tgt_param = self.tab2_cmb_target_param.Text
        if not tgt_param:
            show_warning("Please specify a target parameter.", title="Apply Data", owner=self)
            return
            
        if not confirm_overwrite([(r.spatial.element, r.agg_value) for r in sel_res],
                                 tgt_param, self):
            return
        t = Transaction(doc, "Apply Collected Data to Rooms")
        t.Start()
        try:
            tally = param_values.Tally()
            for r in sel_res:
                tally.add(param_values.set_named(r.spatial.element, tgt_param, r.agg_value))
            if not committed(t):
                raise RuntimeError("Revit rolled the change back; nothing was written.")
            (show_warning if tally.failed else show_info)(
                tally.message, title="Apply Data", details=tally.details or None, owner=self)
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            show_error(str(ex), owner=self)

    def _t2_on_select(self, s, e):
        sel_res = [r for r in self.t2_results if r.is_selected]
        if not sel_res:
            show_warning("No results selected.", title="Select Elements", owner=self)
            return
        ids = List[ElementId]()
        for r in sel_res:
            for elem in r.elements:
                ids.Add(elem.Id)
        uidoc.Selection.SetElementIds(ids)
        show_info("Selected " + str(ids.Count) + " element(s) in active view/model.",
                  title="Select Elements", owner=self)


def main():
    # The module stays loaded for the whole Revit session: without this the
    # second click reads and writes the project that was active the first time.
    global doc, uidoc
    try:
        doc, uidoc = revit.doc, revit.uidoc
    except Exception:
        doc = uidoc = None
    if doc is None:
        show_error("Open a project, then run ManaContains again.", title="ManaContains")
        return
    try:
        win = ManaContainsWindow()
        win.ShowDialog()
    except Exception as ex:
        show_error(str(ex))

if __name__ == "__main__":
    main()
