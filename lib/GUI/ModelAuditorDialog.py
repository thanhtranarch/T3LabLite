# -*- coding: utf-8 -*-
"""Model Auditor — Consolidated logic and event handlers for the Model Auditor dashboard."""

import os
import sys
import json
import codecs
import datetime
import re
import csv
import traceback
from collections import OrderedDict, defaultdict

try:
    _unicode = unicode
except NameError:
    _unicode = str

def _open_csv_write(filepath):
    if sys.version_info[0] >= 3:
        return open(filepath, "w", newline="", encoding="utf-8")
    return open(filepath, "wb")

def _csv_cell(val):
    if val is None:
        return ""
    if sys.version_info[0] >= 3:
        return str(val)
    return val.encode("utf-8") if isinstance(val, _unicode) else str(val)

import clr
clr.AddReference('System')
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')

import System

from pyrevit import forms, script, revit
from GUI.WPF_Base import T3WPFWindow, to_items_source
from GUI.T3Dialog import confirm, show_error, show_info, show_warning

logger = script.get_logger()
from Autodesk.Revit.DB import (
    FilteredElementCollector, BuiltInCategory, ElementId, Transaction,
    Family, FamilyInstance, FamilyInstanceFilter, ImportInstance, RevitLinkInstance,
    View, ViewSheet, Group, GroupType, DesignOption, ReferencePlane, CurveElement, FilledRegion,
    BuiltInParameter, ElementOwnerViewFilter, BuiltInFailures
)

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'ModelAuditor.xaml')
_XAML = os.path.normpath(_XAML)

# Ensure lib/ is on sys.path so `from Services.ModelAuditor...` resolves
_lib_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

# ── REVIT VERSION COMPATIBILITY (2020 - 2027+) ──
from Snippets._compat import committed, make_eid, eid_value

def _eid_int(eid):
    """Get integer value from ElementId - compatible with Revit 2020-2027+"""
    return eid_value(eid)

def _make_eid(value):
    """Construct an ElementId safely for Revit 2020-2027+."""
    return make_eid(value)

def _eid_list(ids):
    """Build a .NET List[ElementId] from a python iterable.

    Under PythonNet 3 (CPython) a plain python list no longer converts to
    IEnumerable<ElementId> during overload resolution, so
    `List[ElementId](some_python_list)` raises:
        No method matches given arguments for List`1..ctor: (<class 'list'>)
    Build it empty and Add() each item instead.
    """
    out = System.Collections.Generic.List[ElementId]()
    for eid in ids:
        out.Add(eid)
    return out

# ── METRIC THRESHOLDS FOR HEALTH CHECK ──
METRIC_THRESHOLDS = OrderedDict([
    ("file_size_mb", {
        "label": "File Size (MB)",
        "thresholds": [100, 250, 500, 750, 1000],
        "tooltip": "Model file size. Large files slow loading and sync.",
        "unit": "MB",
        "selectable": False,
        "weight": 4,
        "recommendation": "Purge unused families, remove imported CAD files, audit model."
    }),
    ("warnings", {
        "label": "Warnings (excl. duplicates)",
        "thresholds": [100, 500, 1000, 2000, 5000],
        "scales": True,
        "tooltip": "Revit warnings, without the 'identical instances in the same place' ones: those are scored once, under Duplicate Elements.",
        "unit": "",
        "selectable": False,
        "weight": 5,
        "recommendation": "Review and resolve warnings. Start with most frequent types."
    }),
    ("critical_warnings", {
        "label": "Critical Warnings",
        "thresholds": [0, 10, 25, 50, 100],
        "scales": True,
        "tooltip": "Warnings that make quantities, areas or coordination wrong: overlapping walls / floors, rooms not enclosed, joined elements that do not intersect, openings that cut nothing. The list is '_critical_warnings' in model_auditor_thresholds.json.",
        "unit": "",
        "selectable": True,
        "weight": 4,
        "recommendation": "Fix these first: each one is a wrong quantity, a wrong area or a clash."
    }),
    ("cad_imports", {
        "label": "CAD Imports",
        "thresholds": [0, 2, 5, 7, 10],
        "tooltip": "CAD imported into the model (not linked). "
                   "Imports placed in the current view only are not counted.",
        "unit": "",
        "selectable": True,
        "weight": 5,
        "recommendation": "Delete CAD imported into the model. Link it, or import it to one view."
    }),
    ("in_place_families", {
        "label": "In-Place Families",
        "thresholds": [5, 15, 30, 60, 100],
        "tooltip": "In-Place families can't be reused, increase file size.",
        "unit": "",
        "selectable": True,
        "weight": 4,
        "recommendation": "Convert In-Place to loadable families."
    }),
    ("rvt_links", {
        "label": "RVT Links",
        "thresholds": [10, 20, 35, 50, 80],
        "tooltip": "Linked Revit files (one per file, however many times it is placed). Too many = slow performance.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Review if all RVT links are necessary. Unload unused."
    }),
    ("worksets", {
        "label": "Wrong Workset",
        "thresholds": [0, 25, 100, 500, 2000],
        "scales": True,
        "tooltip": "Elements on a workset that is not theirs: links off the link worksets, "
                   "grids and levels off the shared workset, model elements on a link or "
                   "grid workset.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Open Detail, select the elements and move them to their workset."
    }),
    ("cad_links", {
        "label": "CAD Links",
        "thresholds": [10, 25, 50, 80, 120],
        "tooltip": "Linked CAD files. Many links degrade navigation.",
        "unit": "",
        "selectable": True,
        "weight": 3,
        "recommendation": "Minimize CAD links. Convert to native Revit elements."
    }),
    ("views", {
        "label": "Views",
        "thresholds": [200, 500, 1000, 2000, 4000],
        "scales": True,
        "tooltip": "Views, without sheets, view templates, schedules and legends. Too many slow file open/save.",
        "unit": "",
        "selectable": True,
        "weight": 3,
        "recommendation": "Delete unused views. Use View Templates."
    }),
    ("sheets", {
        "label": "Sheets",
        "thresholds": [100, 200, 400, 600, 1000],
        "scales": True,
        "tooltip": "Total sheets with placed views increase file size.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Archive completed sheets. Remove test sheets."
    }),
    ("groups", {
        "label": "Group Issues",
        "thresholds": [5, 10, 25, 50, 100],
        "scales": True,
        "tooltip": "Group types never placed, and groups nested inside a group. "
                   "Groups that are placed are not counted.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Purge the unused group types and flatten the nested groups."
    }),
    ("design_options", {
        "label": "Design Options",
        "thresholds": [3, 5, 8, 15, 20],
        "tooltip": "Design Options add complexity and memory usage.",
        "unit": "",
        "selectable": True,
        "weight": 1,
        "recommendation": "Finalize and accept primary design options."
    }),
    ("reference_planes", {
        "label": "Unnamed Ref. Planes",
        "thresholds": [100, 200, 500, 800, 1500],
        "scales": True,
        "tooltip": "Reference planes without a name: leftovers that clutter the model. Named ones are not counted.",
        "unit": "",
        "selectable": True,
        "weight": 1,
        "recommendation": "Delete the unnamed reference planes that are no longer needed, or name the ones in use."
    }),
    ("detail_lines", {
        "label": "Detail Lines",
        "thresholds": [1000, 5000, 10000, 25000, 50000],
        "scales": True,
        "tooltip": "Detail lines (drawn in one view; model lines are not counted). Excessive detail lines = drafting overuse.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Review detail lines. Use line-based detail components."
    }),
    ("filled_regions", {
        "label": "Filled Regions",
        "thresholds": [100, 500, 1000, 3000, 5000],
        "scales": True,
        "tooltip": "Many filled regions slow view rendering.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Minimize filled regions. Use material hatching."
    }),
    ("rooms_unplaced", {
        "label": "Unplaced / Unbounded Rooms",
        "thresholds": [0, 5, 15, 30, 50],
        "tooltip": "Rooms that are not placed, not enclosed or redundant (no area). They cause errors in schedules.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Place or delete unplaced rooms; close the boundary of rooms that have no area."
    }),
    ("linked_dwg_not_pinned", {
        "label": "Unpinned Links",
        "thresholds": [0, 3, 8, 15, 30],
        "tooltip": "Unpinned links can be accidentally moved.",
        "unit": "",
        "selectable": True,
        "weight": 2,
        "recommendation": "Pin all linked files to prevent accidental movement."
    }),
    ("duplicate_elements", {
        "label": "Duplicate Elements",
        "thresholds": [0, 10, 30, 60, 100],
        "tooltip": "Extra copies of an element in the same place (a pair counts as 1: one of the two has to go).",
        "unit": "",
        "selectable": True,
        "weight": 4,
        "recommendation": "Review and delete overlapping duplicate elements."
    })
])

# ============================================================================
# CONFIGURABLE THRESHOLDS/WEIGHTS + RAG STATUS + HISTORY
# (Mirrors Autodesk Model Analytics: company/project-configurable health
#  indicators, red/orange/green health status, and historical score trends.
#  https://help.autodesk.com/view/MODALY/ENU/?guid=MODALY_Understanding_Data_ama_reports_html)
# ============================================================================
_CONFIG_PATH = os.path.normpath(os.path.join(os.path.dirname(__file__), 'Resources', 'model_auditor_thresholds.json'))
# Per-model score history is data about the user's projects, so it lives in
# %APPDATA%\T3LabAI\model_auditor\history — never inside the extension. The
# old Resources/ModelAuditorHistory/ sat in the clone and was committed to the
# public repo with client project names in its file names (2026-10-02); it is
# now only read once per model to carry the trend across (_history_file_for_doc).
_LEGACY_HISTORY_DIR = os.path.normpath(os.path.join(os.path.dirname(__file__), 'Resources', 'ModelAuditorHistory'))


def _history_dir():
    try:
        from core.paths import settings_dir
        base = settings_dir()
    except Exception:
        base = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), 'T3LabAI')
    return os.path.join(base, 'model_auditor', 'history')


def _save_metric_config():
    """Write current thresholds/weights to disk so they can be tuned per company/project."""
    data = OrderedDict()
    for key, info in METRIC_THRESHOLDS.items():
        data[key] = {"thresholds": info["thresholds"], "weight": info["weight"]}
    try:
        with codecs.open(_CONFIG_PATH, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass


def _load_metric_config():
    """Overlay user-editable thresholds/weights from model_auditor_thresholds.json onto the defaults.
    If the file doesn't exist yet, seed it from the built-in defaults above."""
    if not os.path.isfile(_CONFIG_PATH):
        _save_metric_config()
        return
    try:
        with codecs.open(_CONFIG_PATH, 'r', encoding='utf-8') as f:
            overrides = json.load(f)
    except Exception:
        return
    for key, cfg in overrides.items():
        if key == SCORING_KEY and isinstance(cfg, dict):
            for name in SCORING:
                try:
                    if float(cfg.get(name, 0)) > 0:
                        SCORING[name] = float(cfg[name])
                except (TypeError, ValueError):
                    pass
            continue
        if key == WORKSET_KEY and isinstance(cfg, dict):
            for name in WORKSET_RULES:
                if name in cfg:
                    WORKSET_RULES[name] = bool(cfg[name])
            continue
        if key == CRITICAL_KEY and isinstance(cfg, dict):
            for name in CRITICAL_WARNINGS:
                names = cfg.get(name)
                if isinstance(names, list):
                    CRITICAL_WARNINGS[name] = [str(n) for n in names]
            continue
        if key not in METRIC_THRESHOLDS:
            continue
        limits = cfg.get("thresholds")
        # Five rising limits; a list out of order would put a value in two bands.
        if limits and len(limits) == 5 and list(limits) == sorted(limits):
            METRIC_THRESHOLDS[key]["thresholds"] = limits
        if "weight" in cfg:
            METRIC_THRESHOLDS[key]["weight"] = cfg["weight"]
        if "scales" in cfg:
            METRIC_THRESHOLDS[key]["scales"] = bool(cfg["scales"])


# Scoring settings, overridable under "_scoring" in model_auditor_thresholds.json.
# The limits of the "scales" metrics were set for a model of size_reference_elements;
# a bigger model gets them multiplied by elements / reference, up to size_factor_max
# (a 400,000-element model is not unhealthy for having 4x the views).
# A metric this heavy or heavier at Severe caps the grade: C for one, D for more.
SCORING_KEY = "_scoring"
SCORING = {"size_reference_elements": 100000.0, "size_factor_max": 4.0,
           "cap_weight": 4.0}
# Wrong Workset rules, overridable under "_workset_rules". by_category_name
# (walls off the workset named for walls) is off: a stair-core model keeps its
# walls on the stairs workset on purpose (2026-12-25: 813 false hits).
WORKSET_KEY = "_workset_rules"
WORKSET_RULES = {"by_category_name": False}
# Which warnings count as critical, by Revit's own failure name
# ("<BuiltInFailures class>.<property>", the same in every language; "Class.*" = all
# of a class). Revit gives every warning one severity, so the list is curated:
# overridable under "_critical_warnings" in model_auditor_thresholds.json.
CRITICAL_KEY = "_critical_warnings"
CRITICAL_WARNINGS = {
    "include": ["OverlapFailures.*", "RoomFailures.*",
                "JoinElementsFailures.JoiningDisjointWarn",
                "OpeningFailures.OpeningRectDoesnotCutHost"],
    # DuplicateInstances has its own metric; the other two are drafting noise.
    "exclude": ["OverlapFailures.DuplicateInstances", "OverlapFailures.CurvesOverlap",
                "OverlapFailures.WallRoomSeparationOverlap"],
}
_CAP_ONE = 74.9         # top of grade C
_CAP_MANY = 59.9        # top of grade D

_load_metric_config()


# ── STATUS COLOURS — three T3 token families, never a hand-mixed gradient ──
# The six status names carry the detail; the colour only has to say "fine /
# look at this / act now". Painting them from T3.Success/Warning/Danger keeps
# the table, the score badge and the legend strip above the table in step —
# they used to drift because the legend read the stylesheet while the rows
# were painted from hardcoded hexes.
# ============================================================================
_STATUS_TOKENS = OrderedDict([
    ("Good",       ("T3.Success.Fill", "T3.Success.Text")),
    ("Acceptable", ("T3.Success.Fill", "T3.Success.Text")),
    ("Warning",    ("T3.Warning.Fill", "T3.Warning.Text")),
    ("Concerning", ("T3.Warning.Fill", "T3.Warning.Text")),
    ("Critical",   ("T3.Danger.Fill",  "T3.Danger.Text")),
    ("Severe",     ("T3.Danger.Fill",  "T3.Danger.Text")),
])
# Ordered from best to worst; index N is the status for value <= thresholds[N].
_STATUS_ORDER = list(_STATUS_TOKENS)
_NOT_MEASURED = "Not measured"
_STATUS_ATTENTION = ("Warning", "Concerning", "Critical", "Severe")

# Tên họ màu cho DataTrigger trong XAML. Pill của bảng và của danh sách
# khuyến nghị tô màu qua chuỗi này chứ không nhận Brush qua binding: dưới
# PythonNet, Brush đặt trên thuộc tính của một đối tượng Python không đi qua
# được binding tới Background/Foreground (chuỗi thì đi qua được), nên pill
# hiện ra chữ mà không có nền.
_STATUS_SEVERITY = OrderedDict([
    ("Good",       "Success"),
    ("Acceptable", "Success"),
    ("Warning",    "Warning"),
    ("Concerning", "Warning"),
    ("Critical",   "Danger"),
    ("Severe",     "Danger"),
])

_GRADE_TOKENS = {
    "A": ("T3.Success.Fill", "T3.Success.Text"),
    "B": ("T3.Success.Fill", "T3.Success.Text"),
    "C": ("T3.Warning.Fill", "T3.Warning.Text"),
    "D": ("T3.Danger.Fill",  "T3.Danger.Text"),
    "F": ("T3.Danger.Fill",  "T3.Danger.Text"),
}


def _status_for(value, thresholds):
    """Map a metric value onto one of the six status names."""
    for idx, limit in enumerate(thresholds):
        if value <= limit:
            return _STATUS_ORDER[idx]
    return _STATUS_ORDER[-1]


# ── SCORE — pure functions (no Revit, no WPF); lite_guard/test_model_auditor.py ──
def _size_factor(element_count):
    """Multiplier for the limits of the "scales" metrics; 1.0 when unknown."""
    try:
        factor = float(element_count) / SCORING["size_reference_elements"]
    except (TypeError, ValueError, ZeroDivisionError):
        return 1.0
    return round(max(1.0, min(factor, SCORING["size_factor_max"])), 2)


def _effective_thresholds(info, factor=1.0):
    """The five limits of a metric for this model size, as whole numbers."""
    limits = list(info["thresholds"])
    if not info.get("scales") or factor <= 1.0:
        return limits
    return [int(round(limit * factor)) for limit in limits]


def _metric_score(value, thresholds):
    """0-100 for one metric: 100 up to the Good limit, then a straight line
    through 80/60/40/20 at the next limits and on to 0 one band past the last.
    Continuous, so 101 warnings no longer score 20 points under 100."""
    limits = [float(t) for t in thresholds]
    value = float(value)
    if value <= limits[0]:
        return 100.0
    for idx in range(1, len(limits)):
        lo, hi = limits[idx - 1], limits[idx]
        if value <= hi:
            top = 100.0 - 20.0 * (idx - 1)
            return top - 20.0 * (value - lo) / (hi - lo) if hi > lo else top - 20.0
    tail = (limits[-1] - limits[-2]) or 1.0
    return max(0.0, 20.0 - 20.0 * (value - limits[-1]) / tail)


def _health_score(results, factor=1.0):
    """(score, capped_by, measured) for a {metric: value or None} dict.

    A None is left out of both sides of the average. `capped_by` lists the
    labels of the heavy metrics at Severe that capped the score ([] = no cap):
    without it Warnings and CAD Imports both at Severe still averaged to a B.
    """
    total, weights, measured, severe = 0.0, 0.0, 0, []
    for key, value in results.items():
        info = METRIC_THRESHOLDS.get(key)
        if info is None or value is None:
            continue
        limits = _effective_thresholds(info, factor)
        weight = info.get("weight", 1)
        total += _metric_score(value, limits) * weight
        weights += weight
        measured += 1
        if weight >= SCORING["cap_weight"] and _status_for(value, limits) == "Severe":
            severe.append(info["label"])
    score = total / weights if weights else 0.0
    cap = _CAP_MANY if len(severe) > 1 else _CAP_ONE
    if severe and score > cap:
        score = cap
    else:
        severe = []
    return round(score, 1), severe, measured


def _grade_for(score):
    """(letter, word) of a score."""
    for floor, grade, word in ((90, "A", "Excellent"), (75, "B", "Good"),
                               (60, "C", "Fair"), (40, "D", "Poor")):
        if score >= floor:
            return grade, word
    return "F", "Critical"


def _health_verdict(crit_severe, warn_concern, capped_by=()):
    """Last sentence of the summary line."""
    if capped_by:
        return "Grade capped: {} is Severe.".format(" and ".join(capped_by))
    if crit_severe:
        return "Immediate attention needed."
    if warn_concern:
        return "No critical issue; review the warnings below."
    return "Model is in good shape."


# Revit's "identical instances in the same place" failure
# (BuiltInFailures.OverlapFailures.DuplicateInstances; same in Revit 2026 as read
# 2026-12-25). The description text is translated, the id is not.
_DUPLICATE_FAILURE_GUID = "b4176cef-6086-45a8-a066-c3fd424c9412"


def _is_duplicate_warning(warning):
    try:
        return (str(warning.GetFailureDefinitionId().Guid).lower()
                == _DUPLICATE_FAILURE_GUID)
    except Exception:       # no id to read: fall back to the English text
        desc = warning.GetDescriptionText().lower()
        return "identical instances" in desc and "same place" in desc


_FAILURE_NAMES = {}     # guid -> "Class.Property"; Revit's list, read once per session


def _failure_names():
    """Names of Revit's ~2,500 built-in failures by guid (80 ms in Revit 2026)."""
    if _FAILURE_NAMES:
        return _FAILURE_NAMES
    try:
        import clr
        from System.Reflection import BindingFlags
        flags = BindingFlags.Public | BindingFlags.Static
        for group in clr.GetClrType(BuiltInFailures).GetNestedTypes():
            for prop in group.GetProperties(flags):
                try:
                    guid = str(prop.GetValue(None, None).Guid).lower()
                    _FAILURE_NAMES[guid] = "{}.{}".format(group.Name, prop.Name)
                except Exception:
                    continue
    except Exception:
        logger.debug(traceback.format_exc())
    return _FAILURE_NAMES


def _name_matches(name, patterns):
    group = name.split(".", 1)[0]
    return any(p == name or p == group + ".*" for p in patterns)


def _is_critical_warning(warning, names, rules=None):
    """True for a warning on the curated list; `names` = _failure_names()."""
    rules = CRITICAL_WARNINGS if rules is None else rules
    try:
        name = names.get(str(warning.GetFailureDefinitionId().Guid).lower())
    except Exception:
        return False
    if not name or _name_matches(name, rules.get("exclude", ())):
        return False
    return _name_matches(name, rules.get("include", ()))


def _record_run(history, record):
    """(history with this run, the run to compare it with).

    The dashboard runs on every open: a run that measured the same as the
    last one replaces it, so the trend stays "since the model last changed"
    and 50 opens do not push the real history out of the file."""
    history = list(history or [])
    same = ("score", "metrics", "size_factor")
    if history and all(history[-1].get(k) == record.get(k) for k in same) \
            and history[-1].get("metrics") is not None:
        history[-1] = record
    else:
        history.append(record)
    previous = history[-2] if len(history) > 1 else None
    return history[-50:], previous


def _trend_text(score, previous):
    """('Up 3.2 vs 2026-12-20', 'up' | 'down' | 'same' | 'none')."""
    if not previous or previous.get("score") is None:
        return "No previous run to compare", "none"
    when = str(previous.get("timestamp") or "")[:10] or "last run"
    delta = round(score - previous["score"], 1)
    if delta > 0:
        return "Up {} vs {}".format(delta, when), "up"
    if delta < 0:
        return "Down {} vs {}".format(abs(delta), when), "down"
    return "No change vs {}".format(when), "same"


def _model_key(doc):
    """What tells two models apart: the central / cloud path, else the file path."""
    try:
        if doc.IsWorkshared:
            from Autodesk.Revit.DB import ModelPathUtils
            central = ModelPathUtils.ConvertModelPathToUserVisiblePath(
                doc.GetWorksharingCentralModelPath())
            if central:
                return central
    except Exception:
        pass
    return doc.PathName or doc.Title


def _health_csv_rows(summary, rows):
    """The Health CSV: what was audited and how it scored, then one line per metric."""
    out = [["Model", summary.get("model", "")],
           ["Analyzed", summary.get("timestamp", "")],
           ["Score", summary.get("score", "")],
           ["Grade", summary.get("grade", "")],
           ["RAG", summary.get("rag", "")],
           ["Metrics scored", "{} of {}".format(summary.get("measured", ""),
                                               summary.get("total", ""))],
           ["Model elements", summary.get("elements", "")],
           ["Volume limits multiplied by", summary.get("size_factor", "")],
           ["Grade capped by", ", ".join(summary.get("capped_by") or []) or "-"],
           [],
           ["Metric", "Value", "Status", "Points (0-100)", "Weight",
            "Good up to", "Severe above", "Recommendation"]]
    for row in rows:
        limits = getattr(row, "limits", None) or []
        out.append([getattr(row, "label", ""), getattr(row, "value_display", ""),
                    getattr(row, "status", ""), getattr(row, "points", ""),
                    getattr(row, "weight", ""),
                    limits[0] if limits else "", limits[-1] if limits else "",
                    getattr(row, "recommendation", "")])
    return out


# ── THRESHOLD BANDS — cột THRESHOLDS của bảng Health ──
# Năm ngưỡng cắt ra sáu dải (Good … Severe) theo đúng luật của _status_for:
# dải N chứa mọi giá trị <= thresholds[N] và > thresholds[N-1]. Trước đây cột
# chỉ in "100 | 250 | 500 | 750 | 1000" — người dùng không biết số nào là ranh
# giới của dải nào, cũng không biết giá trị hiện tại nằm đâu. Hàm dưới đây là
# logic thuần (không Revit, không WPF) để lite_guard/test_model_auditor.py kiểm được.

def _fmt_number(value):
    """Full-precision number for sentences: 1000 -> '1,000', 312.5 -> '312.5'."""
    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)
    if num.is_integer():
        return "{:,}".format(int(num))
    return "{:,g}".format(num)


def _fmt_tick(value):
    """Short cut-off label that fits a 32px tick slot (at most 5 characters):
    1000 -> '1000', 25000 -> '25k', 12500 -> '12.5k', 312.5 -> '312.5'."""
    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(num) >= 10000:
        return "{:g}k".format(num / 1000.0)
    if num.is_integer():
        return str(int(num))
    return "{:g}".format(num)


def _threshold_bands(value, thresholds, unit=""):
    """Describe where `value` sits among the six health bands.

    Returns a dict:
      index    -- band of the value, 0 (Good) .. 5 (Severe); same as _status_for
      status   -- that band's name
      ticks    -- the five cut-offs as short labels, for the tick slots
      bands    -- [(name, range text)] for all six bands, best to worst
      summary  -- one line: 'Good ≤ 100 · … · Severe > 1,000 MB'
      tooltip  -- every band in words + which one the current value is in
    """
    status = _status_for(value, thresholds)
    index = _STATUS_ORDER.index(status)
    suffix = " " + unit if unit else ""
    cuts = list(thresholds)

    bands = []
    short = []
    for idx, name in enumerate(_STATUS_ORDER):
        if idx == 0:
            hi = cuts[0]
            text = "0" if float(hi) <= 0 else "up to " + _fmt_number(hi)
            short.append("{} ≤ {}".format(name, _fmt_number(hi)))
        elif idx < len(cuts):
            lo, hi = cuts[idx - 1], cuts[idx]
            if float(hi) <= float(lo):
                # A hand-edited config can repeat a limit; the band is then empty.
                text = "not used (same limit as {})".format(_STATUS_ORDER[idx - 1])
            else:
                text = "over {} up to {}".format(_fmt_number(lo), _fmt_number(hi))
            short.append("{} ≤ {}".format(name, _fmt_number(hi)))
        else:
            text = "over " + _fmt_number(cuts[-1])
            short.append("{} > {}".format(name, _fmt_number(cuts[-1])))
        if not text.startswith("not used"):
            text += suffix
        bands.append((name, text))

    lines = ["Health bands, best to worst:"]
    for idx, (name, text) in enumerate(bands):
        lines.append("{}: {}{}".format(name, text, "   (current)" if idx == index else ""))
    lines.append("")
    lines.append("Current {}{} is in {} ({}).".format(
        _fmt_number(value), suffix, status, bands[index][1]))

    return {
        "index": index,
        "status": status,
        "ticks": [_fmt_tick(cut) for cut in cuts],
        "bands": bands,
        "summary": " · ".join(short) + suffix,
        "tooltip": "\n".join(lines),
    }


def _over_limit(value, thresholds, unit=""):
    """OVER LIMIT cell: how far `value` is above the Acceptable limit.

    The Acceptable band ends at thresholds[1]; anything above it is a
    Warning or worse (_STATUS_ATTENTION). Returns (display, tooltip):
    '+60' / '+62.5 MB' for a problem row, an em dash for a row within the
    limit — the number tells the user how much to remove, not just that
    something is wrong.
    """
    limit = thresholds[1]
    suffix = " " + unit if unit else ""
    if _status_for(value, thresholds) not in _STATUS_ATTENTION:
        return "—", "Within the Acceptable limit ({}{} or less).".format(
            _fmt_number(limit), suffix)
    over = value - limit
    if isinstance(over, float):
        over = round(over, 2)
    return ("+{}{}".format(_fmt_number(over), suffix),
            "{}{} above the Acceptable limit of {}{} — reduce it to {}{} or "
            "less to get back to Acceptable.".format(
                _fmt_number(over), suffix, _fmt_number(limit), suffix,
                _fmt_number(limit), suffix))


def _rag_status(score):
    """Red/Amber/Green classification matching Autodesk Model Analytics'
    health-check indicators. Returns (label, fill token, text token)."""
    if score >= 75:
        return "Green", "T3.Success.Fill", "T3.Success.Text"
    elif score >= 40:
        return "Amber", "T3.Warning.Fill", "T3.Warning.Text"
    return "Red", "T3.Danger.Fill", "T3.Danger.Text"


def _history_name(file_name, model_key):
    """'<file name>-<8 hex of the model path>': two models that share a file
    name (a copy in another project folder) no longer share one trend."""
    import hashlib
    safe = re.sub(r'[^A-Za-z0-9_.-]', '_', file_name or '') or "UnsavedProject"
    digest = hashlib.sha1((model_key or '').lower().encode('utf-8')).hexdigest()[:8]
    return safe, "{}-{}".format(safe, digest)


def _history_file_for_doc(doc):
    name = os.path.basename(doc.PathName) if doc.PathName else doc.Title
    safe, keyed = _history_name(name, _model_key(doc))
    hist_dir = _history_dir()
    if not os.path.isdir(hist_dir):
        try:
            os.makedirs(hist_dir)
        except Exception:
            pass
    path = os.path.join(hist_dir, keyed + '.json')
    # One-time carry-over from the file-name-only history (before 2026-12-25),
    # so "vs last run" keeps working. The old file is left untouched.
    if not os.path.isfile(path):
        for old in (os.path.join(hist_dir, safe + '.json'),
                    os.path.join(_LEGACY_HISTORY_DIR, safe + '.json')):
            if os.path.isfile(old):
                try:
                    import shutil
                    shutil.copyfile(old, path)
                except Exception:
                    pass
                break
    return path


def _load_history(doc):
    path = _history_file_for_doc(doc)
    if not os.path.isfile(path):
        return []
    try:
        with codecs.open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return []


def _append_history(doc, record):
    """Store a health run (last 50 kept); returns (history, run to compare with)."""
    history, previous = _record_run(_load_history(doc), record)
    try:
        with codecs.open(_history_file_for_doc(doc), 'w', encoding='utf-8') as f:
            json.dump(history, f, indent=2)
    except Exception:
        pass
    return history, previous


# ── MODEL HEALTH ANALYZER ──
# Workset rules read the workset NAMES: a project names them its own way.
WORKSET_LINK_WORDS = ("link",)
WORKSET_DATUM_WORDS = ("grid", "level")
# (BuiltInCategory, kind, words a workset for that category has in its name)
WORKSET_CATEGORIES = (
    ("OST_Grids", "datum", ()), ("OST_Levels", "datum", ()),
    ("OST_Walls", "model", ("wall",)), ("OST_Floors", "model", ("floor", "slab")),
    ("OST_Roofs", "model", ("roof",)), ("OST_Ceilings", "model", ("ceiling",)),
    ("OST_Doors", "model", ("door",)), ("OST_Windows", "model", ("window",)),
    ("OST_Stairs", "model", ("stair",)), ("OST_StairsRailing", "model", ("railing",)),
    ("OST_Ramps", "model", ("ramp",)), ("OST_Rooms", "model", ("room",)),
    ("OST_Furniture", "model", ("furni",)), ("OST_Columns", "model", ("column",)),
    ("OST_StructuralColumns", "model", ("column", "structur")),
    ("OST_StructuralFraming", "model", ("framing", "beam", "structur")),
    ("OST_StructuralFoundation", "model", ("foundation", "structur")),
    ("OST_GenericModel", "model", ()), ("OST_Casework", "model", ()),
    ("OST_PlumbingFixtures", "model", ()), ("OST_SpecialityEquipment", "model", ()),
)


def _has_word(name, words):
    name = (name or "").lower()
    return any(word in name for word in words)


def _workset_fault(kind, words, workset, all_worksets):
    """Why an element is on the wrong workset, or None.

    A rule only applies when the project has the workset it points to: with no
    "link" workset at all, a link cannot be on the wrong one.
    """
    on_link = _has_word(workset, WORKSET_LINK_WORDS)
    on_datum = _has_word(workset, WORKSET_DATUM_WORDS)
    if kind == "link":
        if not on_link and any(_has_word(n, WORKSET_LINK_WORDS) for n in all_worksets):
            return "Link is not on a link workset"
        return None
    if kind == "datum":
        if not on_datum and any(_has_word(n, WORKSET_DATUM_WORDS) for n in all_worksets):
            return "Grid or level is not on the levels and grids workset"
        return None
    if on_link:
        return "Model element is on a link workset"
    if on_datum:
        return "Model element is on the levels and grids workset"
    if WORKSET_RULES["by_category_name"] and words and not _has_word(workset, words) and any(
            _has_word(n, words) and not _has_word(n, WORKSET_LINK_WORDS)
            for n in all_worksets):
        return "Is on another workset than the one named for its category"
    return None


REVIEW_VIEW_NAME = "T3Lab Warning Review"


def _box_around(boxes, pad=3.0):
    """One (min, max) around every box, padded (feet); None when none has geometry."""
    boxes = [b for b in boxes if b]
    if not boxes:
        return None
    low = tuple(min(b[0][i] for b in boxes) - pad for i in range(3))
    high = tuple(max(b[1][i] for b in boxes) + pad for i in range(3))
    return low, high


_WARNING_KINDS = {"critical": ("Critical", "Danger", 0),
                  "duplicate": ("Duplicate", "Warning", 1)}


def _warning_kind(kind):
    """(pill text, T3.StatusPill severity, sort rank) of a warning type."""
    return _WARNING_KINDS.get(kind, ("Review", "", 2))


def _warning_summary(rows):
    """One line above the Warnings table: totals by kind."""
    if not rows:
        return "No warnings in this model."
    by_kind = defaultdict(int)
    for row in rows:
        by_kind[row.StatusText] += row.count
    return "{} warnings in {} types  \u00b7  {} critical  \u00b7  {} duplicate  \u00b7  {} to review".format(
        sum(by_kind.values()), len(rows), by_kind["Critical"], by_kind["Duplicate"],
        by_kind["Review"])


def _purge_summary(rows, top=4):
    """One line above the Smart Purge table: the biggest categories."""
    if not rows:
        return "Nothing unused found."
    counts = defaultdict(int)
    for row in rows:
        counts[str(row.get("category") or "Other")] += 1
    ranked = sorted(counts.items(), key=lambda item: (-item[1], item[0]))
    parts = ["{} {}".format(name, n) for name, n in ranked[:top]]
    if len(ranked) > top:
        parts.append("{} more categories".format(len(ranked) - top))
    return "{} unused items  \u00b7  ".format(len(rows)) + "  \u00b7  ".join(parts)


def _duplicates_to_delete(warnings_ids):
    """(ids to delete, number of places) for overlap warnings given as id lists.

    Warnings that share an element are one stack: keeping the first of each pair on
    its own would delete all of A, B, C for the pairs AB, BC, CA.
    """
    parent, order = {}, OrderedDict()

    def root(key):
        while parent[key] != key:
            parent[key] = parent[parent[key]]
            key = parent[key]
        return key

    for ids in warnings_ids:
        keys = [_eid_int(eid) for eid in ids]
        for key, eid in zip(keys, ids):
            parent.setdefault(key, key)
            order.setdefault(key, eid)
        for key in keys[1:]:
            parent[root(key)] = root(keys[0])
    kept, doomed = {}, []
    for key, eid in order.items():
        stack = root(key)
        if stack in kept:
            kept[stack] += 1
            doomed.append(eid)
        else:
            kept[stack] = 1
    return doomed, sum(1 for size in kept.values() if size > 1)


class ModelHealthAnalyzer(object):
    """Collects the 17 health metrics with one pass per Revit class.

    Each collection is fetched once and shared between the metrics that need
    it. ImportInstance used to be walked three times (CAD imports, CAD links,
    unpinned links), RevitLinkInstance twice, View twice and GetWarnings()
    twice; on a large model those repeat passes dominated the run.
    """

    def __init__(self, doc):
        self.doc = doc
        self.metrics = OrderedDict()
        self.element_ids = {}
        self.not_applicable = {}    # metric -> why it does not apply to this model
        self.element_count = None   # model size, for _size_factor
        self._cache = {}

    # ── shared collections ───────────────────────────────────────────────
    def _of_class(self, cls):
        """Full elements of `cls`, collected once per analyze() run.

        Only for metrics that must read a property off each element. Anything
        that just needs a count and a selection list uses _ids_of_class(),
        which never builds the managed wrappers.
        """
        key = cls.__name__
        if key not in self._cache:
            self._cache[key] = list(
                FilteredElementCollector(self.doc)
                .OfClass(cls).WhereElementIsNotElementType())
        return self._cache[key]

    def _ids_of_class(self, cls, category=None, view_specific=False):
        """Element ids only — Revit answers from its own index and never
        marshals Element objects into Python. This is the cheap path and most
        metrics are on it: they need a number and a list to select, nothing
        that has to be read off the element itself."""
        col = FilteredElementCollector(self.doc)
        if category is not None:
            col = col.OfCategory(category)
        col = col.OfClass(cls).WhereElementIsNotElementType()
        if view_specific:
            # Owned by a view = "not owned by no view" (inverted filter).
            col = col.WherePasses(ElementOwnerViewFilter(ElementId.InvalidElementId, True))
        return list(col.ToElementIds())

    def _warning_list(self):
        if "warnings" not in self._cache:
            found = self.doc.GetWarnings()
            self._cache["warnings"] = list(found) if found else []
        return self._cache["warnings"]

    def _record(self, key, elements):
        """Store a metric and the element ids behind it in one step.

        The ElementId objects are kept as they come off the element: converting
        each one to an int here cost an extra interop call per element across a
        dozen metrics, and 'Select in model' needs ElementIds back anyway.

        The count comes from the ids actually captured, so a dead element whose
        Id cannot be read is left out of both — otherwise the metric would
        claim rows that 'Select in model' has no ids for.
        """
        ids = []
        for el in elements:
            try:
                if el is not None:
                    ids.append(el.Id)
            except Exception:
                continue
        self._record_ids(key, ids)

    def _record_ids(self, key, ids):
        """Store a metric straight from a list of ElementIds."""
        ids = list(ids)
        self.metrics[key] = len(ids)
        self.element_ids[key] = ids

    # ── driver ───────────────────────────────────────────────────────────
    def analyze(self, progress_callback=None, cancel_check=None):
        self._cache = {}
        self.metrics = OrderedDict()
        self.element_ids = {}
        self.not_applicable = {}
        self.element_count = None
        steps = [
            (self._model_size, "Measuring model size"),
            (self._file_size, "Calculating file size"),
            (self._warnings, "Collecting warnings"),
            (self._critical_warnings, "Rating warnings"),
            (self._imports_and_links, "Scanning CAD imports and links"),
            (self._in_place_families, "Scanning in-place families"),
            (self._revit_links, "Scanning Revit links"),
            (self._worksets, "Scanning worksets"),
            (self._views_and_sheets, "Scanning views and sheets"),
            (self._groups, "Scanning groups"),
            (self._design_options, "Scanning design options"),
            (self._reference_planes, "Scanning reference planes"),
            (self._detail_lines, "Scanning detail lines"),
            (self._filled_regions, "Scanning filled regions"),
            (self._unplaced_rooms, "Scanning unplaced rooms"),
            (self._duplicate_elements, "Scanning duplicate elements"),
        ]

        total = len(steps)
        for idx, (step, name) in enumerate(steps):
            if cancel_check and cancel_check():
                break
            if progress_callback:
                progress_callback(int((idx / float(total)) * 100), name)
            try:
                step()
            except Exception as ex:
                logger.debug("Health metric '%s' failed: %s", name, ex)

        # None = not measured (cancelled, or the step raised). A 0 here would score
        # as a perfect result.
        for key in METRIC_THRESHOLDS:
            self.metrics.setdefault(key, None)

        # Drop the shared collections. Only the ElementIds are worth keeping
        # between runs; holding the Element objects would pin every wrapper the
        # scan touched for as long as the window stays open.
        self._cache = {}

        if progress_callback:
            progress_callback(100, "Done")
        return self.metrics

    # ── metrics ──────────────────────────────────────────────────────────
    def _file_size(self):
        path = self.doc.PathName
        self.metrics["file_size_mb"] = (
            round(os.path.getsize(path) / (1024.0 * 1024.0), 1)
            if path and os.path.exists(path) else None)     # unsaved or cloud model

    def _model_size(self):
        """Element count (native, no wrappers): scales the volume limits."""
        self.element_count = (FilteredElementCollector(self.doc)
                              .WhereElementIsNotElementType().GetElementCount())

    def _warnings(self):
        """Every warning but the duplicate-instance ones, which have their own
        metric: counted in both, one stack of copies cost points twice."""
        self.metrics["warnings"] = len(
            [w for w in self._warning_list() if not _is_duplicate_warning(w)])

    def _critical_warnings(self):
        names = _failure_names()
        if not names:
            self.metrics["critical_warnings"] = None
            self.not_applicable["critical_warnings"] = (
                "Revit's failure list could not be read.")
            return
        ids, count = OrderedDict(), 0
        for warning in self._warning_list():
            if not _is_critical_warning(warning, names):
                continue
            count += 1
            try:
                for eid in warning.GetFailingElements():
                    ids[_eid_int(eid)] = eid
            except Exception:
                pass
        self.metrics["critical_warnings"] = count
        self.element_ids["critical_warnings"] = list(ids.values())

    def _imports_and_links(self):
        """CAD imports, CAD links and unpinned links share one collector pass."""
        imports, cad_links, unpinned = [], [], []
        for inst in self._of_class(ImportInstance):
            try:
                if inst.IsLinked:
                    cad_links.append(inst)
                    if not inst.Pinned:
                        unpinned.append(inst)
                elif not getattr(inst, 'ViewSpecific', False):
                    # "Current view only" imports are a legitimate underlay
                    # (owner, 2026-12-25): only a CAD file imported into the
                    # model itself counts.
                    imports.append(inst)
            except Exception:
                continue
        for link in self._of_class(RevitLinkInstance):
            try:
                if not link.Pinned:
                    unpinned.append(link)
            except Exception:
                continue
        self._record("cad_imports", imports)
        self._record("cad_links", cad_links)
        self._record("linked_dwg_not_pinned", unpinned)

    def _in_place_families(self):
        """In-place instances, asked for by family symbol.

        The obvious version — walk every FamilyInstance and test
        `fi.Symbol.Family.IsInPlace` — is the single most expensive thing this
        class used to do: three interop hops on what is often the largest
        collection in the model, just to find a handful of elements.

        Families are few (hundreds at most), so the in-place ones are found
        first, then Revit is asked directly for their instances through
        FamilyInstanceFilter. A model with no in-place families — the normal
        case — never touches the instance table at all.
        """
        try:
            symbol_ids = []
            for family in (FilteredElementCollector(self.doc)
                           .OfClass(Family).ToElements()):
                try:
                    if family.IsInPlace:
                        symbol_ids.extend(family.GetFamilySymbolIds())
                except Exception:
                    continue

            if not symbol_ids:
                # Nothing in-place: the instance table is never touched.
                self._record_ids("in_place_families", [])
                return

            ids = []
            for symbol_id in symbol_ids:
                ids.extend(FilteredElementCollector(self.doc)
                           .WherePasses(FamilyInstanceFilter(self.doc, symbol_id))
                           .ToElementIds())
            self._record_ids("in_place_families", ids)
        except Exception as ex:
            logger.debug("In-place family scan fell back to the slow path: %s", ex)
            self._record("in_place_families", [
                fi for fi in self._of_class(FamilyInstance)
                if self._is_in_place(fi)])

    @staticmethod
    def _is_in_place(family_instance):
        try:
            symbol = family_instance.Symbol
            return bool(symbol and symbol.Family and symbol.Family.IsInPlace)
        except Exception:
            return False

    def _revit_links(self):
        # Reuses the cached elements rather than asking for ids: links are few,
        # and _imports_and_links has to read .Pinned off them anyway. Taking
        # the id path here would query RevitLinkInstance a second time.
        links = self._of_class(RevitLinkInstance)
        self._record("rvt_links", links)
        try:    # one linked file placed 12 times is one link to load, not 12
            self.metrics["rvt_links"] = len(set(_eid_int(link.GetTypeId()) for link in links))
        except Exception:
            pass

    def _worksets(self):
        if not self.doc.IsWorkshared:
            # None, not 0: a perfect score for a check that cannot apply.
            self.metrics["worksets"] = None
            self.not_applicable["worksets"] = "This model is not workshared."
            return
        # Elements on the wrong workset, not how many worksets there are
        # (owner, 2026-12-25: 46 well-named worksets scored Critical).
        names = self._user_worksets()
        all_names = list(names.values())
        wrong = []
        for element, kind, words in self._workset_candidates():
            try:
                name = names.get(_eid_int(element.WorksetId))
            except Exception:
                continue
            if name and _workset_fault(kind, words, name, all_names):
                wrong.append(element)
        self._record("worksets", wrong)

    def _user_worksets(self):
        """{workset id: name} of the user worksets."""
        from Autodesk.Revit.DB import FilteredWorksetCollector, WorksetKind
        # WorksetId has no .Value: _eid_int falls back to the int it does have.
        return dict((_eid_int(w.Id), w.Name) for w in
                    FilteredWorksetCollector(self.doc).OfKind(WorksetKind.UserWorkset).ToWorksets())

    def _workset_candidates(self):
        """(element, kind, category words) for every element the rules look at."""
        for inst in self._of_class(RevitLinkInstance):
            yield inst, "link", ()
        for inst in self._of_class(ImportInstance):
            try:
                linked = inst.IsLinked and not getattr(inst, 'ViewSpecific', False)
            except Exception:
                linked = False
            if linked:
                yield inst, "link", ()
        for bic_name, kind, words in WORKSET_CATEGORIES:
            bic = getattr(BuiltInCategory, bic_name, None)   # some are missing in old Revit
            if bic is None:
                continue
            for element in (FilteredElementCollector(self.doc).OfCategory(bic)
                            .WhereElementIsNotElementType()):
                yield element, kind, words

    # ViewType names that are not views a user makes and can delete: schedules
    # (a title block's revision schedule is one), legends, browsers.
    NOT_A_VIEW = frozenset(("Internal", "Undefined", "Schedule", "ColumnSchedule",
                            "PanelSchedule", "Legend", "DrawingSheet", "Report",
                            "ProjectBrowser", "SystemBrowser"))

    def _views_and_sheets(self):
        """ViewSheet derives from View, so one View pass covers both metrics."""
        views, sheets = [], []
        for v in self._of_class(View):
            try:
                if isinstance(v, ViewSheet):
                    sheets.append(v)
                elif not v.IsTemplate and str(v.ViewType) not in self.NOT_A_VIEW:
                    views.append(v)
            except Exception:
                continue
        self._record("views", views)
        self._record("sheets", sheets)

    def _groups(self):
        """Problem groups only: a type never placed, a group inside a group.

        A placed group is correct use and costs no score (2026-12-25: 272
        placed groups of 92 types scored Critical on the plain count).
        """
        unused = [t for t in self._of_class(GroupType) if t.Groups.Size == 0]
        nested = [g for g in self._of_class(Group)
                  if _eid_int(getattr(g, 'GroupId', None)) > 0]
        self._record("groups", unused + nested)

    def _design_options(self):
        self._record_ids("design_options", self._ids_of_class(DesignOption))

    def _reference_planes(self):
        """Unnamed planes only: a named one is in use on purpose."""
        self._record("reference_planes", [
            plane for plane in self._of_class(ReferencePlane)
            if self._is_unnamed_plane(plane)])

    @staticmethod
    def _is_unnamed_plane(plane):
        """Name parameter empty (read in Revit 2026: .Name then says "Reference
        Plane", in Revit's language). Unreadable counts as unnamed."""
        try:
            param = plane.get_Parameter(BuiltInParameter.DATUM_TEXT)
            return param is None or not param.AsString()
        except Exception:
            return True

    def _detail_lines(self):
        """Detail lines (view-specific); model lines are geometry, not drafting.

        Revit does the category filtering natively here. The old code pulled
        every CurveElement in the model into Python and read `.Category.Name`
        on each one — two interop calls per element, on the category that is
        usually the most numerous in a drafting-heavy model.
        """
        try:
            ids = self._ids_of_class(CurveElement, BuiltInCategory.OST_Lines,
                                     view_specific=True)
        except Exception as ex:
            logger.debug("Detail lines counted with model lines: %s", ex)
            ids = self._ids_of_class(CurveElement, BuiltInCategory.OST_Lines)
        self._record_ids("detail_lines", ids)

    def _filled_regions(self):
        self._record_ids("filled_regions", self._ids_of_class(FilledRegion))

    def _unplaced_rooms(self):
        col = (FilteredElementCollector(self.doc)
               .OfCategory(BuiltInCategory.OST_Rooms)
               .WhereElementIsNotElementType())
        self._record("rooms_unplaced", [rm for rm in col if self._room_has_no_area(rm)])

    @staticmethod
    def _room_has_no_area(room):
        """Unplaced (no Location), or placed but not enclosed / redundant (Area 0)."""
        if room.Location is None:
            return True
        try:
            return room.Area <= 0
        except Exception:
            return False

    def _duplicate_elements(self):
        """The copies to remove: a stack of 3 counts 2, a pair counts 1."""
        stacks = []
        for warning in self._warning_list():
            try:
                if not _is_duplicate_warning(warning):
                    continue
                ids = []
                for getter in (warning.GetFailingElements, warning.GetAdditionalElements):
                    ids.extend(getter() or [])
                stacks.append(ids)
            except Exception:
                continue
        extra, _places = _duplicates_to_delete(stacks)
        self._record_ids("duplicate_elements", extra)     # ElementIds, for Select


# ── COMPLIANCE CHECKER RULE ENGINE ──
class SilenceOutput(object):
    def __enter__(self):
        self._old_out = sys.stdout
        self._old_err = sys.stderr
        class NullWriter(object):
            def write(self, *args, **kwargs): pass
            def flush(self, *args, **kwargs): pass
        sys.stdout = NullWriter()
        sys.stderr = NullWriter()
        return self
    def __exit__(self, et, ev, tb):
        sys.stdout = self._old_out
        sys.stderr = self._old_err

# ── UTILITIES ──
class GridRow(object):
    def __init__(self, **kwargs):
        for k, v in kwargs.items():
            setattr(self, k, v)
    def get(self, key, default=None):
        return getattr(self, key, default)
    def __getitem__(self, key):
        return getattr(self, key)
    def __setitem__(self, key, value):
        setattr(self, key, value)
    def __contains__(self, key):
        return hasattr(self, key)

# ── METRIC DETAIL WINDOW ──
_DETAIL_XAML = os.path.normpath(
    os.path.join(os.path.dirname(__file__), 'Tools', 'ModelAuditorDetail.xaml'))

# Naming an element costs three interop calls (GetElement, Name, Category.Name).
# A metric can hold tens of thousands of ids, so only this many are resolved —
# 'Select in Model' still reaches the whole set through "select everything".
_DETAIL_ROW_CAP = 1000


class MetricDetailWindow(T3WPFWindow):
    """The elements behind one health metric, pickable so they can be fixed.

    Opened from the Detail button on a metric row, or from a recommendation.
    Ids come in already collected by the health scan; this window is the only
    place that turns them into names, and only for the rows it shows.
    """

    def __init__(self, doc, uidoc, metric_key, element_ids, status, brushes):
        T3WPFWindow.__init__(self, _DETAIL_XAML)
        self.doc = doc
        self.uidoc = uidoc
        self.rows = []

        info = METRIC_THRESHOLDS.get(metric_key, {})
        label = info.get("label", metric_key)
        total = len(element_ids)

        self.txt_detail_title.Text = label
        self.txt_detail_subtitle.Text = "{} element{} behind this metric".format(
            total, "" if total == 1 else "s")
        self.txt_detail_status.Text = status or "--"
        self.txt_detail_recommendation.Text = info.get(
            "recommendation", "No recommendation recorded for this metric.")
        thresholds = info.get("thresholds")
        if thresholds:
            # Same band wording as the THRESHOLDS tooltip in the Health table.
            summary = _threshold_bands(0, thresholds, info.get("unit", ""))["summary"]
            self.txt_detail_thresholds.Text = (
                "Thresholds: " + summary +
                "   ·   Weight: {}/5".format(info.get("weight", 1)))

        fill, text = brushes
        if fill is not None:
            self.border_detail_status.Background = fill
        if text is not None:
            self.txt_detail_status.Foreground = text

        self.btn_detail_select.Click += self.on_select_in_model
        self.btn_detail_export.Click += self.on_export

        self._load(element_ids)

    # ------------------------------------------------------------------
    def _load(self, element_ids):
        shown = list(element_ids[:_DETAIL_ROW_CAP])
        self.hidden_ids = list(element_ids[_DETAIL_ROW_CAP:])

        for eid in shown:
            row = GridRow(eid=eid, id=_eid_int(eid),
                          category="Element", name="Unknown")
            try:
                el = self.doc.GetElement(eid)
                if el is not None:
                    row.name = el.Name or "Unnamed"
                    if el.Category:
                        row.category = el.Category.Name
            except Exception:
                pass
            row.is_selected = False
            self.rows.append(row)

        self._set_rows(self.dg_detail_elements, 'empty_detail_elements', self.rows)

        if self.hidden_ids:
            self.status_text.Text = (
                "Showing the first {} of {} elements. "
                "'Select in Model' with nothing ticked picks up all {}.".format(
                    len(shown), len(shown) + len(self.hidden_ids),
                    len(shown) + len(self.hidden_ids)))
        else:
            self.status_text.Text = "{} element{} listed.".format(
                len(shown), "" if len(shown) == 1 else "s")

    def _set_rows(self, control, empty_name, rows):
        rows = list(rows) if rows else []
        control.ItemsSource = to_items_source(rows) if rows else None
        placeholder = getattr(self, empty_name, None)
        if placeholder is not None:
            visibility = System.Windows.Visibility
            placeholder.Visibility = visibility.Collapsed if rows else visibility.Visible

    # ------------------------------------------------------------------
    def select_all_dg_detail_elements_clicked(self, sender, e):
        self.toggle_all_rows(self.dg_detail_elements, "is_selected", sender.IsChecked)

    def on_select_in_model(self, sender, e):
        picked = [row.eid for row in self.rows if row.get("is_selected", False)]
        scope = "ticked"
        if not picked:
            picked = [row.eid for row in self.rows] + self.hidden_ids
            scope = "all"

        if not picked:
            show_warning("There are no elements to select.", title="Metric Detail", owner=self)
            return

        try:
            self.uidoc.Selection.SetElementIds(_eid_list(picked))
            self.uidoc.ShowElements(_eid_list(picked))
        except Exception as ex:
            self.status_text.Text = "Could not select those elements."
            show_error("Could not select the elements:\n\n{}".format(ex),
                       title="Metric Detail", owner=self)
            return

        self.status_text.Text = "Selected {} {} element{} in the model.".format(
            len(picked), scope, "" if len(picked) == 1 else "s")
        self.Close()

    def on_export(self, sender, e):
        if not self.rows:
            show_warning("Nothing to export.", title="Metric Detail", owner=self)
            return
        filepath = forms.save_file(file_ext="csv", default_name="metric_elements.csv")
        if not filepath:
            return
        try:
            with _open_csv_write(filepath) as f:
                writer = csv.writer(f)
                writer.writerow(["Element ID", "Category", "Name"])
                for row in self.rows:
                    writer.writerow([_csv_cell(row.get("id", "")),
                                     _csv_cell(row.get("category", "")),
                                     _csv_cell(row.get("name", ""))])
                for eid in self.hidden_ids:
                    writer.writerow([_csv_cell(_eid_int(eid)), "", "(not listed)"])
            self.status_text.Text = "Exported to {}".format(os.path.basename(filepath))
        except Exception as ex:
            show_error("Export failed:\n\n{}".format(ex), title="Metric Detail", owner=self)


# ── MAIN AUDITOR WINDOW ──
class ModelAuditorWindow(T3WPFWindow):
    # Nút "Detail" nằm trong DataTemplate của bảng metric và của danh sách
    # khuyến nghị. Element do template sinh ra không có trong namescope của
    # window nên T3WPFWindow không nối được `Click=` cho chúng — bấm vào là
    # không có gì xảy ra. Bật cờ này để T3WPFWindow nối qua routed event.
    WIRE_TEMPLATED_CLICKS = True

    # Progress/Pause panel names consumed by T3WPFWindow
    PP_PANEL      = "ma_progress_panel"
    PP_BAR        = "progress_bar"
    PP_PAUSE      = "ma_btn_pause"
    PP_STOP       = "ma_btn_stop"
    PP_PAUSE_ICON = "ma_btn_pause_icon"
    PP_PAUSE_TEXT = "ma_btn_pause_label"
    PP_STATUS     = "status_text"
    PP_STOP_MSG   = u"Stopping… finishing current step"

    def __init__(self, script_dir, revit):
        T3WPFWindow.__init__(self, _XAML)
        self._script_dir = script_dir
        self._revit = revit
        self.doc = revit.ActiveUIDocument.Document if (revit and getattr(revit, 'ActiveUIDocument', None)) else None
        self.uidoc = revit.ActiveUIDocument if revit else None
        self._doc = self.doc
        self._uidoc = self.uidoc

        self.health_analyzer = ModelHealthAnalyzer(self.doc) if self.doc else None
        self.health_results = {}
        self.purge_items = []
        self._brush_cache = {}
        # Set once each tab has run its scan, so revisiting a tab that
        # legitimately found nothing does not rescan the whole model.
        self._warnings_loaded = False
        self._purge_scanned = False
        
        # Sidebar nav is wired via Click="on_sidebar_clicked" in XAML
        self.main_tab_control.SelectionChanged += self._on_main_tab_changed
        self._go_to_main_tab(0)

        # Hook button events
        # 1. Health tab
        self.btn_health_run.Click += self.on_health_run
        self.btn_health_export.Click += self.on_health_export

        # Progress Pause/Stop — wire footer buttons
        if getattr(self, "ma_btn_pause", None) is not None:
            self.ma_btn_pause.Click += self.pause_resume_clicked
        if getattr(self, "ma_btn_stop", None) is not None:
            self.ma_btn_stop.Click += self.stop_clicked

        # 2. Warnings tab
        self.btn_warning_reload.Click += self.on_warning_reload
        self.btn_warning_autofix.Click += self.on_warning_autofix
        self.btn_warning_export.Click += self.on_warning_export
        self.btn_warning_select_elements.Click += self.on_warning_select_elements
        self.btn_warning_show_3d.Click += self.on_warning_show_3d
        self.dg_warning_groups.MouseDoubleClick += self.on_warning_show_3d
        self.dg_warning_groups.SelectionChanged += self.on_warning_group_changed

        # 3. Smart Purge tab
        self.btn_smart_purge_run.Click += self.on_smart_purge_run

        # The health scan starts by itself, but only once the window has
        # actually painted: running it inline here would leave the user staring
        # at a frozen ribbon with no window and no progress bar. ContentRendered
        # fires after the first frame, so the dashboard is on screen with its
        # progress bar and Stop button live while the model is read.
        self.status_text.Text = "Starting model health analysis…"
        self.ContentRendered += self._on_first_render

    # ── WINDOW CONTROL ACTIONS ──
    # minimize_button_clicked / maximize_button_clicked / close_button_clicked
    # live in T3WPFWindow and are wired there by _wire_window_controls().
    # Re-declaring or re-binding them here makes every chrome click fire twice.
    # ========================================================================

    # Class-level defaults so a handler that runs before (or instead of)
    # __init__ finishing still finds the attribute.
    purge_items = ()
    health_results = {}
    _warnings_loaded = False
    _purge_scanned = False
    _brush_cache = {}

    # The three tabs, in sidebar order. Index is the TabControl index.
    _TABS = (
        ('btn_tab_health',  "Model Health — weighted score across 17 model metrics"),
        ('btn_tab_warning', "Warnings — group, inspect and resolve the Revit warning list"),
        ('btn_tab_purge', "Smart Purge — scan the model for unused items and delete them"),
    )
    _SIDEBAR_MAP = {name: idx for idx, (name, _) in enumerate(_TABS)}

    def _on_first_render(self, sender=None, e=None):
        """Run the health scan once, right after the window first paints."""
        try:
            self.ContentRendered -= self._on_first_render
        except Exception:
            pass
        if self.health_analyzer is None:
            self.status_text.Text = "No Revit project is open — nothing to analyse."
            return
        try:
            self.on_health_run(self.btn_health_run, None)
        except Exception as ex:
            # An exception thrown out of a WPF event handler takes the window
            # with it, and this one runs before the user has touched anything.
            self.end_progress()
            self.status_text.Text = "Health analysis failed — click Re-Analyze to retry."
            show_error("The health analysis could not finish:\n\n{}\n\n"
                        "The other tabs still work; click 'Re-Analyze' to try "
                        "again.".format(ex),
                       title="Model Health Check", owner=self)
            logger.debug(traceback.format_exc())

    def on_sidebar_clicked(self, sender, e):
        idx = self._SIDEBAR_MAP.get(sender.Name, -1)
        if idx >= 0:
            self._go_to_main_tab(idx)

    def _brush(self, token):
        """Resolve a `T3.*` brush from the embedded stylesheet.

        Colours are never written as hex here: the XAML legend and these
        rows have to come from the same source or they drift apart.
        """
        if token in self._brush_cache:
            return self._brush_cache[token]
        brush = None
        try:
            brush = self.FindResource(token)
        except Exception:
            logger.debug("Missing brush resource %s", token)
        self._brush_cache[token] = brush
        return brush

    def _set_rows(self, control, empty_name, rows):
        """Fill a grid/list and show its empty-state message when there is
        nothing to show. Every ItemsSource assignment goes through here so no
        view can end up as a blank white rectangle."""
        rows = list(rows) if rows else []
        control.ItemsSource = to_items_source(rows) if rows else None
        placeholder = getattr(self, empty_name, None)
        if placeholder is not None:
            visibility = System.Windows.Visibility
            placeholder.Visibility = visibility.Collapsed if rows else visibility.Visible
        return rows

    def _on_main_tab_changed(self, sender, e):
        """Sync sidebar toggle buttons when tab changes via keyboard/programmatic switch."""
        try:
            from System.Windows.Controls import TabControl as _TC
            if not isinstance(e.Source, _TC):
                return
            self._sync_tab_chrome(self.main_tab_control.SelectedIndex)
        except Exception:
            pass

    def _go_to_main_tab(self, index):
        if not 0 <= index < len(self._TABS):
            return
        # Assigning SelectedIndex raises SelectionChanged, which lands in
        # _on_main_tab_changed -> _sync_tab_chrome. Sync explicitly too, for the
        # case where the index is already the selected one and no event fires.
        self.main_tab_control.SelectedIndex = index
        self._sync_tab_chrome(index)

    def _sync_tab_chrome(self, index):
        """Match the sidebar toggles and status line to the visible tab."""
        if not 0 <= index < len(self._TABS):
            return
        for idx, (name, _) in enumerate(self._TABS):
            getattr(self, name).IsChecked = (idx == index)
        self.status_text.Text = self._TABS[index][1]

        # Warnings and Smart Purge fill themselves on first visit; Health stays manual
        # (expensive scan). A flag, not ItemsSource: a clean model has zero rows and would
        # re-scan on every click. Raised before the scan so a failed scan does not repeat.
        if index == 1 and not self._warnings_loaded:
            self._warnings_loaded = True
            self.on_warning_reload(None, None)
        elif index == 2 and not self._purge_scanned:
            self._purge_scanned = True
            self.load_smart_purge()

    # ========================================================================

    def on_health_run(self, sender, e):
        if self.health_analyzer is None:
            show_warning("No Revit project is open, so there is nothing to analyse.\n\n"
                        "Open a project and run Model Auditor again.",
                         title="Model Health Check", owner=self)
            return
        self.status_text.Text = "Running model health analysis..."
        # Progress bar + Pause/Stop while the scan runs
        self.begin_progress(100, disable=[sender])
        def progress_cb(pct, name):
            self.step_progress(pct, "Running diagnostics: {}...".format(name))
        self.health_results = self.health_analyzer.analyze(
            progress_callback=progress_cb,
            cancel_check=lambda: self.is_cancelled)
        cancelled = self.is_cancelled
        self.end_progress()
        if cancelled:
            self.status_text.Text = "Health analysis cancelled."
            return

        element_count = getattr(self.health_analyzer, 'element_count', None)
        factor = _size_factor(element_count)
        score, capped_by, measured = _health_score(self.health_results, factor)
        grade, desc = _grade_for(score)

        # Score badge, RAG chip and trend all read from the same three T3
        # token families as the legend above the table.
        fill, text = _GRADE_TOKENS[grade]
        brush_fill = self._brush(fill)
        brush_text = self._brush(text)

        self.ellipse_health_bg.Fill = brush_fill
        self.ellipse_health_color.Fill = brush_text

        self.txt_health_grade.Text = grade
        self.txt_health_score.Text = str(score)
        # Grade chip beside the title. The word for the grade ("Excellent")
        # is already in the title and the number is already in the circle, so
        # the chip carries the letter and nothing else — the old "Weighted
        # Score: x/100" and "Grade: A (Excellent)" lines said the same thing
        # a third and fourth time.
        self.txt_health_badge_label.Text = "Grade {}".format(grade)
        self.txt_health_badge_label.Foreground = brush_text
        self.border_health_grade.Background = brush_fill

        self.txt_health_title.Text = "Model Health: {}".format(desc)

        # RAG (Red/Amber/Green) status — Autodesk Model Analytics style
        rag_label, rag_fill, rag_text = _rag_status(score)
        self.txt_health_rag.Text = "RAG: {}".format(rag_label)
        self.txt_health_rag.Foreground = self._brush(rag_text)
        self.border_health_rag.Background = self._brush(rag_fill)

        # Historical trend — compare against the previous run for this model
        doc_name = os.path.basename(self.doc.PathName) if self.doc.PathName else "Unsaved Project"
        stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._health_summary = {
            "model": doc_name, "timestamp": stamp, "score": score, "grade": grade,
            "rag": rag_label, "measured": measured, "total": len(METRIC_THRESHOLDS),
            "elements": element_count, "size_factor": factor, "capped_by": capped_by}
        _history, previous = _append_history(self.doc, {
            "timestamp": stamp,
            "score": score,
            "grade": grade,
            "rag": rag_label,
            # What the score was made of: two scores only compare when the
            # same metrics were measured with the same limits.
            "measured": measured,
            "size_factor": factor,
            "elements": element_count,
            "metrics": dict(self.health_results),
        })
        trend, direction = _trend_text(score, previous)
        self.txt_health_trend.Text = trend
        self.txt_health_trend.Foreground = self._brush(
            {"up": "T3.Success.Text", "down": "T3.Danger.Text"}.get(direction, "T3.TextMuted"))

        self.txt_health_doc_name.Text = "Model: {}".format(doc_name)
        self.txt_health_last_run.Text = "Last analyzed: {}".format(stamp)

        # Load metrics data to DataGrid and collect counts & recommendations
        grid_data = []
        counts = OrderedDict((name, 0) for name in _STATUS_ORDER)
        recs_data = []
        not_measured = []

        for key, value in self.health_results.items():
            m_info = METRIC_THRESHOLDS.get(key)
            if not m_info:
                continue
            thresholds = _effective_thresholds(m_info, factor)
            if value is None:
                why = getattr(self.health_analyzer, 'not_applicable', {}).get(key)
                not_measured.append(m_info["label"])
                grid_data.append(self._unmeasured_row(key, m_info, why))
                continue
            status = _status_for(value, thresholds)
            counts[status] += 1

            unit = m_info["unit"]
            value_display = "{}{}".format(value, " " + unit if unit else "")
            band = _threshold_bands(value, thresholds, unit)
            if thresholds != list(m_info["thresholds"]):
                band["tooltip"] += ("\n\nLimits x{:g} for the size of this model "
                                    "({} elements).".format(factor, _fmt_number(element_count)))
            ticks = band["ticks"]
            over_display, over_tooltip = _over_limit(value, thresholds, unit)

            has_elements = len(self.health_analyzer.element_ids.get(key, [])) > 0
            selectable = m_info["selectable"] and has_elements

            # Names here must match the bindings in ModelAuditor.xaml exactly —
            # a typo shows up as a silently empty column, not as an error.
            grid_data.append(GridRow(
                key=key,
                label=m_info["label"],
                tooltip=m_info["tooltip"],
                value_display=value_display,
                status=status,
                severity=_STATUS_SEVERITY[status],
                # Bare values: the column headers already say WEIGHT and
                # THRESHOLDS, and each cell is one 26px line high. No star
                # characters (T3 rule 22): "3/5" already states the weight.
                weight_stars="{}/5".format(m_info["weight"]),
                # THRESHOLDS band bar. Every value is a STRING: the XAML picks
                # the raised segment with DataTrigger on band_index (PythonNet
                # does not carry ints/Brushes through a binding reliably —
                # strings do, same as `severity`).
                band_index=str(band["index"]),
                band_tick_0=ticks[0],
                band_tick_1=ticks[1],
                band_tick_2=ticks[2],
                band_tick_3=ticks[3],
                band_tick_4=ticks[4],
                band_unit=unit,
                thresholds_tooltip=band["tooltip"],
                # OVER LIMIT column: distance past the Acceptable limit.
                over_display=over_display,
                over_tooltip=over_tooltip,
                select_visibility="Visible" if selectable else "Collapsed",
                recommendation=m_info["recommendation"],
                # Not bound in the XAML: read by the CSV export.
                weight=m_info["weight"],
                points=round(_metric_score(value, thresholds), 1),
                limits=list(thresholds),
            ))

            # Collect recommendations if status is concerning or worse
            if status in _STATUS_ATTENTION:
                recs_data.append(GridRow(
                    key=key,
                    status=status,
                    severity=_STATUS_SEVERITY[status],
                    headline="{} — {}".format(m_info["label"], value_display),
                    recommendation=m_info["recommendation"],
                    select_visibility="Visible" if selectable else "Collapsed",
                    # How much this metric is dragging the score down: how far
                    # past the thresholds it is, times how much it counts for.
                    impact=_STATUS_ORDER.index(status) * m_info["weight"],
                ))

        crit_severe = counts["Critical"] + counts["Severe"]
        warn_concern = counts["Warning"] + counts["Concerning"]
        self.txt_health_summary.Text = "{} critical/severe issues, {} warnings. {}".format(
            crit_severe, warn_concern,
            _health_verdict(crit_severe, warn_concern, capped_by))

        # The per-status numbers live in the coloured tally strip now; this
        # line only carries the total.
        self.txt_health_summary_metrics.Text = "{} of {} metrics scored{}{}".format(
            measured, len(grid_data),
            ", left out of the score: {}".format(", ".join(not_measured))
            if not_measured else "",
            " · volume limits x{:g} for {} elements".format(factor, _fmt_number(element_count))
            if factor > 1.0 else "")
        self.txt_tally_good.Text = str(counts["Good"] + counts["Acceptable"])
        self.txt_tally_warning.Text = str(warn_concern)
        self.txt_tally_critical.Text = str(crit_severe)

        # Worst first: a list you read top-down and stop when you run out of
        # time is worth more than one in metric order.
        recs_data.sort(key=lambda row: row.impact, reverse=True)
        # The table too — problems on top, Severe first. sort() is stable, so
        # rows of equal status keep METRIC_THRESHOLDS order.
        grid_data.sort(key=lambda row: _STATUS_ORDER.index(row.status)
                       if row.status in _STATUS_ORDER else -1, reverse=True)

        self._set_rows(self.dg_health_metrics, 'empty_health_metrics', grid_data)
        self._set_rows(self.lst_health_recommendations,
                       'empty_health_recommendations', recs_data)
        self.txt_health_rec_count.Text = str(len(recs_data))

        self.status_text.Text = "Health analysis complete. Score: {}".format(score)

    @staticmethod
    def _unmeasured_row(key, m_info, why=None):
        """Row of a metric without a value; no severity, so the pill stays neutral."""
        ticks = _threshold_bands(0, m_info["thresholds"], m_info["unit"])["ticks"]
        note = why or (
            "The model has no file on this computer to measure (unsaved or cloud model)."
            if key == "file_size_mb" else "Revit could not read this metric.")
        note += " It is left out of the score."
        return GridRow(
            key=key, label=m_info["label"], tooltip=m_info["tooltip"],
            value_display="n/a", status=_NOT_MEASURED, severity="",
            weight_stars="{}/5".format(m_info["weight"]), band_index="none",
            band_tick_0=ticks[0], band_tick_1=ticks[1], band_tick_2=ticks[2],
            band_tick_3=ticks[3], band_tick_4=ticks[4], band_unit=m_info["unit"],
            thresholds_tooltip=note, over_display="—", over_tooltip=note,
            select_visibility="Collapsed", recommendation=note)

    # ── metric detail ────────────────────────────────────────────────────
    def on_health_metric_detail(self, sender, e):
        """Open the element table for the metric on this row."""
        row = getattr(sender, 'DataContext', None)
        if row is None:
            return
        self.show_metric_detail(row.get("key"), row.get("status"))

    def on_recommendation_detail(self, sender, e):
        row = getattr(sender, 'DataContext', None)
        if row is None:
            return
        self.show_metric_detail(row.get("key"), row.get("status"))

    def show_metric_detail(self, metric_key, status=None):
        if not metric_key:
            return
        info = METRIC_THRESHOLDS.get(metric_key, {})
        label = info.get("label", metric_key)
        element_ids = []
        if self.health_analyzer is not None:
            element_ids = self.health_analyzer.element_ids.get(metric_key, [])

        if not element_ids:
            show_warning("{} has no elements to list.\n\n"
                        "{}".format(label, info.get("recommendation", "")),
                         title="Model Health Check", owner=self)
            return

        fill_token, text_token = _STATUS_TOKENS.get(
            status, ("T3.SurfaceSunken", "T3.TextMuted"))
        try:
            window = MetricDetailWindow(
                self.doc, self.uidoc, metric_key, element_ids, status,
                (self._brush(fill_token), self._brush(text_token)))
            window.Owner = self
            window.ShowDialog()
            self.status_text.Text = window.status_text.Text
        except Exception as ex:
            self.status_text.Text = "Could not open the detail view."
            show_error("Could not open the detail view for {}:\n\n{}".format(label, ex),
                       title="Model Health Check", owner=self)
            logger.debug(traceback.format_exc())

    def on_health_export(self, sender, e):
        if not hasattr(self, 'health_results') or not self.health_results:
            show_warning("Please run the diagnostics first.",
                         title="Model Health Check", owner=self)
            return
        
        try:
            default_name = "Model_Health_Report_{}".format(datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
            # `filesfilter` is not a parameter of save_file (it is `files_filter`),
            # so the old spelling fell into **kwargs and the report was written
            # without a .csv extension.
            filepath = forms.save_file(file_ext="csv", default_name=default_name)
            if not filepath:
                return
            
            with _open_csv_write(filepath) as f:
                import csv
                writer = csv.writer(f)
                for line in _health_csv_rows(getattr(self, '_health_summary', {}),
                                             self.dg_health_metrics.ItemsSource):
                    writer.writerow([_csv_cell(cell) for cell in line])
            show_info("Health report exported successfully to:\n\n{}".format(filepath),
                      title="Model Health Check", owner=self)
        except Exception as ex:
            show_error("Failed to export health report:\n{}".format(ex), owner=self)

    # ── TAB 2: COMPLIANCE CHECKER ──
    # A warning group can hold thousands of elements. Naming them all costs
    # three interop calls each (GetElement, Name, Category.Name) to fill a list
    # nobody scrolls to the end of, so only the head of the group is rendered.
    # The full id list stays on the row, and 'Select in Model' uses that.
    _MAX_WARNING_ROWS = 200

    def _set_text(self, name, text):
        control = getattr(self, name, None)
        if control is not None:
            control.Text = text

    def on_warning_reload(self, sender, e):
        self.status_text.Text = "Collecting Revit warnings..."
        try:
            warnings = self.doc.GetWarnings()
            groups = defaultdict(list)
            counts = defaultdict(int)       # warnings per group (COUNT column)
            kinds = {}                      # description -> "critical" / "duplicate" / ""
            names = _failure_names()
            total = 0

            if warnings:
                for w in warnings:
                    total += 1
                    counts[w.GetDescriptionText()] += 1
                    if w.GetDescriptionText() not in kinds:
                        kinds[w.GetDescriptionText()] = (
                            "critical" if names and _is_critical_warning(w, names)
                            else "duplicate" if _is_duplicate_warning(w) else "")
                    # The ElementIds are kept as they come out of Revit.
                    # Converting every failing id to an int up front cost one
                    # interop call per element on a list that is usually never
                    # opened — the group counts alone drive the grid.
                    groups[w.GetDescriptionText()].extend(w.GetFailingElements())

            grid_data = []
            for desc, ids in groups.items():
                label, severity, rank = _warning_kind(kinds.get(desc))
                grid_data.append(GridRow(
                    description=desc, count=counts[desc], element_count=len(ids),
                    element_ids=ids, StatusText=label, Severity=severity, rank=rank))
            grid_data.sort(key=lambda row: (row.rank, -row.count))
            self._set_text('txt_warning_summary', _warning_summary(grid_data))

            self._set_rows(self.dg_warning_groups, 'empty_warning_groups', grid_data)
            self._set_rows(self.lst_warning_elements, 'empty_warning_elements', [])
            self._warnings_loaded = True
            self.status_text.Text = "Loaded {} warnings in {} unique groups".format(
                total, len(grid_data))
        except Exception as ex:
            self.status_text.Text = "Failed to read model warnings."
            show_error("Failed to read the warning list from the model:\n\n{}".format(ex),
                       title="Warning Manager", owner=self)
            logger.debug(traceback.format_exc())

    def on_warning_group_changed(self, sender, e):
        selected = self.dg_warning_groups.SelectedItem
        if not selected:
            self._set_rows(self.lst_warning_elements, 'empty_warning_elements', [])
            return

        ids = selected.get("element_ids", [])
        shown = ids[:self._MAX_WARNING_ROWS]
        list_items = []
        for eid in shown:
            id_val = _eid_int(eid)
            try:
                el = self.doc.GetElement(eid)
                name = el.Name if el else "Unknown"
                cat_name = el.Category.Name if (el and el.Category) else "Element"
                list_items.append("{} : {} [{}]".format(cat_name, name, id_val))
            except Exception:
                list_items.append("Element [{}]".format(id_val))

        hidden = len(ids) - len(shown)
        if hidden > 0:
            list_items.append(
                "... and {} more — 'Select in Model' picks up all {} "
                "without selecting rows here".format(hidden, len(ids)))

        self._set_rows(self.lst_warning_elements, 'empty_warning_elements', list_items)

    def on_warning_elements_selection_changed(self, sender, e):
        """Live-select the highlighted row(s) in the Revit view as the user browses the list."""
        try:
            elem_ids = []
            for item in (self.lst_warning_elements.SelectedItems or []):
                found = re.findall(r'\[(\d+)\]', item)
                if found:
                    elem_ids.append(_make_eid(int(found[-1])))
            if not elem_ids:
                return
            self.uidoc.Selection.SetElementIds(_eid_list(elem_ids))
            self.uidoc.ShowElements(_eid_list(elem_ids))
        except Exception:
            pass

    def on_warning_select_elements(self, sender, e):
        """Select the rows ticked in the list, or the whole group if none are."""
        elem_ids = []
        for item in (self.lst_warning_elements.SelectedItems or []):
            # Rows read "Category : Name [id]", and the id is always last —
            # a family called "Door [100]" would fool a first-match search.
            found = re.findall(r'\[(\d+)\]', item)
            if found:
                elem_ids.append(_make_eid(int(found[-1])))

        scope = "from the list"
        if not elem_ids:
            group = self.dg_warning_groups.SelectedItem
            if not group:
                show_warning("Select a warning group, or one or more elements in "
                            "the list on the right.",
                             title="Warning Manager", owner=self)
                return
            elem_ids = [_make_eid(eid) for eid in group.get("element_ids", [])]
            scope = "from the whole group"

        if not elem_ids:
            show_warning("That warning has no elements to select.",
                         title="Warning Manager", owner=self)
            return

        self.uidoc.Selection.SetElementIds(_eid_list(elem_ids))
        self.uidoc.ShowElements(_eid_list(elem_ids))
        self.status_text.Text = "Selected {} elements in model {}".format(
            len(elem_ids), scope)

    def on_warning_show_3d(self, sender, e):
        """Open a 3D view cropped to the elements of the selected warning."""
        group = self.dg_warning_groups.SelectedItem
        elem_ids = []
        for item in (self.lst_warning_elements.SelectedItems or []):
            found = re.findall(r'\[(\d+)\]', item)
            if found:
                elem_ids.append(_make_eid(int(found[-1])))
        if not elem_ids and group:
            elem_ids = [_make_eid(eid) for eid in group.get("element_ids", [])]
        if not elem_ids:
            show_warning("Select a warning first.", title="Warning Manager", owner=self)
            return
        box = _box_around([self._element_box(eid) for eid in elem_ids])
        if box is None:
            show_warning("These elements have no 3D geometry (they belong to a view or a "
                         "sketch).\n\nUse 'Select in Model' to find them.",
                         title="Warning Manager", owner=self)
            return
        try:
            view = self._review_view(box)
            try:
                self.uidoc.ActiveView = view
            except Exception:
                self.uidoc.RequestViewChange(view)   # applied when the window closes
            self.uidoc.Selection.SetElementIds(_eid_list(elem_ids))
            self.status_text.Text = "3D view '{}' shows {} element{} of this warning.".format(
                REVIEW_VIEW_NAME, len(elem_ids), "" if len(elem_ids) == 1 else "s")
        except Exception as ex:
            self.status_text.Text = "Could not open the 3D view."
            show_error("Could not open a 3D view for this warning:\n\n{}".format(ex),
                       title="Warning Manager", owner=self)
            logger.debug(traceback.format_exc())

    def _element_box(self, eid):
        """(min xyz, max xyz) of a model element, None when it has no 3D box."""
        try:
            element = self.doc.GetElement(eid)
            box = element.get_BoundingBox(None) if element is not None else None
            if box is None:
                return None
            return ((box.Min.X, box.Min.Y, box.Min.Z), (box.Max.X, box.Max.Y, box.Max.Z))
        except Exception:
            return None

    def _review_view(self, box):
        """The one 'T3Lab Warning Review' 3D view, its section box set to `box`."""
        from Autodesk.Revit.DB import View3D, ViewFamilyType, ViewFamily, BoundingBoxXYZ, XYZ
        view = None
        for candidate in FilteredElementCollector(self.doc).OfClass(View3D):
            if not candidate.IsTemplate and candidate.Name == REVIEW_VIEW_NAME:
                view = candidate
                break
        t = Transaction(self.doc, "T3Lab: 3D view of a warning")
        t.Start()
        try:
            if view is None:
                type_id = None
                for vft in FilteredElementCollector(self.doc).OfClass(ViewFamilyType):
                    if vft.ViewFamily == ViewFamily.ThreeDimensional:
                        type_id = vft.Id
                        break
                if type_id is None:
                    raise RuntimeError("This model has no 3D view type.")
                view = View3D.CreateIsometric(self.doc, type_id)
                view.Name = REVIEW_VIEW_NAME
            section = BoundingBoxXYZ()
            section.Min = XYZ(*box[0])
            section.Max = XYZ(*box[1])
            view.SetSectionBox(section)
            if not committed(t):
                raise RuntimeError("Revit rolled the view back; the model is unchanged.")
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            raise
        return view

    def on_warning_autofix(self, sender, e):
        self.status_text.Text = "Resolving identical instances in same place warnings..."
        try:
            warnings = self.doc.GetWarnings()
            overlapping_pairs = []
            if warnings:
                for w in warnings:
                    if _is_duplicate_warning(w):
                        overlapping_pairs.append(list(w.GetFailingElements()))
            
            if not overlapping_pairs:
                show_info("No overlapping duplicate warnings found in model.",
                          title="Warning Manager", owner=self)
                return
            
            to_delete, stacks = _duplicates_to_delete(overlapping_pairs)
            
            if not to_delete:
                show_warning("No duplicate elements could be collected for deletion.",
                             title="Warning Manager", owner=self)
                return

            # Destructive, so it asks first: the previous build deleted straight
            # off the button click with no way back except Ctrl+Z.
            if not confirm("Delete {} duplicated elements from {} overlap warnings?\n\n"
                    "One element is kept in each of {} places, the rest are deleted with "
                    "whatever is hosted on or tagged to them. "
                    "Undo restores the whole operation in one step.".format(
                        len(to_delete), len(overlapping_pairs), stacks),
                           title="Warning Manager", ok_text="Delete", danger=True, owner=self):
                self.status_text.Text = "Duplicate resolution cancelled — model unchanged."
                return

            t = Transaction(self.doc, "Resolve Overlapping Duplicates")
            try:
                t.Start()
                count = 0
                for eid in to_delete:
                    try:
                        self.doc.Delete(eid)
                        count += 1
                    except Exception:
                        pass
                if not committed(t):
                    raise RuntimeError("Revit rolled the deletion back; the model is unchanged.")
            except Exception:
                if t.HasStarted() and not t.HasEnded():
                    t.RollBack()
                raise

            skipped = len(to_delete) - count
            msg = "Deleted {} duplicate elements.".format(count)
            if skipped:
                msg += " {} could not be deleted (pinned, in a group, or already gone).".format(skipped)
            show_info(msg, title="Warning Manager", owner=self)
            self.status_text.Text = msg
            self.on_warning_reload(None, None)
        except Exception as ex:
            self.status_text.Text = "Failed to resolve duplicates — see the message for details."
            show_error("Error resolving duplicates:\n\n{}".format(ex),
                       title="Warning Manager", owner=self)
            logger.debug(traceback.format_exc())

    def on_warning_export(self, sender, e):
        groups = self.dg_warning_groups.ItemsSource
        if not groups:
            show_warning("No warnings to export.", title="Warning Manager", owner=self)
            return
        
        filepath = forms.save_file(file_ext="csv", default_name="warnings_report.csv")
        if not filepath:
            return
        
        try:
            with _open_csv_write(filepath) as f:
                writer = csv.writer(f)
                writer.writerow(["Warning Description", "Count", "Element IDs"])
                for g in groups:
                    ids_str = ";".join([str(eid) for eid in g.get("element_ids", [])])
                    writer.writerow([
                        _csv_cell(g.get("description", "")),
                        g.get("count", 0),
                        ids_str
                    ])
            show_info("Warnings report exported successfully.", title="Warning Manager", owner=self)
        except Exception as ex:
            show_error("Failed to export report:\n{}".format(ex), owner=self)

    # ── TAB 4: MODEL CLEANUP ──
    def load_smart_purge(self):
        self.status_text.Text = "Scanning unused families and styles..."
        try:
            # Dynamically import scanners from local packages
            from Services.ModelAuditor.smart_purge.purge_categories_v2 import create_purge_categories
            from Services.ModelAuditor.smart_purge.purge_scanner import create_scanner
            
            self.purge_items = []
            failed_scanners = []
            categories = create_purge_categories()
            total_cats = len(categories)
            self.begin_progress(100)
            for idx, cat in enumerate(categories):
                pct = int((idx / float(total_cats)) * 100)
                if not self.step_progress(pct, "Scanning unused components: {} ({} of {})".format(cat.name, idx + 1, total_cats)):
                    break
                try:
                    scanner = create_scanner(cat.scanner_class, self.doc)
                    if scanner:
                        with SilenceOutput():
                            result = scanner.scan()
                        if result:
                            for item in result:
                                item_row = GridRow(**item)
                                item_row.note = item.get('warning') or ""
                                item_row.is_selected = False
                                item_row.count = 1
                                # Which purge category found it, so the purge run
                                # can hand PurgeExecutor one transaction per
                                # category instead of one flat Delete() call.
                                item_row.purge_category = cat.name
                                self.purge_items.append(item_row)
                except Exception as ex:
                    logger.debug("Purge scanner %s failed: %s", cat.scanner_class, ex)
                    failed_scanners.append(cat.name)

            cancelled = self.is_cancelled
            self.end_progress()
            if cancelled:
                # An incomplete scan should not count as this tab's first visit.
                self._purge_scanned = False
            if not self.purge_items:
                self.empty_smart_purge.Text = (
                    "Nothing found, but the scan is not complete.\nSee the status line below."
                    if failed_scanners or cancelled else
                    "Nothing unused found.\nThe model is already clean.")
            self.purge_items.sort(key=lambda row: (str(row.get("category") or ""),
                                                   str(row.get("name") or "")))
            self._set_rows(self.dg_smart_purge, 'empty_smart_purge', self.purge_items)
            self._set_text('txt_purge_summary', _purge_summary(self.purge_items))
            msg = "Smart Purge scan {}. Unused items found: {}".format(
                "cancelled" if cancelled else "complete", len(self.purge_items))
            if failed_scanners:
                msg += " — {} categories could not be scanned ({}).".format(
                    len(failed_scanners), ", ".join(failed_scanners[:3]))
            self.status_text.Text = msg
        except Exception as ex:
            self.end_progress()
            self.status_text.Text = "Smart Purge scan failed."
            show_error("Failed to scan the model for unused items:\n\n{}".format(ex),
                       title="Smart Purge", owner=self)
            logger.debug(traceback.format_exc())

    def on_smart_purge_run(self, sender, e):
        if not self.purge_items:
            show_info("Nothing to purge yet.\n\n"
                        "{}".format("The last scan found no unused items."
                                    if self._purge_scanned else
                                    "Open the Smart Purge tab to scan the model first."),
                      title="Smart Purge", owner=self)
            return

        # Group the ticked rows back under the category that found them.
        # PurgeExecutor runs one transaction per category inside a single
        # TransactionGroup, so a category that fails rolls back on its own and
        # the whole purge is still one Ctrl+Z step.
        buckets = OrderedDict()
        blocked = 0
        for item in self.purge_items:
            if not item.get("is_selected", False):
                continue
            if not item.get("can_delete", True):
                blocked += 1
                continue
            buckets.setdefault(item.get("purge_category", "Unused items"), []).append(item)

        total = sum(len(v) for v in buckets.values())
        if not total:
            show_warning("No deletable items are ticked.{}".format(
                " {} ticked items are marked as protected.".format(blocked) if blocked else ""),
                         title="Smart Purge", owner=self)
            return

        noted = sum(1 for rows in buckets.values() for row in rows if row.get("note"))
        if not confirm("Purge {} items across {} categories?\n\n{}"
                "Undo restores the whole operation in one step.".format(
                    total, len(buckets),
                    "{} of them carry a note in the NOTE column: they may still be needed.\n\n"
                    .format(noted) if noted else ""),
                       details="\n".join("{}: {}".format(name, len(rows))
                                         for name, rows in buckets.items()),
                       title="Smart Purge", ok_text="Purge", danger=True, owner=self):
            self.status_text.Text = "Purge cancelled — model unchanged."
            return

        class _Bucket(object):
            def __init__(self, name, items):
                self.name = name
                self.unused_items = items

        msg = None
        self.begin_progress(100, disable=[sender])
        try:
            from Services.ModelAuditor.smart_purge.purge_executor import PurgeExecutor

            executor = PurgeExecutor(self.doc)
            executor.progress_callback = lambda cur, tot, text: self.step_progress(
                int(float(cur) / float(tot) * 100) if tot else 0, text)
            deleted_count, failed_count, _, failed_items = executor.execute_purge(
                [_Bucket(name, items) for name, items in buckets.items()])

            msg = "Purged {} items.".format(deleted_count)
            if failed_count:
                reasons = "; ".join(str(f.get("reason", "unknown")) for f in failed_items[:3])
                msg += " {} could not be deleted ({}).".format(failed_count, reasons)
            if executor.stopped:
                msg += " Stopped: the remaining categories were not purged."
        except Exception as ex:
            self.end_progress()
            self.status_text.Text = "Purge failed — model unchanged."
            show_error("Purge failed, nothing was deleted:\n\n{}".format(ex),
                       title="Smart Purge", owner=self)
            logger.debug(traceback.format_exc())
            return

        # end_progress() must finish before load_smart_purge() starts its own
        # progress run, otherwise its begin_progress() drops the record of the
        # controls disabled here and the Purge button never re-enables.
        self.end_progress()
        show_info(msg, title="Smart Purge", owner=self)
        self.load_smart_purge()
        self.status_text.Text = msg

    def select_all_dg_smart_purge_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua dg_smart_purge."""
        self.toggle_all_rows(self.dg_smart_purge, "is_selected", sender.IsChecked)

def show_model_auditor(script_dir, revit):
    doc = revit.ActiveUIDocument.Document if (revit and getattr(revit, 'ActiveUIDocument', None)) else None
    if doc is None:
        show_warning("Model Auditor needs an open Revit project.\n\n"
                    "Open a project and run the tool again.",
                     title="Model Auditor")
        return
    if doc.IsFamilyDocument:
        show_warning("Model Auditor audits project files, not family files.\n\n"
                    "Open a project (.rvt) and run the tool again.",
                     title="Model Auditor")
        return
    ModelAuditorWindow(script_dir, revit).ShowDialog()
