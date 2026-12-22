# -*- coding: utf-8 -*-
"""
requirement_table
=================
Parameter requirements from an Autodesk Model Checker XML or a worksheet: one
reader for Parameter Manager > Loader and IFC-SG (check config, subtype mapping).

.xlsx / .xlsm need no Excel. An old .xls is converted by Excel first, when it
is installed.

Pure Python apart from that conversion. Test: dev/test_requirement_table.py.

Author: T3Lab
"""
import os
import shutil
import tempfile
from collections import OrderedDict, namedtuple
from xml.etree import ElementTree as ET

from Snippets import xlsx_table as xt

XLSX_FORMAT = 51            # XlFileFormat.xlOpenXMLWorkbook
NOT_APPLICABLE = ("", "n.a", "n.a.", "n/a", "nan")
MAX_FIELDS = 5              # rows of Tools/ExcelColumnMap.xaml

# One parameter asked for in one category; disabled = unticked in the XML.
Check = namedtuple("Check", "discipline category parameter discipline_on category_on")
# One thing a worksheet column can hold. `keywords`: lower-case parts of a header.
Field = namedtuple("Field", "key label keywords required")

PARAMETER = Field("parameter", "Parameter", ("parameter", "param", "property", "field"), True)


def requirement_fields(places_required):
    """Columns of a requirement list. IFC-SG checks elements by category, so it
    cannot use a row without one; the Loader can."""
    return [PARAMETER,
            Field("category", "Category", ("category", "element"), places_required),
            Field("discipline", "Discipline", ("discipline", "disc", "group", "heading"),
                  places_required),
            Field("required", "Required", ("required", "mandatory"), False)]


SUBTYPE_FIELDS = [
    Field("component", "Component name", ("identified component", "component", "element name"), True),
    Field("entity", "IFC4 entity", ("ifc4", "ifc entity", "entities"), True),
    Field("subtype", "IFC sub types", ("ifc sub", "sub type", "subtype", "predefined"), False),
    Field("revit", "Revit representation",
          ("suggested revit", "revit representation", "revit"), False),
    Field("agency", "Agency", ("agency",), False),
]


# ── reading ───────────────────────────────────────────────────────────

def _read_xlsx(path):
    with xt.Workbook(path) as wb:
        return OrderedDict((name, wb.text_rows(name)) for name in wb.sheet_names())


def _read_xls(path):
    from Services.office_interop import require_excel
    app = require_excel().ApplicationClass()
    folder = tempfile.mkdtemp(prefix="t3lab_xls_")
    try:
        app.Visible = False
        app.DisplayAlerts = False
        copy = os.path.join(folder, "converted.xlsx")
        book = app.Workbooks.Open(path)
        try:
            book.SaveAs(copy, XLSX_FORMAT)
        finally:
            book.Close(False)
        return _read_xlsx(copy)
    finally:
        app.Quit()
        shutil.rmtree(folder, ignore_errors=True)


def read_sheets(path):
    """{sheet name: rows}, each row a list of text starting at column A. Row 1
    of the sheet is rows[0]. Raises an error whose text is for the user."""
    sheets = _read_xls(path) if path.lower().endswith(".xls") else _read_xlsx(path)
    if not any(sheets.values()):
        raise xt.XlsxError("'{}' has no data.".format(os.path.basename(path)))
    return sheets


def headers(rows, header_row=1):
    """Header texts of a 1-based row, one per used column of the sheet."""
    width = max([len(row) for row in rows] or [0])
    line = rows[header_row - 1] if 0 < header_row <= len(rows) else []
    line = [" ".join(text.split()) for text in line]
    return line + [""] * (width - len(line))


def guess_columns(names, fields):
    """{field key: column index or None}. A column is given out once; the first
    keyword of a field that fits any header wins."""
    out, taken = {}, set()
    for field in fields:
        out[field.key] = None
        for word in field.keywords:
            hit = next((i for i, name in enumerate(names)
                        if i not in taken and word in name.lower()), None)
            if hit is not None:
                out[field.key] = hit
                taken.add(hit)
                break
    return out


def guess_sheet(sheets, words=()):
    """The sheet to open on: a name holding one of `words`, else the first
    with data."""
    for name in sheets:
        if any(word in name.lower() for word in words):
            return name
    return next((name for name, rows in sheets.items() if rows), None)


def records(rows, columns, header_row=1):
    """[{field key: text}] of the rows under the header; blank rows dropped."""
    out = []
    for row in rows[header_row:]:
        record = {}
        for key, col in columns.items():
            record[key] = row[col].strip() if col is not None and col < len(row) else ""
        if any(record.values()):
            out.append(record)
    return out


# ── requirements ──────────────────────────────────────────────────────

def checks_from_xml(path):
    """(name, description, [Check]) of a Model Checker configuration."""
    root = ET.parse(path).getroot()
    found = []
    for heading in root.findall("Heading"):
        for section in heading.findall("Section"):
            for check in section.findall("Check"):
                name = (check.get("CheckName") or "").strip()
                if name:
                    found.append(Check(heading.get("HeadingText", ""),
                                       section.get("SectionName", ""), name,
                                       heading.get("IsChecked", "True") == "True",
                                       section.get("IsChecked", "True") == "True"))
    return root.get("Name", ""), root.get("Description", ""), found


def checks_from_records(rows):
    """[Check] of worksheet rows; "no" in the Required column drops the row."""
    return [Check(r.get("discipline", ""), r.get("category", ""), r["parameter"], True, True)
            for r in rows
            if r.get("parameter") and r.get("required", "").lower() not in ("no", "false", "0")]


def by_parameter(checks):
    """[(parameter, [categories], {disciplines})] sorted by parameter."""
    found = {}
    for check in checks:
        cats, discs = found.setdefault(check.parameter, (set(), set()))
        if check.category:
            cats.add(check.category)
        if check.discipline:
            discs.add(check.discipline)
    return [(name, sorted(cats), discs) for name, (cats, discs) in sorted(found.items())]


def by_discipline(checks):
    """IFC-SG's config tree: {discipline: {"enabled", "categories": {category:
    {"enabled", "params": sorted}}}}. A check without a place is left out."""
    tree = OrderedDict()
    for check in checks:
        if not check.discipline or not check.category:
            continue
        disc = tree.setdefault(check.discipline, {"enabled": check.discipline_on,
                                                  "categories": OrderedDict()})
        cat = disc["categories"].setdefault(check.category, {"enabled": check.category_on,
                                                             "params": []})
        if check.parameter not in cat["params"]:
            cat["params"].append(check.parameter)
    for disc in tree.values():
        for cat in disc["categories"].values():
            cat["params"].sort()
    return tree


def subtype_mapping(rows):
    """{component: {"ifc_entities", "subtypes", "revit_categories", "agencies"}},
    every value a sorted list."""
    found = OrderedDict()
    for row in rows:
        if not row.get("component"):
            continue
        entry = found.setdefault(row["component"], {
            "ifc_entities": set(), "subtypes": set(), "revit_categories": set(), "agencies": set()})
        if row.get("entity"):
            entry["ifc_entities"].add(row["entity"])
        if row.get("agency"):
            entry["agencies"].add(row["agency"])
        if row.get("revit", "").lower() not in NOT_APPLICABLE:
            entry["revit_categories"].add(row["revit"])
        for part in row.get("subtype", "").split(","):
            if part.strip().lower() not in NOT_APPLICABLE:
                entry["subtypes"].add(part.strip())
    return OrderedDict((name, dict((key, sorted(values)) for key, values in entry.items()))
                       for name, entry in found.items())
