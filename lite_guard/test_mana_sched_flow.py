# -*- coding: utf-8 -*-
"""
End-to-end flow test for Schedule Manager (ManaSched) WITHOUT Revit.

Runs the real ManaSchedDialog + Snippets/excel_table_revit.py +
Snippets/schedule_data.py against small fakes of the Revit API and of WPF:

  New Table      open a workbook, sheet tabs, the sheet viewer, drag-select
                 cells -> range, pick a named range, type a range, create a
                 drafting view, a legend and a schedule
  Linked Tables  status Up to date -> edit the Excel file -> Excel changed ->
                 Update (schedule re-placed on its sheet) -> Unlink
  Schedule Data  export -> edit in Excel -> import -> review -> apply

What it proves: the Python wiring, the control names, the data flow and the
call sequence. What it cannot prove: that Revit accepts each API call — the
fakes only check what our code relies on. Revit QA is still required.

Needs openpyxl (dev machines) to build the workbooks; skipped otherwise.
Run: python lite_guard/test_mana_sched_flow.py
"""
import os
import shutil
import sys
import tempfile
import types
import unittest
import xml.etree.ElementTree as ET

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO, 'lib')
XAML = os.path.join(LIB_DIR, 'GUI', 'Tools', 'ManaSched.xaml')
XNS = "{http://schemas.microsoft.com/winfx/2006/xaml}"

try:
    import openpyxl
    from openpyxl.styles import Border, Font, PatternFill, Side
    from openpyxl.workbook.defined_name import DefinedName
except ImportError:                                  # pragma: no cover
    openpyxl = None


# ── GENERIC HELPERS ──

class Event(object):
    def __init__(self):
        self.handlers = []

    def __iadd__(self, fn):
        self.handlers.append(fn)
        return self

    def __isub__(self, fn):
        if fn in self.handlers:
            self.handlers.remove(fn)
        return self

    def fire(self, sender=None, args=None):
        for fn in list(self.handlers):
            fn(sender, args)


class EnumMeta(type):
    def __getattr__(cls, name):
        if name.startswith('__'):
            raise AttributeError(name)
        return "{}.{}".format(cls.__name__, name)


def enum(name):
    return EnumMeta(name, (object,), {})


class Bag(object):
    """Permissive value holder: unknown attributes read as None."""

    def __init__(self, **kw):
        self.__dict__.update(kw)

    def __getattr__(self, name):
        if name.startswith('__'):
            raise AttributeError(name)
        return None


# ── FAKE REVIT API ──

def build_fake_db():
    DB = types.ModuleType('Autodesk.Revit.DB')
    for n in ('BuiltInCategory', 'BuiltInParameter', 'ViewType', 'ViewFamily', 'SectionType',
              'CellType', 'HorizontalAlignmentStyle', 'VerticalAlignmentStyle',
              'HorizontalTextAlignment', 'VerticalTextAlignment', 'GraphicsStyleType',
              'ElementTypeGroup', 'FillPatternTarget', 'ScheduleFilterType',
              'ScheduleFieldType', 'StorageType', 'ViewDuplicateOption', 'TransactionStatus'):
        setattr(DB, n, enum(n))

    state = {'next_id': 1000}
    BIP_IDS = {}

    class ElementId(object):
        InvalidElementId = None

        def __init__(self, value):
            if isinstance(value, str):
                value = BIP_IDS.setdefault(value, -(len(BIP_IDS) + 100))
            self.Value = int(value)

        def __eq__(self, other):
            return isinstance(other, ElementId) and other.Value == self.Value

        def __hash__(self):
            return hash(self.Value)
    ElementId.InvalidElementId = ElementId(-1)
    DB.ElementId = ElementId

    def new_id():
        state['next_id'] += 1
        return ElementId(state['next_id'])

    class XYZ(object):
        def __init__(self, x, y, z):
            self.X, self.Y, self.Z = x, y, z

        def DistanceTo(self, o):
            return ((self.X - o.X) ** 2 + (self.Y - o.Y) ** 2) ** 0.5
    DB.XYZ = XYZ

    class Line(object):
        @staticmethod
        def CreateBound(a, b):
            return Bag(a=a, b=b)
    DB.Line = Line

    class CurveLoop(object):
        def __init__(self):
            self.curves = []

        def Append(self, c):
            self.curves.append(c)
    DB.CurveLoop = CurveLoop

    class Color(object):
        def __init__(self, r, g, b):
            self.rgb = (r, g, b)
    DB.Color = Color

    class Element(object):
        def __init__(self, doc, name=''):
            self.Document = doc
            self.Id = new_id()
            self.Name = name
            self.UniqueId = 'uid-{}'.format(self.Id.Value)
            self.params = {}
            doc.add(self)

        def get_Parameter(self, bip):
            return self.params.get(bip)

        def GetTypeId(self):
            return getattr(self, 'type_id', ElementId(-1))
    DB.Element = Element

    class ElementType(Element):
        def Duplicate(self, name):
            dup = type(self)(self.Document, name)
            for k, p in self.params.items():
                dup.params[k] = Param(p.StorageType, p.value)
            return dup
    DB.ElementType = ElementType

    class Param(object):
        def __init__(self, storage, value=None, read_only=False, pid=None):
            self.StorageType, self.value, self.IsReadOnly = storage, value, read_only
            self.Id = pid
            self.Element = None

        HasValue = property(lambda self: self.value is not None)

        def Set(self, v):
            self.value = v
            return True

        def SetValueString(self, v):
            try:
                self.value = float(v) / 304.8
                return True
            except ValueError:
                return False

        def AsValueString(self):
            if self.StorageType == DB.StorageType.Double and self.value is not None:
                return '{:g}'.format(round(self.value * 304.8, 6))
            return None

        def AsString(self):
            return self.value

        def AsInteger(self):
            return int(self.value or 0)

        def AsDouble(self):
            return float(self.value or 0)
    DB.Param = Param

    class TextNoteType(ElementType):
        def __init__(self, doc, name=''):
            ElementType.__init__(self, doc, name)
            for bip in ('TEXT_FONT', 'TEXT_SIZE', 'TEXT_STYLE_BOLD', 'TEXT_STYLE_ITALIC',
                        'TEXT_STYLE_UNDERLINE', 'LINE_COLOR', 'TEXT_BACKGROUND',
                        'TEXT_BOX_VISIBILITY', 'TEXT_WIDTH_SCALE'):
                self.params.setdefault('BuiltInParameter.' + bip, Param(None))
    DB.TextNoteType = TextNoteType

    class FilledRegionType(ElementType):
        pass
    DB.FilledRegionType = FilledRegionType

    class FillPatternElement(Element):
        def GetFillPattern(self):
            return Bag(IsSolidFill=True, Target=DB.FillPatternTarget.Drafting)
    DB.FillPatternElement = FillPatternElement

    class ViewFamilyType(ElementType):
        ViewFamily = DB.ViewFamily.Drafting
    DB.ViewFamilyType = ViewFamilyType

    class View(Element):
        ViewType = DB.ViewType.DraftingView
        IsTemplate = False
        Scale = 50

        def __init__(self, doc, name=''):
            Element.__init__(self, doc, name)
            self.entity = None

        def GetEntity(self, schema):
            return self.entity or Bag(IsValid=lambda: False)

        def SetEntity(self, ent):
            self.entity = ent

        def DeleteEntity(self, schema):
            self.entity = None

        def CanViewBeDuplicated(self, opt):
            return True

        def Duplicate(self, opt):
            dup = type(self)(self.Document, self.Name + ' copy')
            dup.ViewType = self.ViewType
            dup.Scale = self.Scale
            return dup.Id
    DB.View = View

    class ViewDrafting(View):
        @staticmethod
        def Create(doc, type_id):
            return ViewDrafting(doc, 'Drafting 1')
    DB.ViewDrafting = ViewDrafting

    class Section(object):
        """TableSectionData: header starts with 1 row x 1 column."""

        def __init__(self):
            self.FirstRowNumber = 0
            self.FirstColumnNumber = 0
            self.NumberOfRows = 1
            self.NumberOfColumns = 1
            self.texts, self.styles, self.merges = {}, {}, []
            self.widths, self.heights = {}, {}

        @property
        def LastRowNumber(self):
            return self.NumberOfRows - 1

        @property
        def LastColumnNumber(self):
            return self.NumberOfColumns - 1

        def InsertRow(self, i):
            assert 0 <= i <= self.NumberOfRows
            self.NumberOfRows += 1

        def InsertColumn(self, i):
            assert 0 <= i <= self.NumberOfColumns
            self.NumberOfColumns += 1

        def _check(self, r, c):
            assert 0 <= r < self.NumberOfRows and 0 <= c < self.NumberOfColumns, (r, c)

        def SetColumnWidth(self, c, w):
            self._check(0, c)
            self.widths[c] = w

        def SetRowHeight(self, r, h):
            self._check(r, 0)
            self.heights[r] = h

        def MergeCells(self, m):
            self._check(m.b, m.r)
            self.merges.append(m)

        def SetCellType(self, r, c, t):
            self._check(r, c)

        def SetCellText(self, r, c, t):
            self._check(r, c)
            self.texts[(r, c)] = t

        def AllowOverrideCellStyle(self, r, c):
            return True

        def GetTableCellStyle(self, r, c):
            return TableCellStyle()

        reject_line_id = staticmethod(lambda eid: False)

        def SetCellStyle(self, r, c, st):
            self._check(r, c)
            for side in ('Top', 'Bottom', 'Left', 'Right'):
                eid = getattr(st, 'Border%sLineStyle' % side, None)
                if eid is not None and self.reject_line_id(eid):
                    raise ValueError("not a line style id")
            self.styles[(r, c)] = st

    class TableCellStyle(object):
        TextSize = 6.75             # what a default 3/32" header reports (points)

        def GetCellStyleOverrideOptions(self):
            return Bag()

        def SetCellStyleOverrideOptions(self, o):
            self.opts = o
    DB.TableCellStyle = TableCellStyle

    class TableMergedCell(object):
        def __init__(self, t, l, b, r):
            self.t, self.l, self.b, self.r = t, l, b, r
    DB.TableMergedCell = TableMergedCell

    class ScheduleField(object):
        def __init__(self, sf):
            self.FieldId = new_id()
            self.sf = sf
            self.IsHidden = False
            self.FieldType = sf.FieldType
            self.ParameterId = sf.ParameterId

        def GetName(self):
            return self.sf.name

    class Definition(object):
        def __init__(self, schedulable):
            self.schedulable = schedulable
            self.fields, self.filters = [], []

        def GetSchedulableFields(self):
            return list(self.schedulable)

        def AddField(self, sf):
            f = ScheduleField(sf)
            self.fields.append(f)
            return f

        def AddFilter(self, f):
            self.filters.append(f)

        def GetFieldCount(self):
            return len(self.fields)

        def GetField(self, i):
            return self.fields[i]

    class ViewSchedule(View):
        ViewType = DB.ViewType.Schedule
        IsTitleblockRevisionSchedule = False
        IsInternalKeynoteSchedule = False

        def __init__(self, doc, name=''):
            View.__init__(self, doc, name)
            mark = Bag(ParameterId=ElementId('BuiltInParameter.ALL_MODEL_MARK'),
                       FieldType=DB.ScheduleFieldType.Instance, name='Mark')
            self.Definition = Definition([mark])
            self.header = Section()
            self.rows = []           # elements shown in the body (data page)

        @staticmethod
        def CreateSchedule(doc, cat):
            return ViewSchedule(doc, 'Schedule 1')

        def GetTableData(self):
            header = self.header
            return Bag(GetSectionData=lambda s: header)

        def RefreshData(self):
            pass
    DB.ViewSchedule = ViewSchedule

    class ScheduleFilter(object):
        def __init__(self, fid, ftype, value):
            self.value = value
    DB.ScheduleFilter = ScheduleFilter

    class ScheduleSheetInstance(Element):
        IsTitleblockRevisionSchedule = False

        @staticmethod
        def Create(doc, sheet_id, sched_id, point):
            inst = ScheduleSheetInstance(doc, 'inst')
            inst.OwnerViewId, inst.ScheduleId, inst.Point = sheet_id, sched_id, point
            inst.Rotation = None
            return inst
    DB.ScheduleSheetInstance = ScheduleSheetInstance

    class TextElement(object):
        @staticmethod
        def GetMinimumAllowedWidth(doc, tid):
            return 0.001

        @staticmethod
        def GetMaximumAllowedWidth(doc, tid):
            return 10.0
    DB.TextElement = TextElement

    class TextNoteOptions(object):
        def __init__(self, tid):
            self.TypeId = tid
    DB.TextNoteOptions = TextNoteOptions

    class TextNote(Element):
        @staticmethod
        def Create(doc, vid, pos, width, text, opts):
            assert isinstance(text, str) and text
            n = TextNote(doc, '')
            n.OwnerViewId, n.pos, n.width, n.Text = vid, pos, width, text
            n.type_id = opts.TypeId
            return n

        def get_BoundingBox(self, view):
            h = 0.01 * view.Scale
            return Bag(Min=XYZ(self.pos.X, self.pos.Y - h, 0), Max=XYZ(self.pos.X + 0.2, self.pos.Y, 0))
    DB.TextNote = TextNote

    class FilledRegion(Element):
        @staticmethod
        def Create(doc, tid, vid, loops):
            r = FilledRegion(doc, '')
            r.OwnerViewId, r.type_id = vid, tid
            assert loops.Count == 1
            return r

        def SetLineStyleId(self, i):
            self.line_style = i
    DB.FilledRegion = FilledRegion

    class CurveElement(Element):
        pass
    DB.CurveElement = CurveElement
    DB.Category = Bag(GetCategory=lambda doc, bic: doc.Settings.Categories.get_Item(bic))

    class GraphicsStyle(Element):
        pass

    class Category(object):
        def __init__(self, doc, name):
            self.Id = new_id()              # not a doc element, like Revit
            self.Name = name
            self.SubCategories = []
            self.gs = GraphicsStyle(doc, name)
            self.gs.GraphicsStyleCategory = self
            doc.categories[self.Id.Value] = self

        def GetGraphicsStyle(self, t):
            return self.gs

        def SetLineWeight(self, w, t):
            self.weight = w

    class ElementTransformUtils(object):
        @staticmethod
        def MoveElement(doc, eid, delta):
            el = doc.GetElement(eid)
            el.pos = XYZ(el.pos.X + delta.X, el.pos.Y + delta.Y, 0)
    DB.ElementTransformUtils = ElementTransformUtils

    class TransactionGroup(object):
        def __init__(self, doc, name):
            self.doc, self.name = doc, name

        def Start(self):
            return DB.TransactionStatus.Started

        def Assimilate(self):
            self.doc.groups = getattr(self.doc, 'groups', []) + [self.name]

        def RollBack(self):
            pass

        def Dispose(self):
            pass
    DB.TransactionGroup = TransactionGroup

    class Transaction(object):
        def __init__(self, doc, name):
            self.doc, self.name, self.state = doc, name, 'new'

        def Start(self):
            assert self.doc.open_tx is None, "nested transaction"
            self.doc.open_tx = self
            self.state = 'started'

        def Commit(self):
            self.doc.open_tx = None
            self.state = 'committed'
            self.doc.committed.append(self.name)
            return DB.TransactionStatus.Committed

        def RollBack(self):
            self.doc.open_tx = None
            self.state = 'rolled back'

        def HasStarted(self):
            return self.state != 'new'

        def HasEnded(self):
            return self.state in ('committed', 'rolled back')

        def Dispose(self):
            pass
    DB.Transaction = Transaction

    class Collector(object):
        def __init__(self, doc, view_id=None):
            self.items = list(doc.elements.values())
            if view_id is not None:
                self.items = [e for e in self.items if getattr(e, 'OwnerViewId', None) == view_id]

        def OfClass(self, cls):
            self.items = [e for e in self.items if isinstance(e, cls)]
            return self

        def WhereElementIsNotElementType(self):
            self.items = [e for e in self.items if not isinstance(e, ElementType)]
            return self

        def ToElements(self):
            return list(self.items)

        def FirstElement(self):
            return self.items[0] if self.items else None

        def __iter__(self):
            return iter(list(self.items))
    DB.FilteredElementCollector = Collector

    class Document(object):
        def __init__(self):
            self.elements = {}
            self.categories = {}
            self.open_tx = None
            self.committed = []
            self.PathName = ''
            self.Title = 'Fake Project'
            self.ActiveView = None
            self.Application = Bag(ShortCurveTolerance=0.0025)
            doc = self
            lines = Category(self, 'Lines')
            invisible = Category(self, '<Invisible lines>')

            def new_sub(parent, name):
                assert doc.open_tx is not None, "NewSubcategory outside a transaction"
                c = Category(doc, name)
                parent.SubCategories.append(c)
                return c
            cats = {DB.BuiltInCategory.OST_Lines: lines,
                    DB.BuiltInCategory.OST_InvisibleLines: invisible}
            self.Settings = Bag(Categories=Bag(get_Item=lambda k: cats[k], NewSubcategory=new_sub))

            def new_curve(view, line):
                assert doc.open_tx is not None
                c = CurveElement(doc, '')
                c.OwnerViewId, c.line, c.LineStyle = view.Id, line, None
                return c
            self.Create = Bag(NewDetailCurve=new_curve)
            self.default_text_type = TextNoteType(self, 'Text 2.5mm')

        def add(self, el):
            self.elements[el.Id.Value] = el

        def GetElement(self, eid):
            return self.elements.get(getattr(eid, 'Value', eid))

        def GetDefaultElementTypeId(self, group):
            return self.default_text_type.Id

        def Delete(self, ids):
            if isinstance(ids, ElementId):
                ids = [ids]
            for i in ids:
                el = self.elements.pop(i.Value, None)
                if isinstance(el, ViewSchedule):        # its sheet instances go too
                    for k, e in list(self.elements.items()):
                        if isinstance(e, ScheduleSheetInstance) and e.ScheduleId == el.Id:
                            del self.elements[k]

        def Regenerate(self):
            pass
    DB.Document = Document

    # ── Extensible Storage ───────────────────────────────────────────
    ES = types.ModuleType('Autodesk.Revit.DB.ExtensibleStorage')
    schemas = {}

    class Generic(object):
        def __init__(self, fn):
            self.fn = fn

        def __getitem__(self, t):
            return self.fn

    class Entity(object):
        def __init__(self, schema):
            self.schema, self.data = schema, {}
            self.Get = Generic(lambda f: self.data.get(getattr(f, 'name', f)))
            self.Set = Generic(lambda f, v: self.data.__setitem__(getattr(f, 'name', f), v))

        def IsValid(self):
            return True

    class Schema(object):
        @staticmethod
        def Lookup(guid):
            return schemas.get(str(guid))

        def GetField(self, name):
            return Bag(name=name)

    class SchemaBuilder(object):
        def __init__(self, guid):
            self.guid = guid

        def SetSchemaName(self, n):
            pass

        def SetReadAccessLevel(self, a):
            pass

        def SetWriteAccessLevel(self, a):
            pass

        def AddSimpleField(self, name, t):
            pass

        def Finish(self):
            s = Schema()
            schemas[str(self.guid)] = s
            return s

    ES.Entity, ES.Schema, ES.SchemaBuilder = Entity, Schema, SchemaBuilder
    ES.AccessLevel = enum('AccessLevel')
    return DB, ES


def build_fake_system():
    clr = types.ModuleType('clr')
    clr.AddReference = lambda name: None
    System = types.ModuleType('System')

    class Guid(object):
        def __init__(self, s):
            self.s = s

        def __str__(self):
            return self.s
    System.Guid = Guid
    System.String = str
    System.Type = Bag(GetType=lambda n: n)

    Coll = types.ModuleType('System.Collections.Generic')

    class List(list):
        def __class_getitem__(cls, item):
            return cls

        def Add(self, x):
            self.append(x)

        @property
        def Count(self):
            return len(self)
    Coll.List = List

    Data = types.ModuleType('System.Data')

    class DataTable(object):
        def __init__(self):
            self.Columns = Bag(Add=lambda n: None)
            self.Rows = Bag(Add=lambda r: self._rows.append(r))
            self._rows = []

        def NewRow(self):
            return {}

        @property
        def DefaultView(self):
            return list(self._rows)
    Data.DataTable = DataTable

    Windows = types.ModuleType('System.Windows')
    Windows.Visibility = enum('Visibility')
    Controls = types.ModuleType('System.Windows.Controls')

    class ComboBoxItem(object):
        Content = None
    Controls.ComboBoxItem = ComboBoxItem
    Controls.DataGridCellInfo = lambda item, col: Bag(Item=item, Column=col)
    Controls.DataGridLength = lambda w: w

    class DataGridTemplateColumn(object):
        Header = Width = CellTemplate = None
    Controls.DataGridTemplateColumn = DataGridTemplateColumn
    Controls.RadioButton = lambda: FakeRadio()
    Markup = types.ModuleType('System.Windows.Markup')
    Markup.XamlReader = Bag(Parse=lambda x: ET.fromstring(x) is not None and x)
    Input = types.ModuleType('System.Windows.Input')
    Input.Key = enum('Key')

    Win32 = types.ModuleType('Microsoft.Win32')

    class FileDialog(object):
        queue = []

        def __init__(self):
            self.FileName = ''

        def ShowDialog(self, owner=None):
            if not FileDialog.queue:
                return False
            self.FileName = FileDialog.queue.pop(0)
            return True
    Win32.OpenFileDialog = Win32.SaveFileDialog = FileDialog
    Win32.queue = FileDialog.queue
    Microsoft = types.ModuleType('Microsoft')
    Microsoft.Win32 = Win32
    return {'clr': clr, 'System': System, 'System.Collections': types.ModuleType('System.Collections'),
            'System.Collections.Generic': Coll, 'System.Data': Data,
            'System.Windows': Windows, 'System.Windows.Controls': Controls,
            'System.Windows.Markup': Markup, 'System.Windows.Input': Input,
            'Microsoft': Microsoft, 'Microsoft.Win32': Win32}


# ── FAKE WPF CONTROLS + WINDOW ──

class Items(list):
    def Clear(self):
        del self[:]

    def Add(self, x):
        self.append(x)

    @property
    def Count(self):
        return len(self)

    def Refresh(self):
        pass


class Ctl(object):
    def __init__(self, tag, attrs):
        self.tag = tag
        self.Text = attrs.get('Text', '')
        self.IsEnabled = attrs.get('IsEnabled', 'True') == 'True'
        self.Visibility = attrs.get('Visibility', 'Visibility.Visible')
        self.Content = attrs.get('Content')
        self._checked = attrs.get('IsChecked') == 'True'
        self.Children = Items()
        self.Items = Items()
        self.Columns = Items()
        self.SelectedCells = Items()
        self._index = -1
        self._source = None
        for ev in ('Click', 'Checked', 'SelectionChanged', 'TextChanged', 'LostFocus',
                   'KeyDown', 'SelectedCellsChanged'):
            setattr(self, ev, Event())

    # CheckBox / RadioButton
    @property
    def IsChecked(self):
        return self._checked

    @IsChecked.setter
    def IsChecked(self, v):
        was = self._checked
        self._checked = v
        if v and not was:
            self.Checked.fire(self, None)

    # ComboBox
    @property
    def SelectedIndex(self):
        return self._index

    @SelectedIndex.setter
    def SelectedIndex(self, i):
        changed = i != self._index
        self._index = i
        if changed:
            self.SelectionChanged.fire(self, None)

    @property
    def SelectedItem(self):
        if self.tag == 'TabControl':
            return getattr(self, '_tab', None)
        return self.Items[self._index] if 0 <= self._index < len(self.Items) else None

    @SelectedItem.setter
    def SelectedItem(self, v):
        self._tab = v

    # DataGrid
    @property
    def ItemsSource(self):
        return self._source

    @ItemsSource.setter
    def ItemsSource(self, v):
        self._source = v
        if self.tag == 'DataGrid':
            self.Items = Items(v or [])

    def ScrollIntoView(self, item):
        pass

    def UpdateTarget(self):
        pass


class FakeRadio(Ctl):
    def __init__(self):
        Ctl.__init__(self, 'RadioButton', {})
        self.Style = self.GroupName = self.ToolTip = None


def make_fake_wpf_base():
    mod = types.ModuleType('GUI.WPF_Base')

    class T3WPFWindow(object):
        def __init__(self, xaml_path):
            root = ET.parse(xaml_path).getroot()
            for el in root.iter():
                name = el.get(XNS + 'Name')
                if name:
                    tag = el.tag.rsplit('}', 1)[-1]
                    setattr(self, name, Ctl(tag, el.attrib))
            self.radio_groups = {}
            self.Content = None

        def FindResource(self, key):
            if key == 'T3.Text':
                return Bag(Color=Bag(ToString=lambda: '#FF18181B'))
            return object()

        def set_items_source(self, grid, items):
            grid.ItemsSource = list(items)

        def toggle_all_rows(self, grid, prop, value):
            for r in grid.Items:
                setattr(r, prop, bool(value))

        def sync_header_checkbox(self, cb, grid, prop):
            pass

        def enable_bulk_tick(self, *a, **k):
            return None

        def _do_events(self):
            pass

        def begin_progress(self, maximum=100, disable=None):
            self.progress = []

        def step_progress(self, value, message=None):
            self.progress.append(value)
            return True

        def end_progress(self):
            pass
    mod.T3WPFWindow = T3WPFWindow
    return mod


def make_fake_t3dialog():
    mod = types.ModuleType('GUI.T3Dialog')
    mod.log = []
    mod.answer = [True]

    def rec(kind):
        def fn(message, title='', **kw):
            mod.log.append((kind, title, message, kw.get('details')))
            return mod.answer[0] if kind == 'confirm' else True
        return fn
    for k in ('show_info', 'show_warning', 'show_error', 'confirm'):
        setattr(mod, k, rec(k))
    return mod


# ── THE FLOW ──

@unittest.skipIf(openpyxl is None, "openpyxl not installed")
class ManaSchedFlowTest(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.saved_modules = dict(sys.modules)
        DB, ES = build_fake_db()
        autodesk = types.ModuleType('Autodesk')
        revit = types.ModuleType('Autodesk.Revit')
        revit.DB = DB
        autodesk.Revit = revit
        DB.ExtensibleStorage = ES
        fakes = build_fake_system()
        fakes.update({'Autodesk': autodesk, 'Autodesk.Revit': revit,
                      'Autodesk.Revit.DB': DB, 'Autodesk.Revit.DB.ExtensibleStorage': ES})
        pyrevit = types.ModuleType('pyrevit')
        pyrevit.DB = DB
        fakes['pyrevit'] = pyrevit
        gui = types.ModuleType('GUI')
        gui.__path__ = [os.path.join(LIB_DIR, 'GUI')]
        cls.t3dialog = make_fake_t3dialog()
        gui.T3Dialog = cls.t3dialog
        fakes.update({'GUI': gui, 'GUI.WPF_Base': make_fake_wpf_base(),
                      'GUI.T3Dialog': cls.t3dialog})
        for name in list(sys.modules):
            if name.startswith(('Snippets', 'GUI', 'core')):
                del sys.modules[name]
        sys.modules.update(fakes)
        if LIB_DIR not in sys.path:
            sys.path.insert(0, LIB_DIR)
        cls.DB = DB
        cls.files = fakes['Microsoft.Win32'].queue
        cls.tmp = tempfile.mkdtemp()
        os.environ['APPDATA'] = cls.tmp
        import GUI.ManaSchedDialog as dlg
        cls.dlg = dlg
        cls.etr = sys.modules['Snippets.excel_table_revit']

    @classmethod
    def tearDownClass(cls):
        sys.modules.clear()
        sys.modules.update(cls.saved_modules)
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # ── fixtures ────────────────────────────────────────────────────
    def make_workbook(self, path, mark='D01'):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Doors'
        ws['A1'] = 'DOOR SCHEDULE'
        ws.merge_cells('A1:C1')
        ws['A1'].font = Font(bold=True, size=14)
        ws['A1'].fill = PatternFill('solid', fgColor='DDEBF7')
        thin = Side(style='thin')
        for i, h in enumerate(['Mark', 'Width', 'Height']):
            ws.cell(2, i + 1, h).border = Border(bottom=thin, top=thin, left=thin, right=thin)
        ws.append([mark, 900, 2100])
        ws.append(['D02', 1200, 2400])
        ws['E1'] = 'note'
        wb.defined_names['DoorTable'] = DefinedName('DoorTable', attr_text="'Doors'!$A$2:$C$4")
        other = wb.create_sheet('Windows')
        other['A1'] = 'W01'
        wb.save(path)

    def make_doc(self):
        DB = self.DB
        doc = DB.Document()
        DB.ViewFamilyType(doc, 'Drafting View')
        DB.FilledRegionType(doc, 'Solid Black')
        DB.FillPatternElement(doc, '<Solid fill>')
        legend = DB.View(doc, 'Legend 1')
        legend.ViewType = DB.ViewType.Legend
        # a real schedule with two doors, for the Schedule Data page
        sched = DB.ViewSchedule(doc, 'Door Schedule')
        mark_sf = sched.Definition.schedulable[0]
        width_sf = Bag(ParameterId=DB.ElementId(-2001), FieldType=DB.ScheduleFieldType.Instance,
                       name='Width')
        sched.Definition.AddField(mark_sf)
        sched.Definition.AddField(width_sf)
        mark_id = DB.ElementId('BuiltInParameter.ALL_MODEL_MARK')
        for mark, width in (('D01', 900), ('D02', 1200)):
            el = DB.Element(doc, 'Door')
            el.OwnerViewId = sched.Id
            el.Parameters = [
                DB.Param(DB.StorageType.String, mark, pid=mark_id),
                DB.Param(DB.StorageType.Double, width / 304.8, pid=DB.ElementId(-2001)),
            ]
            for p in el.Parameters:
                p.Element = el
            el.LookupParameter = lambda n, el=el: None
        sheet = DB.View(doc, 'A101')
        return doc, sched, sheet

    def open_window(self, doc):
        revit = Bag(ActiveUIDocument=Bag(Document=doc, RequestViewChange=lambda v: None))
        return self.dlg.ManaSchedWindow(self.tmp, revit)

    # ── the test ────────────────────────────────────────────────────
    def test_full_flow(self):
        DB, etr = self.DB, self.etr
        path = os.path.join(self.tmp, 'doors.xlsx')
        self.make_workbook(path)
        doc, sched, sheet = self.make_doc()
        win = self.open_window(doc)
        self.assertEqual(win.txt_primary.Text, "Create Table")
        self.assertEqual(len(win._table_rows), 0)

        # ── New Table: open workbook -> sheet tabs + viewer ──────────
        self.files.append(path)
        win.btn_browse.Click.fire()
        self.assertEqual([str(r.Content) for r in win.pnl_sheet_tabs.Children], ['Doors', 'Windows'])
        self.assertEqual(win._sheet, 'Doors')
        self.assertEqual(len(win.dg_sheet.Columns), 1 + 5)              # '#' + A..E
        self.assertEqual(len(win.dg_sheet.Items), 4)
        labels = [i.Content for i in win.cmb_range.Items]
        self.assertEqual(labels, ['Selected cells', 'Used range', 'DoorTable'])
        self.assertEqual(win.txt_range.Text, 'A1:E4')                   # used range
        self.assertEqual(len(win.dg_sheet.SelectedCells), 4 * 5)        # highlighted
        self.assertEqual(win.dg_sheet.Items[0]['b0'], '#DDEBF7')         # fill shown
        self.assertEqual(win.dg_sheet.Items[0]['w0'], 'Bold')
        self.assertEqual(win.txt_name.Text, 'doors - Doors')

        # drag over B2:C3
        cols = list(win.dg_sheet.Columns)
        items = win.dg_sheet.Items
        win.dg_sheet.SelectedCells = Items(Bag(Item=items[r], Column=cols[c])
                                           for r in (1, 2) for c in (2, 3))
        win.dg_sheet.SelectedCellsChanged.fire()
        self.assertEqual(win.txt_range.Text, 'B2:C3')
        self.assertEqual(win.cmb_range.SelectedIndex, 0)
        self.assertIn('B2:C3', win.txt_selection.Text)
        self.assertIn('2 rows × 2 columns', win.txt_summary.Text)

        # pick the named range -> fills the box and selects its cells
        win.cmb_range.SelectedIndex = 2
        self.assertEqual(win.txt_range.Text, 'A2:C4')
        self.assertEqual(len(win.dg_sheet.SelectedCells), 3 * 3)
        self.assertEqual(win._range_for_read(), 'DoorTable')

        # type a range
        win.txt_range.Text = 'a1:c4'
        win.txt_range.LostFocus.fire()
        self.assertEqual(win.txt_range.Text, 'A1:C4')
        self.assertEqual(win.cmb_range.SelectedIndex, 0)
        self.assertEqual(win._range_for_read(), 'A1:C4')

        # bad range -> readable message, nothing created
        win.txt_range.Text = 'nope'
        win.txt_range.LostFocus.fire()
        self.assertIn('not a cell reference', win.txt_summary.Text)
        win.txt_range.Text = 'A1:C4'
        win.txt_range.LostFocus.fire()

        # switch sheet tab and back
        win.pnl_sheet_tabs.Children[1].IsChecked = True
        self.assertEqual(win._sheet, 'Windows')
        self.assertEqual(win.txt_range.Text, 'A1:A1')
        win.pnl_sheet_tabs.Children[1]._checked = False
        win.pnl_sheet_tabs.Children[0]._checked = False
        win.pnl_sheet_tabs.Children[0].IsChecked = True
        win.txt_range.Text = 'A1:C4'
        win.txt_range.LostFocus.fire()

        # ── create drafting view ─────────────────────────────────────
        win.cmb_kind.SelectedIndex = 1
        win.btn_primary.Click.fire()
        drafting = [v for v in doc.elements.values() if isinstance(v, DB.ViewDrafting)]
        self.assertEqual(len(drafting), 1, self.t3dialog.log[-3:])
        notes = [n for n in doc.elements.values()
                 if isinstance(n, DB.TextNote) and n.OwnerViewId == drafting[0].Id]
        self.assertEqual(sorted(n.Text for n in notes),
                         sorted(['DOOR SCHEDULE', 'Mark', 'Width', 'Height',
                                 'D01', '900', '2100', 'D02', '1200', '2400']))
        fills = [r for r in doc.elements.values() if isinstance(r, DB.FilledRegion)]
        self.assertEqual(len(fills), 1)
        curves = [c for c in doc.elements.values() if isinstance(c, DB.CurveElement)]
        self.assertTrue(curves and all(c.LineStyle is not None for c in curves))
        self.assertIsNone(doc.open_tx)
        self.assertEqual(etr.get_link(drafting[0])['range'], 'A1:C4')
        self.assertEqual(len(win._table_rows), 1)

        # ── create legend (named range) ──────────────────────────────
        win.cmb_range.SelectedIndex = 2
        win.cmb_kind.SelectedIndex = 2
        win.txt_name.Text = 'Door legend'
        win.btn_primary.Click.fire()
        legends = [v for v in doc.elements.values()
                   if isinstance(v, DB.View) and v.ViewType == DB.ViewType.Legend]
        self.assertEqual(len(legends), 2)
        self.assertEqual(etr.get_link(legends[1])['range'], 'DoorTable')

        # ── create schedule, put it on a sheet ──────────────────────
        win.cmb_kind.SelectedIndex = 0
        win.txt_name.Text = 'Door table'
        win.btn_primary.Click.fire()
        tables = [v for v in doc.elements.values()
                  if isinstance(v, DB.ViewSchedule) and v.Name == 'Door table']
        self.assertEqual(len(tables), 1, self.t3dialog.log[-3:])
        hdr = tables[0].header
        self.assertEqual((hdr.NumberOfRows, hdr.NumberOfColumns), (3, 3))   # A2:C4
        self.assertEqual(hdr.texts[(0, 0)], 'Mark')
        self.assertEqual(hdr.texts[(2, 2)], '2400')
        # borders are line style categories; grid lines stay on or Revit hides them all
        self.assertIs(tables[0].Definition.ShowGridLines, True)
        line = lambda r, c, side: doc.categories[getattr(hdr.styles[(r, c)], side).Value].Name  # noqa: E731
        # row 2 has no borders of its own: its top is row 1's bottom line, not invisible
        self.assertEqual(line(1, 0, 'BorderTopLineStyle'), line(0, 0, 'BorderBottomLineStyle'))
        self.assertTrue(line(1, 0, 'BorderTopLineStyle').startswith(etr.PREFIX))
        self.assertEqual(line(2, 0, 'BorderBottomLineStyle'), '<Invisible lines>')
        self.assertEqual(tables[0].Definition.filters[0].value, etr.NO_ROWS_TOKEN)
        DB.ScheduleSheetInstance.Create(doc, sheet.Id, tables[0].Id, DB.XYZ(1, 2, 0))
        self.assertEqual(len(win._table_rows), 3)
        self.assertTrue(all(r.StatusText == 'Up to date' for r in win._table_rows))
        # the Excel-table schedule is not offered on the Schedule Data page
        self.assertNotIn('Door table', [n for n, _ in win._schedules])

        # ── Linked Tables: edit Excel -> changed -> update ───────────
        win.nav_new._checked = False            # WPF unchecks the rest of the group
        win.nav_tables.IsChecked = True
        self.assertEqual(win.txt_primary.Text, 'Update Tables')
        os.utime(path, None)
        self.make_workbook(path, mark='D01-A')
        win._load_tables()
        self.assertEqual(sorted(r.StatusText for r in win._table_rows), ['Excel changed'] * 3)
        doc.groups = []
        win.btn_primary.Click.fire()                       # nothing ticked -> all changed
        self.assertEqual(doc.groups, ['T3Lab: Update Excel tables'])     # one undo step
        self.assertEqual(win.progress, [0, 1, 2])
        self.assertEqual(sorted(r.StatusText for r in win._table_rows), ['Up to date'] * 3,
                         self.t3dialog.log[-3:])
        new_table = [v for v in doc.elements.values()
                     if isinstance(v, DB.ViewSchedule) and v.Name == 'Door table']
        self.assertEqual(len(new_table), 1)
        self.assertNotEqual(new_table[0].Id, tables[0].Id)               # rebuilt
        insts = [i for i in doc.elements.values() if isinstance(i, DB.ScheduleSheetInstance)]
        self.assertEqual([(i.ScheduleId, i.OwnerViewId) for i in insts],
                         [(new_table[0].Id, sheet.Id)])                  # re-placed
        notes = [n for n in doc.elements.values()
                 if isinstance(n, DB.TextNote) and n.OwnerViewId == drafting[0].Id]
        self.assertIn('D01-A', [n.Text for n in notes])
        self.assertNotIn('D01', [n.Text for n in notes])                 # old drawing gone

        # the open schedule cannot be rebuilt: a clear message, nothing changed
        doc.ActiveView = new_table[0]
        win._table_rows[[r.name for r in win._table_rows].index('Door table')].is_checked = True
        win.btn_primary.Click.fire()
        self.assertIn('active view', self.t3dialog.log[-1][3])
        self.assertIsNone(doc.open_tx)
        doc.ActiveView = None
        for r in win._table_rows:
            r.is_checked = False

        # sheet renamed in Excel -> "Read error", not "File missing"
        wb = openpyxl.load_workbook(path)
        wb['Doors'].title = 'Doors old'
        wb.save(path)
        win._load_tables()
        self.assertEqual(sorted(r.StatusText for r in win._table_rows), ['Read error'] * 3)
        self.make_workbook(path, mark='D01-A')

        # file missing
        os.rename(path, path + '.bak')
        win._load_tables()
        self.assertEqual(sorted(r.StatusText for r in win._table_rows), ['File missing'] * 3)
        os.rename(path + '.bak', path)
        win._load_tables()

        # unlink one
        win._table_rows[0].is_checked = True
        win.btn_tbl_unlink.Click.fire()
        self.assertEqual(len(win._table_rows), 2)

        # ── Schedule Data: export -> edit -> import -> apply ────────
        log_start = len(self.t3dialog.log)
        win.nav_tables._checked = False
        win.nav_data.IsChecked = True
        self.assertEqual(win.txt_primary.Text, 'Export to Excel')
        row = [r for r in win._sched_rows if r.name == 'Door Schedule'][0]
        row.is_checked = True
        out = os.path.join(self.tmp, 'export.xlsx')
        self.files.append(out)
        self.dlg.os.startfile = lambda p: None
        self.t3dialog.answer[0] = False                     # "Open in Excel?" -> Not now
        win.btn_primary.Click.fire()
        self.t3dialog.answer[0] = True
        self.assertTrue(os.path.isfile(out), self.t3dialog.log[-3:])
        wb = openpyxl.load_workbook(out)
        ws = wb['Door Schedule']
        self.assertEqual([c.value for c in ws[1]], ['Element ID', 'Mark', 'Width'])
        ws['B2'] = 'D01-NEW'
        ws['C3'] = 1250
        wb.save(out)
        self.files.append(out)
        win.btn_import.Click.fire()
        got = sorted((r.field, r.old, r.new) for r in win._change_rows)
        self.assertEqual(got, [('Mark', 'D01', 'D01-NEW'), ('Width', '1200', '1250')])
        self.assertTrue(win.btn_apply.IsEnabled)
        win.btn_apply.Click.fire()
        doors = [e for e in doc.elements.values() if getattr(e, 'OwnerViewId', None) == sched.Id
                 and not isinstance(e, DB.View)]
        self.assertEqual(doors[0].Parameters[0].value, 'D01-NEW')
        self.assertAlmostEqual(doors[1].Parameters[1].value * 304.8, 1250)
        self.assertEqual(win._change_rows, [])
        self.assertIsNone(doc.open_tx)
        errors = [e for e in self.t3dialog.log[log_start:] if e[0] in ('show_error', 'show_warning')]
        self.assertEqual(errors, [])

    def test_a_text_value_that_looks_like_a_number_is_a_change(self):
        doc, sched, _sheet = self.make_doc()
        sd = sys.modules['Snippets.schedule_data']
        doors = [e for e in doc.elements.values() if getattr(e, 'OwnerViewId', None) == sched.Id
                 and not isinstance(e, self.DB.View)]
        doors[0].Parameters[0].value = '05'
        fields, live, order = sd.schedule_values(doc, sched)
        eid = order[0]

        def new_values(mark, width):
            changes = sd.diff_rows('Door Schedule', fields, live,
                                   [(eid, {'Mark': mark, 'Width': width})])
            return [(c['field'], c['old'], c['new']) for c in changes]
        self.assertEqual(new_values('5', '900'), [('Mark', '05', '5')])
        self.assertEqual(new_values('05', '900.0'), [])         # the same number is no change

    def test_rejected_border_id_keeps_the_cell_style(self):
        """A Revit that refuses the category id gets the GraphicsStyle id instead."""
        DB, etr = self.DB, self.etr
        path = os.path.join(self.tmp, 'doors.xlsx')
        self.make_workbook(path)
        doc = self.make_doc()[0]
        table = etr.xt.read_table(path, 'Doors', 'A2:C4')
        vs = DB.ViewSchedule(doc, 'T')
        vs.header.reject_line_id = lambda eid: eid.Value in doc.categories
        doc.open_tx = 'test'
        styled = etr._fill_header(doc, vs, table, etr.xt.build_layout(table), True, 1.0,
                                  etr._Styles(doc))
        self.assertEqual(styled, 9)
        top = vs.header.styles[(0, 0)]
        self.assertTrue(doc.GetElement(top.BorderTopLineStyle).Name.startswith(etr.PREFIX))
        self.assertTrue(top.IsFontBold is False and top.BackgroundColor is not None)


    def test_google_sheet_flow(self):
        """Paste a Google Sheets link, create a table, the sheet changes, update,
        then the network drops."""
        DB, etr = self.DB, self.etr
        gs = sys.modules['Snippets.gsheet_source']
        book = os.path.join(self.tmp, 'google_source.xlsx')
        self.make_workbook(book)
        state = {'online': True}

        def fake_fetch(url):
            self.assertTrue(url.endswith('/export?format=xlsx'))
            if not state['online']:
                raise OSError('network down')
            with open(book, 'rb') as fh:
                return fh.read()
        saved = gs._fetch_urllib, gs._fetch_dotnet
        gs._fetch_urllib = fake_fetch
        gs._fetch_dotnet = lambda url: (_ for _ in ()).throw(OSError('no .NET here'))
        try:
            doc, sched, sheet = self.make_doc()
            win = self.open_window(doc)
            link = 'https://docs.google.com/spreadsheets/d/1XWJLkAwch5GXAt_7zOFDcg8Wm8Xv29_8PWuuW15qmAE/edit#gid=0'
            win.txt_file.Text = link
            win.btn_open_link.Click.fire()
            self.assertEqual([str(r.Content) for r in win.pnl_sheet_tabs.Children], ['Doors', 'Windows'])
            self.assertEqual(win.txt_file.Text,
                             'https://docs.google.com/spreadsheets/d/1XWJLkAwch5GXAt_7zOFDcg8Wm8Xv29_8PWuuW15qmAE/edit')
            self.assertEqual(win.txt_name.Text, 'Google Sheet - Doors')
            win.cmb_kind.SelectedIndex = 1
            win.btn_primary.Click.fire()
            view = [v for v in doc.elements.values() if isinstance(v, DB.ViewDrafting)][-1]
            info = etr.get_link(view)
            self.assertTrue(info['gsheet'].endswith('/edit'))
            row = win._table_rows[-1]
            self.assertTrue(row.source.startswith('Google Sheet'))
            self.assertEqual(row.StatusText, 'Up to date')

            # the sheet is edited online -> "Sheet changed" -> update
            self.make_workbook(book, mark='G-01')
            win._load_tables()
            self.assertEqual(win._table_rows[-1].StatusText, 'Sheet changed')
            win.nav_new._checked = False
            win.nav_tables.IsChecked = True
            win.btn_primary.Click.fire()
            self.assertEqual(win._table_rows[-1].StatusText, 'Up to date')
            notes = [n.Text for n in doc.elements.values()
                     if isinstance(n, DB.TextNote) and n.OwnerViewId == view.Id]
            self.assertIn('G-01', notes)

            # offline: a warning status, not an error
            state['online'] = False
            win._load_tables()
            self.assertEqual(win._table_rows[-1].StatusText, 'Offline')
            self.assertEqual(win._table_rows[-1].Severity, 'Warning')

            # a private sheet: Google's sign-in page
            state['online'] = True
            gs._fetch_urllib = lambda url: b'<!DOCTYPE html><html>Sign in</html>'
            win.nav_tables._checked = False
            win.nav_new.IsChecked = True
            win.txt_file.Text = link
            win.btn_open_link.Click.fire()
            self.assertEqual(self.t3dialog.log[-1][0], 'show_error')
            self.assertIn('Anyone with the link', self.t3dialog.log[-1][2])
        finally:
            gs._fetch_urllib, gs._fetch_dotnet = saved


if __name__ == '__main__':
    unittest.main(verbosity=1)
