# -*- coding: utf-8 -*-
"""Parameter Manager — event handling for the Parameter Manager launcher window."""

import os
import codecs
import builtins as __builtin__

import clr
clr.AddReference('System')
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')

import System
from System.Windows import (Window, Thickness, GridLength, GridUnitType, HorizontalAlignment,
                            VerticalAlignment, FontWeights, Visibility)
from System.Windows.Controls import (StackPanel, TextBlock, TextBox, Button,
                                      ComboBox, ComboBoxItem, DataGrid, Orientation,
                                      DataGridTextColumn, ScrollViewer, ListBox,
                                      ListBoxItem, SelectionMode)
import System.Windows.Controls as WPFControls
WPFGrid = WPFControls.Grid
WPFRowDefinition = WPFControls.RowDefinition
WPFColumnDefinition = WPFControls.ColumnDefinition
WPFBorder = WPFControls.Border

from System.Windows.Media import BrushConverter, SolidColorBrush
from System.Windows.Data import Binding as WPFBinding
from System.Windows.Controls import DataGridLength
from System.Collections.ObjectModel import ObservableCollection
from System import Object
from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
from System.Reflection import BindingFlags

from pyrevit import revit, DB, forms, script
from GUI.WPF_Base import T3WPFWindow, to_items_source
from GUI.T3Dialog import show_error, show_info, show_warning, confirm as t3_confirm
from GUI import t3_code_ui as t3ui


_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'ManaPara.xaml')

_brush_converter = BrushConverter()

def _hex_brush(hex_color):
    try:
        return _brush_converter.ConvertFromString(hex_color)
    except:
        return SolidColorBrush()


# ============================================================================
# VERSION HELPERS
# ============================================================================
from Snippets._compat import make_eid, eid_value
from Snippets._project_params import definition_key, delete_project_parameters
from Snippets import param_transfer as pt
from Snippets import param_values
from Snippets import requirement_table as rt
from Snippets import doc_transfer as dt
from GUI.TransferShell import TransferSources
from GUI.ExcelColumnMapDialog import read_records

def _eid_int(element_id):
    """ElementId integer value — compatible across Revit 2020-2027+."""
    return eid_value(element_id)


def _get_revit_version():
    try:
        return int(revit.doc.Application.VersionNumber)
    except:
        return 2024


# ============================================================================
# MODULE-LEVEL HELPER FUNCTIONS (used by dialog classes and window methods)
# ============================================================================

def _get_group_name_from_definition(definition):
    """Return (group_display_name, group_id) — compatible across versions."""
    try:
        if hasattr(definition, 'GetGroupTypeId'):
            group_type_id = definition.GetGroupTypeId()
            if group_type_id and hasattr(group_type_id, 'TypeId'):
                try:
                    label = DB.LabelUtils.GetLabelForGroup(group_type_id)
                    if label:
                        return label, group_type_id
                except:
                    pass
                type_id_str = group_type_id.TypeId
                if type_id_str:
                    parts = type_id_str.split(':')
                    name = parts[-1] if len(parts) > 1 else parts[0]
                    name = name.split('-')[0]
                    name = name.replace('autodesk.parameter.group.', '')
                    name = name.replace('.', ' ').title()
                    return name, group_type_id
    except:
        pass

    try:
        param_group_enum = definition.ParameterGroup
        group_name = str(param_group_enum).replace('PG_', '').replace('_', ' ').title()
        return group_name, param_group_enum
    except:
        pass

    return "Unknown", None


def _get_parameter_data_type(definition):
    """Return readable data type string — compatible across versions."""
    try:
        if hasattr(definition, 'GetDataType'):
            spec_type_id = definition.GetDataType()
            try:
                label = DB.LabelUtils.GetLabelForSpec(spec_type_id)
                if label:
                    return label
            except:
                pass

            type_id_str = spec_type_id.TypeId if hasattr(spec_type_id, 'TypeId') else str(spec_type_id)
            if type_id_str and 'autodesk.spec' in type_id_str.lower():
                parts = type_id_str.split(':')
                if len(parts) > 1:
                    type_part = parts[-1].split('-')[0].replace('spec.', '')
                    type_map = {
                        'string': 'Text', 'int': 'Integer', 'integer': 'Integer',
                        'double': 'Number', 'number': 'Number', 'length': 'Length',
                        'area': 'Area', 'volume': 'Volume', 'angle': 'Angle',
                        'url': 'URL', 'material': 'Material', 'yesno': 'Yes/No',
                        'bool': 'Yes/No', 'boolean': 'Yes/No',
                        'multilinetext': 'Multiline Text', 'familytype': 'Family Type',
                        'image': 'Image',
                    }
                    for key, val in type_map.items():
                        if key in type_part.lower():
                            return val
                    return type_part.replace('.', ' ').title()

        rev_version = _get_revit_version()
        if rev_version < 2026:
            try:
                if hasattr(definition, 'ParameterType'):
                    return str(definition.ParameterType)
            except:
                pass
    except:
        pass
    return "Unknown"


def _is_shared_definition(doc, definition):
    """True when the bound definition is a shared parameter.

    Decided by the element behind the definition, not by the name: a project
    parameter that has the name of an entry in the user's shared parameter
    file (or of another shared parameter) is still a project parameter.
    """
    try:
        return isinstance(doc.GetElement(definition.Id), DB.SharedParameterElement)
    except Exception:
        return False


def _get_all_parameter_groups():
    """Return sorted list of (group_id, display_name) tuples."""
    groups = []
    rev_version = _get_revit_version()

    if rev_version >= 2026:
        try:
            group_type_id_type = clr.GetClrType(DB.GroupTypeId) if hasattr(DB, 'GroupTypeId') else None
            if group_type_id_type:
                props = group_type_id_type.GetProperties(BindingFlags.Public | BindingFlags.Static)
                for prop in props:
                    try:
                        forge_id = prop.GetValue(None)
                        if forge_id:
                            try:
                                label = DB.LabelUtils.GetLabelForGroup(forge_id)
                            except:
                                label = prop.Name.replace('_', ' ').title()
                            groups.append((forge_id, label))
                    except:
                        continue
                if groups:
                    return sorted(groups, key=lambda x: x[1])
        except:
            pass

    try:
        bipg_type = getattr(DB, 'BuiltInParameterGroup', None)
        if bipg_type:
            for group in DB.BuiltInParameterGroup.GetValues(bipg_type):
                if group != DB.BuiltInParameterGroup.INVALID:
                    name = str(group).replace('PG_', '').replace('_', ' ').title()
                    groups.append((group, name))
    except:
        pass

    return sorted(groups, key=lambda x: x[1])


def _get_all_categories():
    """Return sorted list of (category_object, category_name) tuples."""
    cats = []
    try:
        for cat in revit.doc.Settings.Categories:
            if cat.AllowsBoundParameters and cat.CategoryType == DB.CategoryType.Model:
                cats.append((cat, cat.Name))
    except:
        pass
    return sorted(cats, key=lambda x: x[1])


def _same_param(definition, param_name, def_key=None):
    """Khớp theo Definition.Id khi có — hai parameter có thể trùng tên."""
    if def_key is not None:
        return definition_key(definition) == def_key
    return definition.Name == param_name


def _update_parameter_group(param_name, new_group_id, def_key=None):
    doc = revit.doc
    try:
        t = DB.Transaction(doc, "T3Lab: Update Parameter Group")
        t.Start()
        try:
            param_bindings = doc.ParameterBindings
            iterator = param_bindings.ForwardIterator()
            definition = None
            while iterator.MoveNext():
                defn = iterator.Key
                if _same_param(defn, param_name, def_key):
                    definition = defn
                    break
            if not definition:
                t.RollBack()
                return False, "Parameter not found"

            if hasattr(definition, 'SetGroupTypeId'):
                try:
                    if hasattr(new_group_id, 'TypeId'):
                        definition.SetGroupTypeId(new_group_id)
                        t.Commit()
                        return True, "Updated"
                    else:
                        if hasattr(DB, 'ParameterUtils') and hasattr(DB.ParameterUtils, 'GetParameterGroupTypeId'):
                            forge_id = DB.ParameterUtils.GetParameterGroupTypeId(new_group_id)
                            definition.SetGroupTypeId(forge_id)
                            t.Commit()
                            return True, "Updated"
                except:
                    pass

            definition_type = definition.GetType()
            field_names = [
                'm_builtInParameterGroup', 'm_parameterGroup', 'parameterGroup',
                'm_group', 'group', '_builtInParameterGroup', '_parameterGroup'
            ]
            for field_name in field_names:
                try:
                    field = definition_type.GetField(
                        field_name,
                        BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public
                    )
                    if field:
                        field.SetValue(definition, new_group_id)
                        t.Commit()
                        return True, "Updated"
                except:
                    continue

            try:
                prop = definition_type.GetProperty(
                    "ParameterGroup",
                    BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic
                )
                if prop and prop.CanWrite:
                    prop.SetValue(definition, new_group_id, None)
                    t.Commit()
                    return True, "Updated"
            except:
                pass

            t.RollBack()
            return False, "Cannot modify group (API limitation)"
        except Exception as ex:
            t.RollBack()
            return False, str(ex)
    except Exception as ex:
        return False, str(ex)


def _update_parameter_categories(param_name, new_categories, def_key=None):
    doc = revit.doc
    app = doc.Application
    if doc.IsModifiable:
        return False, "Document already in transaction"
    try:
        t = DB.Transaction(doc, "T3Lab: Update Parameter Categories")
        t.Start()
        try:
            param_bindings = doc.ParameterBindings
            iterator = param_bindings.ForwardIterator()
            old_definition = None
            old_binding = None
            while iterator.MoveNext():
                defn = iterator.Key
                binding = iterator.Current
                if _same_param(defn, param_name, def_key):
                    old_definition = defn
                    old_binding = binding
                    break
            if not old_definition:
                t.RollBack()
                return False, "Parameter not found"
            new_cat_set = app.Create.NewCategorySet()
            for cat in new_categories:
                new_cat_set.Insert(cat)
            is_instance = isinstance(old_binding, DB.InstanceBinding)
            if is_instance:
                new_binding = app.Create.NewInstanceBinding(new_cat_set)
            else:
                new_binding = app.Create.NewTypeBinding(new_cat_set)
            success = param_bindings.ReInsert(old_definition, new_binding)
            if success:
                t.Commit()
                return True, "Categories updated"
            else:
                t.RollBack()
                return False, "Failed to update categories"
        except Exception as ex:
            t.RollBack()
            return False, str(ex)
    except Exception as ex:
        return False, str(ex)


def _update_parameter_binding(param_name, new_binding_type, def_key=None):
    doc = revit.doc
    app = doc.Application
    if doc.IsModifiable:
        return False, "Document already in transaction"
    try:
        t = DB.Transaction(doc, "T3Lab: Update Parameter Binding")
        t.Start()
        try:
            param_bindings = doc.ParameterBindings
            iterator = param_bindings.ForwardIterator()
            old_definition = None
            old_binding = None
            while iterator.MoveNext():
                defn = iterator.Key
                binding = iterator.Current
                if _same_param(defn, param_name, def_key):
                    old_definition = defn
                    old_binding = binding
                    break
            if not old_definition:
                t.RollBack()
                return False, "Parameter not found"
            categories = old_binding.Categories
            is_instance = isinstance(old_binding, DB.InstanceBinding)
            wants_instance = (new_binding_type == "Instance")
            if is_instance == wants_instance:
                t.RollBack()
                return True, "Already {}".format(new_binding_type)
            if wants_instance:
                new_binding = app.Create.NewInstanceBinding(categories)
            else:
                new_binding = app.Create.NewTypeBinding(categories)
            success = param_bindings.ReInsert(old_definition, new_binding)
            if success:
                t.Commit()
                return True, "Updated"
            else:
                t.RollBack()
                return False, "ReInsert failed"
        except Exception as ex:
            t.RollBack()
            return False, str(ex)
    except Exception as ex:
        return False, str(ex)


# ============================================================================
# PARAMETER DATA MODEL
# ============================================================================

try:
    _Reactive = getattr(forms, 'Reactive', object)
except Exception:
    _Reactive = object


class ParameterItem(_Reactive):
    """WPF-bindable parameter data model."""

    def __init__(self, name, param_type, data_type, group, group_id,
                 binding, categories, category_objects=None, def_key=None):
        self._handlers = []
        self._def_key = def_key
        self._is_selected = False
        self._name = name
        self._param_type = param_type
        self._data_type = data_type
        self._group = group
        self._group_id = group_id
        self._binding = binding
        self._categories = categories
        self._category_objects = category_objects or []
        self._is_shared = (param_type == "Shared")

    # INotifyPropertyChanged
    def add_PropertyChanged(self, handler):
        self._handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._handlers:
            self._handlers.remove(handler)

    def OnPropertyChanged(self, prop_name):
        for h in self._handlers:
            try:
                h(self, PropertyChangedEventArgs(prop_name))
            except:
                pass

    @property
    def name(self):
        return self._name

    @property
    def param_type(self):
        return self._param_type

    @property
    def data_type(self):
        return self._data_type

    @property
    def group(self):
        return self._group

    @group.setter
    def group(self, value):
        self._group = value
        self.OnPropertyChanged("group")

    @property
    def group_id(self):
        return self._group_id

    @group_id.setter
    def group_id(self, value):
        self._group_id = value

    @property
    def binding(self):
        return self._binding

    @binding.setter
    def binding(self, value):
        self._binding = value
        self.OnPropertyChanged("binding")

    @property
    def categories(self):
        return self._categories

    @categories.setter
    def categories(self, value):
        self._categories = value
        self.OnPropertyChanged("categories")

    @property
    def category_objects(self):
        return self._category_objects

    @category_objects.setter
    def category_objects(self, value):
        self._category_objects = value

    @property
    def is_shared(self):
        return self._is_shared

    @property
    def def_key(self):
        """Definition.Id (int) — khoá xoá an toàn khi hai parameter trùng tên."""
        return self._def_key

    @property
    def is_selected(self):
        return self._is_selected

    @is_selected.setter
    def is_selected(self, value):
        self._is_selected = bool(value)
        self.OnPropertyChanged("is_selected")


# ============================================================================
# EDIT DIALOGS (pure Python WPF windows — no XAML needed)
# ============================================================================

class EditGroupDialog(Window):
    def __init__(self, item, all_groups):
        self.item = item
        self.all_groups = all_groups
        self.result = False
        self._build_ui()

    def _build_ui(self):
        self.Title = "Edit Parameter Group"
        self.Width = 450
        self.Height = 500
        self.WindowStartupLocation = System.Windows.WindowStartupLocation.CenterScreen
        t3ui.skin(self)

        main_grid = WPFGrid()
        main_grid.Margin = Thickness(16)
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Star)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))

        hdr = WPFBorder()
        hdr.Padding = Thickness(0)
        hdr.Margin = Thickness(0, 0, 0, 10)
        hdr_text = TextBlock()
        hdr_text.Text = "Edit Parameter Group: {}".format(self.item.name)
        t3ui.style(hdr_text, "T3.Heading")
        hdr.Child = hdr_text
        WPFGrid.SetRow(hdr, 0)
        main_grid.Children.Add(hdr)

        info = TextBlock()
        info.Text = "Current Group: {}".format(self.item.group)
        info.Foreground = t3ui.brush("T3.TextMuted")
        info.Margin = Thickness(0, 0, 0, 8)
        WPFGrid.SetRow(info, 1)
        main_grid.Children.Add(info)

        list_panel = StackPanel()
        lbl = TextBlock()
        lbl.Text = "Select New Group:"
        lbl.FontWeight = FontWeights.SemiBold
        lbl.Margin = Thickness(0, 0, 0, 4)
        list_panel.Children.Add(lbl)
        self.group_listbox = ListBox()
        self.group_listbox.Height = 300
        for group_id, group_name in self.all_groups:
            lb = ListBoxItem()
            lb.Content = group_name
            lb.Tag = group_id
            if group_name == self.item.group:
                lb.IsSelected = True
            self.group_listbox.Items.Add(lb)
        list_panel.Children.Add(self.group_listbox)
        WPFGrid.SetRow(list_panel, 2)
        main_grid.Children.Add(list_panel)

        btn_panel = StackPanel()
        btn_panel.Orientation = Orientation.Horizontal
        btn_panel.HorizontalAlignment = HorizontalAlignment.Right
        btn_panel.Margin = Thickness(0, 10, 0, 0)
        btn_apply = Button()
        btn_apply.Content = "Apply"
        btn_apply.Width = 90
        btn_apply.Margin = Thickness(0, 0, 8, 0)
        t3ui.style(btn_apply, "T3.Button.Primary")
        btn_apply.Click += self._on_apply
        btn_panel.Children.Add(btn_apply)
        btn_cancel = Button()
        t3ui.style(btn_cancel, "T3.Button.Secondary")
        btn_cancel.Content = "Cancel"
        btn_cancel.Width = 90
        btn_cancel.Click += lambda s, e: self.Close()
        btn_panel.Children.Add(btn_cancel)
        WPFGrid.SetRow(btn_panel, 3)
        main_grid.Children.Add(btn_panel)
        self.Content = main_grid

    def _on_apply(self, sender, args):
        if not self.group_listbox.SelectedItem:
            show_warning("Please select a group.", owner=self)
            return
        sel = self.group_listbox.SelectedItem
        new_name = sel.Content
        new_id = sel.Tag
        if new_name == self.item.group:
            show_info("No change — same group selected.", title="Change Group", owner=self)
            return
        success, msg = _update_parameter_group(self.item.name, new_id, self.item.def_key)
        if success:
            self.item.group = new_name
            self.item.group_id = new_id
            self.result = True
            show_info("Group updated successfully.", title="Success", owner=self)
            self.Close()
        else:
            show_error("Failed to update group:\n\n{}".format(msg), owner=self)


class EditCategoriesDialog(Window):
    def __init__(self, item, all_categories):
        self.item = item
        self.all_categories = all_categories
        self.result = False
        self._build_ui()

    def _build_ui(self):
        self.Title = "Edit Parameter Categories"
        self.Width = 450
        self.Height = 560
        self.WindowStartupLocation = System.Windows.WindowStartupLocation.CenterScreen
        t3ui.skin(self)

        main_grid = WPFGrid()
        main_grid.Margin = Thickness(16)
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Star)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))

        hdr = WPFBorder()
        hdr.Padding = Thickness(0)
        hdr.Margin = Thickness(0, 0, 0, 10)
        hdr_text = TextBlock()
        hdr_text.Text = "Edit Categories: {}".format(self.item.name)
        t3ui.style(hdr_text, "T3.Heading")
        hdr.Child = hdr_text
        WPFGrid.SetRow(hdr, 0)
        main_grid.Children.Add(hdr)

        info = TextBlock()
        info.Text = "Type: {} | Binding: {}".format(self.item.param_type, self.item.binding)
        info.Foreground = t3ui.brush("T3.TextMuted")
        info.Margin = Thickness(0, 0, 0, 6)
        WPFGrid.SetRow(info, 1)
        main_grid.Children.Add(info)

        quick_panel = StackPanel()
        quick_panel.Orientation = Orientation.Horizontal
        quick_panel.Margin = Thickness(0, 0, 0, 8)
        btn_all = Button()
        btn_all.Content = "Select All"
        btn_all.Padding = Thickness(8, 4, 8, 4)
        btn_all.Margin = Thickness(0, 0, 6, 0)
        btn_all.Click += self._on_select_all
        quick_panel.Children.Add(btn_all)
        btn_none = Button()
        btn_none.Content = "Select None"
        btn_none.Padding = Thickness(8, 4, 8, 4)
        btn_none.Click += self._on_select_none
        quick_panel.Children.Add(btn_none)
        WPFGrid.SetRow(quick_panel, 2)
        main_grid.Children.Add(quick_panel)

        list_panel = StackPanel()
        lbl = TextBlock()
        lbl.Text = "Select Categories:"
        lbl.FontWeight = FontWeights.SemiBold
        lbl.Margin = Thickness(0, 0, 0, 4)
        list_panel.Children.Add(lbl)
        current_names = []
        if self.item.categories and self.item.categories != "N/A":
            current_names = [c.strip() for c in self.item.categories.split(',')]
        self.cat_listbox = ListBox()
        self.cat_listbox.Height = 300
        self.cat_listbox.SelectionMode = SelectionMode.Multiple
        for cat_obj, cat_name in self.all_categories:
            lb = ListBoxItem()
            lb.Content = cat_name
            lb.Tag = cat_obj
            if cat_name in current_names:
                lb.IsSelected = True
            self.cat_listbox.Items.Add(lb)
        list_panel.Children.Add(self.cat_listbox)
        WPFGrid.SetRow(list_panel, 3)
        main_grid.Children.Add(list_panel)

        btn_panel = StackPanel()
        btn_panel.Orientation = Orientation.Horizontal
        btn_panel.HorizontalAlignment = HorizontalAlignment.Right
        btn_panel.Margin = Thickness(0, 10, 0, 0)
        btn_apply = Button()
        btn_apply.Content = "Apply"
        btn_apply.Width = 90
        btn_apply.Margin = Thickness(0, 0, 8, 0)
        t3ui.style(btn_apply, "T3.Button.Primary")
        btn_apply.Click += self._on_apply
        btn_panel.Children.Add(btn_apply)
        btn_cancel = Button()
        t3ui.style(btn_cancel, "T3.Button.Secondary")
        btn_cancel.Content = "Cancel"
        btn_cancel.Width = 90
        btn_cancel.Click += lambda s, e: self.Close()
        btn_panel.Children.Add(btn_cancel)
        WPFGrid.SetRow(btn_panel, 4)
        main_grid.Children.Add(btn_panel)
        self.Content = main_grid

    def _on_select_all(self, sender, args):
        for lb in self.cat_listbox.Items:
            lb.IsSelected = True

    def _on_select_none(self, sender, args):
        for lb in self.cat_listbox.Items:
            lb.IsSelected = False

    def _on_apply(self, sender, args):
        selected = [lb for lb in self.cat_listbox.Items if lb.IsSelected]
        if not selected:
            show_warning("Please select at least one category.", owner=self)
            return
        cats = [lb.Tag for lb in selected]
        names = [lb.Content for lb in selected]
        success, msg = _update_parameter_categories(self.item.name, cats, self.item.def_key)
        if success:
            self.item.categories = ', '.join(names)
            self.item.category_objects = cats
            self.result = True
            show_info("Categories updated successfully.", title="Success", owner=self)
            self.Close()
        else:
            show_error("Failed:\n\n{}".format(msg), owner=self)


class EditBindingDialog(Window):
    def __init__(self, item):
        self.item = item
        self.result = False
        self._build_ui()

    def _build_ui(self):
        self.Title = "Edit Parameter Binding"
        self.Width = 400
        self.Height = 280
        self.WindowStartupLocation = System.Windows.WindowStartupLocation.CenterScreen
        t3ui.skin(self)

        main_grid = WPFGrid()
        main_grid.Margin = Thickness(16)
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))
        main_grid.RowDefinitions.Add(WPFRowDefinition(Height=GridLength(1, GridUnitType.Auto)))

        hdr = WPFBorder()
        hdr.Padding = Thickness(0)
        hdr.Margin = Thickness(0, 0, 0, 10)
        hdr_text = TextBlock()
        hdr_text.Text = "Edit Binding: {}".format(self.item.name)
        t3ui.style(hdr_text, "T3.Heading")
        hdr.Child = hdr_text
        WPFGrid.SetRow(hdr, 0)
        main_grid.Children.Add(hdr)

        info_panel = StackPanel()
        info_panel.Margin = Thickness(0, 0, 0, 10)
        info1 = TextBlock()
        info1.Text = "Type: {} | Current Binding: {}".format(self.item.param_type, self.item.binding)
        info1.Foreground = t3ui.brush("T3.TextMuted")
        info_panel.Children.Add(info1)
        if not self.item.is_shared:
            warn = TextBlock()
            warn.Text = u"Project parameters cannot change binding via API"
            warn.Foreground = t3ui.brush("T3.Danger.Text")
            warn.Margin = Thickness(0, 6, 0, 0)
            warn.TextWrapping = System.Windows.TextWrapping.Wrap
            info_panel.Children.Add(warn)
        WPFGrid.SetRow(info_panel, 1)
        main_grid.Children.Add(info_panel)

        select_panel = StackPanel()
        select_panel.Margin = Thickness(0, 0, 0, 10)
        lbl = TextBlock()
        lbl.Text = "Select Binding:"
        lbl.FontWeight = FontWeights.SemiBold
        lbl.Margin = Thickness(0, 0, 0, 4)
        select_panel.Children.Add(lbl)
        self.binding_combo = ComboBox()
        self.binding_combo.Padding = Thickness(8, 4, 8, 4)
        self.binding_combo.IsEnabled = self.item.is_shared
        for opt in ["Instance", "Type"]:
            cb = ComboBoxItem()
            cb.Content = opt
            self.binding_combo.Items.Add(cb)
        self.binding_combo.SelectedIndex = 0 if self.item.binding == "Instance" else 1
        select_panel.Children.Add(self.binding_combo)
        WPFGrid.SetRow(select_panel, 2)
        main_grid.Children.Add(select_panel)

        btn_panel = StackPanel()
        btn_panel.Orientation = Orientation.Horizontal
        btn_panel.HorizontalAlignment = HorizontalAlignment.Right
        btn_apply = Button()
        btn_apply.Content = "Apply"
        btn_apply.Width = 90
        btn_apply.Margin = Thickness(0, 0, 8, 0)
        t3ui.style(btn_apply, "T3.Button.Primary")
        btn_apply.IsEnabled = self.item.is_shared
        btn_apply.Click += self._on_apply
        btn_panel.Children.Add(btn_apply)
        btn_cancel = Button()
        t3ui.style(btn_cancel, "T3.Button.Secondary")
        btn_cancel.Content = "Cancel"
        btn_cancel.Width = 90
        btn_cancel.Click += lambda s, e: self.Close()
        btn_panel.Children.Add(btn_cancel)
        WPFGrid.SetRow(btn_panel, 3)
        main_grid.Children.Add(btn_panel)
        self.Content = main_grid

    def _on_apply(self, sender, args):
        new_binding = self.binding_combo.SelectedItem.Content
        if new_binding == self.item.binding:
            show_info("No change — same binding selected.", title="Change Binding", owner=self)
            return
        success, msg = _update_parameter_binding(self.item.name, new_binding, self.item.def_key)
        if success:
            self.item.binding = new_binding
            self.result = True
            show_info("Binding updated successfully.", title="Success", owner=self)
            self.Close()
        else:
            show_error("Failed:\n\n{}".format(msg), owner=self)


# ============================================================================
# TRANSFER PARAMETERS SUPPORT
# ============================================================================

# Category map for Transfer tab — display name -> BuiltInCategory enum
CATEGORY_MAP = {
    "Walls": DB.BuiltInCategory.OST_Walls,
    "Floors": DB.BuiltInCategory.OST_Floors,
    "Ceilings": DB.BuiltInCategory.OST_Ceilings,
    "Roofs": DB.BuiltInCategory.OST_Roofs,
    "Doors": DB.BuiltInCategory.OST_Doors,
    "Windows": DB.BuiltInCategory.OST_Windows,
    "Rooms": DB.BuiltInCategory.OST_Rooms,
    "Areas": DB.BuiltInCategory.OST_Areas,
    "Spaces": DB.BuiltInCategory.OST_MEPSpaces,
    "Columns": DB.BuiltInCategory.OST_Columns,
    "Structural Columns": DB.BuiltInCategory.OST_StructuralColumns,
    "Structural Framing": DB.BuiltInCategory.OST_StructuralFraming,
    "Structural Foundations": DB.BuiltInCategory.OST_StructuralFoundation,
    "Furniture": DB.BuiltInCategory.OST_Furniture,
    "Casework": DB.BuiltInCategory.OST_Casework,
    "Generic Models": DB.BuiltInCategory.OST_GenericModel,
    "Mechanical Equipment": DB.BuiltInCategory.OST_MechanicalEquipment,
    "Plumbing Fixtures": DB.BuiltInCategory.OST_PlumbingFixtures,
    "Electrical Equipment": DB.BuiltInCategory.OST_ElectricalEquipment,
    "Electrical Fixtures": DB.BuiltInCategory.OST_ElectricalFixtures,
    "Lighting Fixtures": DB.BuiltInCategory.OST_LightingFixtures,
    "Pipe Fittings": DB.BuiltInCategory.OST_PipeFitting,
    "Pipe Accessories": DB.BuiltInCategory.OST_PipeAccessory,
    "Duct Fittings": DB.BuiltInCategory.OST_DuctFitting,
    "Duct Accessories": DB.BuiltInCategory.OST_DuctAccessory,
    "Conduit Fittings": DB.BuiltInCategory.OST_ConduitFitting,
    "Cable Trays": DB.BuiltInCategory.OST_CableTray,
    "Curtain Panels": DB.BuiltInCategory.OST_CurtainWallPanels,
    "Curtain Wall Mullions": DB.BuiltInCategory.OST_CurtainWallMullions,
    "Parking": DB.BuiltInCategory.OST_Parking,
    "Planting": DB.BuiltInCategory.OST_Planting,
    "Site": DB.BuiltInCategory.OST_Site,
    "Topography": DB.BuiltInCategory.OST_Topography,
    "Sheets": DB.BuiltInCategory.OST_Sheets,
}


class TransferPreviewRow(object):
    """Data class for dg_transfer_preview binding."""
    def __init__(self, element_name, element_id, source_val, target_param, status=""):
        self.ElementName = element_name
        self.ElementId = str(element_id)
        self.SourceValue = source_val
        self.TargetParam = target_param
        self.Status = status


# ============================================================================
# PARAMETER LOADER SUPPORT
# ============================================================================

class ParamRequirement(object):
    """A single parameter requirement: param name -> list of categories."""

    GROUP_MAP_RULES = [
        (["Ifc", "IfcObject", "IfcExport"], "IFC Parameters", "PG_IFC"),
        (["AGF_", "AST_", "ACN_", "ALS_", "AVF_"], "IFC Parameters", "PG_IFC"),
        (["AI_", "TED_"], "IFC Parameters", "PG_IFC"),
        (["Fire", "Smoke", "Shelter", "Sprinkler"], "Fire Protection", "PG_FIRE_PROTECTION"),
        (["Width", "Height", "Length", "Depth", "Thickness", "Diameter",
          "Area", "Volume", "Gradient", "Girth", "InnerDiameter", "OuterDiameter",
          "InternalLength", "InternalWidth", "ClearWidth", "ClearHeight", "ClearDepth",
          "OverallWidth", "Breadth", "InnerLength", "InnerWidth", "OuterLength", "OuterWidth",
          "RiserHeight", "TreadLength", "BasePlateThickness", "NominalDiameter",
          "StructuralWidth", "StructuralHeight", "MountingHeight", "SafetyBarrierHeight",
          "Hose_NominalDiameter"], "Dimensions", "PG_GEOMETRY"),
        (["Material", "MaterialGrade", "ReinforcementSteelGrade", "SectionFabricationMethod"],
         "Materials and Finishes", "PG_MATERIALS"),
        (["Phase", "Status", "Retrofit"], "Phasing", "PG_PHASING"),
        (["Mark", "SpaceName", "UnitNumber", "LotNumber", "FamilyLot",
          "BoreholeRef", "TreeNumber", "HedgeNumber"], "Identity Data", "PG_IDENTITY_DATA"),
        (["System", "SystemType", "SystemName"], "Mechanical", "PG_MECHANICAL"),
        (["Ventilation", "VentilationType", "VentilationMode", "CValue",
          "SoundPower", "SoundPressure"], "Mechanical", "PG_MECHANICAL"),
        (["Capacity", "NominalCapacity", "EffectiveCapacity", "LoadingCapacity",
          "OccupancyLoad", "WorkingLoad", "PumpHead", "Duty", "Standby",
          "CompactionRatio"], "Structural", "PG_STRUCTURAL"),
        (["Rebar", "Stirrups", "StirrupsType", "MainRebar", "TopMain", "BottomMain",
          "TopDistribution", "BottomDistribution", "SideBar", "WeldedMesh",
          "TopLeft", "TopMiddle", "TopRight", "BottomLeft", "BottomMiddle", "BottomRight",
          "LatticeGirder", "ColumnCage", "SpliceConnection", "SpliceDetail",
          "PrefabricationReinforcement", "ReinforcementLength"], "Structural", "PG_STRUCTURAL"),
        (["Connection", "ConnectionType", "ConnectionDetail", "MechanicalConnectionType"],
         "Structural", "PG_STRUCTURAL"),
        (["Construction", "ConstructionMethod"], "Construction", "PG_CONSTRUCTION"),
        (["Plumbing", "WELS", "TradeEffluent", "IsPotable", "WaterSupply",
          "Perforated", "PreInsulated", "DemountableStructure"], "Plumbing", "PG_PLUMBING"),
        (["Electrical", "PWCS_Flushing", "Purpose"], "Electrical", "PG_ELECTRICAL"),
    ]

    def __init__(self, name):
        self.name = name
        self.categories = []
        self.disciplines = set()
        self.selected = True
        self.already_exists = False
        self.status = ""
        self.group_under = ""
        self.group_pg = ""
        self._auto_map_group()

    def _auto_map_group(self):
        """Auto-detect parameter group based on name patterns."""
        for keywords, group_name, pg_key in self.GROUP_MAP_RULES:
            for kw in keywords:
                if self.name.startswith(kw) or self.name == kw:
                    self.group_under = group_name
                    self.group_pg = pg_key
                    return
        self.group_under = "IFC Parameters"
        self.group_pg = "PG_IFC"

    @property
    def group_display(self):
        return self.group_under or "IFC Parameters"


def _requirements(checks):
    """ParamRequirement rows of requirement_table checks."""
    out = []
    for name, categories, disciplines in rt.by_parameter(checks):
        req = ParamRequirement(name)
        req.categories, req.disciplines = categories, disciplines
        out.append(req)
    return out


def _get_group_type_id(pg_key):
    """Get ForgeTypeId for parameter group — compatible with Revit 2024-2026+."""
    group_map = {
        "PG_IFC": "Ifc",
        "PG_GEOMETRY": "Geometry",
        "PG_FIRE_PROTECTION": "FireProtection",
        "PG_MATERIALS": "Materials",
        "PG_IDENTITY_DATA": "IdentityData",
        "PG_STRUCTURAL": "Structural",
        "PG_MECHANICAL": "Mechanical",
        "PG_CONSTRUCTION": "Construction",
        "PG_PLUMBING": "Plumbing",
        "PG_ELECTRICAL": "Electrical",
        "PG_PHASING": "Phasing",
        "PG_GENERAL": "General",
        "PG_DATA": "Data",
    }
    try:
        from Autodesk.Revit.DB import GroupTypeId
        attr_name = group_map.get(pg_key, "Ifc")
        return getattr(GroupTypeId, attr_name)
    except:
        pass
    try:
        return getattr(DB.BuiltInParameterGroup, pg_key,
                       DB.BuiltInParameterGroup.PG_IFC)
    except:
        pass
    return None


def _create_ext_def_options(param_name):
    """Create ExternalDefinitionCreationOptions — compatible with Revit 2024-2026+."""
    try:
        from Autodesk.Revit.DB import SpecTypeId, ExternalDefinitionCreationOptions
        opt = ExternalDefinitionCreationOptions(param_name, SpecTypeId.String.Text)
        opt.Visible = True
        return opt
    except:
        pass
    try:
        from Autodesk.Revit.DB import ExternalDefinitionCreationOptions, ParameterType
        opt = ExternalDefinitionCreationOptions(param_name, ParameterType.Text)
        opt.Visible = True
        return opt
    except:
        pass
    return None


def _bind_param_insert(document, defn, binding, pg_key="PG_IFC"):
    """Insert parameter binding — compatible with Revit 2024-2026+."""
    group_id = _get_group_type_id(pg_key)
    if group_id is not None:
        try:
            return document.ParameterBindings.Insert(defn, binding, group_id)
        except:
            pass
    try:
        return document.ParameterBindings.Insert(defn, binding)
    except:
        pass
    return False


def _loader_summary(results):
    """One status line from ParameterAdder results. A parameter that was
    already there (SKIP) is not a failure."""
    if not results:
        return "Done."
    counts = {}
    for r in results:
        st = r.get('status')
        counts[st] = counts.get(st, 0) + 1
    parts = ["{} added".format(counts.get('OK', 0))]
    if counts.get('UPDATED'):
        parts.append("{} got more categories".format(counts['UPDATED']))
    if counts.get('SKIP'):
        parts.append("{} skipped".format(counts['SKIP']))
    parts.append("{} failed".format(counts.get('ERROR', 0)))
    return "Done: " + ", ".join(parts) + "."


class ParameterAdder(object):
    """Add shared parameters to Revit model."""

    def __init__(self, doc, application):
        self.doc = doc
        self.app = application
        self.log = []
        self._original_sp_path = None
        self._temp_sp_path = None


    def _setup_temp_shared_param_file(self):
        """Create temp shared param file using TEMP env var (not script dir)."""
        self._original_sp_path = self.app.SharedParametersFilename
        temp_dir = os.environ.get('TEMP', os.path.dirname(__file__))
        self._temp_sp_path = os.path.join(temp_dir, 'T3Lab_IFC_SG_SharedParams.txt')

        if not os.path.exists(self._temp_sp_path):
            with open(self._temp_sp_path, 'w') as f:
                f.write("# IFC+SG Shared Parameters - Auto-generated by T3Lab\n")
                f.write("*META\tVERSION\tMINVERSION\n")
                f.write("META\t2\t1\n")

        self.app.SharedParametersFilename = self._temp_sp_path
        sp_file = self.app.OpenSharedParameterFile()
        return sp_file

    def _restore_shared_param_file(self):
        # Also when it was empty: otherwise Revit keeps pointing at the
        # T3Lab temp file after the tool closes.
        if self._original_sp_path is None:
            return
        try:
            self.app.SharedParametersFilename = self._original_sp_path or ""
        except:
            pass

    def _find_definition_in_file(self, sp_file, param_name):
        for group in sp_file.Groups:
            for defn in group.Definitions:
                if defn.Name == param_name:
                    return defn
        return None

    def _create_definition(self, sp_file, group_name, param_name):
        group = None
        for g in sp_file.Groups:
            if g.Name == group_name:
                group = g
                break
        if not group:
            group = sp_file.Groups.Create(group_name)
        for d in group.Definitions:
            if d.Name == param_name:
                return d
        try:
            opt = _create_ext_def_options(param_name)
            if opt:
                return group.Definitions.Create(opt)
        except:
            pass
        return None

    def add_parameters(self, requirements, progress_callback=None):
        """Add selected parameters to model. Returns list of result dicts."""
        self.log = []
        results = []

        sp_file = self._setup_temp_shared_param_file()
        if not sp_file:
            self._restore_shared_param_file()
            return [{'name': 'setup', 'status': 'ERROR',
                     'message': 'Could not create shared parameter file'}]

        try:
            return self._add_selected(sp_file, requirements, results, progress_callback)
        finally:
            self._restore_shared_param_file()

    def _add_selected(self, sp_file, requirements, results, progress_callback):
        selected = [r for r in requirements if r.selected]
        total = len(selected)

        for idx, req in enumerate(selected):
            if progress_callback and progress_callback(idx, total, req.name) is False:
                break
            result = {'name': req.name, 'status': 'OK', 'message': ''}
            try:
                group_name = "IFC+SG Parameters"
                if req.disciplines:
                    disc_list = sorted(req.disciplines)
                    if len(disc_list) == 1:
                        group_name = "IFC+SG_{}".format(disc_list[0])

                defn = self._find_definition_in_file(sp_file, req.name)
                if not defn:
                    defn = self._create_definition(sp_file, group_name, req.name)

                if not defn:
                    req.status = "failed"
                    result['status'] = 'ERROR'
                    result['message'] = 'Could not create shared param definition'
                    results.append(result)
                    continue

                from Autodesk.Revit.DB import CategorySet, Category, InstanceBinding
                cat_set = CategorySet()
                for cat_name in req.categories:
                    bic = CATEGORY_MAP.get(cat_name)
                    if bic is not None:
                        try:
                            cat = Category.GetCategory(self.doc, bic)
                            if cat and cat.AllowsBoundParameters:
                                cat_set.Insert(cat)
                        except:
                            pass

                if cat_set.Size == 0:
                    req.status = "skipped"
                    result['status'] = 'SKIP'
                    result['message'] = 'No valid categories found'
                    results.append(result)
                    continue

                # Check for existing binding
                existing_binding = None
                bm = self.doc.ParameterBindings
                it = bm.ForwardIterator()
                it.Reset()
                while it.MoveNext():
                    try:
                        if it.Key.Name == req.name:
                            existing_binding = it.Current
                            defn = it.Key
                            break
                    except:
                        pass

                if existing_binding and hasattr(existing_binding, 'Categories'):
                    changed = False
                    for cat in cat_set:
                        try:
                            if not existing_binding.Categories.Contains(cat):
                                existing_binding.Categories.Insert(cat)
                                changed = True
                        except:
                            pass
                    if changed:
                        self.doc.ParameterBindings.ReInsert(defn, existing_binding)
                        req.status = "updated"
                        result['status'] = 'UPDATED'
                    else:
                        req.status = "exists"
                        result['status'] = 'SKIP'
                else:
                    binding = InstanceBinding(cat_set)
                    pg_key = req.group_pg if req.group_pg else "PG_IFC"
                    success = False
                    try:
                        success = _bind_param_insert(self.doc, defn, binding, pg_key)
                    except:
                        pass
                    if not success:
                        try:
                            success = _bind_param_insert(self.doc, defn, binding, "PG_IFC")
                        except:
                            pass
                    if not success:
                        try:
                            success = self.doc.ParameterBindings.Insert(defn, binding)
                        except:
                            pass
                    if success:
                        req.status = "added"
                    else:
                        req.status = "failed"
                        result['status'] = 'ERROR'
                        result['message'] = 'ParameterBindings.Insert returned false'

            except Exception as ex:
                req.status = "failed"
                result['status'] = 'ERROR'
                result['message'] = str(ex)

            results.append(result)

        return results


# ============================================================================
# LOADER GRID DATA ROW
# ============================================================================

class LoaderGridRow(_Reactive):
    """WPF-bindable row for dg_loader_params."""

    def __init__(self, req):
        self._handlers = []
        self._req = req
        self._is_selected = req.selected

    def add_PropertyChanged(self, handler):
        self._handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._handlers:
            self._handlers.remove(handler)

    def OnPropertyChanged(self, prop_name):
        for h in self._handlers:
            try:
                h(self, PropertyChangedEventArgs(prop_name))
            except:
                pass

    @property
    def is_selected(self):
        return self._is_selected

    @is_selected.setter
    def is_selected(self, value):
        self._is_selected = value
        self._req.selected = value
        self.OnPropertyChanged("is_selected")

    @property
    def status(self):
        st = self._req.status
        if not st:
            return "New" if not self._req.already_exists else "Exists"
        return st.capitalize()

    @property
    def name(self):
        return self._req.name

    @property
    def group(self):
        return self._req.group_display

    @property
    def categories(self):
        cats = self._req.categories
        if not cats:
            return "(none)"
        if len(cats) <= 3:
            return ", ".join(cats)
        return ", ".join(cats[:3]) + " +{}".format(len(cats) - 3)


# ============================================================================
# FILE-TO-FILE TRANSFER GRID ROW
# ============================================================================

XFER_KIND_ALL = "Shared and project"
XFER_KIND_SHARED = "Shared only"
XFER_KIND_PROJECT = "Project only"
XFER_SHOW_ALL = "All parameters"
XFER_SHOW_NEW = "Not in target"
XFER_SHOW_EXISTING = "Already in target"


class XferRow(_Reactive):
    """WPF-bindable row for dg_xfer_params: one parameter of the source file."""

    def __init__(self, info):
        self._handlers = []
        self.info = info
        self._is_selected = False
        self._target_status = u"\u2014"
        self.actions = []               # one Action per ticked target project
        self.exists_in_target = False   # in at least one ticked target
        self.missing_in_target = True   # missing from at least one

    def add_PropertyChanged(self, handler):
        self._handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._handlers:
            self._handlers.remove(handler)

    def OnPropertyChanged(self, prop_name):
        for h in self._handlers:
            try:
                h(self, PropertyChangedEventArgs(prop_name))
            except:
                pass

    @property
    def is_selected(self):
        return self._is_selected

    @is_selected.setter
    def is_selected(self, value):
        if isinstance(value, str):
            value = value.strip().lower() == "true"
        self._is_selected = bool(value)
        self.OnPropertyChanged("is_selected")

    @property
    def name(self):
        return self.info.name

    @property
    def kind(self):
        return self.info.kind_label

    @property
    def binding(self):
        return self.info.binding_label

    @property
    def data_type(self):
        return self.info.data_type

    @property
    def categories_label(self):
        return str(len(self.info.category_ids))

    @property
    def target_status(self):
        return self._target_status

    def set_actions(self, actions):
        self.actions = list(actions)
        found = sum(1 for a in self.actions if a.existing is not None)
        self.exists_in_target = bool(found)
        self.missing_in_target = found < len(self.actions)
        self._target_status = pt.presence_label(self.actions)
        self.OnPropertyChanged("target_status")


# ============================================================================
# MAIN WINDOW
# ============================================================================

class ManaParaWindow(T3WPFWindow):
    AI_TOOL = "ManaPara"

    # Checkbox từng dòng của dg_parameters nằm trong DataTemplate: không bật cờ
    # này thì param_row_checkbox_clicked không chạy và bộ đếm "N selected" đứng.
    WIRE_TEMPLATED_CLICKS = True
    PP_STATUS = "txt_param_status_bar"

    def __init__(self, script_dir, revit_obj):
        T3WPFWindow.__init__(self, _XAML)
        self._script_dir = script_dir
        self._revit = revit_obj
        self._doc = revit.doc
        self._app = revit_obj

        # Window chrome buttons
        self.btn_minimize.Click += self._minimize
        self.btn_maximize.Click += self._maximize
        self.btn_close_chrome.Click += self._close_chrome
        self.PreviewKeyDown += self._on_key_down

        # Sidebar navigation
        self.btn_nav_browse.Checked += self._on_nav_browse
        self.btn_nav_transfer.Checked += self._on_nav_transfer
        self.btn_nav_values.Checked += self._on_nav_values
        self.btn_nav_loader.Checked += self._on_nav_loader

        # Browse Parameters tab — populate ComboBox items from Python
        self._populate_filter_combos()

        # Browse Parameters tab event handlers
        self.txt_param_search.TextChanged += self._on_param_filter_changed
        self.cmb_param_type.SelectionChanged += self._on_param_filter_changed
        self.cmb_param_binding.SelectionChanged += self._on_param_filter_changed
        self.btn_param_refresh.Click += self._on_param_refresh
        self.btn_param_edit_group.Click += self._on_param_edit_group
        self.btn_param_edit_cats.Click += self._on_param_edit_cats
        self.btn_param_edit_binding.Click += self._on_param_edit_binding
        self.btn_param_export.Click += self._on_param_export
        self.btn_param_delete.Click += self._on_param_delete

        # Tick hàng loạt: Shift+click, kéo tô, bôi đen + Space, menu chuột phải
        # (GUI/bulk_tick.py). Bôi đen dòng cũng đổi trạng thái các nút Edit/Delete.
        self.enable_bulk_tick(self.dg_parameters, "is_selected",
                              on_change=self._update_param_selection_count)
        self.dg_parameters.SelectionChanged += self._on_param_highlight_changed

        # State
        self._all_param_items = []
        self._all_groups = []
        self._all_categories = []

        # Initialize new tabs
        self._init_file_transfer_tab()
        self._init_transfer_tab()
        self._init_loader_tab()

        # Load parameter data
        self._load_param_data()

        # AI Mode initialization
        self._init_ai_mode()

        # Force initial tab content to render: btn_nav_browse.IsChecked was already
        # True when the XAML was parsed, so its Checked event fired before the
        # += wiring above and tab_main.SelectedIndex was never explicitly set
        # (same fix as ManaSheets/ManaViews/ManaAnno).
        self.tab_main.SelectedIndex = 0

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _vis(self, state):
        from System.Windows import Visibility
        return Visibility.Visible if state == 'Visible' else Visibility.Collapsed

    def _minimize(self, sender, e):
        self.WindowState = System.Windows.WindowState.Minimized

    def _maximize(self, sender, e):
        if self.WindowState == System.Windows.WindowState.Maximized:
            self.WindowState = System.Windows.WindowState.Normal
        else:
            self.WindowState = System.Windows.WindowState.Maximized

    def _close_chrome(self, sender, e):
        self.Close()

    def _on_key_down(self, sender, e):
        import System.Windows.Input as WI
        if e.Key == WI.Key.Escape:
            self.Close()
        elif e.Key == WI.Key.F5:
            try:
                self._on_param_refresh(None, None)
            except Exception:
                pass

    # ------------------------------------------------------------------
    # Sidebar navigation handlers
    # ------------------------------------------------------------------

    def _on_nav_browse(self, s, e):
        self.tab_main.SelectedIndex = 0

    def _on_nav_transfer(self, s, e):
        self.tab_main.SelectedIndex = 1

    def _on_nav_values(self, s, e):
        self.tab_main.SelectedIndex = 2

    def _on_nav_loader(self, s, e):
        self.tab_main.SelectedIndex = 3

    # ------------------------------------------------------------------
    # Browse Parameters helpers
    # ------------------------------------------------------------------

    def _populate_filter_combos(self):
        for text in ["All", "Shared Only", "Project Only"]:
            cb = ComboBoxItem()
            cb.Content = text
            self.cmb_param_type.Items.Add(cb)
        self.cmb_param_type.SelectedIndex = 0

        for text in ["All", "Instance", "Type"]:
            cb = ComboBoxItem()
            cb.Content = text
            self.cmb_param_binding.Items.Add(cb)
        self.cmb_param_binding.SelectedIndex = 0

    def _set_status(self, text):
        try:
            self.txt_param_status_bar.Text = text
        except:
            pass

    def _load_param_data(self):
        self._set_status("Loading parameters...")
        self._all_param_items = []
        try:
            doc = revit.doc
            param_bindings = doc.ParameterBindings
            iterator = param_bindings.ForwardIterator()
            while iterator.MoveNext():
                definition = iterator.Key
                binding = iterator.Current
                param_name = definition.Name
                is_shared = _is_shared_definition(doc, definition)
                param_type = "Shared" if is_shared else "Project"
                data_type = _get_parameter_data_type(definition)
                group_name, group_id = _get_group_name_from_definition(definition)
                if isinstance(binding, DB.InstanceBinding):
                    binding_type = "Instance"
                elif isinstance(binding, DB.TypeBinding):
                    binding_type = "Type"
                else:
                    binding_type = "Unknown"
                categories = []
                cat_objects = []
                if hasattr(binding, 'Categories'):
                    for cat in binding.Categories:
                        categories.append(cat.Name)
                        cat_objects.append(cat)
                item = ParameterItem(
                    param_name, param_type, data_type, group_name, group_id,
                    binding_type,
                    ', '.join(categories) if categories else 'N/A',
                    cat_objects,
                    def_key=definition_key(definition)
                )
                self._all_param_items.append(item)
            self._all_param_items.sort(key=lambda x: x.name)
            self._all_groups = _get_all_parameter_groups()
            self._all_categories = _get_all_categories()
            self._apply_param_filters()
            self._set_status("Loaded {} parameters.".format(len(self._all_param_items)))
        except Exception as ex:
            self._set_status("Error loading parameters: {}".format(str(ex)))

    def _apply_param_filters(self):
        try:
            search_text = ""
            if self.txt_param_search and self.txt_param_search.Text:
                search_text = self.txt_param_search.Text.lower()

            type_idx = 0
            if self.cmb_param_type:
                type_idx = self.cmb_param_type.SelectedIndex

            binding_idx = 0
            if self.cmb_param_binding:
                binding_idx = self.cmb_param_binding.SelectedIndex

            filtered = []
            for item in self._all_param_items:
                if search_text and search_text not in item.name.lower():
                    continue
                if type_idx == 1 and not item.is_shared:
                    continue
                if type_idx == 2 and item.is_shared:
                    continue
                if binding_idx == 1 and item.binding != "Instance":
                    continue
                if binding_idx == 2 and item.binding != "Type":
                    continue
                filtered.append(item)

            self.dg_parameters.ItemsSource = to_items_source(filtered)
            self.dg_parameters_empty.Visibility = (
                Visibility.Collapsed if filtered else Visibility.Visible)
            self._update_param_selection_count()
            self._set_status("Showing {} of {} parameters.".format(
                len(filtered), len(self._all_param_items)))
        except Exception as ex:
            self._set_status("Filter error: {}".format(str(ex)))

    def _get_selected_param(self):
        """Return the single selected ParameterItem or None."""
        try:
            sel = self.dg_parameters.SelectedItem
            return sel
        except:
            return None

    # ------------------------------------------------------------------
    # Browse Parameters event handlers
    # ------------------------------------------------------------------

    def _on_param_filter_changed(self, sender, e):
        self._apply_param_filters()

    def _on_param_refresh(self, sender, e):
        self._load_param_data()

    def _on_param_edit_group(self, sender, e):
        item = self._get_selected_param()
        if not item:
            show_warning("Please select a parameter first.", owner=self)
            return
        dlg = EditGroupDialog(item, self._all_groups)
        dlg.ShowDialog()
        if dlg.result:
            self.dg_parameters.Items.Refresh()
            self._set_status("Group updated for '{}'.".format(item.name))

    def _on_param_edit_cats(self, sender, e):
        item = self._get_selected_param()
        if not item:
            show_warning("Please select a parameter first.", owner=self)
            return
        dlg = EditCategoriesDialog(item, self._all_categories)
        dlg.ShowDialog()
        if dlg.result:
            self.dg_parameters.Items.Refresh()
            self._set_status("Categories updated for '{}'.".format(item.name))

    def _on_param_edit_binding(self, sender, e):
        item = self._get_selected_param()
        if not item:
            show_warning("Please select a parameter first.", owner=self)
            return
        dlg = EditBindingDialog(item)
        dlg.ShowDialog()
        if dlg.result:
            self.dg_parameters.Items.Refresh()
            self._set_status("Binding updated for '{}'.".format(item.name))

    def _on_param_export(self, sender, e):
        save_path = forms.save_file(file_ext='csv', default_name='Revit_Parameters.csv')
        if not save_path:
            return
        try:
            with codecs.open(save_path, 'w', encoding='utf-8-sig') as f:
                f.write('Parameter Name,Type,Data Type,Group,Binding,Categories\n')
                for item in self._all_param_items:
                    name = '"{}"'.format(item.name) if ',' in item.name else item.name
                    cats = '"{}"'.format(item.categories) if ',' in item.categories else item.categories
                    f.write('{},{},{},{},{},{}\n'.format(
                        name, item.param_type, item.data_type,
                        item.group, item.binding, cats
                    ))
            self._set_status("Exported {} parameters to {}".format(
                len(self._all_param_items), save_path))
            show_info("Exported {} parameters.".format(len(self._all_param_items)),
                      title="Export Complete", owner=self)
        except Exception as ex:
            show_error("Export error:\n{}".format(str(ex)), owner=self)

    # ── Chọn nhiều + xoá hàng loạt ──────────────────────────────────────

    def select_all_dg_parameters_clicked(self, sender, e):
        """Header checkbox: tick/bỏ tick mọi dòng ĐANG HIỂN THỊ (tôn trọng filter)."""
        self.toggle_all_rows(self.dg_parameters, "is_selected", sender.IsChecked)
        self._update_param_selection_count()

    def param_row_checkbox_clicked(self, sender, e):
        self._update_param_selection_count()

    def _visible_param_rows(self):
        try:
            return [r for r in self.dg_parameters.Items if isinstance(r, ParameterItem)]
        except Exception:
            return []

    def _on_param_highlight_changed(self, sender, e):
        self._update_param_selection_count()

    def _update_param_selection_count(self):
        visible = self._visible_param_rows()
        ticked = sum(1 for r in visible if r.is_selected)
        try:
            self.txt_param_selected.Text = "{} selected".format(ticked)
        except Exception:
            pass
        self.sync_header_checkbox(self.chk_all_dg_parameters, self.dg_parameters, "is_selected")
        self._update_param_action_buttons(ticked)

    def _update_param_action_buttons(self, ticked):
        """Edit* làm việc trên dòng đang bôi đen; Delete trên dòng tick, không tick
        thì trên dòng bôi đen (_params_to_delete) — nút nào không có đối tượng thì tắt."""
        try:
            highlighted = [r for r in self.dg_parameters.SelectedItems
                           if isinstance(r, ParameterItem)]
        except Exception:
            highlighted = []
        has_current = isinstance(self._get_selected_param(), ParameterItem)
        for btn in (self.btn_param_edit_group, self.btn_param_edit_cats,
                    self.btn_param_edit_binding):
            try:
                btn.IsEnabled = has_current
            except Exception:
                pass
        try:
            self.btn_param_delete.IsEnabled = bool(ticked or highlighted)
        except Exception:
            pass

    def _params_to_delete(self):
        """Dòng đã tick và đang hiển thị; không tick dòng nào thì lấy các dòng đang bôi đen.

        Dòng đã tick nhưng bị filter ẩn đi KHÔNG bị xoá — người dùng chỉ xoá
        cái mình đang nhìn thấy. Trả về (targets, số dòng tick bị ẩn).
        """
        visible = self._visible_param_rows()
        targets = [r for r in visible if r.is_selected]
        if not targets:
            try:
                targets = [r for r in self.dg_parameters.SelectedItems
                           if isinstance(r, ParameterItem)]
            except Exception:
                targets = []
        visible_ids = set(id(r) for r in visible)
        hidden = sum(1 for r in self._all_param_items
                     if r.is_selected and id(r) not in visible_ids)
        return targets, hidden

    def _on_param_delete(self, sender, e):
        targets, hidden = self._params_to_delete()
        if not targets:
            show_warning("No parameter selected. Tick the parameters to delete, "
                         "or highlight rows in the table.",
                         title="Delete Parameters", owner=self)
            return

        count = len(targets)
        names = [t.name for t in targets]
        shown = "\n".join(names[:15])
        if count > 15:
            shown += "\n… and {} more".format(count - 15)
        details = shown
        if hidden:
            details += ("\n\n{} ticked parameter(s) hidden by the current filter "
                        "are NOT included.".format(hidden))
        if not t3_confirm(
                "Delete {} parameter{} from this project?\n"
                "Every value stored in them is removed. One Undo (Ctrl+Z) restores them all."
                .format(count, "" if count == 1 else "s"),
                title="Delete Parameters", details=details,
                ok_text="Delete {}".format(count), cancel_text="Cancel",
                danger=True, owner=self):
            return

        missing_key = [t.name for t in targets if t.def_key is None]
        try:
            deleted, failed = delete_project_parameters(
                revit.doc, [t.def_key for t in targets if t.def_key is not None])
        except Exception as ex:
            show_error("Delete failed — nothing was changed.",
                       title="Delete Parameters", details=str(ex), owner=self)
            return
        failed = [(n, "Could not identify the parameter definition") for n in missing_key] + failed

        self._load_param_data()
        msg = "Deleted {} of {} parameter{}.".format(
            len(deleted), count, "" if count == 1 else "s")
        self._set_status(msg if not failed else msg + " {} failed.".format(len(failed)))
        if failed:
            show_warning(msg + " {} could not be deleted.".format(len(failed)),
                         title="Delete Parameters",
                         details="\n".join("{} — {}".format(n, why) for n, why in failed),
                         owner=self)

    # ------------------------------------------------------------------
    # Transfer Parameters tab: copy parameters from one file to others.
    # Sources and targets are GUI/TransferShell.TransferSources, as in Family
    # and View Template Transfer; here a file that is not open can be added on
    # either side. One Undo step per target project.
    # ------------------------------------------------------------------

    def _init_file_transfer_tab(self):
        self._xfer_rows = []
        self._xfer_opened = []          # source files opened here (closed unsaved)
        self._xfer_opened_targets = []  # target files opened here (saved after a transfer)
        self._xfer_busy = False
        self._xfer_loading = True
        self._xfer = TransferSources(
            self, self.cmb_xfer_source, self.chk_xfer_include_links, self.pnl_xfer_targets,
            self.txt_xfer_targets_empty, self._xfer_open_projects, self._doc,
            self._xfer_read_index, self._xfer_load_source, self._xfer_replan,
            allow_alone=True,
            source_only=lambda d: self._xfer_is_opened(d, self._xfer_opened),
            label_of=self._xfer_file_label)

        for text in (XFER_KIND_ALL, XFER_KIND_SHARED, XFER_KIND_PROJECT):
            self.cmb_xfer_kind.Items.Add(text)
        self.cmb_xfer_kind.SelectedIndex = 0
        for text in (XFER_SHOW_ALL, XFER_SHOW_NEW, XFER_SHOW_EXISTING):
            self.cmb_xfer_show.Items.Add(text)
        self.cmb_xfer_show.SelectedIndex = 0

        self.txt_xfer_search.TextChanged += self._xfer_filter_changed
        self.cmb_xfer_kind.SelectionChanged += self._xfer_filter_changed
        self.cmb_xfer_show.SelectionChanged += self._xfer_filter_changed
        self.btn_xfer_browse.Click += self._xfer_browse
        self.btn_xfer_browse_target.Click += self._xfer_browse_target
        self.rb_xfer_skip.Checked += self._xfer_options_changed
        self.rb_xfer_merge.Checked += self._xfer_options_changed
        self.chk_xfer_project_as_shared.Click += self._xfer_options_changed
        self.btn_xfer_run.Click += self._xfer_run
        self.enable_bulk_tick(self.dg_xfer_params, "is_selected",
                              on_change=self._xfer_update_count)
        self.Closed += self._xfer_close_opened

        self._xfer_loading = False
        try:
            self._xfer.start()
        except Exception as ex:
            self.txt_xfer_status.Text = u"Could not list the open projects: {}".format(ex)

    # ── sources and targets ──
    def _xfer_open_projects(self):
        try:
            return dt.open_projects(self._doc.Application)
        except Exception:
            return [self._doc]

    def _xfer_is_opened(self, doc, opened):
        return any(dt.same_doc(doc, o) for o in opened)

    def _xfer_file_label(self, doc):
        """A file opened here shows as "File: name" on both sides."""
        if self._xfer_is_opened(doc, self._xfer_opened + self._xfer_opened_targets):
            return u"File: {}".format(doc.Title)
        return None

    def _xfer_read_index(self, doc):
        try:
            return pt.target_index(doc)
        except Exception as ex:
            self.txt_xfer_status.Text = u"Could not read {}: {}".format(doc.Title, ex)
            return pt.TargetIndex()

    def _xfer_load_source(self):
        self._xfer_rows = []
        source = self._xfer.doc
        if source is not None:
            try:
                self._xfer_rows = [XferRow(i) for i in pt.collect_params(source)]
            except Exception as ex:
                self.txt_xfer_status.Text = u"Could not read {}: {}".format(source.Title, ex)
        if source is None:
            if len(self._xfer_open_projects()) < 2 and not self.chk_xfer_include_links.IsChecked:
                self.dg_xfer_empty.Text = (u"Only one project is open. Tick 'Include Revit links' to copy "
                                           u"from a model linked into it, or browse to a file to copy from.")
            else:
                self.dg_xfer_empty.Text = u"Choose a project, link or file to copy parameters from."
        elif not self._xfer_rows:
            self.dg_xfer_empty.Text = u"'{}' has no project or shared parameters.".format(source.Title)
        else:
            self.dg_xfer_empty.Text = u"No parameters match. Clear the search or choose another filter."
        self._xfer_replan()

    # ── files that are not open ──
    def _xfer_pick_file(self, title):
        from Microsoft.Win32 import OpenFileDialog
        dlg = OpenFileDialog()
        dlg.Title = title
        dlg.Filter = "Revit project (*.rvt)|*.rvt"
        if not dlg.ShowDialog(self):
            return None
        return dlg.FileName

    def _xfer_find_open(self, path):
        for d in self._doc.Application.Documents:
            try:
                if d.PathName and os.path.normcase(d.PathName) == os.path.normcase(path):
                    return d
            except Exception:
                continue
        return None

    def _xfer_open_failed(self, path, ex):
        self._set_status("Ready")
        show_error(u"Could not open the file.", title="Transfer Parameters",
                   details=u"{}\n\n{}".format(path, ex), owner=self)

    def _xfer_browse(self, sender, e):
        path = self._xfer_pick_file("File to copy parameters from")
        if not path:
            return
        doc = self._xfer_find_open(path)
        if doc is None:
            self._set_status(u"Opening {} ...".format(os.path.basename(path)))
            try:
                doc = pt.open_source_file(self._doc.Application, path)
            except Exception as ex:
                self._xfer_open_failed(path, ex)
                return
            if doc is None:
                self._set_status("Ready")
                return
            self._xfer_opened.append(doc)
            self._set_status(u"Opened {} in the background - closed without saving when this window closes.".format(
                doc.Title))
        self._xfer.fill(prefer=doc)

    def _xfer_browse_target(self, sender, e):
        path = self._xfer_pick_file("File to copy parameters into")
        if not path:
            return
        doc = self._xfer_find_open(path)
        if doc is not None and self._xfer_is_opened(doc, self._xfer_opened):
            show_warning(u"This file is open here as a source, read-only.",
                         title="Transfer Parameters",
                         details=u"Close this window and open it again, then add it as a target.",
                         owner=self)
            return
        if doc is not None and dt.same_doc(doc, self._xfer.doc):
            show_warning(u"This file is the source. Add another file as the target.",
                         title="Transfer Parameters", owner=self)
            return
        if doc is None:
            self._set_status(u"Opening {} ...".format(os.path.basename(path)))
            try:
                doc = pt.open_target_file(self._doc.Application, path)
            except pt.WorksharedTargetError as ex:
                self._set_status("Ready")
                show_warning(str(ex), title="Transfer Parameters", details=path, owner=self)
                return
            except Exception as ex:
                self._xfer_open_failed(path, ex)
                return
            if doc is None:
                self._set_status("Ready")
                return
            self._xfer_opened_targets.append(doc)
            self._set_status(u"Opened {} in the background - saved after a transfer.".format(doc.Title))
        self._xfer.fill()
        self._xfer.fill_targets(prefer=doc)
        self._xfer_replan()

    def _xfer_close_opened(self, sender, e):
        for doc in self._xfer_opened + self._xfer_opened_targets:
            try:
                doc.Close(False)
            except Exception:
                pass
        self._xfer_opened = []
        self._xfer_opened_targets = []

    # ── plan + view ──
    def _xfer_mode(self):
        return pt.MODE_MERGE if self.rb_xfer_merge.IsChecked else pt.MODE_SKIP

    def _xfer_project_as_shared(self):
        return bool(self.chk_xfer_project_as_shared.IsChecked)

    def _xfer_replan(self):
        if self._xfer_loading:
            return
        mode, as_shared = self._xfer_mode(), self._xfer_project_as_shared()
        indexes = self._xfer.indexes()
        for row in self._xfer_rows:
            row.set_actions([pt.plan_one(row.info, index, mode, as_shared) for index in indexes])
        self._xfer_apply_filters()

    def _xfer_options_changed(self, sender, e):
        if hasattr(self, "_xfer_rows"):
            self._xfer_replan()

    def _xfer_filter_changed(self, sender, e):
        if hasattr(self, "_xfer_rows") and not self._xfer_loading:
            self._xfer_apply_filters()

    def _xfer_apply_filters(self):
        text = (self.txt_xfer_search.Text or "").strip().lower()
        kind = str(self.cmb_xfer_kind.SelectedItem or XFER_KIND_ALL)
        show = str(self.cmb_xfer_show.SelectedItem or XFER_SHOW_ALL)
        has_targets = bool(self._xfer.targets.checked)
        rows = []
        for row in self._xfer_rows:
            if text and text not in row.name.lower():
                continue
            if kind == XFER_KIND_SHARED and not row.info.is_shared:
                continue
            if kind == XFER_KIND_PROJECT and row.info.is_shared:
                continue
            if has_targets and show == XFER_SHOW_NEW and not row.missing_in_target:
                continue
            if has_targets and show == XFER_SHOW_EXISTING and not row.exists_in_target:
                continue
            rows.append(row)
        self.dg_xfer_params.ItemsSource = to_items_source(rows)
        self._xfer_update_count()

    def select_all_dg_xfer_params_clicked(self, sender, e):
        self.toggle_all_rows(self.dg_xfer_params, "is_selected", sender.IsChecked)
        self._xfer_update_count()

    def xfer_row_checkbox_clicked(self, sender, e):
        self._xfer_update_count()

    def _xfer_ticked(self):
        return [r for r in self._xfer_rows if r.is_selected]

    def _xfer_work(self, rows):
        return sum(1 for r in rows for a in r.actions if a.kind in (pt.ADD, pt.MERGE))

    def _xfer_update_count(self):
        self.sync_header_checkbox(self.chk_all_dg_xfer_params, self.dg_xfer_params, "is_selected")
        ticked = self._xfer_ticked()
        targets = self._xfer.targets.checked
        work = self._xfer_work(ticked)
        if self._xfer.doc is None:
            text = u"Choose a project, link or file to copy parameters from."
        elif not targets:
            text = u"Tick a project under TO PROJECTS, or add a file."
        elif not ticked:
            text = u"{} parameters in {}. Tick the ones to copy.".format(
                len(self._xfer_rows), self._xfer.doc.Title)
        else:
            text = u"{} ticked - {} change{} in {} project{}".format(
                len(ticked), work, "" if work == 1 else "s",
                len(targets), "" if len(targets) == 1 else "s")
        if not self._xfer_busy:
            self.txt_xfer_status.Text = text
        self.btn_xfer_run.IsEnabled = bool(work) and not self._xfer_busy

    # ── run ──
    def _xfer_run(self, sender, e):
        if self._xfer_busy:
            return
        rows = self._xfer_ticked()
        infos = [r.info for r in rows]
        mode, as_shared = self._xfer_mode(), self._xfer_project_as_shared()
        plans = []
        for doc in self._xfer.targets.checked:
            actions = pt.plan_transfer(infos, self._xfer.index_of(doc), mode, as_shared)
            if any(a.kind in (pt.ADD, pt.MERGE) for a in actions):
                plans.append((doc, actions))
        if not plans:
            return
        lines = [u"From: {}".format(self._xfer.doc.Title), u""]
        for doc, actions in plans:
            adds = sum(1 for a in actions if a.kind == pt.ADD)
            merges = sum(1 for a in actions if a.kind == pt.MERGE)
            skips = len(actions) - adds - merges
            parts = []
            if adds:
                parts.append(u"add {}".format(adds))
            if merges:
                parts.append(u"add categories to {}".format(merges))
            if skips:
                parts.append(u"skip {}".format(skips))
            saved = u" (saved)" if self._xfer_is_opened(doc, self._xfer_opened_targets) else u""
            lines.append(u"{}{}: {}".format(doc.Title, saved, u", ".join(parts)))
        if not t3_confirm(u"\n".join(lines), title="Transfer Parameters",
                          ok_text="Transfer", owner=self):
            return

        self._xfer_busy = True
        self.begin_progress(sum(len([a for a in actions if a.kind in (pt.ADD, pt.MERGE)])
                                for _, actions in plans), disable=[self.btn_xfer_run])
        before = 0          # parameters of the projects already done
        report, totals, failed_docs = [], [0, 0, 0, 0], []
        try:
            for doc, actions in plans:
                if self.is_cancelled:
                    failed_docs.append((doc.Title, u"Stopped"))
                    continue

                def step(index, total, name, title=doc.Title, before=before):
                    return self.step_progress(before + index, u"{} - {}/{}  {}".format(
                        title, index + 1, total, name))
                before += len([a for a in actions if a.kind in (pt.ADD, pt.MERGE)])
                try:
                    results = pt.execute(doc, actions, step=step)
                except Exception as ex:
                    failed_docs.append((doc.Title, str(ex)))
                    continue
                counts = pt.summarize(results)
                totals = [t + c for t, c in zip(totals, counts)]
                if (counts[0] or counts[1]) and self._xfer_is_opened(doc, self._xfer_opened_targets):
                    error = pt.save_document(doc)
                    if error:
                        failed_docs.append((doc.Title, u"Not saved: {}".format(error)))
                for name, outcome, message in results:
                    if message and outcome != "skipped":
                        report.append(u"{} \u00b7 {} - {}".format(doc.Title, name, message))
                self._xfer.forget([doc])
        finally:
            self._xfer_busy = False
            self.end_progress()

        if any(dt.same_doc(doc, self._doc) for doc, _ in plans):
            self._load_param_data()
        self._xfer_replan()
        added, merged, skipped, failed = totals
        message = u"{} added, {} updated, {} skipped, {} failed.".format(added, merged, skipped, failed)
        if failed_docs:
            message += u" {} project{} not changed.".format(
                len(failed_docs), "" if len(failed_docs) == 1 else "s")
        self.txt_xfer_status.Text = message
        self._set_status(u"Transfer Parameters: {}".format(message))
        details = u"\n".join([u"{} - {}".format(t, m) for t, m in failed_docs] + report)
        if failed or failed_docs:
            show_warning(message, title="Transfer Parameters", details=details or None, owner=self)
        elif details:
            from GUI.T3Dialog import show_info
            show_info(message, title="Transfer Parameters", details=details, owner=self)

    # ------------------------------------------------------------------
    # Copy Values tab (this model): one parameter's values into another
    # ------------------------------------------------------------------

    def _init_transfer_tab(self):
        """Wire events and initialise state for the Transfer Parameters tab."""
        # Populate category dropdown
        self.cmb_transfer_category.Items.Clear()
        for name in sorted(CATEGORY_MAP.keys()):
            self.cmb_transfer_category.Items.Add(name)

        # Wire events
        self.cmb_transfer_category.SelectionChanged += self._on_transfer_category_changed
        self.txt_transfer_src_search.TextChanged += self._on_transfer_src_search
        self.txt_transfer_tgt_search.TextChanged += self._on_transfer_tgt_search
        self.btn_transfer_preview.Click += self._on_transfer_preview
        self.btn_transfer_run.Click += self._on_transfer_run
        if hasattr(self, "btn_transfer_ai_match"):
            self.btn_transfer_ai_match.Click += self._on_transfer_ai_match

        # Set up DataGrid columns for preview
        self._setup_transfer_preview_columns()

        # State
        self._transfer_elements = []
        self._transfer_source_items = []
        self._transfer_target_items = []
        self._selected_source = None
        self._selected_target = None

    def _setup_transfer_preview_columns(self):
        """Add columns to dg_transfer_preview via code-behind."""
        try:
            self.dg_transfer_preview.Columns.Clear()
            col_defs = [
                ("Element", "ElementName", 200),
                ("ID", "ElementId", 80),
                ("Source Value", "SourceValue", 180),
                ("Target Param", "TargetParam", 150),
                ("Status", "Status", 90),
            ]
            for header, binding_path, width in col_defs:
                col = DataGridTextColumn()
                col.Header = header
                col.Width = DataGridLength(width)
                col.IsReadOnly = True
                col.Binding = WPFBinding(binding_path)
                self.dg_transfer_preview.Columns.Add(col)
        except Exception as ex:
            pass

    def _on_transfer_category_changed(self, s, e):
        selected_name = self.cmb_transfer_category.SelectedItem
        if not selected_name:
            return
        bic = CATEGORY_MAP.get(str(selected_name))
        if bic is None:
            return
        self._transfer_elements = self._get_elements_by_category(bic)

        # Update element count label if present
        try:
            self.txt_transfer_count.Text = "{} elements".format(len(self._transfer_elements))
        except:
            pass

        self._refresh_transfer_params()
        self._selected_source = None
        self._selected_target = None
        self.btn_transfer_run.IsEnabled = False
        self.dg_transfer_preview.ItemsSource = None

    def _get_elements_by_category(self, bic):
        """Collect elements of given BuiltInCategory from the active view."""
        try:
            view = self._doc.ActiveView
            if view is None:
                return list(DB.FilteredElementCollector(self._doc)
                            .OfCategory(bic)
                            .WhereElementIsNotElementType()
                            .ToElements())
            return list(DB.FilteredElementCollector(self._doc, view.Id)
                        .OfCategory(bic)
                        .WhereElementIsNotElementType()
                        .ToElements())
        except Exception:
            return []

    def _copy_names(self):
        """(source names, target names): a computed value such as Area is
        read-only, so it can be copied from but not into."""
        return (param_values.names(self._transfer_elements),
                param_values.names(self._transfer_elements, writable=True))

    def _refresh_transfer_params(self):
        """Rebuild both param panels from current element list."""
        if not self._transfer_elements:
            self.pnl_transfer_source.Children.Clear()
            self.pnl_transfer_target.Children.Clear()
            self._transfer_source_items = []
            self._transfer_target_items = []
            return
        source_names, target_names = self._copy_names()
        src_filter = self.txt_transfer_src_search.Text if self.txt_transfer_src_search.Text else ""
        tgt_filter = self.txt_transfer_tgt_search.Text if self.txt_transfer_tgt_search.Text else ""
        self._transfer_source_items = self._populate_param_panel(
            self.pnl_transfer_source, source_names, src_filter,
            self._on_source_param_selected, 'source')
        self._transfer_target_items = self._populate_param_panel(
            self.pnl_transfer_target, target_names, tgt_filter,
            self._on_target_param_selected, 'target')

    def _populate_param_panel(self, panel, param_names, filter_text, click_handler, role):
        """Create clickable param rows in panel. Returns list of (name, border) tuples."""
        panel.Children.Clear()
        ft = filter_text.lower() if filter_text else ""
        items = []
        for name in param_names:
            if ft and ft not in name.lower():
                continue
            border, txt = self._make_param_item(name, click_handler, role)
            panel.Children.Add(border)
            items.append((name, border, txt))
        return items

    def _t3_brush(self, key, fallback):
        """A brush from the T3 resource dictionary, else the fallback hex."""
        try:
            b = self.TryFindResource(key)
            if b is not None:
                return b
        except Exception:
            pass
        return _hex_brush(fallback)

    def _paint_param_item(self, border, txt, selected):
        """Selected = Ink fill with Surface text; otherwise Surface fill, Text."""
        if selected:
            border.Background = self._t3_brush("T3.Ink", "#0A0A0A")
            border.BorderBrush = self._t3_brush("T3.BorderStrong", "#29000000")
            txt.Foreground = self._t3_brush("T3.Surface", "#FFFFFF")
        else:
            border.Background = self._t3_brush("T3.Surface", "#FFFFFF")
            border.BorderBrush = _hex_brush("Transparent")
            txt.Foreground = self._t3_brush("T3.Text", "#0A0A0A")

    def _make_param_item(self, name, click_handler, role):
        """Create a clickable border+textblock parameter row."""
        border = WPFBorder()
        border.Padding = Thickness(8, 5, 8, 5)
        border.Margin = Thickness(1)
        border.Cursor = System.Windows.Input.Cursors.Hand
        border.BorderThickness = Thickness(1)

        txt = TextBlock()
        txt.Text = name
        txt.FontSize = 11.5
        txt.VerticalAlignment = VerticalAlignment.Center
        txt.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
        self._paint_param_item(border, txt, False)
        border.Child = txt

        # Capture variables for closure
        item_data = [name, border, txt, False]  # [name, border, txt, selected]

        def on_click(s, e, _name=name, _border=border, _txt=txt, _data=item_data, _role=role):
            click_handler(_name, _border, _txt, _data, _role)

        border.MouseLeftButtonUp += on_click
        return border, txt

    def _on_source_param_selected(self, name, border, txt, data, role):
        """Deselect previous source, select this one."""
        # Deselect old (text colour too: white text on white was invisible)
        for n, b, t in self._transfer_source_items:
            self._paint_param_item(b, t, False)
        self._selected_source = name
        self._paint_param_item(border, txt, True)
        try:
            self.txt_transfer_src_info.Text = "Source: {}".format(name)
        except:
            pass
        self._check_enable_run()

    def _on_target_param_selected(self, name, border, txt, data, role):
        """Deselect previous target, select this one."""
        for n, b, t in self._transfer_target_items:
            self._paint_param_item(b, t, False)
        self._selected_target = name
        self._paint_param_item(border, txt, True)
        try:
            self.txt_transfer_tgt_info.Text = "Target: {}".format(name)
        except:
            pass
        self._check_enable_run()

    def _check_enable_run(self):
        if self._selected_source and self._selected_target:
            self.btn_transfer_run.IsEnabled = True
        else:
            self.btn_transfer_run.IsEnabled = False

    def _on_transfer_src_search(self, s, e):
        if not self._transfer_elements:
            return
        param_names = self._copy_names()[0]
        filter_text = self.txt_transfer_src_search.Text if self.txt_transfer_src_search.Text else ""
        self._transfer_source_items = self._populate_param_panel(
            self.pnl_transfer_source, param_names, filter_text,
            self._on_source_param_selected, 'source')
        self._selected_source = self._reselect(
            self._transfer_source_items, self._selected_source)
        self._check_enable_run()

    def _on_transfer_tgt_search(self, s, e):
        if not self._transfer_elements:
            return
        param_names = self._copy_names()[1]
        filter_text = self.txt_transfer_tgt_search.Text if self.txt_transfer_tgt_search.Text else ""
        self._transfer_target_items = self._populate_param_panel(
            self.pnl_transfer_target, param_names, filter_text,
            self._on_target_param_selected, 'target')
        self._selected_target = self._reselect(
            self._transfer_target_items, self._selected_target)
        self._check_enable_run()

    def _reselect(self, items, name):
        """Highlight `name` again after a search refill; None if filtered out."""
        for n, b, t in items or []:
            if n == name:
                self._paint_param_item(b, t, True)
                return name
        return None

    def _init_ai_mode(self):
        self.init_ai_badge()

    def _on_transfer_ai_match(self, sender, e):
        """Use AI to semantically match the selected source parameter to candidate target parameters."""
        if not self._selected_source:
            show_warning("Please select a Source Parameter first to match.",
                         title="AI Parameter Match", owner=self)
            return

        if not self._transfer_target_items:
            show_warning("No target parameters available in the current category.",
                         title="AI Parameter Match", owner=self)
            return

        if not self.ai_require():
            return

        src_name = self._selected_source
        tgt_candidates = [item[0] for item in self._transfer_target_items if item[0] != src_name]
        if not tgt_candidates:
            return

        # Visual feedback
        btn = getattr(self, 'btn_transfer_ai_match', None)

        def _restore_btn():
            self.ai_busy(btn, False)

        self.ai_busy(btn, True)

        self.txt_transfer_tgt_info.Text = "AI matching target parameter for '{}'...".format(src_name)
        if hasattr(self, "txt_param_status_bar"):
            self.txt_param_status_bar.Text = "AI reasoning: matching '{}' to candidates...".format(src_name)

        system_prompt = (
            "You are an expert BIM Manager and Autodesk Revit data specialist. "
            "Given a source Revit parameter name and a list of target parameter candidates, "
            "identify the single best semantic target match. "
            "Return JSON: {\"target_param\": \"<name>\", \"confidence\": 0.0-1.0, \"reasoning\": \"<brief 1-sentence reason>\"}."
        )
        prompt = (
            "Source parameter: \"{}\"\n"
            "Target candidates:\n{}\n\n"
            "Select the best target candidate that matches the semantic intent of the source parameter."
        ).format(src_name, "\n".join("- " + c for c in tgt_candidates[:60]))

        def _worker():
            return self.ai_bridge.ask_json(prompt, system_prompt=system_prompt)

        def _on_success(result):
            try:
                if not result or not isinstance(result, dict) or "target_param" not in result:
                    self.txt_transfer_tgt_info.Text = "AI could not find a confident match."
                    return

                best_param = result.get("target_param")
                confidence = result.get("confidence", 0.0)
                reasoning = result.get("reasoning", "")

                # Find matching item in target list
                found = False
                for name, border, txt in self._transfer_target_items:
                    if name.lower() == str(best_param).lower():
                        # Trigger selection handler
                        self._on_target_param_selected(name, border, txt, [name, border, txt, True], 'target')
                        found = True
                        break

                if found:
                    try:
                        conf_pct = float(confidence) * 100
                    except:
                        conf_pct = 90.0
                    self.txt_transfer_tgt_info.Text = "Target: {} (AI: {:.0f}% - {})".format(
                        best_param, conf_pct, reasoning
                    )
                    if hasattr(self, "txt_param_status_bar"):
                        self.txt_param_status_bar.Text = "AI matched '{}' -> '{}' ({:.0f}%)".format(
                            src_name, best_param, conf_pct
                        )
                else:
                    self.txt_transfer_tgt_info.Text = "AI suggested '{}', but it is not in the active list.".format(best_param)
            finally:
                _restore_btn()

        def _on_error(err):
            _restore_btn()
            self.txt_transfer_tgt_info.Text = "AI match error: {}".format(err)

        self.run_ai_async(_worker, on_success=_on_success, on_error=_on_error)

    def _on_transfer_preview(self, s, e):
        if not self._selected_source or not self._selected_target:
            show_warning("Select a source and a target parameter.",
                         title="Copy Values", owner=self)
            return
        if self._selected_source == self._selected_target:
            show_warning("Source and target must be different parameters.",
                         title="Copy Values", owner=self)
            return

        src_name = self._selected_source
        tgt_name = self._selected_target
        rows = []
        for elem in self._transfer_elements:
            try:
                elem_name = self._get_element_display_name(elem)
                elem_id_str = str(_eid_int(elem.Id))
                src_p = param_values.lookup(elem, src_name)
                src_val = param_values.read_text(src_p)
                problem = param_values.copy_problem(src_p, param_values.lookup(elem, tgt_name))
                status = problem[:1].upper() + problem[1:] if problem else "Ready"
                rows.append(TransferPreviewRow(elem_name, elem_id_str, src_val, tgt_name, status))
            except Exception:
                continue

        self.dg_transfer_preview.ItemsSource = to_items_source(rows)
        try:
            self.txt_transfer_preview_status.Text = "{} element(s) previewed".format(len(rows))
        except:
            pass
        self.txt_transfer_status.Text = "{} element(s) ready for transfer.".format(
            sum(1 for r in rows if r.Status == "Ready"))

    def _get_element_display_name(self, elem):
        """Get a readable name for an element."""
        try:
            type_id = elem.GetTypeId()
            if type_id and _eid_int(type_id) != -1:
                elem_type = self._doc.GetElement(type_id)
                if elem_type:
                    fam_name = ""
                    try:
                        fam_name = elem_type.FamilyName
                    except Exception:
                        pass
                    type_name = getattr(elem_type, 'Name', '')
                    if fam_name and type_name:
                        return "{}: {}".format(fam_name, type_name)
                    elif type_name:
                        return type_name
            name_param = elem.LookupParameter("Name")
            if name_param and name_param.HasValue:
                return name_param.AsString()
            return "ID: {}".format(_eid_int(elem.Id))
        except Exception:
            return "ID: {}".format(_eid_int(elem.Id))

    def _on_transfer_run(self, s, e):
        if not self._selected_source or not self._selected_target:
            show_warning("Select a source and a target parameter.",
                         title="Copy Values", owner=self)
            return
        if self._selected_source == self._selected_target:
            show_warning("Source and target must be different parameters.",
                         title="Copy Values", owner=self)
            return

        if not t3_confirm(
                u"Copy values on {} element(s):\n  From: {}\n  To: {}".format(
                    len(self._transfer_elements), self._selected_source,
                    self._selected_target),
                title="Copy Values", ok_text="Copy Values", owner=self):
            return

        t = DB.Transaction(self._doc, "T3Lab: Copy Parameter Values")
        t.Start()
        tally = param_values.Tally()
        try:
            for elem in self._transfer_elements:
                tally.add(param_values.copy_value(
                    param_values.lookup(elem, self._selected_source),
                    param_values.lookup(elem, self._selected_target)))
            t.Commit()
        except Exception as ex:
            try:
                t.RollBack()
            except:
                pass
            self.txt_transfer_status.Text = "Error: {}".format(str(ex))
            return
        # Refresh preview after run
        self._on_transfer_preview(None, None)
        self.txt_transfer_status.Text = tally.message
        if tally.failed:
            show_warning(tally.message, title="Copy Values", details=tally.details, owner=self)

    # ------------------------------------------------------------------
    # Parameter Loader tab
    # ------------------------------------------------------------------

    def _init_loader_tab(self):
        """Wire events and initialise state for the Parameter Loader tab."""
        self.btn_loader_import_xml.Click += self._on_loader_import_xml
        self.btn_loader_import_excel.Click += self._on_loader_import_excel
        self.btn_loader_add.Click += self._on_loader_add_params

        # Wire selection buttons if present in XAML
        try:
            self.btn_loader_select_new.Click += self._on_loader_select_new
        except:
            pass

        # Set up DataGrid columns via code-behind
        self._setup_loader_grid_columns()
        self.enable_bulk_tick(self.dg_loader_params, "is_selected")

        # State
        self._loader_requirements = []

    def _setup_loader_grid_columns(self):
        """DataGrid columns are declared in XAML; no code-behind setup needed.
        This method is kept as a hook for future customisation."""
        pass

    def _on_loader_import_xml(self, s, e):
        from System.Windows.Forms import OpenFileDialog, DialogResult
        dlg = OpenFileDialog()
        dlg.Filter = "XML Files (*.xml)|*.xml|All Files (*.*)|*.*"
        dlg.Title = "Import Autodesk Model Checker XML"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        try:
            self._loader_requirements = _requirements(
                rt.checks_from_xml(dlg.FileName)[2])
            self._loader_loaded(dlg.FileName, "XML")
        except Exception as ex:
            self.txt_loader_status.Text = "Error loading XML: {}".format(str(ex))

    def _on_loader_import_excel(self, s, e):
        from System.Windows.Forms import OpenFileDialog, DialogResult
        dlg = OpenFileDialog()
        dlg.Filter = "Excel Files (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls"
        dlg.Title = "Import Excel Parameter Mapping"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        try:
            rows = read_records(dlg.FileName, rt.requirement_fields(places_required=False),
                                "Which columns hold the parameters to load", owner=self)
            if rows is None:
                return
            self._loader_requirements = _requirements(rt.checks_from_records(rows))
            self._loader_loaded(dlg.FileName, "Excel")
        except Exception as ex:
            self.txt_loader_status.Text = "Error: {}".format(str(ex))

    def _mark_loader_existing(self):
        """already_exists = a parameter with that name is bound in the project."""
        names = set()
        try:
            it = self._doc.ParameterBindings.ForwardIterator()
            it.Reset()
            while it.MoveNext():
                try:
                    names.add(it.Key.Name)
                except Exception:
                    pass
        except Exception:
            pass
        for r in self._loader_requirements:
            r.already_exists = r.name in names
        return sum(1 for r in self._loader_requirements if r.already_exists)

    def _loader_loaded(self, path, source):
        """Common tail of the XML and Excel import."""
        self.txt_loader_filepath.Text = path
        existing = self._mark_loader_existing()
        self._refresh_loader_grid()
        total = len(self._loader_requirements)
        self.btn_loader_add.IsEnabled = total > 0
        self.txt_loader_stats.Text = "{} parameter(s) loaded".format(total)
        self.txt_loader_status.Text = (
            "Loaded {} requirement(s) from {}: {} new, {} already in the project."
            .format(total, source, total - existing, existing))

    def _refresh_loader_grid(self):
        """Populate dg_loader_params with current requirements."""
        try:
            self.dg_loader_params.ItemsSource = to_items_source(
                [LoaderGridRow(r) for r in self._loader_requirements])
        except Exception as ex:
            self.txt_loader_status.Text = "Grid error: {}".format(str(ex))

    def _on_loader_select_new(self, s, e):
        for r in self._loader_requirements:
            r.selected = not r.already_exists
        self._refresh_loader_grid()

    def _on_loader_add_params(self, s, e):
        if not self._loader_requirements:
            return

        selected = [r for r in self._loader_requirements if r.selected]
        if not selected:
            show_warning("Tick at least one parameter.", title="Add Parameters",
                         owner=self)
            return

        if not t3_confirm(
                u"Add {} parameter(s) to the project?\n\nUndo with Ctrl+Z.".format(
                    len(selected)),
                title="Add Parameters", ok_text="Add", owner=self):
            return

        self.begin_progress(len(selected), disable=[self.btn_loader_add])

        try:
            adder = ParameterAdder(self._doc, revit.doc.Application)
            results = [None]

            def on_progress(index, total, name):
                return self.step_progress(index, u"Adding {} / {}  {}".format(index + 1, total, name))

            t = DB.Transaction(self._doc, "T3Lab: Add Parameters to Project")
            t.Start()
            try:
                results[0] = adder.add_parameters(self._loader_requirements, on_progress)
                t.Commit()
            except Exception as tx_ex:
                try:
                    t.RollBack()
                except:
                    pass
                self.txt_loader_status.Text = "Transaction error: {}".format(str(tx_ex))
                return

            self.txt_loader_status.Text = _loader_summary(results[0])
            self._mark_loader_existing()
            self._refresh_loader_grid()

        except Exception as ex:
            self.txt_loader_status.Text = "Error: {}".format(str(ex))
        finally:
            self.end_progress()
            self._set_status(self.txt_loader_status.Text)

    # ── Select-all o header cot checkbox ────────────────────────────────
    # toggle_all_rows() nam trong T3WPFWindow: no chay tren grid.Items nen chi
    # dong dang hien thi (sau filter/sort) bi doi, dung nhu nguoi dung thay.

    def select_all_dg_loader_params_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua dg_loader_params."""
        self.toggle_all_rows(self.dg_loader_params, "is_selected", sender.IsChecked)


# ============================================================================
# PUBLIC API
# ============================================================================

def show_parameter_manager(script_dir, revit_obj):
    ManaParaWindow(script_dir, revit_obj).ShowDialog()
