# -*- coding: utf-8 -*-
"""
Sheet Manager - Custom Parameters Service

Copyright © T3Lab
"""

from Autodesk.Revit.DB import (BuiltInParameter, FilteredElementCollector, ViewSheet)
from core.mana_sheets import PARAMETERS
from Snippets import param_values


class CustomParametersService(object):
    """Manage custom sheet parameters"""
    
    def __init__(self, doc, app):
        self.doc = doc
        self.app = app
    
    def get_all_sheet_parameters(self):
        """Get all parameters available on sheets"""
        try:
            # Get a sample sheet
            sheets = FilteredElementCollector(self.doc).OfClass(ViewSheet).WhereElementIsNotElementType()
            sample_sheet = None
            
            for sheet in sheets:
                if not sheet.IsPlaceholder:
                    sample_sheet = sheet
                    break
            
            if not sample_sheet:
                return []
            
            # Get all parameters
            parameters = []
            for param in sample_sheet.Parameters:
                group_name = ""
                try:
                    if hasattr(param.Definition, "GetGroupTypeId"):
                        forge_id = param.Definition.GetGroupTypeId()
                        if forge_id:
                            group_name = str(forge_id.TypeId)
                except Exception:
                    pass
                if not group_name:
                    try:
                        group_name = str(param.Definition.ParameterGroup)
                    except Exception:
                        group_name = "Other"

                param_info = {
                    'name': param.Definition.Name,
                    'type': str(param.StorageType),
                    'is_read_only': param.IsReadOnly,
                    'is_shared': param.IsShared,
                    'group': group_name
                }
                parameters.append(param_info)
            
            # Sort alphabetically by name
            parameters.sort(key=lambda x: x['name'].lower())
            
            return parameters
            
        except Exception as e:
            print("Error getting sheet parameters: {}".format(str(e)))
            return []
    
    
    def bulk_update_parameter(self, sheets, param_name, value):
        """Write one value on every sheet: (number written, ["A101: reason"])."""
        return self._write_all(sheets, value, lambda sheet: param_values.lookup(sheet, param_name))

    def apply_parameter_template(self, sheets, template):
        """Write {field of mana_sheets.PARAMETERS: value}. Found by built-in id, because the
        names ("Designed By") change with Revit's language. Returns like bulk_update_parameter."""
        written, problems = 0, []
        for field, value in template['parameters'].items():
            built_in = getattr(BuiltInParameter, PARAMETERS[field])
            count, reasons = self._write_all(
                sheets, value, lambda sheet: sheet.get_Parameter(built_in))
            written += count
            problems += ["{} ({})".format(reason, field.replace("_", " "))
                         for reason in reasons]
        return written, problems

    @staticmethod
    def _write_all(sheets, value, find):
        written, problems = 0, []
        for sheet in sheets:
            reason = param_values.write_text(find(sheet), value)
            if reason:
                problems.append("{}: {}".format(sheet.SheetNumber, reason))
            else:
                written += 1
        return written, problems
