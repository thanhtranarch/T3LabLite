# -*- coding: utf-8 -*-
"""
Sheet Manager - Custom Parameters Service

Copyright © T3Lab
"""

from Autodesk.Revit.DB import (FilteredElementCollector, ViewSheet)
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
    
    
    def set_parameter_value(self, sheet, param_name, value):
        """Write text (project units) into a sheet parameter. '' or the reason."""
        return param_values.set_named(sheet, param_name, value)

    def bulk_update_parameter(self, sheets, param_name, value):
        """Update parameter on multiple sheets"""
        try:
            success_count = 0
            for sheet in sheets:
                if not self.set_parameter_value(sheet, param_name, value):
                    success_count += 1
            return success_count
        except Exception as e:
            print("Error in bulk update: {}".format(str(e)))
            return 0
    
    
    def apply_parameter_template(self, sheets, template):
        """Apply a parameter template to sheets"""
        try:
            results = {}
            for param_name, value in template['parameters'].items():
                count = self.bulk_update_parameter(sheets, param_name, value)
                results[param_name] = count
            return results
        except Exception as e:
            print("Error applying template: {}".format(str(e)))
            return None