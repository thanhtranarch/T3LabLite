# -*- coding: utf-8 -*-
"""
View Template Core Execution Logic
Handles Revit API operations for View Templates.
"""

from pyrevit import DB

from Snippets._compat import committed
from Snippets.usage import template_views

def _commit(transaction):
    if not committed(transaction):
        raise RuntimeError("Revit rolled the change back")


def _undo(transaction):
    if transaction.GetStatus() == DB.TransactionStatus.Started:
        transaction.RollBack()


def calculate_viewtemplate_usage(doc, template_items):
    """Write usage_count / usage_percentage on the rows; returns the number of uses
    (views, and view types that name a default template)."""
    counts = dict((key, len(views)) for key, views in template_views(doc).items())
    total = sum(counts.values())
    for item in template_items:
        item.usage_count = counts.get(item.id, 0)
        item.usage_percentage = 100.0 * item.usage_count / total if total else 0.0
    return total

def rename_template(doc, template, new_name):
    """Rename a single view template within a transaction"""
    t = DB.Transaction(doc, "T3Lab - Rename View Template")
    t.Start()
    try:
        template.Name = new_name
        _commit(t)
        return True
    except Exception as e:
        _undo(t)
        raise e


def duplicate_templates(doc, templates):
    """Duplicate multiple view templates in a single transaction.
    templates is a list of view template elements.
    """
    t = DB.Transaction(doc, "T3Lab - Duplicate View Templates")
    t.Start()
    success_count = 0
    try:
        for template in templates:
            try:
                new_id = template.Duplicate(DB.ViewDuplicateOption.Duplicate)
                if new_id and new_id != DB.ElementId.InvalidElementId:
                    new_view = doc.GetElement(new_id)
                    new_view.Name = "Copy of " + template.Name
                    success_count += 1
            except:
                pass
        _commit(t)
        return success_count
    except Exception as e:
        _undo(t)
        raise e

def delete_templates(doc, templates):
    """Delete multiple view templates in a single transaction.
    templates is a list of view template elements.
    """
    t = DB.Transaction(doc, "T3Lab - Delete View Templates")
    t.Start()
    success_count = 0
    error_count = 0
    try:
        for template in templates:
            try:
                doc.Delete(template.Id)
                success_count += 1
            except:
                error_count += 1
        _commit(t)
        return success_count, error_count
    except Exception as e:
        _undo(t)
        raise e
