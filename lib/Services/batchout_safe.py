# -*- coding: utf-8 -*-
"""Safe Mode of BatchOut: simplify the views on a sheet that crashes Revit's
renderer, export it, roll back. Used by the BatchOut window (user's model, always
rolled back) and by the second Revit (a copy of the model).

SAFE_LADDER, least destructive first; rungs add up. 'wireframe' hides nothing and
skips hidden-line removal / face tessellation, where every fatal journal signature
comes from. The crash history stores the INDEX: never reorder.
"""
from __future__ import unicode_literals

import logging

from Services.batchout_job import SAFE_LADDER

logger = logging.getLogger('T3Lab.batchout_safe')

# Categories carrying the spline solids behind "SilSolver::eval ... Hermite surface"
# crashes: used by 'categories' when the Bad Geometry check named nothing.
SUSPECT = ('OST_PlumbingFixtures', 'OST_SpecialityEquipment', 'OST_GenericModel',
           'OST_Casework', 'OST_Furniture')


def _db():
    from Autodesk.Revit import DB
    return DB


def _id_list(DB):
    from System.Collections.Generic import List
    return List[DB.ElementId]()


def _hide(view, ids):
    if not ids.Count:
        return 0
    try:
        view.HideElements(ids)
        return ids.Count
    except Exception as ex:
        logger.debug("HideElements failed on {}: {}".format(view.Id, ex))
        return 0


def apply_rung(doc, rung, views, bad_ids=(), bad_category_ids=()):
    """Apply one rung across `views`; returns the change count. Needs an open Transaction."""
    DB = _db()
    changed = 0
    if rung == 'elements':
        # Surgical: only what the Bad Geometry check named.
        for view in views if bad_ids else ():
            hideable = _id_list(DB)
            for eid in bad_ids:
                try:
                    element = doc.GetElement(eid)
                    if element is not None and not element.IsHidden(view) \
                            and element.CanBeHidden(view):
                        hideable.Add(eid)
                except Exception:
                    continue
            changed += _hide(view, hideable)

    elif rung == 'categories':
        # Reaches geometry inside a RevitLink: linked ids cannot go to HideElements,
        # category visibility propagates.
        cat_ids = list(bad_category_ids)
        if not cat_ids:
            for name in SUSPECT:
                try:
                    category = DB.Category.GetCategory(doc, getattr(DB.BuiltInCategory, name))
                    if category is not None:
                        cat_ids.append(category.Id)
                except Exception:
                    continue
        for view in views:
            for cat_id in cat_ids:
                try:
                    if view.CanCategoryBeHidden(cat_id) and not view.GetCategoryHidden(cat_id):
                        view.SetCategoryHidden(cat_id, True)
                        changed += 1
                except Exception as ex:
                    logger.debug("SetCategoryHidden failed on {}: {}".format(view.Id, ex))

    elif rung == 'links':
        # Every crash journal shows RVT-link graphics regenerating right before death.
        for view in views:
            hideable = _id_list(DB)
            try:
                links = DB.FilteredElementCollector(doc, view.Id) \
                    .OfClass(DB.RevitLinkInstance).ToElements()
            except Exception:
                continue
            for link in links:
                try:
                    if not link.IsHidden(view) and link.CanBeHidden(view):
                        hideable.Add(link.Id)
                except Exception:
                    continue
            changed += _hide(view, hideable)

    elif rung in ('coarse', 'wireframe'):
        prop, value = (('DetailLevel', DB.ViewDetailLevel.Coarse) if rung == 'coarse'
                       else ('DisplayStyle', DB.DisplayStyle.Wireframe))
        for view in views:
            try:
                if getattr(view, prop) != value:
                    setattr(view, prop, value)
                    changed += 1
            except Exception as ex:
                logger.debug("{} not settable on {}: {}".format(prop, view.Id, ex))
    return changed


def placed_views(doc, sheet):
    views = []
    try:
        for vid in sheet.GetAllPlacedViews():
            view = doc.GetElement(vid)
            if view is not None and not view.IsTemplate:
                views.append(view)
    except Exception as ex:
        logger.error("Could not read placed views: {}".format(ex))
    return views


def begin(doc, sheet, level, bad_ids=(), bad_category_ids=()):
    """Open a TransactionGroup and apply every rung up to `level` (index).

    Returns (group, level_used, applied): roll the group back with end(). A rung that
    changes nothing must not waste a Revit session, so it climbs until one applies;
    group is None when none did."""
    DB = _db()
    views = placed_views(doc, sheet)
    if not views:
        return None, level, []
    group = trans = None
    try:
        group = DB.TransactionGroup(doc, "BatchOut safe-mode export")
        group.Start()
        trans = DB.Transaction(doc, "Simplify views for safe export")
        trans.Start()
        applied, rung = [], 0
        top = min(level, len(SAFE_LADDER) - 1)
        while rung < len(SAFE_LADDER) and (rung <= top or not applied):
            changed = apply_rung(doc, SAFE_LADDER[rung], views, bad_ids, bad_category_ids)
            if changed:
                applied.append("{}={}".format(SAFE_LADDER[rung], changed))
            rung += 1
        trans.Commit()
        used = max(0, rung - 1)
        if not applied:
            group.RollBack()
            return None, used, []
        return group, used, applied
    except Exception as ex:
        logger.error("Could not enter safe mode: {}".format(ex))
        # A group cannot roll back around a transaction that is still open.
        if trans is not None and trans.HasStarted() and not trans.HasEnded():
            trans.RollBack()
        if group is not None:
            try:
                group.RollBack()
            except Exception:
                pass
        return None, level, []


def hide_images(doc, element, group=None):
    """Hide Raster Images on `element` (sheet or view) and its placed views, so Revit
    writes no image file beside a DWG. Joins the open `group` or opens one; returns the
    group for end(), None when nothing was hidden."""
    DB = _db()
    try:
        category = DB.Category.GetCategory(doc, DB.BuiltInCategory.OST_RasterImages)
    except Exception:
        category = None
    if category is None:
        return group
    views = [element]
    if hasattr(element, 'GetAllPlacedViews'):
        views += placed_views(doc, element)
    own = trans = None
    try:
        if group is None:
            own = DB.TransactionGroup(doc, "BatchOut DWG without images")
            own.Start()
        trans = DB.Transaction(doc, "Hide images for DWG export")
        trans.Start()
        changed = 0
        for view in views:
            try:
                # Raises when a view template owns V/G: the caller also deletes
                # the image files Revit still writes.
                if view.CanCategoryBeHidden(category.Id) and not view.GetCategoryHidden(category.Id):
                    view.SetCategoryHidden(category.Id, True)
                    changed += 1
            except Exception as ex:
                logger.debug("Raster Images not hideable on {}: {}".format(view.Id, ex))
        trans.Commit()
        if changed or own is None:
            return group or own
        own.RollBack()
        return None
    except Exception as ex:
        logger.warning("Could not hide images for DWG export: {}".format(ex))
        try:
            if trans is not None and trans.HasStarted() and not trans.HasEnded():
                trans.RollBack()
        except Exception:
            pass
        end(own)
        return group


def end(group):
    """Always roll back: safe mode must never leave a model modified."""
    if group is None:
        return
    try:
        group.RollBack()
    except Exception as ex:
        logger.error("Safe-mode rollback FAILED: {} - undo manually".format(ex))
