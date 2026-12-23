# -*- coding: utf-8 -*-
"""The copy of the model the second Revit exports from.

Only reads the open document and copies its file on disk: never saves, never syncs.
So unsaved changes are not in the copy, and the window asks about them first.
Design §5.2. Test: lite_guard/test_batchout_snapshot.py.
"""
from __future__ import unicode_literals

import os
import shutil

MIN_FREE_FACTOR = 2.0


def _text(value):
    return '{}'.format(value or '')


def _links(doc, DB):
    """[{uid, name, path, loaded}] of the top-level RVT links."""
    from Snippets._compat import elem_name
    out = []
    for link in DB.FilteredElementCollector(doc).OfClass(DB.RevitLinkType):
        if link.IsNestedLink:
            continue
        path = ''
        try:
            ref = link.GetExternalFileReference()
            if ref is not None:
                path = DB.ModelPathUtils.ConvertModelPathToUserVisiblePath(ref.GetAbsolutePath())
        except Exception:
            pass                                  # cloud link: Revit finds it by itself
        out.append({'uid': _text(link.UniqueId), 'name': _text(elem_name(link)),
                    'path': _text(path),
                    'loaded': bool(DB.RevitLinkType.IsLoaded(doc, link.Id))})
    return out


def doc_info(doc):
    """What the copy needs to look like the open model. Revit thread only."""
    from Autodesk.Revit import DB
    from Snippets._compat import eid_value
    info = {'title': _text(doc.Title), 'path': _text(doc.PathName),
            'workshared': bool(doc.IsWorkshared), 'cloud': bool(doc.IsModelInCloud),
            'modified': bool(doc.IsModified), 'guid': '', 'open_worksets': None,
            'links': _links(doc, DB)}
    if info['cloud']:
        info['guid'] = _text(doc.GetCloudModelPath().GetModelGUID())
    if info['workshared']:
        info['open_worksets'] = [
            eid_value(w.Id) for w in DB.FilteredWorksetCollector(doc).OfKind(
                DB.WorksetKind.UserWorkset) if w.IsOpen]
    return info


def cloud_cache_roots(revit_year):
    base = os.environ.get('LOCALAPPDATA')
    if not base:
        return []
    return [os.path.join(base, 'Autodesk', 'Revit', 'Autodesk Revit {}'.format(revit_year),
                         'CollaborationCache')]


def source_file(info, cache_roots=()):
    """(path, '') of the file to copy, or (None, reason)."""
    if not info.get('cloud'):
        path = info.get('path') or ''
        if not path:
            return None, 'the model has never been saved'
        if not os.path.isfile(path):
            return None, 'the model file was not found on disk'
        return path, ''
    wanted = (info.get('guid') or '').lower() + '.rvt'
    found = []
    for root in cache_roots:
        for folder, dirs, files in os.walk(root):
            # A model that is also linked somewhere has a second copy there.
            dirs[:] = [d for d in dirs if d.lower() != 'linkedmodels']
            found += [os.path.join(folder, f) for f in files if f.lower() == wanted]
    if len(found) != 1:
        return None, 'the local copy of this cloud model was {}'.format(
            'found more than once' if found else 'not found')
    return found[0], ''


def free_bytes(folder):
    """Free space for `folder`, or None when it cannot be read."""
    try:
        return shutil.disk_usage(folder).free
    except Exception:
        pass
    try:
        from System.IO import DriveInfo, Path
        return int(DriveInfo(Path.GetPathRoot(folder)).AvailableFreeSpace)
    except Exception:
        return None


def copy(source, folder):
    """Copy the model into the job folder; returns the path relative to it. Raises."""
    size, free = os.path.getsize(source), free_bytes(folder)
    if free is not None and free < size * MIN_FREE_FACTOR:
        raise EnvironmentError('not enough free disk space for a copy of the model '
                               '({:.1f} GB needed)'.format(size * MIN_FREE_FACTOR / 1e9))
    target = os.path.join(folder, 'snapshot')
    if not os.path.isdir(target):
        os.makedirs(target)
    shutil.copyfile(source, os.path.join(target, 'model.rvt'))
    if os.path.getsize(os.path.join(target, 'model.rvt')) != size:
        raise EnvironmentError('the copy of the model is not complete')
    return 'snapshot/model.rvt'
