# -*- coding: utf-8 -*-
"""
param_transfer.py
=================
Copy project parameters (shared and project parameters bound in
`doc.ParameterBindings`) from one Revit file into another, the way Transfer
Project Standards does it for other settings.

* Source: any open project, a link loaded in one (read through
  GetLinkDocument, never opened), or an .rvt file opened in the background.
* Target: an open project.

Revit's API can only bind *shared* parameters. A shared parameter is recreated
in the target with its own GUID, data type, group, binding (instance / type)
and categories, through a temporary shared parameter file; the user's own file
setting is put back afterwards. A project (non-shared) parameter can only be
copied as a shared parameter with the same name; its GUID is derived from the
name and data type, so copying it into several files gives the same GUID.

No WPF here. Pure planning logic is tested in lite_guard/test_param_transfer.py.

Part of T3Lab Extension.
"""

import os
import uuid

from Snippets._compat import eid_value, make_eid

ADD = "add"          # create the parameter in the target
MERGE = "merge"      # already in target: add the categories it lacks
SKIP = "skip"        # already in target, nothing to do
BLOCKED = "blocked"  # cannot be copied (reason says why)

MODE_SKIP = "skip"
MODE_MERGE = "merge"

# Fixed namespace: the same project parameter gets the same GUID in every file.
_PROJECT_PARAM_NS = uuid.UUID("5d0c7e2a-6f3b-4c1e-9a8d-3b7f2e1c4a90")
TEMP_GROUP = "T3Lab Parameter Transfer"


# ── data ─────────────────────────────────────────────────────────────────────
class ParamInfo(object):
    """One parameter bound in a document, with what is needed to recreate it."""

    def __init__(self, name, is_shared, guid, is_instance, category_ids,
                 category_names=None, data_type="", group="", key=None,
                 spec_id=None, group_id=None, visible=True, varies_groups=False,
                 spec_key=""):
        self.name = name
        self.is_shared = bool(is_shared)
        self.guid = (str(guid).lower() if guid else None)
        self.is_instance = bool(is_instance)
        self.category_ids = list(category_ids or [])
        self.category_names = list(category_names or [])
        self.data_type = data_type
        self.group = group
        self.key = key
        self.spec_id = spec_id
        self.group_id = group_id
        self.visible = visible
        self.varies_groups = varies_groups
        self.spec_key = spec_key or data_type or ""

    @property
    def binding_label(self):
        return "Instance" if self.is_instance else "Type"

    @property
    def kind_label(self):
        return "Shared" if self.is_shared else "Project"


class TargetIndex(object):
    """What the target already has: by GUID (shared) and by name (all)."""

    def __init__(self, params=None):
        self.by_guid = {}
        self.by_name = {}
        for p in params or []:
            if p.guid:
                self.by_guid[p.guid] = p
            self.by_name.setdefault(p.name, []).append(p)


class Action(object):
    def __init__(self, info, kind, reason="", guid=None, missing_ids=None, existing=None):
        self.info = info
        self.kind = kind
        self.reason = reason
        self.guid = guid
        self.missing_ids = list(missing_ids or [])
        self.existing = existing


def project_param_guid(name, spec_key):
    """Stable GUID for a project parameter copied as shared (same in every file)."""
    return str(uuid.uuid5(_PROJECT_PARAM_NS, u"{}|{}".format(name, spec_key or ""))).lower()


# ── planning (pure) ──────────────────────────────────────────────────────────
def plan_one(info, target, mode=MODE_MERGE, project_as_shared=True):
    """Decide what happens to one parameter. Returns an Action."""
    if not info.category_ids:
        return Action(info, BLOCKED, "Bound to no category")

    if info.is_shared:
        guid = info.guid
    elif project_as_shared:
        guid = project_param_guid(info.name, info.spec_key)
    else:
        return Action(info, BLOCKED,
                      "Project parameter - Revit's API can only add shared parameters. "
                      "Tick 'Copy project parameters as shared'.")
    if not guid:
        return Action(info, BLOCKED, "No GUID")

    existing = target.by_guid.get(guid)
    if existing is not None:
        missing = [c for c in info.category_ids if c not in set(existing.category_ids)]
        if mode == MODE_MERGE and missing:
            return Action(info, MERGE, "Add {} categor{}".format(
                len(missing), "y" if len(missing) == 1 else "ies"),
                guid=guid, missing_ids=missing, existing=existing)
        if missing:
            return Action(info, SKIP, "Already in target ({} categor{} missing)".format(
                len(missing), "y" if len(missing) == 1 else "ies"), guid=guid,
                missing_ids=missing, existing=existing)
        return Action(info, SKIP, "Already in target", guid=guid, existing=existing)

    if target.by_name.get(info.name):
        return Action(info, BLOCKED,
                      "Target has a different parameter named '{}'".format(info.name))
    return Action(info, ADD, "New", guid=guid)


def plan_transfer(infos, target, mode=MODE_MERGE, project_as_shared=True):
    """[Action] for the parameters chosen, in order. Two picks with the same
    target GUID (or name) cannot both be added: the second is blocked."""
    actions = []
    taken_guids, taken_names = set(), set()
    for info in infos:
        action = plan_one(info, target, mode, project_as_shared)
        if action.kind == ADD:
            if action.guid in taken_guids or info.name in taken_names:
                action = Action(info, BLOCKED, "Another selected parameter has this name")
            else:
                taken_guids.add(action.guid)
                taken_names.add(info.name)
        actions.append(action)
    return actions


def status_label(action):
    """Short text for the IN TARGET column."""
    if action.kind == ADD:
        return "New"
    if action.kind == MERGE:
        return "Exists - {} categor{} missing".format(
            len(action.missing_ids), "y" if len(action.missing_ids) == 1 else "ies")
    if action.kind == SKIP:
        return "Exists"
    return "Cannot copy"


def presence_label(actions):
    """IN TARGET text for one parameter planned against every ticked target
    (one Action per target): New / Exists / In 1 of 2 / Cannot copy."""
    n = len(actions)
    if not n:
        return u"\u2014"
    blocked = sum(1 for a in actions if a.kind == BLOCKED and a.existing is None)
    found = sum(1 for a in actions if a.existing is not None)
    missing_cats = any(a.kind == MERGE or (a.kind == SKIP and a.missing_ids) for a in actions)
    if blocked == n:
        return u"Cannot copy"
    if blocked:
        return u"Cannot copy to {} of {}".format(blocked, n)
    if not found:
        return u"New"
    if found == n:
        return u"Exists - categories missing" if missing_cats else u"Exists"
    return u"In {} of {}".format(found, n)


def summarize(results):
    """(added, merged, skipped, failed) counts from execute() results."""
    counts = {"added": 0, "merged": 0, "skipped": 0, "failed": 0}
    for r in results:
        counts[r[1]] = counts.get(r[1], 0) + 1
    return counts["added"], counts["merged"], counts["skipped"], counts["failed"]


# ── reading a document (Revit) ───────────────────────────────────────────────
def _label_for_spec(spec_id):
    try:
        from Autodesk.Revit.DB import LabelUtils
        return LabelUtils.GetLabelForSpec(spec_id)
    except Exception:
        try:
            return spec_id.TypeId
        except Exception:
            return ""


def _label_for_group(group_id):
    try:
        from Autodesk.Revit.DB import LabelUtils
        return LabelUtils.GetLabelForGroup(group_id)
    except Exception:
        try:
            return group_id.TypeId
        except Exception:
            return ""


def _shared_guid(doc, definition):
    """GUID (str) of a bound definition when it is a shared parameter, else None."""
    from Autodesk.Revit.DB import SharedParameterElement
    try:
        element = doc.GetElement(definition.Id)
    except Exception:
        element = None
    if isinstance(element, SharedParameterElement):
        try:
            return str(element.GuidValue)
        except Exception:
            return None
    return None


def collect_params(doc):
    """[ParamInfo] for every parameter bound in `doc`, sorted by name."""
    from Autodesk.Revit.DB import InstanceBinding
    infos = []
    iterator = doc.ParameterBindings.ForwardIterator()
    while iterator.MoveNext():
        definition = iterator.Key
        binding = iterator.Current
        try:
            name = definition.Name
        except Exception:
            continue
        guid = _shared_guid(doc, definition)
        cat_ids, cat_names = [], []
        try:
            for cat in binding.Categories:
                cat_ids.append(eid_value(cat.Id))
                cat_names.append(cat.Name)
        except Exception:
            pass
        spec_id = group_id = None
        try:
            spec_id = definition.GetDataType()
        except Exception:
            pass
        try:
            group_id = definition.GetGroupTypeId()
        except Exception:
            pass
        try:
            visible = definition.Visible
        except Exception:
            visible = True
        try:
            varies = definition.VariesAcrossGroups
        except Exception:
            varies = False
        try:
            spec_key = spec_id.TypeId if spec_id is not None else ""
        except Exception:
            spec_key = ""
        infos.append(ParamInfo(
            name=name, is_shared=guid is not None, guid=guid,
            is_instance=isinstance(binding, InstanceBinding),
            category_ids=cat_ids, category_names=sorted(cat_names),
            data_type=_label_for_spec(spec_id) if spec_id is not None else "",
            group=_label_for_group(group_id) if group_id is not None else "",
            key=eid_value(definition.Id), spec_id=spec_id, group_id=group_id,
            visible=visible, varies_groups=varies, spec_key=spec_key))
    infos.sort(key=lambda p: (p.name.lower(), p.kind_label))
    return infos


def target_index(doc):
    return TargetIndex(collect_params(doc))


# ── opening a file as a source ───────────────────────────────────────────────
def open_source_file(app, path):
    """Open an .rvt in the background to read its parameters. Returns the Document.

    A workshared file is detached (worksets preserved, all closed) so the
    central model is never touched; the caller closes it without saving.
    """
    from Autodesk.Revit.DB import (ModelPathUtils, OpenOptions, BasicFileInfo,
                                   DetachFromCentralOption, WorksetConfiguration,
                                   WorksetConfigurationOption)
    options = OpenOptions()
    try:
        if BasicFileInfo.Extract(path).IsWorkshared:
            options.DetachFromCentralOption = DetachFromCentralOption.DetachAndPreserveWorksets
    except Exception:
        pass
    try:
        options.SetOpenWorksetsConfiguration(
            WorksetConfiguration(WorksetConfigurationOption.CloseAllWorksets))
    except Exception:
        pass
    model_path = ModelPathUtils.ConvertUserVisiblePathToModelPath(path)
    return app.OpenDocumentFile(model_path, options)


class WorksharedTargetError(Exception):
    pass


def open_target_file(app, path):
    """Open a non-workshared .rvt in the background to write parameters into it.

    A workshared file is refused: writing into it needs a local copy and a
    Synchronize with Central, which the user does in Revit. Open it there and
    pick it from the list instead.
    """
    from Autodesk.Revit.DB import ModelPathUtils, OpenOptions, BasicFileInfo
    try:
        workshared = BasicFileInfo.Extract(path).IsWorkshared
    except Exception:
        workshared = False
    if workshared:
        raise WorksharedTargetError(
            "This is a workshared file. Open it in Revit (as a local copy), "
            "then pick it from the target list.")
    model_path = ModelPathUtils.ConvertUserVisiblePathToModelPath(path)
    return app.OpenDocumentFile(model_path, OpenOptions())


def save_document(doc):
    """Save a document opened in the background. Returns None, or the error text."""
    try:
        doc.Save()
        return None
    except Exception as exc:
        return _short_error(exc)


# ── writing (Revit) ──────────────────────────────────────────────────────────
def _short_error(exc):
    text = (str(exc) or exc.__class__.__name__).strip().splitlines()
    return text[0] if text else "Unknown error"


def _category_set(doc, category_ids):
    from Autodesk.Revit.DB import CategorySet, Category
    cats = CategorySet()
    for cid in category_ids:
        try:
            cat = Category.GetCategory(doc, make_eid(cid))
        except Exception:
            cat = None
        if cat is not None and cat.AllowsBoundParameters:
            cats.Insert(cat)
    return cats


def _binding_of(doc, guid):
    """(definition, binding) of the shared parameter `guid` bound in `doc`."""
    from Autodesk.Revit.DB import SharedParameterElement
    import System
    element = SharedParameterElement.Lookup(doc, System.Guid(guid))
    if element is None:
        return None, None
    wanted = eid_value(element.Id)
    iterator = doc.ParameterBindings.ForwardIterator()
    while iterator.MoveNext():
        try:
            if eid_value(iterator.Key.Id) == wanted:
                return iterator.Key, iterator.Current
        except Exception:
            continue
    return None, None


class _TempSharedFile(object):
    """Point Revit at a fresh shared parameter file; put the user's back on exit."""

    def __init__(self, app):
        self.app = app
        self.original = None
        self.path = None
        self.file = None

    def __enter__(self):
        import tempfile
        self.original = self.app.SharedParametersFilename
        handle, self.path = tempfile.mkstemp(prefix="T3Lab_ParamTransfer_", suffix=".txt")
        os.close(handle)
        with open(self.path, "w") as f:
            f.write("# Temporary file written by T3Lab Parameter Transfer\n")
            f.write("*META\tVERSION\tMINVERSION\n")
            f.write("META\t2\t1\n")
        try:
            self.app.SharedParametersFilename = self.path
            self.file = self.app.OpenSharedParameterFile()
            if self.file is None:
                raise Exception("Revit could not open a temporary shared parameter file")
        except Exception:
            self.__exit__()         # `with` skips it when __enter__ raises
            raise
        return self

    def definition(self, info, guid):
        """ExternalDefinition with the parameter's name, type and GUID."""
        from Autodesk.Revit.DB import ExternalDefinitionCreationOptions
        import System
        # Same name twice (a shared and a project parameter) needs two groups.
        index = 1
        while True:
            group_name = TEMP_GROUP if index == 1 else "{} {}".format(TEMP_GROUP, index)
            group = self.file.Groups[group_name]
            if group is None:
                group = self.file.Groups.Create(group_name)
            if group.Definitions[info.name] is None:
                break
            index += 1
        options = ExternalDefinitionCreationOptions(info.name, info.spec_id)
        options.GUID = System.Guid(guid)
        options.Visible = bool(info.visible)
        return group.Definitions.Create(options)

    def __exit__(self, *exc):
        try:
            self.app.SharedParametersFilename = self.original or ""
        except Exception:
            pass
        try:
            os.remove(self.path)
        except Exception:
            pass
        return False


def _insert(doc, definition, binding, group_id):
    if group_id is not None:
        try:
            return doc.ParameterBindings.Insert(definition, binding, group_id)
        except Exception:
            pass
    return doc.ParameterBindings.Insert(definition, binding)


def _reinsert(doc, definition, binding):
    """ReInsert that keeps the parameter's group and "values can vary by group
    instance"; Revit resets the latter, which makes the values in groups equal."""
    from Autodesk.Revit.DB import InstanceBinding
    try:
        varies = bool(definition.VariesAcrossGroups) and isinstance(binding, InstanceBinding)
    except Exception:
        varies = False                      # an external definition has no such setting
    try:
        group_id = definition.GetGroupTypeId()
        done = doc.ParameterBindings.ReInsert(definition, binding, group_id)
    except Exception:
        done = doc.ParameterBindings.ReInsert(definition, binding)
    if done and varies and not definition.VariesAcrossGroups:
        definition.SetAllowVaryBetweenGroups(doc, True)
    return done


def _add(doc, temp, action):
    from Autodesk.Revit.DB import InstanceBinding, TypeBinding, SharedParameterElement
    import System
    info = action.info
    cats = _category_set(doc, info.category_ids)
    if cats.IsEmpty:
        return "failed", "None of its categories can take parameters in the target"
    if info.spec_id is None:
        return "failed", "Unknown data type"
    definition = temp.definition(info, action.guid)
    binding = InstanceBinding(cats) if info.is_instance else TypeBinding(cats)
    if not _insert(doc, definition, binding, info.group_id):
        return "failed", "Revit refused the binding"
    if info.is_instance and info.varies_groups:
        try:
            element = SharedParameterElement.Lookup(doc, System.Guid(action.guid))
            element.GetDefinition().SetAllowVaryBetweenGroups(doc, True)
        except Exception:
            pass
    note = "" if info.is_shared else "copied as a shared parameter"
    skipped = len(info.category_ids) - cats.Size
    if skipped > 0:
        note = (note + "; " if note else "") + "{} categor{} not in target".format(
            skipped, "y" if skipped == 1 else "ies")
    return "added", note


def _merge(doc, action):
    definition, binding = _binding_of(doc, action.guid)
    if definition is None or binding is None:
        return "failed", "Not bound in target any more"
    cats = _category_set(doc, action.missing_ids)
    added = 0
    for cat in cats:
        if not binding.Categories.Contains(cat):
            binding.Categories.Insert(cat)
            added += 1
    if not added:
        return "skipped", "No category to add"
    if not _reinsert(doc, definition, binding):
        return "failed", "Revit refused the new categories"
    return "merged", "{} categor{} added".format(added, "y" if added == 1 else "ies")


def execute(doc, actions, step=None, transaction_name=None):
    """Apply `actions` to target `doc` in ONE transaction (one Undo).

    Returns [(name, outcome, message)], outcome in added / merged / skipped / failed.
    `step(index, total, name)` is called before each parameter; False stops
    there and keeps what is done.
    """
    results = []
    work = [a for a in actions if a.kind in (ADD, MERGE)]
    for a in actions:
        if a.kind == SKIP:
            results.append((a.info.name, "skipped", a.reason))
        elif a.kind == BLOCKED:
            results.append((a.info.name, "failed", a.reason))
    if not work:
        return results

    from Autodesk.Revit.DB import Transaction
    app = doc.Application
    done = 0
    transaction = Transaction(doc, transaction_name or "T3Lab: Transfer {} Parameter{}".format(
        len(work), "" if len(work) == 1 else "s"))
    with _TempSharedFile(app) as temp:
        transaction.Start()
        try:
            for index, action in enumerate(work):
                if step is not None and step(index, len(work), action.info.name) is False:
                    results.extend((a.info.name, "skipped", "stopped") for a in work[index:])
                    break
                try:
                    if action.kind == ADD:
                        outcome, message = _add(doc, temp, action)
                    else:
                        outcome, message = _merge(doc, action)
                except Exception as exc:
                    outcome, message = "failed", _short_error(exc)
                if outcome in ("added", "merged"):
                    done += 1
                results.append((action.info.name, outcome, message))
            if done:
                status = transaction.Commit()
                if status is not None and str(status) != "Committed":
                    raise Exception("Revit rolled the transfer back; nothing was changed")
            else:
                transaction.RollBack()
        except Exception:
            try:
                if transaction.HasStarted() and not transaction.HasEnded():
                    transaction.RollBack()
            except Exception:
                pass
            raise
    return results
