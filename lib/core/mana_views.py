"""Revit operations owned by ManaViews (no WPF dependencies)."""
import uuid
from pyrevit import DB
from Snippets._compat import eid_value, fold, short_error
from Snippets.usage import template_views


class PendingCommit(RuntimeError):
    """Revit still waits for an answer to a failure dialog: write nothing more."""


def _write(doc, label, action):
    transaction = DB.Transaction(doc, "T3Lab: " + label)
    pending = False
    try:
        if transaction.Start() != DB.TransactionStatus.Started:
            raise RuntimeError("Revit did not start " + label)
        options = transaction.GetFailureHandlingOptions()
        options.SetForcedModalHandling(True)
        transaction.SetFailureHandlingOptions(options)
        result = action()
        status = transaction.Commit()
        if status == DB.TransactionStatus.Pending:
            pending = True      # disposing it now would discard Revit's pending answer
            raise PendingCommit("Revit is waiting for an answer to a warning")
        if status != DB.TransactionStatus.Committed:
            raise RuntimeError("Revit did not commit " + label)
        return result
    except Exception:
        if transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
        raise
    finally:
        if not pending:
            transaction.Dispose()


class OneUndo(object):
    """`with OneUndo(doc, label) as undo:` the transactions inside become one undo step.

    Set undo.written after a commit; nothing written leaves no step. Set undo.pending
    when Revit still waits for an answer: the group is then left alone.
    """

    def __init__(self, doc, label):
        self.group = DB.TransactionGroup(doc, "T3Lab: " + label)
        self.written = self.pending = False

    def __enter__(self):
        if self.group.Start() != DB.TransactionStatus.Started:
            self.group.Dispose()
            raise RuntimeError("Revit did not start the changes")
        return self

    def __exit__(self, *_error):
        if self.pending:
            return
        try:
            if self.written:
                self.group.Assimilate()
            else:
                self.group.RollBack()
        finally:
            self.group.Dispose()


def name_swaps(edits):
    """Indexes of the [(element, new name)] edits that need each other to move first:
    the new name is still held by another edited element (swap, shift)."""
    holders = {}
    for index, (element, _name) in enumerate(edits):
        holders.setdefault(fold(element.Name), []).append(index)
    out = set()
    for index, (_element, name) in enumerate(edits):
        others = [i for i in holders.get(fold(str(name or "")), ()) if i != index]
        if others:
            out.update([index] + others)
    return sorted(out)


def rename_together(doc, edits):
    """Rename [(element, new name)] in two passes, so names can be swapped."""
    if any(not str(name or "").strip() for _element, name in edits):
        raise ValueError("A name cannot be empty")

    def apply():
        for element, _name in edits:
            element.Name = "T3Lab-" + uuid.uuid4().hex
        for element, name in edits:
            element.Name = name
    _write(doc, "Rename", apply)


def templates_by_name(doc):
    """{template name: [ids]}. Templates of two view types can share a name."""
    out = {}
    for view in DB.FilteredElementCollector(doc).OfClass(DB.View):
        if view.IsTemplate:
            out.setdefault(view.Name, []).append(view.Id)
    return out


def write_field(doc, item, field, value, templates=None):
    """Write a single cell; update the row only after a confirmed commit.

    templates: templates_by_name(doc), read once by a caller that writes many cells.
    """
    view = item.element
    def apply():
        if field == "name":
            if not str(value or "").strip():
                raise ValueError("View name cannot be empty")
            view.Name = value
        elif field == "view_template":
            template_id = DB.ElementId.InvalidElementId
            if value != "None":
                named = (templates_by_name(doc) if templates is None else templates).get(value)
                if not named:
                    raise ValueError("Template not found: " + str(value))
                valid = [key for key in named if view.IsValidViewTemplate(key)]
                if not valid:
                    raise ValueError("Template is incompatible with this view")
                template_id = valid[0]
            view.ViewTemplateId = template_id
        elif field == "scale":
            scale = int(str(value).strip())
            if scale <= 0:
                raise ValueError("Scale must be a positive integer")
            view.Scale = scale
        elif field == "detail_level":
            if value not in ("Coarse", "Medium", "Fine"):
                raise ValueError("Invalid detail level")
            view.DetailLevel = getattr(DB.ViewDetailLevel, value)
        elif field == "title_on_sheet":
            parameter = view.get_Parameter(DB.BuiltInParameter.VIEW_DESCRIPTION)
            if parameter is None or parameter.IsReadOnly:
                raise ValueError("Title on Sheet is unavailable or read-only")
            if not parameter.Set(str(value or "")):
                raise ValueError("Revit rejected Title on Sheet")
        else:
            raise ValueError("Unsupported view field: " + field)
    _write(doc, "Update view " + field, apply)
    setattr(item, field, value)
    return True


# Excel round trip: (header, field). None = information only, never read back.
EXCEL_COLUMNS = (("Element ID", None), ("View Name", "name"), ("Type", None),
                 ("View Template", "view_template"), ("Scale", "scale"),
                 ("Detail Level", "detail_level"), ("Title on Sheet", "title_on_sheet"))


def excel_table(items, id_of):
    """(headers, rows) for write_xlsx, one row per view."""
    rows = [[id_of(item.id), item.name, item.view_type, item.view_template, item.scale,
             item.detail_level, item.title_on_sheet] for item in items]
    return [header for header, _ in EXCEL_COLUMNS], rows


def excel_updates(headers, rows):
    """{element id: {field: text}} from read_xlsx. Rows without a numeric
    Element ID are ignored; a blank cell only means something where the model
    accepts it (no template, no title)."""
    names = [str(h or "").strip().lower() for h in headers]
    if "element id" not in names:
        raise ValueError("The first sheet has no 'Element ID' column. "
                         "Export the views first and edit that file.")
    id_column = names.index("element id")
    columns = [(names.index(h.lower()), field) for h, field in EXCEL_COLUMNS
               if field and h.lower() in names]
    blank = {"view_template": "None", "title_on_sheet": ""}
    updates = {}
    for row in rows:
        cells = [str(c if c is not None else "").strip() for c in row]
        cells += [""] * (len(names) - len(cells))
        try:
            view_id = int(float(cells[id_column]))
        except ValueError:
            continue
        data = {}
        for column, field in columns:
            if cells[column] or field in blank:
                data[field] = cells[column] or blank[field]
        updates[view_id] = data
    return updates


def rename_template(doc, template, new_name):
    if not str(new_name or "").strip():
        raise ValueError("Template name cannot be empty")
    _write(doc, "Rename view template", lambda: setattr(template, "Name", new_name))
    return True


def duplicate_views(doc, elements):
    """One transaction per element (rejected copies leave no orphan views), one undo step."""
    with OneUndo(doc, "Duplicate views") as undo:
        return _duplicate_each(doc, elements, undo)


def _duplicate_each(doc, elements, undo):
    succeeded = failed = 0
    names = {fold(v.Name) for v in DB.FilteredElementCollector(doc).OfClass(DB.View)}
    for element in elements:
        base = element.Name + " - Copy"
        name, index = base, 2
        while fold(name) in names:
            name = "{} {}".format(base, index)
            index += 1
        try:
            def duplicate():
                option = DB.ViewDuplicateOption.Duplicate
                if not element.CanViewBeDuplicated(option):
                    raise ValueError("View cannot be duplicated")
                new_view = doc.GetElement(element.Duplicate(option))
                new_view.Name = name
            _write(doc, "Duplicate view", duplicate)
            undo.written = True
            names.add(fold(name))
            succeeded += 1
        except PendingCommit:
            undo.pending = True
            raise
        except Exception:
            failed += 1
    return succeeded, failed


def delete_impact(doc, elements):
    """What deleting these views takes with it, for the confirm text:
    (names of dependent views not among them, ["view (sheet number)"] placements)."""
    names = {eid_value(element.Id): element.Name for element in elements}
    dependents = []
    for element in elements:
        try:
            children = element.GetDependentViewIds()
        except Exception:
            continue                        # this kind of view has none
        for child_id in children:
            key = eid_value(child_id)
            if key not in names:
                names[key] = doc.GetElement(child_id).Name
                dependents.append(names[key])
    placements = []
    for cls, view_of, sheet_of in ((DB.Viewport, "ViewId", "SheetId"),
                                   (DB.ScheduleSheetInstance, "ScheduleId", "OwnerViewId")):
        for placed in DB.FilteredElementCollector(doc).OfClass(cls):
            key = eid_value(getattr(placed, view_of))
            if key in names:
                sheet = doc.GetElement(getattr(placed, sheet_of))
                placements.append("{} ({})".format(
                    names[key], getattr(sheet, "SheetNumber", None) or "?"))
    return sorted(dependents), sorted(placements)


def delete_views(doc, elements):
    """Delete views or templates one by one: (number deleted, ["name: reason"]).
    A dependent view that went with its parent counts as deleted. One undo step."""
    with OneUndo(doc, "Delete views") as undo:
        return _delete_each(doc, elements, undo)


def _delete_each(doc, elements, undo):
    succeeded, failed = 0, []
    # Read before the first delete: a deleted element cannot be read any more.
    targets = [(element.Id, element.Name, element.IsTemplate) for element in elements]
    gone, used = set(), None
    for element_id, name, is_template in targets:
        if eid_value(element_id) in gone:
            succeeded += 1
            continue
        try:
            if is_template:
                if used is None:
                    used = template_views(doc)
                users = used.get(eid_value(element_id))
                if users:
                    raise ValueError("in use by {} view(s) or view type(s)".format(len(users)))
            deleted = _write(doc, "Delete view", lambda: list(doc.Delete(element_id) or ()))
            undo.written = True
            gone.update(eid_value(key) for key in deleted)
            if not is_template:
                used = None                 # that view may have been a template's last user
            succeeded += 1
        except PendingCommit:
            undo.pending = True
            raise
        except Exception as ex:
            failed.append("{}: {}".format(name, short_error(ex)))
    return succeeded, failed
