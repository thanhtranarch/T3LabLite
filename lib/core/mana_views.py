"""Revit operations owned by ManaViews (no WPF dependencies)."""
from pyrevit import DB
from Snippets._compat import fold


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


def write_field(doc, item, field, value):
    """Write a single cell; update the row only after a confirmed commit."""
    view = item.element
    def apply():
        if field == "name":
            if not str(value or "").strip():
                raise ValueError("View name cannot be empty")
            view.Name = value
        elif field == "view_template":
            template_id = DB.ElementId.InvalidElementId
            if value != "None":
                matches = [v for v in DB.FilteredElementCollector(doc).OfClass(DB.View)
                           if v.IsTemplate and v.Name == value]
                if len(matches) != 1:
                    raise ValueError("Template not found: " + str(value))
                template_id = matches[0].Id
                if not view.IsValidViewTemplate(template_id):
                    raise ValueError("Template is incompatible with this view")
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
    """One transaction per element: rejected copies leave no orphan views."""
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
            names.add(fold(name))
            succeeded += 1
        except Exception:
            failed += 1
    return succeeded, failed


def delete_views(doc, elements):
    succeeded = failed = 0
    for element in elements:
        try:
            if element.IsTemplate:
                if any(not v.IsTemplate and v.ViewTemplateId == element.Id
                       for v in DB.FilteredElementCollector(doc).OfClass(DB.View)):
                    raise ValueError("Template is in use")
            _write(doc, "Delete view", lambda: doc.Delete(element.Id))
            succeeded += 1
        except Exception:
            failed += 1
    return succeeded, failed
