"""Revit operations owned by ManaSheets; callers supply staged fields only."""
import re
import uuid
from pyrevit import DB
from Snippets._compat import fold


PARAMETERS = {
    "designed_by": "SHEET_DESIGNED_BY", "checked_by": "SHEET_CHECKED_BY",
    "drawn_by": "SHEET_DRAWN_BY", "approved_by": "SHEET_APPROVED_BY",
}


EXCEL_COLUMNS = (("Sheet Number", "sheet_number"), ("Sheet Name", "sheet_name"),
                 ("Designed By", "designed_by"), ("Checked By", "checked_by"),
                 ("Drawn By", "drawn_by"), ("Approved By", "approved_by"), ("ID", "id"))


def excel_sheet(items, id_of):
    """The sheet list for Snippets.schedule_data.write_xlsx; the ID column is shaded."""
    return {"name": "Sheet List", "headers": [label for label, _field in EXCEL_COLUMNS],
            "rows": [[id_of(item.id) if field == "id" else getattr(item, field)
                      for _label, field in EXCEL_COLUMNS] for item in items],
            "locked": {len(EXCEL_COLUMNS) - 1}}


def excel_updates(rows):
    """[{field: text}] from an edited list, header in rows[0]; "id" is an int when the
    row has one. Columns may move or be missing; a blank cell means "leave it"."""
    names = [name.strip().lower() for name in rows[0]] if rows else []
    columns = [(names.index(label.lower()), field) for label, field in EXCEL_COLUMNS
               if label.lower() in names]
    if not {"id", "sheet_number"} & {field for _index, field in columns}:
        raise ValueError("The first sheet has no ID or Sheet Number column. "
                         "Export the sheets first and edit that file.")
    out = []
    for row in rows[1:]:
        data = {field: row[index].strip() for index, field in columns
                if index < len(row) and row[index].strip()}
        if "id" in data:
            try:
                data["id"] = int(float(data["id"]))
            except ValueError:
                del data["id"]
        if "id" in data or "sheet_number" in data:
            out.append(data)
    return out


def natural_key(number):
    """Sheet number order: A-2 before A-10, case ignored."""
    return [(0, int(part), "") if part.isdigit() else (1, 0, fold(part))
            for part in re.split("([0-9]+)", number or "") if part]


def number_text(start, offset):
    """Number `offset` after START AT, keeping its zero padding: "001", 9 -> "010"."""
    start = str(start or "").strip()
    text = str(int(start) + offset)
    return text.zfill(len(start)) if start.startswith("0") else text


def sheet_values(element):
    """Read language-independent values without display placeholders."""
    values = {"sheet_number": element.SheetNumber, "sheet_name": element.Name}
    for field, parameter_id in PARAMETERS.items():
        parameter = element.get_Parameter(getattr(DB.BuiltInParameter, parameter_id))
        values[field] = (parameter.AsString() or "") if parameter is not None else ""
    return values


def _write(doc, label, action):
    transaction = DB.Transaction(doc, "T3Lab: " + label)
    try:
        if transaction.Start() != DB.TransactionStatus.Started:
            raise RuntimeError("Revit did not start " + label)
        options = transaction.GetFailureHandlingOptions()
        options.SetForcedModalHandling(True)
        transaction.SetFailureHandlingOptions(options)
        action()
        if transaction.Commit() != DB.TransactionStatus.Committed:
            raise RuntimeError("Revit did not commit " + label)
    except Exception:
        if transaction.GetStatus() == DB.TransactionStatus.Started:
            transaction.RollBack()
        raise
    finally:
        transaction.Dispose()


def update_sheet(doc, element, changes):
    """Atomic row update, including empty text values and localized parameters."""
    def apply():
        for field, value in changes.items():
            value = "" if value is None else str(value)
            if field in ("sheet_number", "sheet_name"):
                if not value.strip():
                    raise ValueError("Sheet number and name cannot be empty")
                setattr(element, "SheetNumber" if field == "sheet_number" else "Name", value)
            elif field in PARAMETERS:
                parameter = element.get_Parameter(getattr(DB.BuiltInParameter, PARAMETERS[field]))
                if parameter is None or parameter.IsReadOnly:
                    raise ValueError(field + " is unavailable or read-only")
                if not parameter.Set(value):
                    raise ValueError("Revit rejected " + field)
            else:
                raise ValueError("Unsupported sheet field: " + field)
    _write(doc, "Update sheet", apply)


def validate_renumber(doc, pairs):
    """Return normalized pairs or reject an invalid plan without writing."""
    pairs = list(pairs)
    targets = ["" if number is None else str(number).strip() for _, number in pairs]
    if any(not number for number in targets):
        raise ValueError("Sheet numbers cannot be empty")
    if len({fold(number) for number in targets}) != len(targets):
        raise ValueError("Two sheets would get the same number")
    ids = {sheet.Id for sheet, _ in pairs}
    if len(ids) != len(pairs):
        raise ValueError("A sheet appears more than once")
    others = {fold(sheet.SheetNumber)
              for sheet in DB.FilteredElementCollector(doc).OfClass(DB.ViewSheet)
              if sheet.Id not in ids}
    if any(fold(number) in others for number in targets):
        raise ValueError("A new number belongs to a sheet that is not being renumbered")
    return [(sheet, number) for (sheet, _), number in zip(pairs, targets)]


def renumber_sheets(doc, pairs, progress=None):
    """Atomic two-pass numbering permits swaps and rolls back on Stop."""
    pairs = validate_renumber(doc, pairs)
    if not pairs:
        return 0
    def apply():
        for index, (sheet, _) in enumerate(pairs):
            if progress is not None and not progress(index, len(pairs) * 2):
                raise RuntimeError("Renumber cancelled; no sheet numbers changed")
            sheet.SheetNumber = "T3Lab-" + uuid.uuid4().hex
        for index, (sheet, number) in enumerate(pairs):
            if progress is not None and not progress(len(pairs) + index, len(pairs) * 2):
                raise RuntimeError("Renumber cancelled; no sheet numbers changed")
            sheet.SheetNumber = number
        if progress is not None and not progress(len(pairs) * 2, len(pairs) * 2):
            raise RuntimeError("Renumber cancelled; no sheet numbers changed")
    _write(doc, "Renumber sheets", apply)
    return len(pairs)


def _number_swaps(edits):
    """Indexes of the edits whose numbers must change together: the new number is
    still held by another edited sheet (swap, shift)."""
    renamed = [i for i, (_sheet, changes) in enumerate(edits) if "sheet_number" in changes]
    holder = {fold(edits[i][0].SheetNumber): i for i in renamed}
    out = set()
    for i in renamed:
        j = holder.get(fold(str(edits[i][1]["sheet_number"] or "").strip()))
        if j is not None and j != i:
            out.update((i, j))
    return sorted(out)


def apply_edits(doc, edits, progress=None):
    """Write [(sheet, {field: value})] as one undo step.

    Returns [(changes written, reason or "")], one per edit; ({}, "") after Stop.
    A refused sheet keeps its old values and does not undo the others.
    """
    results = []
    group = DB.TransactionGroup(doc, "T3Lab: Apply sheet changes")
    try:
        if group.Start() != DB.TransactionStatus.Started:
            raise RuntimeError("Revit did not start the sheet changes")
        numbered, refused = set(), ""
        for index, (sheet, changes) in enumerate(edits):
            if progress is not None and not progress(index, len(edits)):
                break
            if index == 0:
                swaps = _number_swaps(edits)
                if swaps:
                    try:
                        renumber_sheets(doc, [(edits[i][0], edits[i][1]["sheet_number"])
                                              for i in swaps])
                        numbered = set(swaps)
                    except Exception as ex:
                        refused = str(ex)
            written, reason = {}, ""
            rest = dict(changes)
            if index in numbered:
                written["sheet_number"] = rest.pop("sheet_number")
            elif refused and index in swaps:
                results.append(({}, refused))
                continue
            if rest:
                try:
                    update_sheet(doc, sheet, rest)
                    written.update(rest)
                except Exception as ex:
                    reason = str(ex)
            results.append((written, reason))
        # Sheets renumbered together before a Stop: report their numbers too.
        for index in range(len(results), len(edits)):
            results.append(({"sheet_number": edits[index][1]["sheet_number"]}
                            if index in numbered else {}, ""))
        if any(written for written, _reason in results):
            if group.Assimilate() != DB.TransactionStatus.Committed:
                raise RuntimeError("Revit did not keep the sheet changes")
        else:
            group.RollBack()
        return results
    except Exception:
        if group.GetStatus() == DB.TransactionStatus.Started:
            group.RollBack()
        raise
    finally:
        group.Dispose()
