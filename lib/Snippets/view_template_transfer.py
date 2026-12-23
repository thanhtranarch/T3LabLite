# -*- coding: utf-8 -*-
"""
View Template Transfer — copy view templates from an open project, or from a
Revit link loaded in one (read in place: the link file is never opened), into
one or more open projects.

Hai nửa tách bạch:
  * plan_transfer()  — Python thuần: template nào copy / thay thế / bỏ qua và
                        vì sao. Test được không cần Revit
                        (lite_guard/test_view_template_transfer.py).
  * execute_plan()   — chạy kế hoạch trên Revit, gói trong MỘT TransactionGroup
                        ở project đích để Ctrl+Z gỡ cả lần chuyển bằng một bước.
                        execute_plans() chạy nó cho từng project đích được tick.

Hai cơ chế Revit:
  * COPY     ElementTransformUtils.CopyElements(template) — Revit mang theo
             View Filter, line/fill pattern... mà template tham chiếu. Type trùng
             tên ở đích được giữ nguyên (UseDestinationTypes).
  * REPLACE  template cùng tên + cùng loại view đã có ở đích: đổi tên bản cũ sang
             tên tạm, copy bản nguồn vào (giữ đúng tên), chuyển mọi view và View
             Type đang dùng bản cũ sang bản mới, rồi xoá bản cũ. Không dựa vào
             cách Revit tự xử lý tên trùng lúc paste.

Nguồn / đích (project đang mở, link đã load) dùng chung với Family Transfer:
Snippets/doc_transfer.py.

Author: T3Lab
"""

import uuid
from collections import namedtuple

from Snippets.doc_transfer import SKIP_KIND, run_targets, rollback, error_text

# Người dùng chọn cách xử lý template đã có trong project đích.
SKIP = "skip"               # để nguyên template ở đích
OVERWRITE = "overwrite"     # thay bằng bản nguồn, view đang dùng vẫn dùng tiếp
CONFLICT_MODES = (SKIP, OVERWRITE)

# Kind của một Action (SKIP_KIND = "skip", dùng chung với doc_transfer).
COPY_KIND = "copy"
OVERWRITE_KIND = "overwrite"

# existing: ElementId của template bị thay ở project đích (None khi copy mới).
Action = namedtuple("Action", "kind template existing reason")
Result = namedtuple("Result", "template status detail")

# ViewType.ToString() -> tên Revit hiện trong View Templates dialog.
VIEW_TYPE_LABELS = {
    "FloorPlan": u"Floor Plan",
    "CeilingPlan": u"Ceiling Plan",
    "EngineeringPlan": u"Structural Plan",
    "AreaPlan": u"Area Plan",
    "Section": u"Section",
    "Elevation": u"Elevation",
    "Detail": u"Detail View",
    "ThreeD": u"3D View",
    "Walkthrough": u"Walkthrough",
    "Rendering": u"Rendering",
    "DraftingView": u"Drafting View",
    "Legend": u"Legend",
    "Schedule": u"Schedule",
    "PanelSchedule": u"Panel Schedule",
    "ColumnSchedule": u"Graphical Column Schedule",
}


def view_type_label(view_type):
    return VIEW_TYPE_LABELS.get(view_type) or view_type or u"—"


class TemplateInfo(object):
    """Một view template của project nguồn."""

    def __init__(self, name, view_type, element_id, filters=0):
        self.name = name
        self.view_type = view_type          # nhãn đọc được, vd "Floor Plan"
        self.element_id = element_id
        self.filters = filters              # số View Filter template đang dùng

    @property
    def key(self):
        # Revit cho phép hai template trùng tên khác loại view (Floor Plan
        # "A" và Section "A"): so khớp theo cả hai.
        return (self.view_type, self.name)


# ── Plan (pure Python) ───────────────────────────────────────────────────────

def plan_transfer(templates, target_index, mode):
    """Quyết định việc làm cho từng template được chọn.

    templates    : [TemplateInfo]
    target_index : {(view type, tên): ElementId} của project đích
    mode         : SKIP / OVERWRITE — cho template đã có ở đích
    """
    if mode not in CONFLICT_MODES:
        raise ValueError("unknown conflict mode: %r" % (mode,))

    actions = []
    for info in templates:
        existing = target_index.get(info.key)
        if existing is None:
            actions.append(Action(COPY_KIND, info, None, u""))
        elif mode == SKIP:
            actions.append(Action(SKIP_KIND, info, None, u"already in the target project"))
        else:
            actions.append(Action(OVERWRITE_KIND, info, existing, u""))
    return actions


def summarize(results):
    """{'ok': n, 'skipped': n, 'failed': n} từ danh sách Result."""
    out = {"ok": 0, "skipped": 0, "failed": 0}
    for r in results:
        out[r.status] = out.get(r.status, 0) + 1
    return out


def temp_name(name):
    """Tên tạm (không thể trùng) cho template cũ trong lúc bản mới được copy vào."""
    return u"%s (T3Lab old %s)" % (name, uuid.uuid4().hex[:8])


# ── Revit side ───────────────────────────────────────────────────────────────

def _name(element):
    try:
        from Snippets._compat import elem_name
        return elem_name(element)
    except Exception:
        return getattr(element, "Name", u"")


def collect_templates(doc):
    """[TemplateInfo] cho mọi view template trong `doc`."""
    from Autodesk.Revit.DB import FilteredElementCollector, View

    out = []
    for view in FilteredElementCollector(doc).OfClass(View):
        try:
            if not view.IsTemplate:
                continue
            kind = view_type_label(view.ViewType.ToString())
        except Exception:
            continue
        try:
            filters = len(list(view.GetFilters()))
        except Exception:
            filters = 0             # schedule templates have no filters
        out.append(TemplateInfo(_name(view), kind, view.Id, filters))
    return sorted(out, key=lambda t: (t.view_type.lower(), t.name.lower()))


def target_index(doc):
    """{(view type, tên): ElementId} của project đích."""
    return dict((t.key, t.element_id) for t in collect_templates(doc))


from Snippets.revit_handlers import silence_warnings
from Snippets.usage import template_views
from Snippets._compat import clr_namespace, committed   # per-load .NET type name (CLAUDE.md rule 5)
def _handler_classes():
    """Tạo (một lần) các class implement interface .NET.

    Class nằm trong lib/ nên `__namespace__` tĩnh là an toàn: module chỉ được
    import một lần mỗi phiên engine. Tạo lười để import module này không kéo
    theo Revit API (test chạy ngoài Revit).
    """
    global _HANDLERS
    if _HANDLERS is not None:
        return _HANDLERS
    from Autodesk.Revit.DB import IDuplicateTypeNamesHandler, DuplicateTypeAction

    class UseDestinationTypes(IDuplicateTypeNamesHandler):
        __namespace__ = clr_namespace('ViewTemplateTransfer')

        def OnDuplicateTypeNamesFound(self, args):
            return DuplicateTypeAction.UseDestinationTypes

    _HANDLERS = UseDestinationTypes
    return _HANDLERS


_HANDLERS = None


def _copy_template(src_doc, dst_doc, template_id, options):
    """CopyElements một template; trả về template mới ở đích."""
    from Autodesk.Revit.DB import ElementTransformUtils, Transform, ElementId
    from Snippets._compat import net_list

    ids = ElementTransformUtils.CopyElements(
        src_doc, net_list(ElementId, [template_id]), dst_doc, Transform.Identity, options)
    for new_id in ids:
        element = dst_doc.GetElement(new_id)
        if element is not None and getattr(element, "IsTemplate", False):
            return element
    raise RuntimeError(u"Revit did not copy the view template")


def _copy(src_doc, dst_doc, action, options):
    new = _copy_template(src_doc, dst_doc, action.template.element_id, options)
    got = _name(new)
    if got != action.template.name:
        return u"copied as '%s' (the name is taken)" % got
    return u"copied"


def _replace(src_doc, dst_doc, action, options, usage):
    """Thay template ở đích bằng bản nguồn, giữ mọi view đang dùng nó."""
    from Autodesk.Revit.DB import FilteredElementCollector, ViewFamilyType
    from Snippets._compat import eid_value

    old = dst_doc.GetElement(action.existing)
    if old is None:
        return _copy(src_doc, dst_doc, action, options)
    name = action.template.name
    old_key = eid_value(old.Id)

    # Giải phóng tên trước, để bản copy vào giữ đúng tên gốc.
    old.Name = temp_name(name)
    new = _copy_template(src_doc, dst_doc, action.template.element_id, options)
    if _name(new) != name:
        new.Name = name

    # usage names the view types too; those are switched in their own loop below.
    views = [v for v in usage.get(old_key, []) if not isinstance(v, ViewFamilyType)]
    for view in views:
        view.ViewTemplateId = new.Id
    # View Type có thể lấy template này làm template mặc định cho view mới.
    for vft in FilteredElementCollector(dst_doc).OfClass(ViewFamilyType):
        try:
            if eid_value(vft.DefaultTemplateId) == old_key:
                vft.DefaultTemplateId = new.Id
        except AttributeError:
            continue
    dst_doc.Delete(old.Id)
    usage[eid_value(new.Id)] = usage.pop(old_key, [])
    if views:
        return u"replaced · %d view%s now use%s it" % (
            len(views), u"" if len(views) == 1 else u"s", u"s" if len(views) == 1 else u"")
    return u"replaced"


def execute_plan(src_doc, dst_doc, actions, step=None):
    """Chạy kế hoạch vào `dst_doc` thành MỘT bước undo. Trả về [Result].

    step(index, total, label) được gọi trước mỗi template; trả False để dừng —
    những template chưa làm được báo là skipped ("stopped").
    """
    from Autodesk.Revit.DB import (TransactionGroup, Transaction, SubTransaction,
                                   CopyPasteOptions)

    results = [Result(a.template.name, "skipped", a.reason)
               for a in actions if a.kind == SKIP_KIND]
    work = [a for a in actions if a.kind != SKIP_KIND]
    if not work:
        return results

    use_destination = _handler_classes()
    group = TransactionGroup(dst_doc, u"T3Lab: Transfer View Templates")
    group.Start()
    try:
        pending = []
        t = Transaction(dst_doc, u"Copy view templates")
        t.Start()
        try:
            silence_warnings(t)
            options = CopyPasteOptions()
            options.SetDuplicateTypeNamesHandler(use_destination())
            usage = None
            for i, action in enumerate(work):
                if step is not None and step(i + 1, len(work), action.template.name) is False:
                    pending = work[i:]
                    break
                sub = SubTransaction(dst_doc)
                sub.Start()
                try:
                    if action.kind == OVERWRITE_KIND:
                        if usage is None:
                            usage = template_views(dst_doc)
                        detail = _replace(src_doc, dst_doc, action, options, usage)
                    else:
                        detail = _copy(src_doc, dst_doc, action, options)
                    sub.Commit()
                    results.append(Result(action.template.name, "ok", detail))
                except Exception as exc:
                    rollback(sub)
                    results.append(Result(action.template.name, "failed", error_text(exc)))
            if not committed(t):        # everything copied above is gone again
                raise RuntimeError(u"Revit rolled the transfer back. No template was changed.")
        except Exception:
            rollback(t)
            raise

        for action in pending:
            results.append(Result(action.template.name, "skipped", u"stopped"))
        group.Assimilate()
    except Exception:
        rollback(group)
        raise
    return results


def execute_plans(src_doc, plans, step=None):
    """Chạy kế hoạch cho NHIỀU project đích — mỗi project MỘT bước undo riêng.

    plans : [(dst_doc, [Action])] — plan_transfer() theo index của từng project.
    Trả về [(dst_doc, [Result], error)]; xem doc_transfer.run_targets.
    """
    def run_one(dst_doc, actions, one):
        return execute_plan(src_doc, dst_doc, actions, step=one)

    def stopped(action):
        if action.kind == SKIP_KIND:
            return Result(action.template.name, "skipped", action.reason)
        return Result(action.template.name, "skipped", u"stopped")

    return run_targets(plans, run_one, stopped, step)
