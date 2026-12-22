# -*- coding: utf-8 -*-
"""
Family Transfer — copy loadable families (every type, or only some) from one
open project (or a loaded link) into one or more open projects.

Hai nửa tách bạch:
  * plan_transfer()  — Python thuần: quyết định family nào copy / overwrite /
                        bỏ qua và vì sao. Test được không cần Revit
                        (lite_guard/test_family_transfer.py).
  * execute_plan()   — chạy kế hoạch trên Revit, gói trong MỘT TransactionGroup
                        ở project đích để Ctrl+Z gỡ cả lần chuyển bằng một bước.
                        execute_plans() chạy nó cho từng project đích được tick.

Nguồn / đích (project đang mở, link đã load) dùng chung với View Template
Transfer: Snippets/doc_transfer.py.

Hai cơ chế Revit:
  * COPY      ElementTransformUtils.CopyElements với id của các FamilySymbol
              được chọn — mang theo family và đúng những type đó. Type trùng
              tên ở đích được giữ nguyên (UseDestinationTypes).
  * OVERWRITE EditFamily + LoadFamily(đích, IFamilyLoadOptions) — thay định
              nghĩa family ở đích bằng bản nguồn. LoadFamily luôn nạp MỌI type,
              nên sau đó xoá những type mới đến mà người dùng không chọn.

Author: T3Lab
"""

from collections import namedtuple

# Re-export: dialog và test vẫn gọi ft.same_doc / ft.list_sources / ...
from Snippets.doc_transfer import (same_doc, SourceEntry, list_sources,   # noqa: F401
                                   open_projects, pick_targets, run_targets,
                                   rollback as _rollback,
                                   error_text as _error_text)

# Người dùng chọn cách xử lý family đã có trong project đích.
SKIP = "skip"               # để nguyên family ở đích
ADD = "add"                 # chỉ thêm type còn thiếu
OVERWRITE = "overwrite"     # thay bằng bản nguồn
CONFLICT_MODES = (SKIP, ADD, OVERWRITE)

# Kind của một Action.
COPY_KIND = "copy"
OVERWRITE_KIND = "overwrite"
SKIP_KIND = "skip"

Action = namedtuple("Action", "kind family types keep reason")
Result = namedtuple("Result", "family status types detail")


class FamilyInfo(object):
    """Một family nạp được (loadable) trong project nguồn."""

    def __init__(self, name, category, family_id, types, editable=True):
        self.name = name
        self.category = category or u"—"
        self.family_id = family_id
        self.types = types              # {type name: FamilySymbol ElementId}
        self.editable = editable        # EditFamily được không (cần cho overwrite)

    @property
    def type_names(self):
        return sorted(self.types)


# ── Plan (pure Python) ───────────────────────────────────────────────────────

def plan_transfer(selections, target_index, mode):
    """Quyết định việc làm cho từng family được chọn.

    selections   : [(FamilyInfo, [tên type được chọn])]
    target_index : {tên family: set(tên type)} của project đích
    mode         : SKIP / ADD / OVERWRITE — cho family đã có ở đích
    """
    if mode not in CONFLICT_MODES:
        raise ValueError("unknown conflict mode: %r" % (mode,))

    actions = []
    for info, chosen in selections:
        chosen = [t for t in chosen if t in info.types]
        if not chosen:
            actions.append(Action(SKIP_KIND, info, [], set(), u"no types selected"))
            continue

        existing = target_index.get(info.name)
        if existing is None:
            actions.append(Action(COPY_KIND, info, chosen, set(), u""))
            continue

        if mode == SKIP:
            actions.append(Action(SKIP_KIND, info, [], set(),
                                  u"already in the target project"))
        elif mode == ADD:
            missing = [t for t in chosen if t not in existing]
            if missing:
                actions.append(Action(COPY_KIND, info, missing, set(), u""))
            else:
                actions.append(Action(SKIP_KIND, info, [], set(),
                                      u"all selected types already exist"))
        else:
            if not info.editable:
                actions.append(Action(SKIP_KIND, info, [], set(),
                                      u"family cannot be edited, so it cannot be overwritten"))
            else:
                # Giữ type vốn có ở đích (có thể đang được đặt) + type được chọn.
                actions.append(Action(OVERWRITE_KIND, info, chosen,
                                      set(existing) | set(chosen), u""))
    return actions


def summarize(results):
    """{'ok': n, 'skipped': n, 'failed': n, 'types': n} từ danh sách Result."""
    out = {"ok": 0, "skipped": 0, "failed": 0, "types": 0}
    for r in results:
        out[r.status] = out.get(r.status, 0) + 1
        if r.status == "ok":
            out["types"] += r.types
    return out


# ── Revit side ───────────────────────────────────────────────────────────────

def _symbol_name(symbol):
    try:
        from Snippets._compat import elem_name
        return elem_name(symbol)
    except Exception:
        return getattr(symbol, "Name", u"")


def collect_families(doc):
    """[FamilyInfo] cho mọi family loadable (bỏ in-place) trong `doc`."""
    from Autodesk.Revit.DB import FilteredElementCollector, FamilySymbol

    by_family = {}
    for sym in FilteredElementCollector(doc).OfClass(FamilySymbol):
        try:
            fam = sym.Family
        except Exception:
            continue
        if fam is None or fam.IsInPlace:
            continue
        key = fam.Id
        entry = by_family.get(key)
        if entry is None:
            try:
                cat = fam.FamilyCategory.Name if fam.FamilyCategory else None
            except Exception:
                cat = None
            try:
                editable = bool(fam.IsEditable)
            except Exception:
                editable = False
            entry = FamilyInfo(fam.Name, cat, fam.Id, {}, editable)
            by_family[key] = entry
        entry.types[_symbol_name(sym)] = sym.Id

    return sorted(by_family.values(), key=lambda f: (f.category.lower(), f.name.lower()))


def target_index(doc):
    """{tên family: set(tên type)} của project đích."""
    return dict((f.name, set(f.types)) for f in collect_families(doc))


from Snippets.revit_handlers import overwrite_load_options, silence_warnings
from Snippets._compat import clr_namespace   # per-load .NET type name (CLAUDE.md rule 5)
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
        __namespace__ = clr_namespace('FamilyTransfer')

        def OnDuplicateTypeNamesFound(self, args):
            return DuplicateTypeAction.UseDestinationTypes

    _HANDLERS = UseDestinationTypes
    return _HANDLERS


_HANDLERS = None


def _overwrite_family(src_doc, dst_doc, action, overwrite_values):
    """EditFamily + LoadFamily vào đích, rồi xoá type thừa. Trả về số type được chọn."""
    from Autodesk.Revit.DB import Transaction, ElementId
    from Snippets._compat import committed, net_list

    family = src_doc.GetElement(action.family.family_id)
    fam_doc = src_doc.EditFamily(family)
    try:
        loaded = fam_doc.LoadFamily(dst_doc, overwrite_load_options(overwrite_values))
    finally:
        fam_doc.Close(False)
    if loaded is None:
        raise RuntimeError(u"Revit did not load the family")

    # LoadFamily nạp mọi type của bản nguồn; bỏ những type người dùng không chọn
    # (và vốn không có ở đích). Không bao giờ xoá hết: family phải còn một type.
    ids = list(loaded.GetFamilySymbolIds())
    extra = [i for i in ids if _symbol_name(dst_doc.GetElement(i)) not in action.keep]
    if extra and len(extra) < len(ids):
        t = Transaction(dst_doc, u"Remove unselected types")
        t.Start()
        try:
            silence_warnings(t)
            dst_doc.Delete(net_list(ElementId, extra))
            if not committed(t):
                raise RuntimeError(u"loaded, but Revit kept the types you did not select")
        except Exception:
            _rollback(t)
            raise
    return len(action.types)


def _assimilated(group):
    from Autodesk.Revit.DB import TransactionStatus
    return group.Assimilate() == TransactionStatus.Committed


def execute_plan(src_doc, dst_doc, actions, overwrite_values=False, step=None):
    """Chạy kế hoạch vào `dst_doc` thành MỘT bước undo. Trả về [Result].

    step(index, total, label) được gọi trước mỗi family; trả False để dừng —
    những family chưa làm được báo là skipped ("stopped").
    """
    from Autodesk.Revit.DB import (TransactionGroup, Transaction, SubTransaction,
                                   ElementTransformUtils, CopyPasteOptions,
                                   Transform, ElementId)
    from Snippets._compat import committed, net_list

    results = [Result(a.family.name, "skipped", 0, a.reason)
               for a in actions if a.kind == SKIP_KIND]
    copies = [a for a in actions if a.kind == COPY_KIND]
    overwrites = [a for a in actions if a.kind == OVERWRITE_KIND]
    total = len(copies) + len(overwrites)
    if not total:
        return results

    done = [0]

    def advance(label):
        done[0] += 1
        if step is None:
            return True
        return step(done[0], total, label) is not False

    use_destination = _handler_classes()
    group = TransactionGroup(dst_doc, u"T3Lab: Transfer Families")
    group.Start()
    try:
        pending = []
        if copies:
            t = Transaction(dst_doc, u"Copy families")
            t.Start()
            try:
                silence_warnings(t)
                options = CopyPasteOptions()
                options.SetDuplicateTypeNamesHandler(use_destination())
                for i, action in enumerate(copies):
                    if not advance(action.family.name):
                        pending = copies[i:]
                        break
                    ids = net_list(ElementId, [action.family.types[n] for n in action.types])
                    sub = SubTransaction(dst_doc)
                    sub.Start()
                    try:
                        ElementTransformUtils.CopyElements(
                            src_doc, ids, dst_doc, Transform.Identity, options)
                        if not committed(sub):
                            raise RuntimeError(u"Revit rolled the copy back")
                        results.append(Result(action.family.name, "ok",
                                              len(action.types), u"copied"))
                    except Exception as exc:
                        _rollback(sub)
                        results.append(Result(action.family.name, "failed", 0,
                                              _error_text(exc)))
                if not committed(t):         # none of the copies is in the project
                    results = [Result(r.name, "failed", 0, u"Revit rolled the copy back")
                               if r.status == "ok" else r for r in results]
            except Exception:
                _rollback(t)
                raise

        if not pending:
            for i, action in enumerate(overwrites):
                if not advance(action.family.name):
                    pending = overwrites[i:]
                    break
                try:
                    n = _overwrite_family(src_doc, dst_doc, action, overwrite_values)
                    results.append(Result(action.family.name, "ok", n, u"overwritten"))
                except Exception as exc:
                    results.append(Result(action.family.name, "failed", 0,
                                          _error_text(exc)))
        else:
            pending = pending + overwrites

        for action in pending:
            results.append(Result(action.family.name, "skipped", 0, u"stopped"))
        if not _assimilated(group):
            raise RuntimeError(u"Revit rolled the transfer back")
    except Exception:
        _rollback(group)
        raise
    return results


def execute_plans(src_doc, plans, overwrite_values=False, step=None):
    """Chạy kế hoạch cho NHIỀU project đích — mỗi project MỘT bước undo riêng.

    plans : [(dst_doc, [Action])] — plan_transfer() theo index của từng project.
    Trả về [(dst_doc, [Result], error)]; xem doc_transfer.run_targets.
    """
    def run_one(dst_doc, actions, one):
        return execute_plan(src_doc, dst_doc, actions,
                            overwrite_values=overwrite_values, step=one)

    def stopped(action):
        if action.kind == SKIP_KIND:
            return Result(action.family.name, "skipped", 0, action.reason)
        return Result(action.family.name, "skipped", 0, u"stopped")

    return run_targets(plans, run_one, stopped, step)
