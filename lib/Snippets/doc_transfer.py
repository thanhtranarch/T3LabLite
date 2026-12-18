# -*- coding: utf-8 -*-
"""
Phần dùng chung của các tool transfer (Family Transfer, View Template Transfer):

  * nguồn  — project đang mở, hoặc link đã load trong một project (đọc thẳng
             qua RevitLinkInstance.GetLinkDocument(), không cần mở file link);
  * đích   — một hoặc NHIỀU project đang mở, mỗi project là MỘT bước undo;
  * run_targets() chạy lần lượt kế hoạch của từng project đích với một thanh
             tiến trình chung và nút Stop chung.

Python thuần, trừ _loaded_link_docs (Revit API, import lười) — test được ngoài
Revit: dev/test_family_transfer.py, dev/test_view_template_transfer.py.

Author: T3Lab
"""

# Kind của một Action không phải làm gì (cả hai tool dùng chung giá trị này).
SKIP_KIND = "skip"


def same_doc(a, b):
    """True when `a` and `b` are the same open document.

    Không dựa riêng vào reference hay Equals: document lấy từ `revit.doc` và
    từ `app.Documents` có thể là hai wrapper khác nhau của cùng một model — so
    sai ở đây là project nguồn lọt vào danh sách đích (copy vào chính nó).
    """
    if a is None or b is None:
        return False
    if a is b:
        return True
    try:
        if a.Equals(b):
            return True
    except Exception:
        pass
    try:
        path_a, path_b = a.PathName or u"", b.PathName or u""
        if path_a or path_b:
            return path_a == path_b
        return a.Title == b.Title
    except Exception:
        return False


class SourceEntry(object):
    """A place to copy FROM: an open project, or a loaded link.

    Linked models are read straight from the host through
    RevitLinkInstance.GetLinkDocument() — the file never has to be opened.
    `host` is the project that holds the link (None for an open project); it is
    the natural target, since that is where the user is working.
    """

    def __init__(self, doc, label, host=None):
        self.doc = doc
        self.label = label
        self.host = host

    @property
    def is_link(self):
        return self.host is not None


def _loaded_link_docs(host):
    """Linked documents loaded in `host` (unloaded links have none)."""
    from Autodesk.Revit.DB import FilteredElementCollector, RevitLinkInstance
    docs = []
    for inst in FilteredElementCollector(host).OfClass(RevitLinkInstance):
        try:
            link_doc = inst.GetLinkDocument()
        except Exception:
            link_doc = None
        if link_doc is not None:
            docs.append(link_doc)
    return docs


def no_links(host):
    """link_docs_of for list_sources() when links must stay out of the list."""
    return []


def list_sources(projects, link_docs_of=None):
    """[SourceEntry]: every open project, then every loaded link of each of them.

    A model linked into two projects (or linked twice) is listed once — Revit
    shares one linked Document per file in a session.
    """
    link_docs_of = link_docs_of or _loaded_link_docs
    entries = [SourceEntry(p, p.Title) for p in projects]
    for host in projects:
        try:
            links = link_docs_of(host)
        except Exception:
            links = []
        for link_doc in links:
            if any(same_doc(e.doc, link_doc) for e in entries):
                continue
            entries.append(SourceEntry(
                link_doc, u"Link: %s  (in %s)" % (link_doc.Title, host.Title), host))
    return entries


def usable_sources(sources, projects):
    """Sources with at least one open project, other than themselves, to copy into."""
    return [e for e in sources
            if any(not same_doc(p, e.doc) for p in projects)]


def pick_source(sources, active, prefer_link=False):
    """Index of the source to preselect; -1 when `sources` is empty.

    prefer_link (vừa tick "Include Revit links"): link đầu tiên load trong
    project đang active, không có thì link bất kỳ. Ngược lại: chính project
    active (copy ra từ nó), không có thì mục đầu tiên.
    """
    if not sources:
        return -1
    if prefer_link:
        for i, entry in enumerate(sources):
            if entry.is_link and same_doc(entry.host, active):
                return i
        for i, entry in enumerate(sources):
            if entry.is_link:
                return i
    for i, entry in enumerate(sources):
        if not entry.is_link and same_doc(entry.doc, active):
            return i
    return 0


def open_projects(app):
    """Các project đang mở (không phải family document, không phải link)."""
    out = []
    for d in app.Documents:
        try:
            if d.IsFamilyDocument or d.IsLinked:
                continue
        except Exception:
            continue
        out.append(d)
    return out


def pick_targets(candidates, previous=(), prefer=None):
    """Which candidate projects are ticked as targets after the list changes.

    Giữ những project vẫn còn trong danh sách mà người dùng đã tick; thêm
    `prefer` (project chứa link vừa chọn làm nguồn — nơi người dùng đang làm
    việc); không còn gì thì tick project đầu tiên. Trả về theo thứ tự của
    `candidates`.
    """
    picked = [d for d in candidates if any(same_doc(d, p) for p in previous)]
    if prefer is not None:
        for d in candidates:
            if same_doc(d, prefer) and not any(same_doc(d, p) for p in picked):
                picked.append(d)
    if not picked and candidates:
        picked = [candidates[0]]
    return [d for d in candidates if any(same_doc(d, p) for p in picked)]


def run_targets(plans, run_one, stopped, step=None):
    """Chạy kế hoạch của từng project đích, mỗi project MỘT bước undo riêng.

    plans    : [(dst_doc, [Action])] — Action có `.kind`; SKIP_KIND không phải làm.
    run_one  : run_one(dst_doc, actions, step) -> [Result], chạy MỘT project.
               Exception = cả project đó đã rollback, không đổi gì.
    stopped  : stopped(action) -> Result cho action không được chạy vì người
               dùng đã bấm Stop ở một project trước.
    step     : step(index, total, label) — tiến trình CHUNG của mọi project;
               trả False để dừng.

    Trả về [(dst_doc, [Result], error)] — error là câu lỗi khi cả project bị
    rollback (Result khi đó rỗng), ngược lại None.
    """
    total = sum(1 for _, actions in plans for a in actions if a.kind != SKIP_KIND)
    state = {"done": 0, "stop": False}
    out = []
    for dst_doc, actions in plans:
        work = sum(1 for a in actions if a.kind != SKIP_KIND)
        if state["stop"]:
            out.append((dst_doc, [stopped(a) for a in actions], None))
            continue
        base = state["done"]
        try:
            title = dst_doc.Title
        except Exception:
            title = u"?"

        def one(index, _total, label, base=base, title=title):
            if step is None:
                return True
            go = step(base + index, total, u"%s · %s" % (title, label)) is not False
            if not go:
                state["stop"] = True
            return go

        try:
            results, error = run_one(dst_doc, actions, one), None
        except Exception as exc:
            results, error = [], error_text(exc)
        state["done"] = base + work
        out.append((dst_doc, results, error))
    return out


def rollback(txn):
    try:
        if txn.HasStarted() and not txn.HasEnded():
            txn.RollBack()
    except Exception:
        pass


def error_text(exc):
    msg = getattr(exc, "Message", None) or str(exc) or exc.__class__.__name__
    return msg.strip().splitlines()[0]
