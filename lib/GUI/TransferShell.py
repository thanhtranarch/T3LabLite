# -*- coding: utf-8 -*-
"""
TransferShell
=============
What the project-to-project tools share, so they behave the same:

  * TransferSources — FROM PROJECT OR LINK + 'Include Revit links' + TO PROJECTS.
    Used by Family Transfer, View Template Transfer and Parameter Manager's
    Transfer page (a page, not a window: composition).
  * TransferWindow — the whole window of Family Transfer and View Template
    Transfer: filters, grid, confirm, progress, report. A subclass names its
    engine (Snippets/*_transfer.py), its row class and its words.

Windows are modal, so every handler runs inside the Revit API context.
Test: dev/test_transfer_shell.py.

Author: T3Lab
"""
import System.Windows

from GUI.ProjectChecklist import ProjectChecklist
from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Services.workset_naming import natural_sort_key
from Snippets import doc_transfer as dt

SHOW_NEW = "Not in target"
SHOW_EXISTING = "Already in target"


def as_bool(value):
    if isinstance(value, str):
        return value.strip().lower() == "true"
    return bool(value)


def plural(n, word, many=None):
    return u"{} {}".format(n, word if n == 1 else (many or word + "s"))


def presence(found, total):
    """IN TARGET text of an item found in `found` of `total` ticked projects."""
    if not total:
        return u"—"
    if not found:
        return u"New"
    if found == total:
        return u"Exists"
    return u"In {} of {}".format(found, total)


class TransferSources(object):
    """The source combo, its 'Include Revit links' box and the TO PROJECTS list.

    projects_of() -> open projects · read_index(doc) -> what a target already
    holds, read once per project · on_source() / on_targets() run after a change.
    Options: allow_alone lists a source even when no other project can receive
    it (files can be added as targets); source_only(doc) keeps a project out of
    TO PROJECTS; label_of(doc) replaces its title.
    """

    def __init__(self, window, combo, include, panel, empty, projects_of, active,
                 read_index, on_source, on_targets, allow_alone=False,
                 source_only=None, label_of=None):
        self._combo, self._include = combo, include
        self._projects_of, self._active = projects_of, active
        self._read_index, self._on_source, self._on_targets = read_index, on_source, on_targets
        self._allow_alone = allow_alone
        self._source_only = source_only or (lambda doc: False)
        self._label_of = label_of or (lambda doc: None)
        self._loading = False
        self._index_cache = []          # [(doc, index)]
        self.entries = []
        self.entry = None
        self.targets = ProjectChecklist(window, panel, empty, self._ticked, label_of)
        combo.SelectionChanged += self._picked
        include.Checked += self._links_changed
        include.Unchecked += self._links_changed

    @property
    def doc(self):
        return self.entry.doc if self.entry is not None else None

    @property
    def with_links(self):
        return bool(self._include.IsChecked)

    @property
    def has_link(self):
        return any(e.is_link for e in self.entries)

    def start(self):
        """First fill. With nothing but links to copy from (one open project),
        tick 'Include Revit links' instead of opening an empty window."""
        self.fill()
        if self.entry is None:
            self._loading = True
            try:
                self._include.IsChecked = True
            finally:
                self._loading = False
            self.fill(prefer_link=True)

    def fill(self, prefer=None, prefer_link=False):
        """Rebuild the source list, on `prefer` (a document) when it is listed."""
        projects = self._projects_of()
        entries = dt.list_sources(projects, None if self.with_links else dt.no_links)
        if not self._allow_alone:
            entries = dt.usable_sources(entries, projects)
        for entry in entries:
            if not entry.is_link:
                entry.label = self._label_of(entry.doc) or entry.label
        # Open projects first, then links; Revit returns both in opening order.
        entries = sorted(entries, key=lambda e: (e.is_link, natural_sort_key(e.label)))

        index = -1
        wanted = prefer if prefer is not None else (None if prefer_link else self.doc)
        if wanted is not None:
            index = next((i for i, e in enumerate(entries) if dt.same_doc(e.doc, wanted)), -1)
        if index < 0:
            index = dt.pick_source(entries, self._active, prefer_link=prefer_link)

        loading, self._loading = self._loading, True
        try:
            self.entries = entries
            self._combo.Items.Clear()
            for entry in entries:
                self._combo.Items.Add(entry.label)
            self._combo.SelectedIndex = index
        finally:
            self._loading = loading
        self._select(entries[index] if index >= 0 else None)

    def fill_targets(self, prefer=None):
        """TO PROJECTS: every open project but the source, by name. `prefer` gets ticked."""
        docs = [d for d in self._projects_of()
                if not self._source_only(d) and not dt.same_doc(d, self.doc)]
        self.targets.fill(sorted(docs, key=lambda d: natural_sort_key(self._label_of(d) or d.Title)),
                          prefer)

    def indexes(self):
        """What each ticked project already holds, in the order of the ticks."""
        return [self.index_of(d) for d in self.targets.checked]

    def index_of(self, doc):
        for known, index in self._index_cache:
            if dt.same_doc(known, doc):
                return index
        index = self._read_index(doc)
        self._index_cache.append((doc, index))
        return index

    def forget(self, docs):
        """These projects changed: read them again when next needed."""
        self._index_cache = [(d, i) for d, i in self._index_cache
                             if not any(dt.same_doc(d, x) for x in docs)]

    def _select(self, entry):
        before, self.entry = self.entry, entry
        # A link's items go into the project that holds it: tick that one too.
        self.fill_targets(entry.host if entry is not None else None)
        # Same source as before (only the links came or went): keep its rows and ticks.
        same = (before is not None and entry is not None and before.is_link == entry.is_link
                and dt.same_doc(before.doc, entry.doc))
        if same:
            self._on_targets()
        else:
            self._on_source()

    def _picked(self, sender, args):
        index = self._combo.SelectedIndex
        if self._loading or not (0 <= index < len(self.entries)) \
                or self.entries[index] is self.entry:
            return
        self._select(self.entries[index])

    def _links_changed(self, sender, args):
        if not self._loading:
            self.fill(prefer_link=self.with_links)

    def _ticked(self):
        self._on_targets()


class TransferRow(object):
    """One item of the source. A subclass may override `set_targets`."""

    def __init__(self, info):
        self.info = info
        self.name = info.name
        self.target_status = u"New"
        self.exists_in_target = False       # in at least one ticked project
        self.missing_in_target = True       # missing from at least one
        self._selected = False

    @property
    def is_selected(self):
        return self._selected

    @is_selected.setter
    def is_selected(self, value):
        self._selected = as_bool(value)

    def set_presence(self, found, total):
        self.exists_in_target = bool(found)
        self.missing_in_target = found < total
        self.target_status = presence(found, total)


class TransferWindow(T3WPFWindow):
    """Base window. XAML contract: txt_search, cmb_kind, cmb_show, cmb_source,
    chk_include_links, pnl_targets, txt_targets_empty, dg_items,
    chk_all_dg_items, txt_items_empty, btn_transfer, rb_skip, rb_overwrite."""

    # Row checkboxes live in DataTemplates; without this their Click never fires.
    WIRE_TEMPLATED_CLICKS = True

    TITLE = XAML_FILE = ""
    ENGINE = None                   # Snippets module: target_index, execute_plans, summarize...
    ITEM = ""                       # attribute of an Action / a Result that names the item
    ONE = MANY = ""                 # "view template", "view templates"
    KIND = ""                       # row attribute behind cmb_kind
    ALL_KINDS = OTHER_KIND = ""     # "All view types", "view type"
    NONE_IN_SOURCE = ""             # "'{}' has no view templates."
    REPLACE_NOTE = ""

    # ── what a tool must or may define ───────────────────────────────────────
    def _collect_rows(self, doc):
        raise NotImplementedError

    def _present(self, row, indexes):
        """Tell `row` which ticked projects already have it."""
        raise NotImplementedError

    def _plan(self, rows, index):
        raise NotImplementedError

    def _mode(self):
        return self.ENGINE.OVERWRITE if self.rb_overwrite.IsChecked else self.ENGINE.SKIP

    def _plan_parts(self, actions):
        raise NotImplementedError

    def _amount(self, n, types=0):
        return plural(n, self.ONE, self.MANY)

    def _picked_extra(self, rows):
        """Text between 'Selected 3 of 9 families' and the target count."""
        return u""

    def _run_options(self):
        return {}

    def _worth_listing(self, result):
        return result.status != "ok"

    def _source_loaded(self):
        pass

    def _items_changed(self):
        """Ticks or IN TARGET changed outside the grid's own click."""

    # ── data ─────────────────────────────────────────────────────────────────
    def __init__(self, projects, active):
        T3WPFWindow.__init__(self, self.XAML_FILE)
        self._rows = []
        self._sort_member, self._sort_desc = "name", False
        self.dg_items.Sorting += self._header_sorting
        self._loading = True
        for label in (u"All " + self.MANY, SHOW_NEW, SHOW_EXISTING):
            self.cmb_show.Items.Add(label)
        self.cmb_show.SelectedIndex = 0
        self._sources = TransferSources(
            self, self.cmb_source, self.chk_include_links, self.pnl_targets,
            self.txt_targets_empty, lambda: projects, active, self.ENGINE.target_index,
            self._load_source, self._targets_changed)
        self._loading = False
        self._sources.start()

    def _load_source(self):
        doc = self._sources.doc
        self._loading = True
        try:
            self._rows = self._collect_rows(doc) if doc is not None else []
            kinds = sorted(set(getattr(r, self.KIND) for r in self._rows), key=lambda k: k.lower())
            self.cmb_kind.Items.Clear()
            for kind in [self.ALL_KINDS] + kinds:
                self.cmb_kind.Items.Add(kind)
            self.cmb_kind.SelectedIndex = 0
        finally:
            self._loading = False

        if doc is None and self._sources.with_links:
            text = (u"No Revit link is loaded in the open projects. Load one "
                    u"(Insert > Link Revit) or open the project to copy from.")
        elif doc is None:
            text = (u"Only one project is open. Tick 'Include Revit links' to copy "
                    u"from a model linked into it, or open the project to copy from.")
        elif not self._rows:
            text = self.NONE_IN_SOURCE.format(doc.Title) + u" Choose another project or link."
        else:
            text = u"No {} match. Clear the search or choose another {}.".format(
                self.MANY, self.OTHER_KIND)
        self.txt_items_empty.Text = text
        self._source_loaded()
        self._targets_changed()

    def _targets_changed(self):
        indexes = self._sources.indexes()
        for row in self._rows:
            self._present(row, indexes)
        self._apply_filters()
        self._items_changed()

    # ── view ─────────────────────────────────────────────────────────────────
    def _apply_filters(self):
        if self._loading:
            return
        text = (self.txt_search.Text or u"").strip().lower()
        kind = str(self.cmb_kind.SelectedItem or self.ALL_KINDS)
        show = str(self.cmb_show.SelectedItem or "")
        visible = []
        for row in self._rows:
            row_kind = getattr(row, self.KIND)
            if text and text not in row.name.lower() and text not in row_kind.lower():
                continue
            if kind != self.ALL_KINDS and row_kind != kind:
                continue
            if show == SHOW_NEW and not row.missing_in_target:
                continue
            if show == SHOW_EXISTING and not row.exists_in_target:
                continue
            visible.append(row)
        self.dg_items.ItemsSource = to_items_source(self._sorted(visible))
        self._refresh_summary()

    def _sorted(self, rows):
        """Rows in the order of the chosen column; equal ones by name, then kind."""
        rows = sorted(rows, key=lambda r: (natural_sort_key(r.name),
                                           natural_sort_key(getattr(r, self.KIND))))
        # Second pass is stable (also with reverse), so ties keep the name order.
        return sorted(rows, key=lambda r: natural_sort_key(getattr(r, self._sort_member)),
                      reverse=self._sort_desc)

    def _header_sorting(self, sender, args):
        """Header click. The choice is kept, so a search, filter or target change
        does not lose it as WPF's own sort does (and that one compares PyObjects)."""
        args.Handled = True
        member = args.Column.SortMemberPath     # a text column: its binding path
        if not member:
            return
        self._sort_desc = member == self._sort_member and not self._sort_desc
        self._sort_member = member
        self._apply_filters()

    def _refresh_summary(self):
        self.sync_header_checkbox(self.chk_all_dg_items, self.dg_items, "is_selected")
        picked = [r for r in self._rows if r._selected]
        targets = self._sources.targets
        if self._sources.doc is None:
            text = u"Choose a project or link to copy from."
        elif not targets.candidates:
            text = u"Open the target project in this Revit session to transfer {} into it.".format(
                self.MANY)
        elif not targets.checked:
            text = u"Tick at least one project under TO PROJECTS."
        else:
            text = u"Selected {} of {}{} · {}".format(
                len(picked), plural(len(self._rows), self.ONE, self.MANY),
                self._picked_extra(picked), plural(len(targets.checked), "target project"))
        self.status_text.Text = text
        self.btn_transfer.Content = (u"Transfer {}".format(plural(len(picked), self.ONE, self.MANY))
                                     if picked else u"Transfer")
        self.btn_transfer.IsEnabled = bool(picked and targets.checked and self._sources.doc)

    # ── handlers ─────────────────────────────────────────────────────────────
    def filter_changed(self, sender, args):
        self._apply_filters()

    def item_check_clicked(self, sender, args):
        # T3WPFWindow already wrote the tick into the row (checkbox bridge).
        self._refresh_summary()
        self._items_changed()

    def select_all_dg_items_clicked(self, sender, args):
        self.toggle_all_rows(self.dg_items, "is_selected", sender.IsChecked)
        self._refresh_summary()
        self._items_changed()

    def transfer_clicked(self, sender, args):
        source = self._sources.doc
        targets = list(self._sources.targets.checked)
        picked = [r for r in self._rows if r._selected]
        if source is None or not targets or not picked:     # Enter on the default button
            self._refresh_summary()
            return
        read_only = [u"'{}'".format(d.Title) for d in targets if d.IsReadOnly]
        if read_only:
            one = len(read_only) == 1
            show_warning(u"{} {} read-only, so nothing can be copied into {}.".format(
                             u", ".join(read_only), u"is" if one else u"are", u"it" if one else u"them"),
                         title=self.TITLE, owner=self,
                         details=(u"Untick it under TO PROJECTS, or open an editable copy "
                                  u"of the project and try again."))
            return

        plans = [(d, self._plan(picked, index))
                 for d, index in zip(targets, self._sources.indexes())]
        todo = [a for _, actions in plans for a in actions if a.kind != dt.SKIP_KIND]
        if not todo:
            show_info(u"Nothing to transfer: every selected {} is skipped.".format(self.ONE),
                      title=self.TITLE, owner=self,
                      details=u"\n".join(
                          u"'{}' · {} — {}".format(d.Title, getattr(a, self.ITEM).name, a.reason)
                          for d, actions in plans for a in actions))
            return
        if not self._confirm_run(source, plans, todo):
            return

        self.begin_progress(len(todo), disable=[
            self.btn_transfer, self.cmb_source, self.chk_include_links, self.pnl_targets,
            self.dg_items])

        def step(index, total, label):
            return self.step_progress(index, u"Transferring {} / {} · {}".format(index, total, label))

        try:
            outcome = self.ENGINE.execute_plans(source, plans, step=step, **self._run_options())
        except Exception as exc:
            self.end_progress()
            show_error(u"The transfer failed and nothing was changed.",
                       title=self.TITLE, details=dt.error_text(exc), owner=self)
            self._refresh_summary()
            return
        self.end_progress()
        # The targets changed: read them again so IN TARGET is current.
        self._sources.forget(targets)
        self._targets_changed()
        self.status_text.Text = self._report(outcome)

    def _confirm_run(self, source, plans, todo):
        replaces = any(a.kind == self.ENGINE.OVERWRITE_KIND for a in todo)
        lines = [u"'{}': {}".format(d.Title, u" · ".join(self._plan_parts(actions)))
                 for d, actions in plans]
        if replaces:
            lines.append(self.REPLACE_NOTE)
        lines += [u"", u"The transfer is one undo step in each target project."]
        if len(plans) == 1:
            types = sum(len(getattr(a, "types", ())) for a in todo)
            question = u"Transfer {} from '{}' to '{}'?".format(
                self._amount(len(todo), types), source.Title, plans[0][0].Title)
            ok_text = u"Transfer {}".format(plural(len(todo), self.ONE, self.MANY))
        else:
            # The same item may go into several projects: count it once here,
            # the per-project lines carry the detail.
            items = set(id(getattr(a, self.ITEM)) for a in todo)
            question = u"Transfer {} from '{}' to {}?".format(
                plural(len(items), self.ONE, self.MANY), source.Title, plural(len(plans), "project"))
            ok_text = u"Transfer to {}".format(plural(len(plans), "project"))
        return confirm(question, title=self.TITLE, ok_text=ok_text, danger=replaces,
                       details=u"\n".join(lines), owner=self)

    def _report(self, outcome):
        """Show what happened; returns the sentence for the status line."""
        ok = types = skipped = failed = 0
        broken, details = [], []
        for doc, results, error in outcome:
            if error is not None:
                broken.append(doc.Title)
                details.append(u"'{}': failed, nothing was changed — {}".format(doc.Title, error))
                continue
            tally = self.ENGINE.summarize(results)
            ok += tally["ok"]
            types += tally.get("types", 0)
            skipped += tally["skipped"]
            failed += tally["failed"]
            indent = u""
            if len(outcome) > 1:
                details.append(u"'{}': {}".format(
                    doc.Title, self._amount(tally["ok"], tally.get("types", 0))))
                indent = u"  "
            details.extend(u"{}{:<8} {} — {}".format(indent, r.status, getattr(r, self.ITEM), r.detail)
                           for r in results if self._worth_listing(r))

        if len(broken) == len(outcome):
            message = u"The transfer failed and nothing was changed."
            show_error(message, title=self.TITLE, details=u"\n".join(details), owner=self)
            return message
        if len(outcome) == 1:
            message = u"Transferred {} to '{}'.".format(self._amount(ok, types), outcome[0][0].Title)
        else:
            message = u"Transferred {} in total to {}.".format(
                self._amount(ok, types), plural(len(outcome) - len(broken), "project"))
        extra = []
        if skipped:
            extra.append(u"{} skipped".format(skipped))
        if failed:
            extra.append(u"{} failed".format(failed))
        if broken:
            extra.append(u"{} rolled back".format(plural(len(broken), "project")))
        if extra:
            message += u" " + u" · ".join(extra) + u"."
        if ok:
            details += [u"", u"To undo, switch to each target project and press Ctrl+Z once."]
        show = show_warning if failed or broken else show_info
        show(message, title=self.TITLE, details=u"\n".join(details).strip(), owner=self)
        return message

    # ── window chrome ────────────────────────────────────────────────────────
    def minimize_button_clicked(self, sender, args):
        self.WindowState = System.Windows.WindowState.Minimized

    def maximize_button_clicked(self, sender, args):
        if self.WindowState == System.Windows.WindowState.Maximized:
            self.WindowState = System.Windows.WindowState.Normal
        else:
            self.WindowState = System.Windows.WindowState.Maximized

    def close_button_clicked(self, sender, args):
        self.Close()


def open_transfer(window_class, doc=None):
    """Entry point of a ribbon button: check there is something to copy, then open."""
    from Snippets._host import resolve_doc
    title, many = window_class.TITLE, window_class.MANY
    doc, error = resolve_doc(doc)
    if doc is None:
        show_warning(error, title=title)
        return
    projects = dt.open_projects(doc.Application)
    if not projects:
        show_info(u"Open the project the {} should be copied into, then run {} again.".format(
            many, title), title=title)
        return
    if not dt.usable_sources(dt.list_sources(projects), projects):
        show_info(u"There is nothing to copy {} from.".format(many), title=title,
                  details=(u"{} copies from a second open project, or from a Revit link loaded in "
                           u"this project. Load a link (Insert > Link Revit) or open the other "
                           u"project, then run it again.".format(title)))
        return
    window_class(projects, doc).ShowDialog()
