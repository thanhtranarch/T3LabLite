# -*- coding: utf-8 -*-
"""Ribbon Tabs: show or hide ribbon tabs, and give them short names.

Everything goes through one Apply button. Revit rebuilds the ribbon at every
start, so tab titles and visibility last until Revit closes; the short names are
kept. Rows are DataRowViews (real .NET values), so cells bind directly.
Test: lite_guard/test_ribbon_names.py.
"""

import os
from GUI.WPF_Base import T3WPFWindow
from ribbon_memory import tab_names
import clr
clr.AddReference("System.Data")
from System import Boolean as System_Boolean
from System import String as System_String
from System import DBNull
from System.Data import DataTable
from System.Windows import WindowState

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'RibbonTabs.xaml')

# Revit shows and hides these itself, and pyRevit holds the button that brings a
# tab back: they can be renamed here, not hidden.
KEEP_VISIBLE = frozenset((
    "Architecture", "Structure", "Steel", "Precast", "Systems", "Insert", "Annotate",
    "Analyze", "Massing & Site", "Collaborate", "View", "Manage", "Add-Ins", "Modify",
    "Create", "In-Place Model", "In-Place Mass", "Zone", "Family Editor", "pyRevit", "MEOS"))


# T3Lab's own tab holds this very button: hidden, only a Revit restart undoes it.
OWN_TABS = frozenset(tab_names())


def can_hide(tab, full):
    """False for T3Lab's tab and Revit's own, contextual ones ('Modify | Walls') included."""
    return full not in KEEP_VISIBLE and full not in OWN_TABS and not getattr(tab, "IsContextualTab", False)


def like_pattern(text):
    """`text` as a DataView LIKE pattern: its wildcards and quotes are literal."""
    out = "".join("[{}]".format(c) if c in "[]%*" else c for c in text)
    return "CurrentName LIKE '%{0}%' OR ShortName LIKE '%{0}%'".format(out.replace("'", "''"))


class RibbonTabsWindow(T3WPFWindow):
    def __init__(self, live_tabs, short_map, originals, default_map, on_save_callback,
                 on_state_callback, on_originals_callback):
        T3WPFWindow.__init__(self, _XAML)

        self.live_tabs = list(live_tabs)
        self.short_map = dict(short_map)
        self.originals = dict(originals)
        self.default_map = default_map

        self.on_save_callback = on_save_callback
        self.on_state_callback = on_state_callback
        self.on_originals_callback = on_originals_callback
        self.message = None
        self._snapshot_identities()

        self.table = DataTable("tabs")
        self.table.Columns.Add("Visible", System_Boolean)
        self.table.Columns.Add("CanHide", System_Boolean)
        self.table.Columns.Add("CurrentName", System_String)
        self.table.Columns.Add("ShortName", System_String)
        self._build_rows()
        self.Grid.ItemsSource = self.table.DefaultView

        # A shortened tab on the ribbon: keep short names, or Apply would undo them.
        short = any(str(tab.Title) != full for tab, full in self._tab_identities)
        (self.chip_short if short else self.chip_full).IsChecked = True

        self.BtnApply.Click += self._on_apply
        self.BtnReset.Click += self._on_reset
        if self._identity_errors or self._identity_warnings:
            self._say(" ".join(self._identity_errors + self._identity_warnings))

    def minimize_button_clicked(self, sender, e):
        self.WindowState = WindowState.Minimized

    def maximize_button_clicked(self, sender, e):
        if self.WindowState == WindowState.Maximized:
            self.WindowState = WindowState.Normal
            self.btn_maximize.ToolTip = "Maximize"
        else:
            self.WindowState = WindowState.Maximized
            self.btn_maximize.ToolTip = "Restore"

    def close_button_clicked(self, sender, e):
        self.Close()

    def _snapshot_identities(self):
        """Resolve once, before the editable alias map or live titles can change."""
        stored = self.originals.get("__tab_ids__", {})
        identities = dict(stored) if isinstance(stored, dict) else {}
        self._tab_identities = []
        self._identity_errors = []
        self._identity_warnings = []
        self._originals_dirty = False
        tab_ids = []
        for tab in self.live_tabs:
            try:
                tab_id = str(tab.Id).strip() if tab.Id is not None else ""
            except Exception:
                tab_id = ""
            tab_ids.append(tab_id)

        for tab, tab_id in zip(self.live_tabs, tab_ids):
            try:
                title = str(tab.Title)
            except Exception as exc:
                self._identity_errors.append("Cannot read a ribbon tab title: {}.".format(exc))
                continue
            if tab_id and tab_ids.count(tab_id) > 1:
                self._identity_errors.append("Duplicate tab ID for '{}'; no title change will be made.".format(title))
                continue
            full = identities.get(tab_id) if tab_id else None
            if not isinstance(full, str) or not full:
                candidates = {name for name, alias in self.short_map.items() if alias == title}
                if title in self.short_map or self.originals.get(title) == title:
                    candidates.add(title)
                if len(candidates) > 1:
                    self._identity_errors.append(
                        "Ambiguous title '{}': {}. Restore its full title and reopen this tool.".format(
                            title, ", ".join(sorted(candidates))))
                    continue
                full = next(iter(candidates)) if candidates else title
            self._tab_identities.append((tab, full))
            if tab_id:
                if identities.get(tab_id) != full:
                    identities[tab_id] = full
                    self._originals_dirty = True
            else:
                self._identity_warnings.append(
                    "Tab '{}' has no stable ID; its identity is available only in this session.".format(title))
            if self.originals.get(full) != full:
                self.originals[full] = full
                self._originals_dirty = True
        self.originals["__tab_ids__"] = identities

    def _build_rows(self):
        self._hideable = {}             # full name -> tabs this window may hide
        shown = {}
        for tab, full in self._tab_identities:
            shown[full] = shown.get(full, False) or bool(tab.IsVisible)
            self._hideable.setdefault(full, [])
            if can_hide(tab, full):
                self._hideable[full].append(tab)
        for full, tabs in self._hideable.items():
            self.table.Rows.Add(shown[full], bool(tabs), full, self.short_map.get(full, full))

    def _collect_visible_from_grid(self):
        return dict((self._cell(row, "CurrentName"), bool(row["Visible"]))
                    for row in self.table.Rows)

    def _collect_map_from_grid(self):
        m = {}
        for row in self.table.Rows:
            full = self._cell(row, "CurrentName")
            short = self._cell(row, "ShortName").strip()
            if not short:
                short = full
            m[full] = short
        return m

    @staticmethod
    def _cell(row, col):
        try:
            val = row[col]
        except Exception:
            return u""
        if val is None or val == DBNull.Value:
            return u""
        return str(val)

    def _commit_grid(self):
        try:
            if not self.Grid.CommitEdit() or not self.Grid.CommitEdit():
                self._say("Finish correcting the current cell before applying.")
                return False
            return True
        except Exception as exc:
            self._say("Could not finish editing the current cell: {}.".format(exc))
            return False

    @staticmethod
    def _persist(callback, value, label):
        if callback is None:
            return False, "{} was not saved: no save callback is available.".format(label)
        try:
            if callback(value):
                return True, ""
            return False, "{} was not saved. Check write access and retry.".format(label)
        except Exception as exc:
            return False, "{} was not saved: {}.".format(label, exc)

    def _ensure_originals_saved(self):
        if not self._originals_dirty:
            return True
        ok, error = self._persist(self.on_originals_callback, self.originals, "Original tab identities")
        if not ok:
            self._say(error + " No title changes were attempted.")
            return False
        self._originals_dirty = False
        return True

    def _candidate_map(self):
        candidate = dict(self.short_map)
        candidate.update(self._collect_map_from_grid())
        aliases = {}
        for full, alias in candidate.items():
            if alias in aliases and aliases[alias] != full:
                self._say("Short name '{}' is shared by '{}' and '{}'. Use distinct names before applying.".format(
                    alias, aliases[alias], full))
                return None
            aliases[alias] = full
        return candidate

    def _apply_titles(self, names):
        changed = unchanged = 0
        failures = list(self._identity_errors)
        for tab, full in self._tab_identities:
            target = names.get(full, full)
            try:
                if tab.Title == target:
                    unchanged += 1
                else:
                    tab.Title = target
                    if tab.Title != target:
                        raise RuntimeError("the ribbon did not accept the new title")
                    changed += 1
            except Exception as exc:
                failures.append("Tab '{}': {}.".format(full, exc))
        return changed, unchanged, failures

    def _apply_visibility(self, visible):
        """Show / hide the tabs this window may hide: (shown, hidden, failures)."""
        shown = hidden = 0
        failures = []
        for full, tabs in self._hideable.items():
            wanted = visible.get(full, True)
            for tab in tabs:
                try:
                    if bool(tab.IsVisible) == wanted:
                        continue
                    tab.IsVisible = wanted
                    if wanted:
                        shown += 1
                    else:
                        hidden += 1
                except Exception as exc:
                    failures.append("Tab '{}': {}.".format(full, exc))
        return shown, hidden, failures

    def _on_apply(self, sender, args):
        if not self._commit_grid():
            return
        short = bool(self.chip_short.IsChecked)
        candidate = self._candidate_map()
        duplicate = self.message if candidate is None else ""
        # Full names never depend on the short ones: a clash must not block a restore.
        if (candidate is None and short) or not self._ensure_originals_saved():
            return
        renamed, _unchanged, failures = self._apply_titles(candidate if short else {})
        shown, hidden, not_switched = self._apply_visibility(self._collect_visible_from_grid())
        if candidate is None:
            map_ok, map_error = True, duplicate + " Short names were not saved."
        else:
            map_ok, map_error = self._persist(self.on_save_callback, candidate, "Short-name map")
        if map_ok and candidate is not None:
            self.short_map = candidate
        state = "mixed" if failures or not map_ok else ("short" if short else "full")
        _state_ok, state_error = self._persist(self.on_state_callback, state, "Ribbon state")
        failures += not_switched
        report = "{} renamed · {} shown · {} hidden · {} failed or unresolved.".format(
            renamed, shown, hidden, len(failures))
        self._say(" ".join([report, map_error] + failures + [state_error]
                           + self._identity_warnings).strip())

    def _on_reset(self, sender, args):
        if not self._commit_grid():
            return
        for row in self.table.Rows:
            full = self._cell(row, "CurrentName")
            row["ShortName"] = self.default_map.get(full, full)
        self._say("Short names reset to defaults. Click Apply to use them.")

    def search_changed(self, sender, args):
        text = (self.txt_search.Text or "").strip()
        self.table.DefaultView.RowFilter = like_pattern(text) if text else ""

    def _say(self, text):
        self.message = text
        self.status_text.Text = text
        self.status_text.ToolTip = text


def show_ribbon_tabs_dialog(live_tabs, short_map, originals, default_map, on_save_callback,
                            on_state_callback, on_originals_callback):
    """Open the window; returns it."""
    dlg = RibbonTabsWindow(live_tabs, short_map, originals, default_map, on_save_callback,
                           on_state_callback, on_originals_callback)
    dlg.ShowDialog()
    return dlg
