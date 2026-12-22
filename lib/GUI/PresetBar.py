# -*- coding: utf-8 -*-
"""The preset row of a tool: combo `cb_preset`, buttons `btn_preset_save` and
`btn_preset_delete`. Built-in presets come first and are read-only.

The window keeps one bar and forwards its three events to it; the file format stays
with the tool (`load` / `save`). Test: dev/test_preset_bar.py.
"""
from GUI.T3Dialog import ask_for_string, confirm
from GUI.WPF_Base import to_items_source


class PresetBar(object):
    def __init__(self, window, builtins, load, save, read, apply, path, what):
        """builtins  [(name, values)], the first is the default
        load()    -> ({name: values}, last name or None, [warnings])
        save(presets, last) -> error text or None
        read()    -> (values, None), or (None, why the form cannot be saved)
        apply(values)  write the values into the form
        what      what a preset holds, for the name prompt
        The window must have `_set_status(text, severity)`."""
        self.window, self.builtins = window, list(builtins)
        self._load, self._save, self._read, self._apply = load, save, read, apply
        self.path, self.what = path, what
        self.presets, self.names = {}, []
        self._filling = False

    @property
    def default(self):
        return self.builtins[0][0]

    @property
    def current(self):
        index = self.window.cb_preset.SelectedIndex
        return self.names[index] if 0 <= index < len(self.names) else self.default

    def is_builtin(self, name):
        return name in [n for n, _values in self.builtins]

    def load(self):
        """Read the file, fill the combo and apply the last used preset."""
        self.presets, last, warnings = self._load()
        self._fill(last)
        self._apply(self.values(self.current))
        for warning in warnings:
            self.window._set_status(warning, "Warning")

    def values(self, name):
        found = dict(self.builtins).get(name) or self.presets.get(name)
        return found if found is not None else self.builtins[0][1]

    def update_delete(self):
        self.window.btn_preset_delete.IsEnabled = not self.is_builtin(self.current)

    def _fill(self, select):
        self.names = [n for n, _values in self.builtins] + sorted(
            n for n in self.presets if not self.is_builtin(n))
        self._filling = True
        try:
            combo = self.window.cb_preset
            combo.ItemsSource = to_items_source(list(self.names))
            combo.SelectedIndex = self.names.index(select) if select in self.names else 0
        finally:
            self._filling = False
        self.update_delete()

    def changed(self):
        """Apply the picked preset; False while the combo is being filled."""
        if self._filling:
            return False
        self._apply(self.values(self.current))
        self.update_delete()
        return True

    def save_clicked(self):
        status = self.window._set_status
        values, problem = self._read()
        if values is None:
            status(u"Not saved: " + problem, "Danger")
            return
        name = ask_for_string(u"Preset name (saves %s):" % self.what,
                              default=u"My preset" if self.is_builtin(self.current) else self.current,
                              title="Save preset", owner=self.window)
        name = (name or u"").strip()
        if not name:
            return
        if self.is_builtin(name):
            status(u'"%s" is a built-in preset. Save under another name.' % name, "Warning")
            return
        if name in self.presets and not confirm(
                u'Replace the preset "%s"?' % name, title="Save preset",
                ok_text="Replace preset", owner=self.window):
            return
        presets = dict(self.presets)
        presets[name] = values
        if self._write(presets, name, u"saved"):
            status(u'Saved preset "%s".' % name, "Success")

    def delete_clicked(self):
        """The deleted name, with the default preset applied; None when nothing changed.
        The window reports it, after refreshing what depends on the form."""
        name = self.current
        if self.is_builtin(name):
            self.window._set_status(u'"%s" is built in and cannot be deleted.' % name, "Warning")
            return None
        if not confirm(u'Delete the preset "%s"?' % name, title="Delete preset",
                       ok_text="Delete preset", danger=True, owner=self.window,
                       details="Only the saved values are removed. The model does not change."):
            return None
        presets = dict(self.presets)
        presets.pop(name, None)
        if not self._write(presets, self.default, u"deleted"):
            return None
        self._apply(self.values(self.default))
        return name

    def _write(self, presets, select, done):
        """The list on screen changes only when the file did."""
        error = self._save(presets, select)
        if error:
            self.window._set_status(u"Preset not %s: %s. Check that %s is writable."
                                    % (done, error, self.path), "Danger")
            return False
        self.presets = presets
        self._fill(select)
        return True
