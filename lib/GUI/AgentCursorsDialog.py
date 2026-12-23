# -*- coding: utf-8 -*-
"""Settings > Agent Cursors window: the on/off switch and the few choices that are left
(owner, 2026-12-23: the rest is always on). Laid out like BatchOut's Format page (owner,
2026-11-19): a card with a sunken header.

No Revit API and no settings I/O here: the button script passes the current values and
core.agent_cursors.usable in and saves what ask() returns. Checkboxes are found by name,
`opt_<option>` in Tools/AgentCursorsSettings.xaml; an option without one is kept as it
was. Test: lite_guard/test_agent_cursors_overlay.py (on a fake WPF).
"""

import os

try:
    from GUI.WPF_Base import T3WPFWindow as _Window
except Exception:           # no WPF (tests, a broken engine): ask() falls back
    _Window = object

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'AgentCursorsSettings.xaml')


class AgentCursorsSettingsWindow(_Window):
    """result: None on Cancel / X, else {'enabled': bool, option: bool, ...}."""

    def __init__(self, enabled, options, usable, open_studio):
        _Window.__init__(self, _XAML)
        self.result = None
        self._setup(enabled, options, usable, open_studio)

    def _setup(self, enabled, options, usable, open_studio):
        """enabled = the feature is on now (the button then says Save); options =
        {name: bool}; usable(name, options) = the option does something now."""
        self._usable, self._open_studio = usable, open_studio
        self._options = dict(options)
        self._boxes = {}
        for name, value in self._options.items():
            box = getattr(self, 'opt_' + name, None)
            if box is not None:
                box.IsChecked = bool(value)
                self._boxes[name] = box
        self.chk_enabled.IsChecked = True       # opened to turn it on, or it is on
        self.btn_ok.Content = 'Save' if enabled else 'Turn On'
        self._sync()

    def _sync(self):
        """Grey out what cannot act. A greyed box keeps its tick."""
        on = bool(self.chk_enabled.IsChecked)
        ticks = self._ticks()
        for name, box in self._boxes.items():
            box.IsEnabled = on and self._usable(name, ticks)
        try:                                    # BatchOut: the card of a ticked format is inked
            self.card_options.BorderBrush = self.FindResource('T3.Ink' if on else 'T3.Border')
        except Exception:
            pass

    def _ticks(self):
        out = dict(self._options)
        out.update((name, bool(box.IsChecked)) for name, box in self._boxes.items())
        return out

    def values(self):
        return dict(self._ticks(), enabled=bool(self.chk_enabled.IsChecked))

    # ── handlers (AgentCursorsSettings.xaml) ────────────────────────────────

    def option_clicked(self, sender, e):
        self._sync()

    def open_studio_clicked(self, sender, e):
        try:
            self._open_studio()
            text = 'Agent Studio opens in your browser.'
        except Exception as ex:
            text = 'Agent Studio did not start: {}. Open MCP Control > Agents and try there.'.format(ex)
        self.studio_status.Text = text

    def ok_clicked(self, sender, e):
        self.result = self.values()
        self.Close()

    def cancel_clicked(self, sender, e):
        self.result = None
        self.Close()


def ask(enabled, options, usable, open_studio):
    """Show the window. {'enabled': bool, option: bool, ...} on Turn On / Save; None on
    Cancel. Raises when the window cannot be built: the caller falls back to the plain
    checkbox dialog."""
    window = AgentCursorsSettingsWindow(enabled, options, usable, open_studio)
    window.ShowDialog()
    return window.result
