# -*- coding: utf-8 -*-
"""Every tool shows progress through T3WPFWindow's begin / step / end_progress.

A private bar never pumped the dispatcher (the window looked frozen) and had no
Stop button: PDF Import, ManaPara, Batch Link, Group Manager (2026-12-22).
"""
import glob
import io
import os
import re
import unittest

GUI = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "lib", "GUI")
# XAML -> why it drives a bar itself
EXEMPT = {
    "ExportManager.xaml": "BatchOut wizard page, see .claude/CLAUDE.md (no pause / re-queue)",
    "T3LabAssistant.xaml": "chat loading bar in the dock pane",
}
METERS = {("RebarCheck.xaml", "meter_ok")}      # a share, not a running task


def read(path):
    with io.open(path, encoding="utf-8") as fh:
        return fh.read()


class ProgressPanels(unittest.TestCase):
    def test_no_window_moves_its_own_bar(self):
        code = {os.path.basename(p): read(p) for p in glob.glob(os.path.join(GUI, "*.py"))}
        seen = 0
        for path in sorted(glob.glob(os.path.join(GUI, "Tools", "*.xaml"))):
            name = os.path.basename(path)
            if name in EXEMPT:
                continue
            for bar in re.findall(r'<ProgressBar[^>]*?x:Name="(\w+)"', read(path)):
                if (name, bar) in METERS:
                    continue
                seen += 1
                for py, src in code.items():
                    if name in src:
                        self.assertNotRegex(src, r"\bself\.%s\.(Value|Visibility) *=" % bar,
                                            "%s moves %s of %s" % (py, bar, name))
        self.assertGreater(seen, 15)


if __name__ == "__main__":
    unittest.main()
