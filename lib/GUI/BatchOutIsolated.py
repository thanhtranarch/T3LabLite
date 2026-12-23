# -*- coding: utf-8 -*-
"""BatchOut's protected export (PDF, DWG, DGN): the window side of the second Revit.

prepare() runs in the Revit API context: it reads the model, copies its last saved
file and writes the job. From start() on, everything happens on a DispatcherTimer
without one Revit API call, so the user can go on working and a crash of the second
Revit is only a state change here.
Engine: Services/batchout_supervisor.py. Design: docs/batchout-pdf.md.
Test: lite_guard/test_batchout_isolated.py.
"""
import os
import time

from GUI.T3Dialog import choose
from Services import batchout_delivery, batchout_job as job, batchout_snapshot, batchout_supervisor
from Snippets._compat import eid_value

IN_SESSION = "Export in This Session"
CANCEL = "Cancel"


def ask_for_fatal(window, names):
    """Offer the second Revit for sheets that crashed this one before."""
    return choose(
        "Exporting these sheets crashed Revit before:\n  {}\n\nExport in a second Revit? "
        "If a sheet crashes there, this session and your work are not affected.".format(
            "\n  ".join(names[:15])),
        ["Use Second Revit", "Continue in This Session"],
        title="Protect this Revit session", owner=window) == "Use Second Revit"


def _in_session_instead(window, reason):
    """'session' or 'cancel' after the protected export cannot run."""
    answer = choose("{}\n\nExport in this session instead?".format(reason), [IN_SESSION, CANCEL],
                    title="Protected export not possible", owner=window)
    return 'session' if answer == IN_SESSION else 'cancel'


def _unit(manifest):
    return "sheets" if len(set(r['format'] for r in manifest['items'])) == 1 else "files"


def build_items(window, items, formats):
    """(manifest rows, {index: item}); everything the second Revit cannot ask the window.
    `items` in page order, one row per item and format."""
    rows, by_index = [], {}
    for fmt in formats:
        ext = '.' + fmt.lower()
        for item in items:
            element, name = window._element_of(item)
            if element is None:
                continue
            stem = window._export_name(item)
            if stem.lower().endswith(ext):
                stem = stem[:-4]
            row = {'index': len(rows), 'key': str(element.UniqueId), 'number': str(name),
                   'name': str(getattr(item, 'SheetName', '') or ''),
                   'kind': 'sheet' if hasattr(item, 'Sheet') else 'view',
                   'format': ext[1:], 'stem': stem, 'has_viewports': None}
            if fmt == "PDF":
                paper, orientation = window._pdf24_paper_for(item)
                row.update(paper=None if paper == "Use Sheet Size" else paper,
                           orientation=orientation,
                           zoom='fit' if window.pdf_fit_to_page.IsChecked else 100,
                           has_viewports=window._pdf_has_content(item))
            by_index[row['index']] = item
            rows.append(row)
    return rows, by_index


def cad_settings(window):
    """The DWG card, in the keys of sheet_export.cad_options."""
    setup = window.cad_export_setup.SelectedItem if window.cad_export_setup.SelectedIndex > 0 else None
    tag = getattr(setup, 'Tag', None)
    version = window.dwg_version.SelectedItem
    return {'export_setup': str(tag.Name) if tag else None,
            'dwg_version': str(version.Content) if version is not None else '',
            'match_display': bool(window.cad_match_revit_display.IsChecked),
            'views_on_sheets': bool(window.cad_export_views_on_sheets.IsChecked),
            'links_external': bool(window.cad_export_links_as_external.IsChecked),
            'skip_images': bool(window.cad_skip_image_references.IsChecked)}


def prepare(window, items, folders):
    """'session', 'cancel', or an IsolatedExport ready to start. `items`: page order;
    `folders`: {format: output folder}."""
    launcher = batchout_supervisor.Launcher()
    busy = batchout_supervisor.other_job(launcher=launcher)
    if busy:
        return _in_session_instead(window, "Another protected export is still running on this "
                                           "computer.")
    problem = batchout_supervisor.ram_problem(launcher)
    if problem:
        return _in_session_instead(window, problem)
    folder_made = None
    try:
        info = batchout_snapshot.doc_info(window.doc)
        source, problem = batchout_snapshot.source_file(
            info, batchout_snapshot.cloud_cache_roots(window.doc.Application.VersionNumber))
        if source is None:
            return _in_session_instead(
                window, "The protected export needs a saved copy of the model, but {}.".format(problem))
        if info['modified']:
            saved = time.strftime("%d %b %H:%M", time.localtime(os.path.getmtime(source)))
            answer = choose(
                "This model has changes that are not saved. The protected export uses the last "
                "saved version (saved {}).\n\nTo include your changes safely, save in Revit and "
                "press Export again.".format(saved),
                ["Export Saved Version", "Export Everything in This Session", CANCEL],
                title="Unsaved changes", owner=window)
            if answer == "Export Everything in This Session":
                return 'session'
            if answer != "Export Saved Version":
                return 'cancel'
        rows, by_index = build_items(window, items, folders)
        if not rows:
            return 'session'            # its loop names every unreadable row
        combined = window._combined_stem(items) \
            if "PDF" in folders and window.combine_pdf.IsChecked else None
        for row in rows:
            if combined is None or row['format'] != 'pdf':
                row['stem'] = window._reserve_filename(
                    folders[row['format'].upper()], row['stem'], '.' + row['format'])
        manifest = {
            'items': rows, 'doc': info, 'cad': cad_settings(window),
            'pdf': {'hide_ref_planes': bool(window.pdf_hide_ref_planes.IsChecked),
                    'hide_scope_boxes': bool(window.pdf_hide_scope_boxes.IsChecked),
                    'hide_crop_boundaries': bool(window.pdf_hide_crop_boundaries.IsChecked),
                    'hide_unreferenced_tags': bool(window.pdf_hide_unreferenced_tags.IsChecked),
                    'view_links_blue': bool(window.pdf_view_links_blue.IsChecked)},
            'bad_ids': [eid_value(i) for i in window._bad_geometry_ids()],
            'bad_category_ids': [eid_value(i) for i in window._bad_geometry_category_ids()],
            'limits': {'max_crashes': job.MAX_CRASHES * len(folders)},
            'output': {'folder': window.output_folder.Text, 'folders': folders, 'combined': combined,
                       'optimise': bool(window.pdf_optimise.IsChecked)}}
        window._update_progress(0, "Preparing a copy of the model...")
        folder_made = job.create(manifest)
        info['snapshot'] = batchout_snapshot.copy(source, folder_made)
        job.update_manifest(folder_made, doc=info)
        return IsolatedExport(window, folder_made, by_index)
    except Exception as ex:
        if folder_made:
            job.archive(folder_made)
        return _in_session_instead(window, "The protected export could not start ({}).".format(ex))


class IsolatedExport(object):
    """One running job, as the window sees it."""

    def __init__(self, window, folder, items, supervisor=None, python=batchout_delivery.FIND):
        self.window, self.folder, self.items = window, folder, items
        self.supervisor = supervisor or batchout_supervisor.Supervisor(folder)
        self.manifest = self.supervisor.manifest
        self.rows = dict((r['index'], r) for r in self.manifest['items'])
        self.formats = []
        for row in self.manifest['items']:
            if row['format'].upper() not in self.formats:
                self.formats.append(row['format'].upper())
        self.deliveries = dict((fmt, self._delivery(fmt, python)) for fmt in self.formats)
        self.exported = dict((fmt, set()) for fmt in self.formats)
        self._here = {}                 # format -> DWG / DGN files made in this session
        self.started = False
        self._known = set()             # indexes already handed to the delivery
        self._timer = self._done = None
        self._busy = self._stopping = self._ending = False

    def _delivery(self, fmt, python):
        output = self.manifest['output']
        folder = output['folders'][fmt]
        if fmt != "PDF":
            return batchout_delivery.Delivery(folder, self.folder, python=None, ext='.' + fmt.lower())
        # Only the combined file is reserved here: single names are in the manifest.
        return batchout_delivery.Delivery(
            folder, self.folder, python=python, optimise=output['optimise'],
            reserve=lambda stem: self.window._reserve_filename(folder, stem, ".pdf"),
            combined=output['combined'])

    def _fmt(self, index):
        return self.rows[index]['format'].upper()

    def _indexes(self, fmt):
        return [i for i in sorted(self.rows) if self._fmt(i) == fmt]

    def _name(self, index):
        number = self.rows[index]['number']
        return number if self.formats == ["PDF"] else "{} ({})".format(number, self._fmt(index))

    def _lose(self, index, reason):
        fmt = self._fmt(index)
        self.deliveries[fmt].fail(index)
        self.window._note_failure(self.items[index], fmt, reason)

    # ─── life cycle ───

    def start(self, done):
        """`done(count)` runs once, when every file is in place."""
        from System import TimeSpan
        from System.Windows.Threading import DispatcherTimer
        self._done, self.started = done, True
        self._running_ui(True)
        self._timer = DispatcherTimer()
        self._timer.Interval = TimeSpan.FromSeconds(1)
        self._timer.Tick += self._on_tick
        self._timer.Start()
        self._on_tick(None, None)

    def discard(self):
        self.supervisor.close()

    def detach(self):
        """The window closes: the second Revit finishes alone, the job folder stays."""
        if self._timer is not None:
            self._timer.Stop()

    def stop(self):
        """First press: after the current sheet. Second: now."""
        if self._ending:
            return
        now, self._stopping = self._stopping, True
        self.supervisor.stop(now=now)
        self.window.stop_button.Content = "Stop Now"
        self.window.stop_button.ToolTip = "End the second Revit without waiting for the sheet."
        self.window.progress_text.Text = "Stopping..." if now else "Stopping after this sheet..."

    def _running_ui(self, running):
        from System.Windows import Visibility
        w = self.window
        w.stop_button.Content = "Stop"
        w.stop_button.ToolTip = "Stop after the current sheet. Files already exported are kept."
        w.stop_button.Visibility = Visibility.Visible if running else Visibility.Collapsed
        for name in ('next_button', 'back_button', 'nav_toggle_selection', 'nav_toggle_format',
                     'nav_toggle_queue'):
            getattr(w, name).IsEnabled = not running

    def _on_tick(self, sender, e):
        if self._busy:                  # a dialog of this tick is open
            return
        self._busy = True
        try:
            self.step()
        except Exception as ex:
            self._broke(ex)
        finally:
            self._busy = False

    def _broke(self, ex):
        """A bug here must not cost the files that are already exported."""
        problem = "The protected export stopped: {}".format(ex)
        if self._ending:
            self._finish(problem)
            return
        self.window._failed_items.append(problem)
        try:
            self.supervisor.stop(now=True)
            for index in self.rows:
                delivery = self.deliveries[self._fmt(index)]
                if index not in delivery.parts and index not in delivery.missing:
                    self._lose(index, "the export stopped")
        finally:
            self._end()

    # ─── one step ───

    def step(self):
        if self._ending:
            self._pump()
            if not any(d.pending for d in self.deliveries.values()):
                self._finish()
            return
        state = self.supervisor.tick()
        self._take(state)
        self._pump()
        phase = state['phase']
        if phase in ('starting', 'opening', 'exporting'):
            if not self._stopping:
                self._show(state)
        elif phase == 'gave_up':
            self._gave_up(state)
        elif phase == 'stopped':
            self._stopped(state)
        else:
            crashed = job.crashed_items(state)
            if not crashed or not self._offer_safe_mode(crashed):
                self._end()

    def _show(self, state):
        w = self.window
        w._overall_counter = getattr(w, '_overall_counter', 0)
        total = max(1, state['total'])
        w._update_progress(int((state['done'] + state['failed']) * 100.0 / total), state['message'])
        running = self.items.get(state['running'])
        if running is not None:
            fmt = self._fmt(state['running'])
            row = w._queue_row(running, fmt)
            if row is not None and row.Progress != 50:
                w.update_export_item_progress(running, fmt, 50, "Exporting...")

    def _take(self, state):
        """Hand new files to the delivery and show new failures."""
        for index, now in state['items'].items():
            if index in self._known or now['status'] not in ('done', 'failed'):
                continue
            item, row, fmt = self.items[index], self.rows[index], self._fmt(index)
            delivery = self.deliveries[fmt]
            if now['status'] == 'failed':
                if index not in delivery.missing:
                    self._lose(index, now['reason'])
                    if now['reason'] == job.CRASH_REASON:
                        self._remember_crash(row, now)
                continue
            self._known.add(index)
            if index in delivery.missing:               # Safe Mode brought it back
                delivery.missing.remove(index)
                self._forget_failure(item, fmt)
            rung = now['safe']
            lossy = rung in job.LOSSY_RUNGS
            queue_row = self.window._queue_row(item, fmt)
            if queue_row is not None:
                queue_row.Engine = "Second Revit"
                queue_row.ModelSource = "Last saved version"
                queue_row.SafeMode = rung or ''
            if rung:
                self.window._note_safe_mode(row['number'], fmt, rung, [rung])
            title = row['number'] if row['kind'] == 'view' else '{} - {}'.format(
                row['number'], row['name'])
            delivery.add(index, os.path.join(self.folder, now['file']),
                         row['stem'] + ('_INCOMPLETE' if lossy else ''),
                         title + (' [SAFE MODE]' if rung else ''), row['has_viewports'])
            self.window._overall_counter += 1

    def _pump(self):
        for fmt, delivery in self.deliveries.items():
            for event in delivery.pump():
                self.window._pdf_delivered(event, self.items[event['key']], self.exported[fmt], fmt)

    def _forget_failure(self, item, fmt):
        w, label = self.window, self.window._label_of(item)
        w._failed_items[:] = [t for t in w._failed_items
                              if not t.startswith("{} ({})".format(label, fmt))]
        w._failure_reasons.pop((str(label), fmt), None)
        w._set_row_reason(item, fmt, '')

    def _remember_crash(self, row, now):
        """In the crash history, so an export in this session warns about the sheet."""
        w = self.window
        level = job.SAFE_LADDER.index(now['rung']) if now['rung'] in job.SAFE_LADDER else None
        w._crash_history.append({
            'sheet': row['number'], 'format': row['format'].upper(),
            'doc': self.manifest['doc']['title'],
            'safe_level': level, 'safe_rung': now['rung'], 'engine': 'isolated',
            'time': time.strftime("%Y-%m-%d %H:%M:%S")})
        w._write_crash_history()
        self.supervisor.save_journal_tail()

    # ─── endings ───

    def _offer_safe_mode(self, crashed):
        names = ", ".join(self._name(i) for i in crashed[:15])
        answer = choose(
            "These sheets crash Revit's renderer: {}. Your Revit session was not affected."
            "\n\nSafe Mode simplifies them so Revit can draw them. The file may miss content and is "
            "labelled. Your model is not changed.".format(names),
            ["Export in Safe Mode", "Finish Without Them"],
            title="{} sheet(s) could not be exported".format(len(crashed)), owner=self.window)
        if answer != "Export in Safe Mode":
            return False
        self.supervisor.safe_mode(crashed)
        self._stopping = False
        self._running_ui(True)
        return True

    def _stopped(self, state):
        asked = state['problem'] == 'stopped by you'
        answer = choose(
            "{} {} of {} {} are exported.".format(
                "The export is stopped." if asked else "The export stopped: {}.".format(
                    state['problem']), state['done'], state['total'], _unit(self.manifest)),
            ["Continue Export", "Finish Now"], title="Export stopped", owner=self.window)
        if answer == "Continue Export":
            self.supervisor.resume()
            self._stopping = False
            self._running_ui(True)
            return
        for index, now in state['items'].items():
            if now['status'] not in ('done', 'failed'):
                self._lose(index, "the export was stopped")
        self._end()

    def _gave_up(self, state):
        left = [i for i, r in state['items'].items() if r['status'] not in ('done', 'failed')]
        answer = _in_session_instead(
            self.window, "The protected export cannot go on: {}.\n{} of {} {} are exported."
            .format(state['problem'], state['done'], state['total'], _unit(self.manifest)))
        self.supervisor.stop(now=True)
        if answer == 'session' and left:
            self._timer.Stop()
            if self.window._run_in_api_context(lambda: self._export_left_here(left)):
                return
            self._timer.Start()
        for index in left:
            self._lose(index, state['problem'])
        self._end()

    def _export_left_here(self, left):
        """The remaining sheets in the user's session, PDFs into the same delivery."""
        w, todo = self.window, list(left)
        lock = getattr(w, '_input_lock', None)
        try:
            w.IsEnabled = False
            w._isolated = None              # Safe Mode is about this session now
            asked = []
            for i in left:              # one item can wait for several formats
                if self.items[i] not in asked:
                    asked.append(self.items[i])
            w._ask_safe_mode(asked)
            w._isolated = self
            if lock is not None:
                lock.acquire()              # no lock: _flush_ui does not pump
            for fmt, delivery in self.deliveries.items():
                mine = [i for i in left if self._fmt(i) == fmt]
                if not mine:
                    continue
                if not os.path.isdir(delivery.folder):
                    os.makedirs(delivery.folder)
                if fmt == "PDF":
                    self.exported[fmt] |= w._export_pdf_sheets(
                        [(i, self.items[i]) for i in mine], delivery,
                        os.path.join(self.folder, 'out') if delivery.combined else delivery.folder)
                else:
                    for i in mine:      # reserved for the second Revit; asked for again below
                        w._used_filenames.discard(os.path.join(
                            delivery.folder, self.rows[i]['stem'] + delivery.ext).lower())
                    export = w.export_to_dwg if fmt == "DWG" else w.export_to_dgn
                    self._here[fmt] = export([self.items[i] for i in mine], delivery.folder)
                todo = [i for i in todo if i not in mine]
        except Exception as ex:
            for index in todo:
                if index not in self.deliveries[self._fmt(index)].parts:
                    self._lose(index, ex)
        finally:
            w._isolated = self
            if lock is not None and lock.active:
                lock.release()
            w.IsEnabled = True
            self._end()
            self._timer.Start()

    def _end(self):
        """No more input: combine and place what is there."""
        self._ending = True
        self.window.stop_button.IsEnabled = False
        self.window.progress_text.Text = "Combining sheets..." if any(
            d.combined for d in self.deliveries.values()) else "Checking and saving files..."
        for fmt, delivery in self.deliveries.items():
            delivery.close(self._indexes(fmt))

    def _finish(self, problem=''):
        self._timer.Stop()
        w, count, unplaced, missing = self.window, 0, [], False
        for fmt, delivery in self.deliveries.items():
            made = w._pdf_result(delivery, self.exported[fmt]) if fmt == "PDF" \
                else len(self.exported[fmt])
            made += self._here.get(fmt, 0)
            expected = 1 if delivery.combined else len(self._indexes(fmt))
            if made < expected:
                w._failed_items.append(
                    "{}: {} of {} expected output(s) confirmed".format(fmt, made, expected))
            count += made
            unplaced += delivery.unplaced
            missing = missing or bool(delivery.missing)
        w._run_notes += ["All DWG / DGN files: {}".format(text) for text in self.supervisor.notes()]
        logs = self.supervisor.close(keep=unplaced)
        if problem:
            w._failed_items.append(problem)
        if unplaced:
            w._run_notes.append(
                "{} file(s) could not be saved in the output folder and are kept in {}".format(
                    len(unplaced), logs))
        elif missing or problem:
            w._run_notes.append("Log of the protected export: {}".format(logs))
        self._running_ui(False)
        w.stop_button.IsEnabled = True
        self._done(count)


# ─── A job from an earlier window ───

def offer_resume(window):
    """Ask about the newest unfinished job of this model; tidy up old ones."""
    job.purge()
    for folder, manifest, state in job.unfinished():
        doc = manifest.get('doc') or {}
        if doc.get('path') != str(window.doc.PathName or '') or \
                doc.get('title') != str(window.doc.Title) or \
                'folders' not in (manifest.get('output') or {}):
            continue
        if not doc.get('snapshot'):         # cut off while the model was being copied
            job.archive(folder)
            continue
        answer = choose(
            'An export of "{}" stopped at {} of {} {} on {}.'.format(
                doc['title'], state['done'], state['total'], _unit(manifest),
                time.strftime("%d %b %H:%M", time.localtime(manifest['created']))),
            ["Continue", "Discard"], title="Unfinished export", owner=window)
        if answer == "Continue":
            resume(window, folder, manifest)
        elif answer == "Discard":
            batchout_supervisor.Supervisor(folder).close()
        return


def resume(window, folder, manifest):
    """Show the job in the queue and go on with it."""
    from types import SimpleNamespace
    from GUI.BatchOutDialog import ExportPreviewItem
    from GUI.WPF_Base import to_items_source
    items = {}
    for row in manifest['items']:
        items[row['index']] = SimpleNamespace(SheetNumber=row['number'], SheetName=row['name'])
    window.export_items = [
        ExportPreviewItem(items[r['index']], r['format'].upper(), r.get('paper') or "Use Sheet Size",
                          r.get('orientation') or '') for r in manifest['items']]
    window._export_running = True           # keeps the tab change from rebuilding the queue
    window.main_tabs.SelectedIndex = 2
    window.export_preview_list.ItemsSource = to_items_source(window.export_items)
    window._overall_total, window._overall_counter = len(items), 0
    window._skipped_fatal, window._safe_applied = [], []
    window._reset_run_state()
    window._export_started_at = time.time()
    window._live_progress_running = True
    for row in window.export_items:
        row.Status = "Queued"
    running = IsolatedExport(window, folder, items)
    running.supervisor.resume()
    window._isolated = running
    window._start_protected_export(manifest['output']['folder'], 0)
