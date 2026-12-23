# -*- coding: utf-8 -*-
"""The second Revit of a protected BatchOut export (IronPython 2.7, from startup.py).

startup.py calls install() when Revit was started with T3LAB_BATCHOUT_JOB: on the
first Idling it opens a detached COPY of the model, exports every sheet still to do,
writes one event per step, and ends its own process. A crash here loses this process,
not the user's session. Design §5. Test: lite_guard/test_batchout_worker.py.
"""
from __future__ import unicode_literals

import io
import os
import shutil
import time
import traceback

from Services import batchout_job as job

_KEEP = []                  # the Idling handler must outlive install()


class WorkerFatal(Exception):
    """Nothing in this job can be exported here; the message is shown to the user."""


class ExportRefused(Exception):
    """Revit said no to one sheet; the next one may still work."""


def run(folder, adapter, clock=time.time):
    """Export what is left. Returns 'finished' | 'recycle' | 'fatal' | 'stopped'.

    sheet_started is on disk BEFORE the native call: if Revit dies in it, that line is
    how the supervisor knows which sheet did it.
    """
    manifest = job.read_manifest(folder)
    limits = manifest.get('limits') or {}
    out_dir = os.path.join(folder, 'out')
    try:
        job.append_event(folder, 'worker_started', **adapter.describe())
        job.append_event(folder, 'doc_opened', **adapter.open(folder, manifest))
        state = job.reduce_state(manifest, job.read_events(folder))
        for item in job.pending(manifest, state):
            if job.stop_requested(folder):
                job.append_event(folder, 'finished', stopped=True)
                return 'stopped'
            rung = item.get('rung')
            if rung == 'elements' and not manifest.get('bad_ids'):
                rung = 'wireframe'                 # nothing named: that rung changes nothing
            job.append_event(folder, 'sheet_started', index=item['index'], rung=rung)
            began = clock()
            try:
                path = adapter.export(dict(item, rung=rung), manifest, out_dir)
            except ExportRefused as ex:
                job.append_event(folder, 'sheet_failed', index=item['index'],
                                 reason='{}'.format(ex)[:300])
                continue
            job.append_event(folder, 'sheet_done', index=item['index'], rung=rung,
                             file=os.path.relpath(path, folder), bytes=os.path.getsize(path),
                             seconds=round(clock() - began, 1), mb=adapter.memory_mb())
            limit = limits.get('recycle_mb') or 0
            if limit and (adapter.memory_mb() or 0) > limit:
                job.append_event(folder, 'recycle', reason='memory')
                return 'recycle'
        job.append_event(folder, 'finished')
        return 'finished'
    except WorkerFatal as ex:
        job.append_event(folder, 'fatal', reason='{}'.format(ex)[:300])
        return 'fatal'
    except Exception as ex:
        _log(folder, traceback.format_exc())
        job.append_event(folder, 'fatal', reason='{}'.format(ex)[:300] or 'unexpected error')
        return 'fatal'


def _log(folder, text):
    try:
        with io.open(os.path.join(folder, 'worker.log'), 'a', encoding='utf-8') as f:
            f.write('{}\n'.format(text))
    except Exception:
        pass


class RevitAdapter(object):
    """Everything that touches Revit."""

    def __init__(self, uiapp, folder):
        self.uiapp, self.app, self.folder, self.doc = uiapp, uiapp.Application, folder, None
        self.shown = False
        self._cad = {}
        uiapp.DialogBoxShowing += self._on_dialog
        self.app.FailuresProcessing += self._on_failures

    def _on_dialog(self, sender, args):
        """Nobody sits at this Revit: every dialog is answered and logged."""
        try:
            name = '{}'.format(getattr(args, 'DialogId', '') or '')
            answered = False
            for value in (1, 8, 2):                # OK, Close, Cancel
                if args.OverrideResult(value):
                    answered = True
                    break
            job.append_event(self.folder, 'dialog', id=name, answered=answered)
        except Exception:
            pass

    def _on_failures(self, sender, args):
        """Warnings of a copy that is thrown away need no reader."""
        try:
            args.GetFailuresAccessor().DeleteAllWarnings()
        except Exception:
            pass

    def describe(self):
        from Services import batchout_proc
        return {'pid': batchout_proc.own_pid(), 'revit': '{}'.format(self.app.VersionBuild),
                'journal': '{}'.format(self.app.RecordingJournalFilename)}

    def memory_mb(self):
        from Services import batchout_proc
        value = batchout_proc.own_ram_mb()
        return None if value is None else int(value)

    def open(self, folder, manifest):
        from Autodesk.Revit import DB
        from System.Collections.Generic import List
        began = time.time()
        info = manifest['doc']
        path = os.path.join(folder, *info['snapshot'].split('/'))
        model = DB.ModelPathUtils.ConvertUserVisiblePathToModelPath(path)
        options = DB.OpenOptions()
        if info.get('workshared'):
            options.DetachFromCentralOption = DB.DetachFromCentralOption.DetachAndPreserveWorksets
            worksets = DB.WorksetConfiguration(DB.WorksetConfigurationOption.CloseAllWorksets)
            ids = List[DB.WorksetId]()
            for number in info.get('open_worksets') or []:
                ids.Add(DB.WorksetId(int(number)))
            if ids.Count:
                worksets.Open(ids)
            options.SetOpenWorksetsConfiguration(worksets)
        self._path, self._options = model, options
        try:
            self.doc = self.app.OpenDocumentFile(model, options)
        except Exception as ex:
            raise WorkerFatal('the copy of the model could not be opened ({})'.format(ex))
        links = self._match_links(info.get('links') or [])
        wrong = [l['name'] for l in links if not l['ok']]
        if wrong:
            # A sheet without its link is a wrong drawing, not a lesser one.
            raise WorkerFatal('these links could not be loaded: {}'.format(', '.join(wrong[:10])))
        return {'seconds': round(time.time() - began, 1), 'links': links}

    def _match_links(self, wanted):
        """Load / unload the links of the copy until they are as in the user's session."""
        from Autodesk.Revit import DB
        out = []
        for link in wanted:
            element = self.doc.GetElement(link['uid'])
            if element is None:
                out.append({'name': link['name'], 'ok': not link['loaded']})
                continue
            if bool(DB.RevitLinkType.IsLoaded(self.doc, element.Id)) != link['loaded']:
                try:
                    if not link['loaded']:
                        element.Unload(None)
                    elif link.get('path') and os.path.isfile(link['path']):
                        # Relative paths break when the model is copied elsewhere.
                        element.LoadFrom(DB.ModelPathUtils.ConvertUserVisiblePathToModelPath(
                            link['path']), DB.WorksetConfiguration())
                    else:
                        element.Load()
                except Exception as ex:
                    _log(self.folder, 'link {}: {}'.format(link['name'], ex))
            now = bool(DB.RevitLinkType.IsLoaded(self.doc, element.Id))
            out.append({'name': link['name'], 'ok': now == link['loaded']})
        return out

    def _show(self):
        """Fallback when Revit does not export from a document without a window."""
        try:
            self.doc.Close(False)
            self.doc = self.uiapp.OpenAndActivateDocument(self._path, self._options, False).Document
            self.shown = True
        except Exception as ex:
            raise WorkerFatal('Revit does not allow exporting from the copy ({})'.format(ex))

    def export(self, item, manifest, out_dir):
        from Autodesk.Revit.Exceptions import InvalidOperationException
        try:
            return self._export(item, manifest, out_dir)
        except InvalidOperationException as ex:
            if self.shown or self._exported:
                raise ExportRefused(ex)
        self._show()
        links = self._match_links(manifest['doc'].get('links') or [])
        if any(not l['ok'] for l in links):
            raise WorkerFatal('the links of the model could not be loaded')
        return self._export(item, manifest, out_dir)

    _exported = False

    def _export(self, item, manifest, out_dir):
        from Autodesk.Revit.Exceptions import InvalidOperationException
        from Services import batchout_refs, batchout_safe, sheet_export
        element = self.doc.GetElement(item['key'])
        if element is None:
            raise ExportRefused('not in the last saved version of the model')
        fmt = item.get('format') or 'pdf'
        stem = '{:04d}'.format(item['index'])
        cad = manifest.get('cad') or {}
        if fmt != 'pdf':
            # A folder per sheet and the final name: a DWG refers to its view and
            # image files by name, and those names start with its own.
            out_dir = os.path.join(out_dir, stem)
            shutil.rmtree(out_dir, ignore_errors=True)
            os.makedirs(out_dir)
            stem = item['stem']
        path = os.path.join(out_dir, stem + '.' + fmt)
        if os.path.exists(path):
            os.remove(path)
        group = None
        skip_images = fmt == 'dwg' and cad.get('skip_images')
        try:
            if item.get('rung'):
                from Snippets._compat import make_eid
                bad = [make_eid(i) for i in manifest.get('bad_ids') or []]
                cats = [make_eid(i) for i in manifest.get('bad_category_ids') or []]
                group, _used, applied = batchout_safe.begin(
                    self.doc, element, job.SAFE_LADDER.index(item['rung']), bad, cats)
                if group is None:
                    raise ExportRefused('Safe Mode found nothing to simplify on this sheet')
                _log(self.folder, '{}: {}'.format(item.get('number'), ', '.join(applied)))
            if skip_images:
                group = batchout_safe.hide_images(self.doc, element, group)
            ids = sheet_export._ids([element])
            try:
                if fmt == 'pdf':
                    ok = self.doc.Export(out_dir, ids, sheet_export.pdf_options(
                        stem, manifest.get('pdf') or {}, item.get('paper'),
                        item.get('orientation'), item.get('zoom')))
                else:
                    if fmt not in self._cad:
                        self._cad[fmt], notes = sheet_export.cad_options(
                            self.doc, fmt, cad, for_sheets=item.get('kind') != 'view')
                        for text in notes:
                            job.append_event(self.folder, 'note', text='{}'.format(text)[:300])
                    ok = self.doc.Export(out_dir, stem, ids, self._cad[fmt])
            except InvalidOperationException:
                raise
            except Exception as ex:
                raise ExportRefused(getattr(ex, 'Message', None) or ex)
        finally:
            batchout_safe.end(group)
        if ok is False:
            raise ExportRefused('Revit reported the export as incomplete')
        if skip_images:                 # images inside a title block cannot be hidden
            batchout_refs.delete_files(
                batchout_refs.written_reference_files(out_dir, {}, keep=[path]))
        if not os.path.isfile(path) or os.path.getsize(path) == 0:
            raise ExportRefused('Revit wrote no file')
        self._exported = True
        return path

    def close(self):
        try:
            if self.doc is not None and not self.shown:
                self.doc.Close(False)
        except Exception as ex:
            _log(self.folder, 'close: {}'.format(ex))


def claim(folder):
    """True for the first caller only: T3Lab and T3Lab Lite both see the job."""
    try:
        os.mkdir(os.path.join(folder, 'worker.claim'))      # atomic on both Pythons
        return True
    except EnvironmentError:
        return False


def install(uiapp, folder):
    """Run the job on the first Idling, then end this Revit. Called by startup.py."""
    if not job.read_manifest(folder) or not claim(folder):
        return False

    def on_idling(sender, args):
        uiapp.Idling -= on_idling
        try:
            adapter = RevitAdapter(sender, folder)      # a UIApplication, whatever uiapp is
            run(folder, adapter)
            adapter.close()
        except Exception:
            _log(folder, traceback.format_exc())
        finally:
            # No "save changes?" dialog, nothing to save: the model is a copy.
            from System.Diagnostics import Process
            Process.GetCurrentProcess().Kill()

    _KEEP.append(on_idling)
    uiapp.Idling += on_idling
    return True
