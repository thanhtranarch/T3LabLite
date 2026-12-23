# -*- coding: utf-8 -*-
"""BatchOut export report: one row per queue item x format, written as XLSX or CSV.

Revit-free; tested by `lite_guard/test_batchout_report.py`.
"""

import csv
import io
import os
from datetime import datetime

# (key, header). Order = default column order; a profile's ReportColumns picks
# and reorders these keys.
COLUMNS = (
    ('number', 'Number'),
    ('name', 'Name'),
    ('revision', 'Revision'),
    ('format', 'Format'),
    ('size', 'Paper Size'),
    ('orientation', 'Orientation'),
    ('status', 'Status'),
    ('reason', 'Reason'),
    ('file', 'File'),
    ('file_kb', 'File Size (KB)'),
    ('model', 'Model'),
    ('exported_at', 'Exported At'),
    ('source', 'Source'),
    ('engine', 'Engine'),
    ('safe_mode', 'Safe Mode'),
    ('pdf_size', 'PDF Size'),
    ('pdf_note', 'PDF Note'),
)
DEFAULT_COLUMNS = [key for key, _ in COLUMNS]
_HEADERS = dict(COLUMNS)

# XLSX first: a comma CSV opens as one column in Excel on locales whose list
# separator is ';' (vi-VN, de-DE, ...).
REPORT_FORMATS = ('XLSX', 'CSV')
NOT_EXPORTED = 'Not exported'


def normalize_columns(keys):
    """Known keys in the given order, no duplicates; nothing usable -> defaults."""
    out = []
    for key in keys or ():
        key = str(key).strip().lower()
        if key in _HEADERS and key not in out:
            out.append(key)
    return out or list(DEFAULT_COLUMNS)


def normalize_format(fmt):
    fmt = str(fmt or '').strip().upper()
    return fmt if fmt in REPORT_FORMATS else REPORT_FORMATS[0]


def _file_kb(path):
    try:
        if path and os.path.isfile(path):
            return int(round(os.path.getsize(path) / 1024.0))
    except OSError:
        pass
    return ''


def build_rows(items, reasons=None, model='', exported_at=None):
    """Report rows (dicts keyed by column key) from BatchOut queue rows.

    `reasons`: {(item number, format): text} from the run's failures. A row
    whose status was never set counts as not exported.
    """
    reasons = reasons or {}
    stamp = (exported_at or datetime.now()).strftime('%Y-%m-%d %H:%M')
    rows = []
    for item in items:
        number = str(getattr(item, 'SheetNumber', '') or '')
        fmt = str(getattr(item, 'Format', '') or '')
        status = str(getattr(item, 'Status', '') or '') or NOT_EXPORTED
        path = getattr(item, 'OutputFile', '') or ''
        exported = status == 'Exported'
        rows.append({
            'number': number,
            'name': str(getattr(item, 'SheetName', '') or ''),
            'revision': str(getattr(item, 'Revision', '') or ''),
            'format': fmt,
            'size': str(getattr(item, 'Size', '') or ''),
            'orientation': str(getattr(item, 'Orientation', '') or ''),
            'status': status,
            # The row's own reason first: two views may share one name.
            'reason': '' if exported else (getattr(item, 'Reason', '')
                                           or reasons.get((number, fmt), '')),
            'file': path if exported else '',
            'file_kb': _file_kb(path) if exported else '',
            'model': model or '',
            'exported_at': stamp,
            'source': str(getattr(item, 'ModelSource', '') or ''),
            'engine': str(getattr(item, 'Engine', '') or ''),
            'safe_mode': str(getattr(item, 'SafeMode', '') or ''),
            'pdf_size': str(getattr(item, 'PdfSize', '') or ''),
            'pdf_note': str(getattr(item, 'PdfNote', '') or ''),
        })
    return rows


def pdf_result(result):
    """(size text, note text) for the report, from a pdf_post 'finish' result."""
    def mb(value):
        return '{:.1f} MB'.format(value / 1048576.0) if value >= 104858 \
            else '{:.0f} KB'.format(value / 1024.0)
    before, after = result.get('before'), result.get('after')
    if not before or not after:
        return '', result.get('error') or ''
    notes = []
    if after < before:
        notes.append('Optimised: {} -> {}'.format(mb(before), mb(after)))
    elif result.get('error') or result.get('note'):
        notes.append('Not optimised: {}'.format(result.get('error') or result['note']))
    if result.get('problems'):
        notes.append('Check: {}'.format('; '.join(result['problems'])))
    return mb(after), '. '.join(notes)


def summarize(rows):
    """{status: count}, for the completion message."""
    counts = {}
    for row in rows:
        counts[row['status']] = counts.get(row['status'], 0) + 1
    return counts


def report_path(folder, fmt, when=None):
    """Timestamped path, so a new run never overwrites the last report."""
    when = when or datetime.now()
    ext = '.csv' if normalize_format(fmt) == 'CSV' else '.xlsx'
    return os.path.join(folder, 'BatchOut_Report_{}{}'.format(
        when.strftime('%Y%m%d_%H%M%S'), ext))


def write_report(path, rows, columns=None, fmt=None):
    """Write `rows` to `path`; returns the path. Raises on I/O errors."""
    columns = normalize_columns(columns)
    headers = [_HEADERS[key] for key in columns]
    table = [['' if row.get(key) is None else row.get(key) for key in columns]
             for row in rows]
    if normalize_format(fmt or os.path.splitext(path)[1].lstrip('.')) == 'CSV':
        # Excel needs the BOM to read Vietnamese sheet names.
        # io.open: also runs under IronPython (MCP export_sheets).
        # The BOM is written once by hand: IronPython's utf-8-sig adds one per write.
        with io.open(path, 'w', encoding='utf-8', newline='') as f:
            f.write(u'\ufeff')
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows(table)
    else:
        from Snippets.schedule_data import write_xlsx
        write_xlsx(path, [{'name': 'BatchOut Report', 'headers': headers,
                           'rows': [[str(v) for v in r] for r in table]}])
    return path
