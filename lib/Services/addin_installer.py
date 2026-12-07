# -*- coding: utf-8 -*-
"""Install a T3Lab MCP for another app from its GitHub release, so MCP Control's Connect works
without a manual setup (owner, 2026-11-17; SketchUp, Archicad and T3Lab Revit MCP added 2026-12-02, Tekla 2026-12-07).

Each package is built by CI in its repo (scripts/package.py) and has a kind:
    bundle    T3LabCAD (t3lab_mcp-cad), AutoCAD / Civil 3D 2022-2027:
                <Package>.bundle/... -> %APPDATA%\\Autodesk\\ApplicationPlugins\\<Package>.bundle
                <Package>/...        -> %APPDATA%\\<Package>  (bridge.py, tools_snapshot.json...)
                manifest.json        {"name": "<Package>", "version": ...}
    sketchup  T3LabSketchUp (t3lab_mcp-sketchup), SketchUp 2021-2026: <Package>/... -> %APPDATA%\\<Package>,
              then <Package>/T3LabSketchUp.rbz is unpacked into every %APPDATA%\\SketchUp\\SketchUp 20xx\\SketchUp\\Plugins
    bridge    T3LabArchicad (t3lab_mcp-archicad), T3LabTekla (t3lab_mcp-tekla): <Package>/... -> %APPDATA%\\<Package>
              only. Archicad answers through its own JSON API; the Tekla bridge starts its agent/<year>/T3LabTekla.exe
              (Tekla Open API) itself.
    revit     T3LabRevit (t3lab_mcp-revit, zip folder T3LabRevitMCP/): addin/<year>/ -> %APPDATA%\\T3LabRevit\\addin\\<year>,
              bridge/*, pylib/, scripts/register_mcp.py -> %APPDATA%\\T3LabRevit, and a T3LabRevit.addin manifest per
              Revit year on this PC (what its install.ps1 does). It runs beside T3Lab in the same Revit.
A file the host app holds open (a loader DLL) is skipped and reported: closing the app and connecting again
updates it.

mcp_paths.json "<package>_addin_url" (e.g. "T3LabCAD_addin_url") points at another zip: an https URL or a
local file (offline installs).

Engine-agnostic (CPython 3 + IronPython 2.7). Test: lite_guard/test_addin_installer.py.
"""
from __future__ import unicode_literals

import io
import json
import os
import shutil
import tempfile
import zipfile

_GITHUB = 'https://github.com/thanhtranarch/{}/releases/latest/download/{}'
PACKAGES = {
    'T3LabCAD': {
        'url': _GITHUB.format('t3lab_mcp-cad', 'T3LabCAD.zip'),
        'kind': 'bundle',
        'bundle': 'T3LabCAD.bundle',
        'apps': 'AutoCAD and Civil 3D 2022-2027',
        'host': 'AutoCAD / Civil 3D',
        'old': ('T3LabCAD.Core.dll', 'T3LabCAD.Core.pdb',
                'T3LabCAD.Loader.dll', 'T3LabCAD.Loader.pdb'),   # pre-1.1 layout
    },
    'T3LabSketchUp': {
        'url': _GITHUB.format('t3lab_mcp-sketchup', 'T3LabSketchUp.zip'),
        'kind': 'sketchup',
        'apps': 'SketchUp 2021-2026',
        'host': 'SketchUp',
        'old': (),
    },
    'T3LabArchicad': {
        'url': _GITHUB.format('t3lab_mcp-archicad', 'T3LabArchicad.zip'),
        'kind': 'bridge',
        'apps': 'Archicad 25 or later (its JSON API; the Tapir add-on unlocks more tools)',
        'host': 'Archicad',
        'note': 'Nothing goes into Archicad: open it with a project (its JSON API answers the bridge).',
        'old': (),
    },
    'T3LabTekla': {
        'url': _GITHUB.format('t3lab_mcp-tekla', 'T3LabTekla.zip'),
        'kind': 'bridge',
        'apps': 'Tekla Structures 2023-2026',
        'host': 'Tekla Structures',
        'note': ('Nothing goes into Tekla Structures: open it with a model; the bridge starts the '
                 'Tekla agent for that version (Open API).'),
        'old': (),
    },
    'T3LabRevit': {
        'url': _GITHUB.format('t3lab_mcp-revit', 'T3LabRevitMCP.zip'),
        'kind': 'revit',
        'top': 'T3LabRevitMCP',
        'apps': 'Revit 2022-2027 (T3Lab Revit MCP add-in, beside T3Lab)',
        'host': 'Revit',
        'old': (),
    },
}
# Program Files\<vendor>\<prefix><version>[\<subfolder that must exist>], per app; versions below the minimum are ignored.
_PRODUCTS = {
    'autocad': ('Autodesk', 2022, (('AutoCAD 20', ''),)),
    'civil3d': ('Autodesk', 2022, (('AutoCAD 20', 'C3D'), ('Civil 3D 20', ''))),
    'revitmcp': ('Autodesk', 2022, (('Revit 20', ''),)),
    'sketchup': ('SketchUp', 2021, (('SketchUp 20', ''),)),
    'archicad': ('Graphisoft', 25, (('Archicad ', ''), ('ARCHICAD ', ''))),
    'tekla': ('Tekla Structures', 2023, (('20', ''),)),   # Tekla Structures\2024.0
}
_ADDIN_ID = '5C1D3E9A-7B42-4F6E-9A3D-2E8B7C41F0A3'   # = t3lab_mcp-revit install.ps1 ClientId
MIN_YEAR = 2022   # Autodesk apps (kept for older callers)
TIMEOUT_S = 60


class InstallError(Exception):
    pass


def appdata():
    return os.environ.get('APPDATA') or os.path.join(os.path.expanduser('~'), 'AppData', 'Roaming')


def plugins_dir():
    return os.path.join(appdata(), 'Autodesk', 'ApplicationPlugins')


def installed_years(app, roots=None):
    """Versions of `app` installed under Program Files\\<vendor> (a year; Archicad its version number), sorted.
    roots: the vendor folders to look in (tests)."""
    vendor, minimum, products = _PRODUCTS.get(app, ('', 0, ()))
    if roots is None:
        roots = [os.path.join(os.environ.get(v, ''), vendor)
                 for v in ('ProgramW6432', 'ProgramFiles') if os.environ.get(v)]
    years = set()
    for root in roots:
        try:
            names = os.listdir(root)
        except OSError:
            continue
        for prefix, sub in products:
            for name in names:
                if not name.startswith(prefix):
                    continue
                head = prefix[:-2] if prefix.endswith('20') else prefix
                digits = ''
                for ch in name[len(head):]:
                    if not ch.isdigit():
                        break
                    digits += ch
                if not digits or int(digits) < minimum or len(digits) not in (2, 4):
                    continue
                if sub and not os.path.isdir(os.path.join(root, name, sub)):
                    continue
                years.add(int(digits))
    return sorted(years)


def _safe_members(z, package, bundle):
    """{zip name: (kind, relative path)} for files we install; rejects anything else."""
    out = {}
    for info in z.infolist():
        name = info.filename.replace('\\', '/')
        if name.endswith('/'):
            continue
        parts = name.split('/')
        if name.startswith('/') or '..' in parts or ':' in parts[0]:
            raise InstallError('Unsafe path in the add-in zip: {}'.format(name))
        if bundle and parts[0] == bundle and len(parts) > 1:
            out[info.filename] = ('bundle', '/'.join(parts[1:]))
        elif parts[0] == package and len(parts) > 1:
            out[info.filename] = ('data', '/'.join(parts[1:]))
        elif name != 'manifest.json':
            raise InstallError('Unexpected file in the add-in zip: {}'.format(name))
    return out


_REVIT_DOCS = ('install.ps1', 'Install.cmd', 'README.md', 'INSTALL_FOR_AI.md', 'LICENSE')


def _revit_members(z, top):
    """T3LabRevitMCP/... -> ('data', path under %APPDATA%\\T3LabRevit) as its install.ps1 lays it out."""
    out = {}
    for info in z.infolist():
        name = info.filename.replace('\\', '/')
        if name.endswith('/'):
            continue
        parts = name.split('/')
        if name.startswith('/') or '..' in parts or ':' in parts[0]:
            raise InstallError('Unsafe path in the add-in zip: {}'.format(name))
        if parts[0] != top or len(parts) < 2:
            raise InstallError('Unexpected file in the add-in zip: {}'.format(name))
        rest = parts[1:]
        if rest == ['manifest.json']:
            continue
        if rest[0] in ('addin', 'pylib'):
            rel = '/'.join(rest)
        elif rest[0] == 'bridge' and len(rest) == 2:
            rel = rest[1]
        elif rest == ['scripts', 'register_mcp.py'] or (len(rest) == 1 and rest[0] in _REVIT_DOCS):
            rel = rest[-1]
        else:
            continue
        out[info.filename] = ('data', rel)
    return out


def _sketchup_plugins():
    """Plugins folders of every SketchUp used on this PC (it creates them at first start)."""
    root = os.path.join(appdata(), 'SketchUp')
    out = []
    try:
        names = sorted(os.listdir(root))
    except OSError:
        return out
    for name in names:
        if name.startswith('SketchUp 20') and os.path.isdir(os.path.join(root, name, 'SketchUp')):
            out.append(os.path.join(root, name, 'SketchUp', 'Plugins'))
    return out


def _write(target, data, written, locked, rel):
    folder = os.path.dirname(target)
    if not os.path.isdir(folder):
        os.makedirs(folder)
    try:
        with io.open(target, 'rb') as f:
            if f.read() == data:
                return
    except (IOError, OSError):
        pass
    try:
        with io.open(target, 'wb') as f:
            f.write(data)
        written.append(rel)
    except (IOError, OSError):
        locked.append(rel)          # the host app holds it open


def _after_sketchup(data_dir, written, locked):
    """Unpack the .rbz into every SketchUp's Plugins folder; returns the folders."""
    rbz = os.path.join(data_dir, 'T3LabSketchUp.rbz')
    if not os.path.isfile(rbz):
        raise InstallError('The SketchUp zip has no T3LabSketchUp.rbz.')
    targets = _sketchup_plugins()
    with zipfile.ZipFile(rbz) as z:
        for info in z.infolist():
            name = info.filename.replace('\\', '/')
            parts = name.split('/')
            if name.endswith('/') or name.startswith('/') or '..' in parts or ':' in parts[0]:
                continue
            if parts[0] not in ('t3lab_sketchup_mcp.rb', 't3lab_sketchup_mcp'):
                raise InstallError('Unexpected file in T3LabSketchUp.rbz: {}'.format(name))
            data = z.read(info.filename)
            for plugins in targets:
                _write(os.path.join(plugins, *parts), data, written, locked, 'Plugins/' + name)
    return targets


def _after_revit(data_dir, written, locked, roots=None):
    """A T3LabRevit.addin manifest per Revit year that is on this PC and in the package; returns the years."""
    packaged = set()
    try:
        packaged = set(int(y) for y in os.listdir(os.path.join(data_dir, 'addin')) if y.isdigit())
    except OSError:
        pass
    years = [y for y in installed_years('revitmcp', roots) if y in packaged] or sorted(packaged)
    for y in years:
        dll = os.path.join(data_dir, 'addin', str(y), 'T3LabRevit.Loader.dll')
        xml = ('<?xml version="1.0" encoding="utf-8"?>\n'
               '<!-- Written by T3Lab MCP Control (t3lab-revit-api); same as T3Lab Revit MCP install.ps1 -->\n'
               '<RevitAddIns>\n  <AddIn Type="Application">\n    <Name>T3Lab Revit MCP</Name>\n'
               '    <Assembly>{}</Assembly>\n    <FullClassName>T3LabRevit.Loader.LoaderApp</FullClassName>\n'
               '    <ClientId>{}</ClientId>\n    <VendorId>T3LAB</VendorId>\n'
               '    <VendorDescription>T3Lab, https://github.com/thanhtranarch/t3lab_mcp-revit</VendorDescription>\n'
               '  </AddIn>\n</RevitAddIns>\n').format(dll, _ADDIN_ID)
        target = os.path.join(appdata(), 'Autodesk', 'Revit', 'Addins', str(y), 'T3LabRevit.addin')
        _write(target, xml.encode('utf-8'), written, locked, 'Addins/{}/T3LabRevit.addin'.format(y))
    return years


def _fetch(source, dest):
    """Copy a local zip, or download an https one, to dest."""
    if os.path.isfile(source):
        shutil.copyfile(source, dest)
        return
    if not source.lower().startswith('https://'):
        raise InstallError('Add-in source must be an https URL or a file: {}'.format(source))
    try:
        from urllib.request import Request, urlopen
    except ImportError:                       # IronPython 2.7
        from urllib2 import Request, urlopen
    req = Request(source, headers={'User-Agent': 'T3Lab-MCP-Control'})
    try:
        resp = urlopen(req, timeout=TIMEOUT_S)
        with io.open(dest, 'wb') as f:
            shutil.copyfileobj(resp, f)
    except Exception as ex:
        code = getattr(ex, 'code', None)
        if code == 404:
            raise InstallError('No add-in release published yet ({}).'.format(source))
        raise InstallError('Could not download the add-in: {}'.format(ex))


def install(package, source=None, roots=None):
    """Download and install `package`. Returns a dict:
    version, bundle_dir, data_dir, written [...], locked [...], targets [...]. Raises InstallError."""
    spec = PACKAGES.get(package)
    if spec is None:
        raise InstallError('No T3Lab add-in package named {}.'.format(package))
    kind = spec.get('kind', 'bundle')
    source = source or spec['url']
    bundle_dir = os.path.join(plugins_dir(), spec['bundle']) if kind == 'bundle' else None
    data_dir = os.path.join(appdata(), package)
    tmp = tempfile.mkdtemp(prefix='t3lab_addin_')
    try:
        zpath = os.path.join(tmp, package + '.zip')
        _fetch(source, zpath)
        try:
            z = zipfile.ZipFile(zpath)
        except zipfile.BadZipfile:
            raise InstallError('The downloaded add-in is not a zip file.')
        with z:
            manifest_name = spec['top'] + '/manifest.json' if kind == 'revit' else 'manifest.json'
            try:
                manifest = json.loads(z.read(manifest_name).decode('utf-8'))
            except KeyError:
                raise InstallError('The add-in zip has no manifest.json.')
            if manifest.get('name') != spec.get('top', package):
                raise InstallError('The zip is {}, not {}.'.format(manifest.get('name'), spec.get('top', package)))
            if kind == 'revit':
                members = _revit_members(z, spec['top'])
                if not any(r.startswith('addin/') and r.endswith('/T3LabRevit.Loader.dll') for k, r in members.values()):
                    raise InstallError('The add-in zip has no addin/<year>/T3LabRevit.Loader.dll.')
            else:
                members = _safe_members(z, package, spec.get('bundle'))
            if kind == 'bundle' and not any(k == 'bundle' and r == 'PackageContents.xml' for k, r in members.values()):
                raise InstallError('The add-in zip has no PackageContents.xml.')
            if not any(k == 'data' and r == 'bridge.py' for k, r in members.values()):
                raise InstallError('The add-in zip has no bridge.py.')
            written, locked = [], []
            for name, (where, rel) in sorted(members.items()):
                target = os.path.join(bundle_dir if where == 'bundle' else data_dir, *rel.split('/'))
                _write(target, z.read(name), written, locked, rel)
        targets = []
        if kind == 'sketchup':
            targets = _after_sketchup(data_dir, written, locked)
        elif kind == 'revit':
            targets = _after_revit(data_dir, written, locked, roots)
        for old in spec['old']:
            try:
                os.remove(os.path.join(bundle_dir, 'Contents', old))
            except (OSError, TypeError):
                pass
        return {'version': manifest.get('version', ''), 'bundle_dir': bundle_dir,
                'data_dir': data_dir, 'written': written, 'locked': locked, 'targets': targets,
                'kind': kind, 'apps': spec['apps'], 'host': spec['host'], 'note': spec.get('note', '')}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def summary(result):
    """One line for MCP Control's status text."""
    text = 'Installed the T3Lab add-in {} for {}.'.format(
        result.get('version') or '', result.get('apps') or '')
    host = result.get('host') or 'the app'
    if result.get('locked'):
        text += ' {} file(s) are in use: close {} and click Connect again to update them.'.format(
            len(result['locked']), host)
    elif result.get('kind') == 'bridge':
        text += ' ' + (result.get('note') or 'Nothing goes into {}.'.format(host))
    else:
        text += ' Restart {} if it is open.'.format(host)
    if result.get('kind') == 'sketchup' and not result.get('targets'):
        text += (' No SketchUp profile found yet: open SketchUp once and click Connect again, or install '
                 '{} with Extension Manager.'.format(os.path.join(result.get('data_dir') or '', 'T3LabSketchUp.rbz')))
    return text.replace('  ', ' ')
