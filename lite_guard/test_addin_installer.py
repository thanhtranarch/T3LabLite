# -*- coding: utf-8 -*-
"""MCP Control's Connect installs the other T3Lab MCPs from their release zips: AutoCAD / Civil 3D,
SketchUp, Archicad, Tekla, the T3Lab Revit MCP add-in (lib/Services/addin_installer.py, MCPService.install_addin).
Plain CPython 3."""
import io
import json
import os
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(ROOT, 'lib')
sys.path.insert(0, LIB)
_TMP = tempfile.mkdtemp(prefix='t3lab_addin_test_')
os.environ['APPDATA'] = _TMP

from Services import addin_installer as AI   # noqa: E402


def make_zip(path, name='T3LabCAD', extra=None, manifest=True, bridge=True):
    with zipfile.ZipFile(path, 'w') as z:
        if manifest:
            z.writestr('manifest.json', json.dumps({'name': name, 'version': '1.1.0'}))
        z.writestr('T3LabCAD.bundle/PackageContents.xml', '<ApplicationPackage/>')
        for s in ('R24', 'R25', 'R26'):
            z.writestr('T3LabCAD.bundle/Contents/{}/T3LabCAD.Loader.dll'.format(s), 'dll ' + s)
        if bridge:
            z.writestr('T3LabCAD/bridge.py', '# bridge')
        for arc, data in (extra or {}).items():
            z.writestr(arc, data)
    return path


class InstallTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix='t3lab_addin_src_')
        os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_addin_appdata_')

    def test_installs_bundle_and_bridge(self):
        src = make_zip(os.path.join(self.dir, 'T3LabCAD.zip'))
        res = AI.install('T3LabCAD', source=src)
        bundle = os.path.join(os.environ['APPDATA'], 'Autodesk', 'ApplicationPlugins', 'T3LabCAD.bundle')
        self.assertTrue(os.path.isfile(os.path.join(bundle, 'PackageContents.xml')))
        self.assertTrue(os.path.isfile(os.path.join(bundle, 'Contents', 'R26', 'T3LabCAD.Loader.dll')))
        self.assertTrue(os.path.isfile(os.path.join(os.environ['APPDATA'], 'T3LabCAD', 'bridge.py')))
        self.assertEqual(res['version'], '1.1.0')
        self.assertEqual(res['locked'], [])
        self.assertIn('1.1.0', AI.summary(res))
        again = AI.install('T3LabCAD', source=src)
        self.assertEqual(again['written'], [])          # unchanged files are left alone

    def test_old_layout_removed(self):
        old = os.path.join(os.environ['APPDATA'], 'Autodesk', 'ApplicationPlugins', 'T3LabCAD.bundle',
                           'Contents', 'T3LabCAD.Loader.dll')
        os.makedirs(os.path.dirname(old))
        open(old, 'w').close()
        AI.install('T3LabCAD', source=make_zip(os.path.join(self.dir, 'a.zip')))
        self.assertFalse(os.path.exists(old))

    def test_rejects_bad_zips(self):
        cases = {
            'unsafe': make_zip(os.path.join(self.dir, 'u.zip'), extra={'T3LabCAD/../../evil.py': 'x'}),
            'unexpected': make_zip(os.path.join(self.dir, 'x.zip'), extra={'other/file.txt': 'x'}),
            'wrong name': make_zip(os.path.join(self.dir, 'n.zip'), name='Other'),
            'no manifest': make_zip(os.path.join(self.dir, 'm.zip'), manifest=False),
            'no bridge': make_zip(os.path.join(self.dir, 'b.zip'), bridge=False),
        }
        for label, path in cases.items():
            with self.assertRaises(AI.InstallError, msg=label):
                AI.install('T3LabCAD', source=path)
        notzip = os.path.join(self.dir, 'n.txt')
        open(notzip, 'w').write('hello')
        with self.assertRaises(AI.InstallError):
            AI.install('T3LabCAD', source=notzip)
        with self.assertRaises(AI.InstallError):
            AI.install('T3LabCAD', source='http://example.com/T3LabCAD.zip')    # not https
        with self.assertRaises(AI.InstallError):
            AI.install('T3LabNavisworks')

    def test_installed_years(self):
        root = tempfile.mkdtemp(prefix='t3lab_pf_')
        for name in ('AutoCAD 2021', 'AutoCAD 2024', 'AutoCAD 2027', 'Navisworks Manage 2025',
                     '3ds Max 2026'):
            os.makedirs(os.path.join(root, name))
        os.makedirs(os.path.join(root, 'AutoCAD 2024', 'C3D'))
        self.assertEqual(AI.installed_years('autocad', [root]), [2024, 2027])
        self.assertEqual(AI.installed_years('civil3d', [root]), [2024])
        for dropped in ('navisworks', '3dsmax', 'inventor'):
            self.assertEqual(AI.installed_years(dropped, [root]), [])


def make_sketchup_zip(path, rbz_extra=None):
    rbz = io.BytesIO()
    with zipfile.ZipFile(rbz, 'w') as r:
        r.writestr('t3lab_sketchup_mcp.rb', '# loader')
        r.writestr('t3lab_sketchup_mcp/main.rb', '# main')
        for arc, data in (rbz_extra or {}).items():
            r.writestr(arc, data)
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('manifest.json', json.dumps({'name': 'T3LabSketchUp', 'version': '3.0.0'}))
        z.writestr('T3LabSketchUp/T3LabSketchUp.rbz', rbz.getvalue())
        z.writestr('T3LabSketchUp/bridge.py', '# bridge')
        z.writestr('T3LabSketchUp/t3lab_agent_bar.py', '# bar')
    return path


def make_archicad_zip(path):
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('manifest.json', json.dumps({'name': 'T3LabArchicad', 'version': '3.0.0'}))
        z.writestr('T3LabArchicad/bridge.py', '# bridge')
        z.writestr('T3LabArchicad/register_mcp.py', '# register')
    return path


def make_tekla_zip(path):
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('manifest.json', json.dumps({'name': 'T3LabTekla', 'version': '1.0.0',
                                                'bridge': 'T3LabTekla/bridge.py'}))
        for f in ('bridge.py', 't3lab_agent_bar.py', 'tools_snapshot.json', 'register_mcp.py'):
            z.writestr('T3LabTekla/' + f, '# ' + f)
        for y in ('2023', '2024', '2025', '2026'):
            z.writestr('T3LabTekla/agent/{}/T3LabTekla.exe'.format(y), 'exe ' + y)
            z.writestr('T3LabTekla/agent/{}/Tekla.Structures.Model.dll'.format(y), 'dll ' + y)
    return path


def make_revit_zip(path, years=('2024', '2026'), extra=None):
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('T3LabRevitMCP/manifest.json', json.dumps({'name': 'T3LabRevitMCP', 'version': '3.0.0'}))
        for y in years:
            z.writestr('T3LabRevitMCP/addin/{}/T3LabRevit.Loader.dll'.format(y), 'loader ' + y)
            z.writestr('T3LabRevitMCP/addin/{}/scripting/IronPython.dll'.format(y), 'ipy')
        z.writestr('T3LabRevitMCP/bridge/bridge.py', '# bridge')
        z.writestr('T3LabRevitMCP/bridge/tools_snapshot.json', '{}')
        z.writestr('T3LabRevitMCP/pylib/os.py', '# os')
        z.writestr('T3LabRevitMCP/scripts/register_mcp.py', '# register')
        z.writestr('T3LabRevitMCP/install.ps1', '# ps1')
        for arc, data in (extra or {}).items():
            z.writestr(arc, data)
    return path


class OtherMcpTests(unittest.TestCase):
    """SketchUp, Archicad and T3Lab Revit MCP (2026-12-02)."""

    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix='t3lab_addin_src_')
        os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_addin_appdata_')

    def test_sketchup_unpacks_the_rbz_into_every_profile(self):
        ad = os.environ['APPDATA']
        for v in ('SketchUp 2024', 'SketchUp 2026'):
            os.makedirs(os.path.join(ad, 'SketchUp', v, 'SketchUp'))
        res = AI.install('T3LabSketchUp', source=make_sketchup_zip(os.path.join(self.dir, 's.zip')))
        for v in ('SketchUp 2024', 'SketchUp 2026'):
            plugins = os.path.join(ad, 'SketchUp', v, 'SketchUp', 'Plugins')
            self.assertTrue(os.path.isfile(os.path.join(plugins, 't3lab_sketchup_mcp.rb')))
            self.assertTrue(os.path.isfile(os.path.join(plugins, 't3lab_sketchup_mcp', 'main.rb')))
        self.assertTrue(os.path.isfile(os.path.join(ad, 'T3LabSketchUp', 'bridge.py')))
        self.assertEqual(len(res['targets']), 2)
        self.assertIn('Restart SketchUp', AI.summary(res))

    def test_sketchup_without_a_profile_says_how(self):
        res = AI.install('T3LabSketchUp', source=make_sketchup_zip(os.path.join(self.dir, 's.zip')))
        self.assertEqual(res['targets'], [])
        self.assertIn('Extension Manager', AI.summary(res))

    def test_sketchup_rbz_with_a_stranger_is_refused(self):
        os.makedirs(os.path.join(os.environ['APPDATA'], 'SketchUp', 'SketchUp 2024', 'SketchUp'))
        src = make_sketchup_zip(os.path.join(self.dir, 's.zip'), rbz_extra={'evil.rb': 'x'})
        with self.assertRaises(AI.InstallError):
            AI.install('T3LabSketchUp', source=src)

    def test_archicad_is_the_bridge_only(self):
        res = AI.install('T3LabArchicad', source=make_archicad_zip(os.path.join(self.dir, 'a.zip')))
        self.assertTrue(os.path.isfile(os.path.join(os.environ['APPDATA'], 'T3LabArchicad', 'bridge.py')))
        self.assertIsNone(res['bundle_dir'])
        self.assertIn('JSON API', AI.summary(res))

    def test_tekla_is_the_bridge_and_its_agents(self):
        res = AI.install('T3LabTekla', source=make_tekla_zip(os.path.join(self.dir, 't.zip')))
        data = os.path.join(os.environ['APPDATA'], 'T3LabTekla')
        self.assertEqual(res['data_dir'], data)
        self.assertIsNone(res['bundle_dir'])
        self.assertEqual(res['version'], '1.0.0')
        for rel in ('bridge.py', 'tools_snapshot.json', 'register_mcp.py',
                    os.path.join('agent', '2024', 'T3LabTekla.exe'), os.path.join('agent', '2026', 'T3LabTekla.exe')):
            self.assertTrue(os.path.isfile(os.path.join(data, rel)), rel)
        text = AI.summary(res)
        self.assertIn('Tekla Structures 2023-2026', text)
        self.assertIn('Tekla agent', text)
        self.assertNotIn('JSON API', text)

    def test_revit_mcp_lays_out_like_its_installer(self):
        ad = os.environ['APPDATA']
        pf = tempfile.mkdtemp(prefix='t3lab_pf_')
        os.makedirs(os.path.join(pf, 'Revit 2024'))
        res = AI.install('T3LabRevit', source=make_revit_zip(os.path.join(self.dir, 'r.zip')), roots=[pf])
        data = os.path.join(ad, 'T3LabRevit')
        for rel in ('bridge.py', 'tools_snapshot.json', 'register_mcp.py', 'install.ps1', os.path.join('pylib', 'os.py'),
                    os.path.join('addin', '2024', 'T3LabRevit.Loader.dll'), os.path.join('addin', '2026', 'scripting', 'IronPython.dll')):
            self.assertTrue(os.path.isfile(os.path.join(data, rel)), rel)
        self.assertEqual(res['targets'], [2024])          # only the Revit on this PC gets a manifest
        manifest = os.path.join(ad, 'Autodesk', 'Revit', 'Addins', '2024', 'T3LabRevit.addin')
        with io.open(manifest, encoding='utf-8') as f:
            xml = f.read()
        self.assertIn(os.path.join(data, 'addin', '2024', 'T3LabRevit.Loader.dll'), xml)
        self.assertIn('T3LabRevit.Loader.LoaderApp', xml)
        self.assertFalse(os.path.exists(os.path.join(ad, 'Autodesk', 'Revit', 'Addins', '2026')))

    def test_revit_mcp_bad_zips(self):
        for label, src in {
            'unsafe': make_revit_zip(os.path.join(self.dir, 'u.zip'), extra={'T3LabRevitMCP/../evil.py': 'x'}),
            'outside': make_revit_zip(os.path.join(self.dir, 'o.zip'), extra={'other.txt': 'x'}),
            'no loader': make_revit_zip(os.path.join(self.dir, 'n.zip'), years=()),
        }.items():
            with self.assertRaises(AI.InstallError, msg=label):
                AI.install('T3LabRevit', source=src)

    def test_installed_versions_per_vendor(self):
        su, gs, ad = (tempfile.mkdtemp() for _ in range(3))
        for name in ('SketchUp 2020', 'SketchUp 2024', 'SketchUp 2026', 'LayOut 2024'):
            os.makedirs(os.path.join(su, name))
        for name in ('Archicad 24', 'Archicad 27', 'ARCHICAD 28', 'BIMx'):
            os.makedirs(os.path.join(gs, name))
        for name in ('Revit 2021', 'Revit 2025', 'AutoCAD 2025'):
            os.makedirs(os.path.join(ad, name))
        tk = tempfile.mkdtemp()      # Program Files\Tekla Structures\<version>.0
        for name in ('2022.0', '2023.0', '2024.0', '2025.1', 'TeklaStructuresModels', '20'):
            os.makedirs(os.path.join(tk, name))
        self.assertEqual(AI.installed_years('sketchup', [su]), [2024, 2026])
        self.assertEqual(AI.installed_years('archicad', [gs]), [27, 28])
        self.assertEqual(AI.installed_years('revitmcp', [ad]), [2025])
        self.assertEqual(AI.installed_years('tekla', [tk]), [2023, 2024, 2025])


class ServiceTests(unittest.TestCase):
    def setUp(self):
        os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_addin_svc_')
        from Services import mcp_service as M
        self.M = M

    def test_connect_installs_then_writes_the_entry(self):
        M = self.M
        src = make_zip(os.path.join(tempfile.mkdtemp(), 'T3LabCAD.zip'))
        paths = M._get_paths_module()
        real_load = paths.load_settings
        paths.load_settings = lambda *a, **k: dict(real_load(*a, **k), T3LabCAD_addin_url=src)
        self.addCleanup(setattr, paths, 'load_settings', real_load)
        cfg = os.path.join(os.environ['APPDATA'], 'agy.json')
        real_resolve = M._resolve_client_path
        M._resolve_client_path = lambda spec: cfg
        self.addCleanup(setattr, M, '_resolve_client_path', real_resolve)
        ok, msg = M.MCPService.configure_client('antigravity', server='civil3d')
        self.assertTrue(ok, msg)
        with io.open(cfg, encoding='utf-8') as f:
            entry = json.load(f)['mcpServers']['t3lab-cad-mcp']
        self.assertTrue(entry['args'][-1].endswith('T3LabCAD/bridge.py'), entry)
        st = M.MCPService.app_bridge_status('autocad')
        self.assertTrue(st['installed'] and st['installable'])

    def test_connect_sketchup_writes_its_own_entry(self):
        M = self.M
        src = make_sketchup_zip(os.path.join(tempfile.mkdtemp(), 'T3LabSketchUp.zip'))
        paths = M._get_paths_module()
        real_load = paths.load_settings
        paths.load_settings = lambda *a, **k: dict(real_load(*a, **k), T3LabSketchUp_addin_url=src)
        self.addCleanup(setattr, paths, 'load_settings', real_load)
        cfg = os.path.join(os.environ['APPDATA'], 'agy.json')
        with io.open(cfg, 'w', encoding='utf-8') as f:
            json.dump({'mcpServers': {'t3lab-revit': {'command': 'py'}, 't3lab-cad-mcp': {'command': 'py'}}}, f)
        real_resolve = M._resolve_client_path
        M._resolve_client_path = lambda spec: cfg
        self.addCleanup(setattr, M, '_resolve_client_path', real_resolve)
        ok, msg = M.MCPService.configure_client('antigravity', server='sketchup')
        self.assertTrue(ok, msg)
        with io.open(cfg, encoding='utf-8') as f:
            servers = json.load(f)['mcpServers']
        self.assertTrue(servers['t3lab-sketchup-mcp']['args'][-1].endswith('T3LabSketchUp/bridge.py'), servers)
        self.assertEqual(servers['t3lab-sketchup-mcp']['args'][0], '-I')
        self.assertIn('t3lab-revit', servers)
        self.assertIn('t3lab-cad-mcp', servers)

    def test_connect_updates_an_installed_addin(self):
        M = self.M
        src = os.path.join(tempfile.mkdtemp(), 'T3LabCAD.zip')
        make_zip(src)
        paths = M._get_paths_module()
        real_load = paths.load_settings
        paths.load_settings = lambda *a, **k: dict(real_load(*a, **k), T3LabCAD_addin_url=src)
        self.addCleanup(setattr, paths, 'load_settings', real_load)
        M._addin_refreshed.clear()
        AI.install('T3LabCAD', source=src)                    # 1.1.0 already installed
        make_zip(src, extra={'T3LabCAD/tools_snapshot.json': '{}'})   # a newer release
        note = M.MCPService.update_addin('autocad')
        self.assertIn('Installed the T3Lab add-in', note)
        os.remove(src)                                        # offline now
        self.assertEqual(M.MCPService.update_addin('civil3d'), '')     # throttled
        M._addin_refreshed.clear()
        self.assertEqual(M.MCPService.update_addin('autocad'), '')     # failure is not fatal
        M._addin_refreshed.clear()
        make_zip(src)
        AI.install('T3LabCAD', source=src)
        self.assertEqual(M.MCPService.update_addin('autocad'), '')     # unchanged -> no note
        # One app's Update click: no 10-minute wait, and it always answers.
        self.assertIn('already the latest', M.MCPService.update_addin('autocad', force=True))
        make_zip(src, extra={'T3LabCAD/new_tool.json': '{}'})          # a newer release
        self.assertIn('Installed the T3Lab add-in',
                      M.MCPService.update_addin('autocad', force=True))
        os.remove(src)
        self.assertIn('not updated', M.MCPService.update_addin('autocad', force=True))

    def test_connect_all_waits_for_a_dead_network_once(self):
        M, calls = self.M, []
        M._addin_failed.clear()
        real = AI.install
        AI.install = lambda *a, **k: calls.append(1) or (_ for _ in ()).throw(
            AI.InstallError('offline'))
        self.addCleanup(setattr, AI, 'install', real)
        self.addCleanup(M._addin_failed.clear)
        for _ in range(3):
            self.assertIn('offline', M.MCPService.install_addin('autocad', retry=False)[1])
        self.assertEqual(len(calls), 1)
        M.MCPService.install_addin('autocad')               # the Install button always tries
        self.assertEqual(len(calls), 2)

    def test_only_one_click_apps_are_listed(self):
        keys = [a[0] for a in self.M.MCPService.autodesk_apps()]
        self.assertEqual(keys, ['autocad', 'civil3d', 'sketchup', 'archicad', 'tekla', 'revitmcp'])
        self.assertEqual(sorted(AI.PACKAGES),
                         ['T3LabArchicad', 'T3LabCAD', 'T3LabRevit', 'T3LabSketchUp', 'T3LabTekla'])
        servers = dict((a[0], a[2]) for a in self.M.MCPService.autodesk_apps())
        self.assertEqual(servers['sketchup'], 't3lab-sketchup-mcp')
        self.assertEqual(servers['archicad'], 't3lab-archicad-mcp')
        self.assertEqual(servers['tekla'], 't3lab-tekla-mcp')
        self.assertEqual(servers['revitmcp'], 't3lab-revit-mcp')
        self.assertNotEqual(servers['revitmcp'], self.M.MCP_SERVER_NAME)   # never overwrites T3Lab's own entry
        for app in keys:
            self.assertTrue(self.M.MCPService.app_bridge_status(app)['installable'], app)


if __name__ == '__main__':
    unittest.main()
