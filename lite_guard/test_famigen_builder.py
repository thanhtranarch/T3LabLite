"""FamilyGen.builder orchestration with stub Revit modules (no Revit needed).

Run:  python3 lite_guard/test_famigen_builder.py

Geometry creation itself (NewExtrusion, NewBlend, ...) is Revit's and still
needs a Revit check. What is covered here is everything around it: validation
before any document is opened, template resolution without silent fallback,
materials -> Material elements + one Material family parameter each + the
association of every solid, subcategories, created/set parameters, one
transaction committed or rolled back, SaveAs, LoadFamily and Close.
"""
import os
import sys
import tempfile
import types
import unittest

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)


# ── stub Revit API ───────────────────────────────────────────────────────────

class _Any(object):
    def __init__(self, *args, **kwargs):
        self.args = args

    def __getattr__(self, name):
        return _Any()

    def __call__(self, *args, **kwargs):
        return _Any()


class ForgeTypeId(object):
    def __init__(self, type_id):
        self.TypeId = type_id


class _Ns(object):
    pass


GroupTypeId = _Ns()
for _n in ('Materials', 'Geometry', 'Data', 'Text'):
    setattr(GroupTypeId, _n, ForgeTypeId('autodesk.parameter.group:' + _n.lower() + '-1.0.0'))
SpecTypeId = _Ns()
SpecTypeId.Length = ForgeTypeId('autodesk.spec.aec:length-2.0.0')
SpecTypeId.Number = ForgeTypeId('autodesk.spec:number-2.0.0')
SpecTypeId.Int = _Ns()
SpecTypeId.Int.Integer = ForgeTypeId('autodesk.spec:int64-2.0.0')
SpecTypeId.String = _Ns()
SpecTypeId.String.Text = ForgeTypeId('autodesk.spec:string-2.0.0')
SpecTypeId.Reference = _Ns()
SpecTypeId.Reference.Material = ForgeTypeId('autodesk.spec.reference:material-2.0.0')
SPEC_OF = {'length': SpecTypeId.Length, 'number': SpecTypeId.Number,
           'integer': SpecTypeId.Int.Integer, 'text': SpecTypeId.String.Text,
           'material': SpecTypeId.Reference.Material}


class ElementId(object):
    def __init__(self, value):
        self.value = value


class Color(object):
    def __init__(self, r, g, b):
        self.rgb = (r, g, b)


class Material(object):
    created = []

    def __init__(self, doc, name):
        self.Name = name
        self.Id = ElementId(name)
        self.Color = None
        self.Transparency = None
        self.Shininess = None
        self.Smoothness = None

    @staticmethod
    def Create(doc, name):
        mat = Material(doc, name)
        doc.elements[name] = mat
        return mat.Id


class Transaction(object):
    def __init__(self, doc, name):
        self.doc, self.name, self.state = doc, name, 'new'
        doc.transactions.append(self)

    def GetFailureHandlingOptions(self):
        return _Any()

    def SetFailureHandlingOptions(self, options):
        pass

    def Start(self):
        self.state = 'started'

    refuse = False

    def Commit(self):
        self.state = 'rolled back' if Transaction.refuse else 'committed'
        return self.state

    def RollBack(self):
        self.state = 'rolled back'

    def HasStarted(self):
        return self.state != 'new'

    def HasEnded(self):
        return self.state in ('committed', 'rolled back')

    def Dispose(self):
        pass


class FilteredElementCollector(object):
    def __init__(self, doc):
        self.doc = doc

    def OfClass(self, cls):
        return [e for e in self.doc.elements.values() if isinstance(e, cls)]

    def Dispose(self):
        pass


class SaveAsOptions(object):
    OverwriteExistingFile = False


class _BuiltInCategory(object):
    OST_Furniture = 'OST_Furniture'
    OST_GenericModel = 'OST_GenericModel'


class Category(object):
    @staticmethod
    def GetCategory(doc, bic):
        return 'category:' + bic


DB = types.ModuleType('Autodesk.Revit.DB')
for _name in ('Arc', 'CurveArrArray', 'CurveArray', 'Ellipse', 'FailureProcessingResult',
              'FailureSeverity', 'HermiteSpline', 'Line', 'Plane', 'ProfilePlaneLocation',
              'SketchPlane', 'XYZ', 'FamilySource'):
    setattr(DB, _name, _Any())
for _name in ('FamilyElementVisibility', 'FamilyElementVisibilityType', 'Options',
              'ReferenceArray', 'Transform', 'ViewType'):
    setattr(DB, _name, _Any())
for _name in ('Level', 'PlanarFace', 'ReferencePlane', 'Solid', 'View'):
    setattr(DB, _name, type(_name, (object,), {}))    # classes: OfClass / isinstance
DB.BuiltInParameter = _Ns()
DB.BuiltInParameter.MATERIAL_ID_PARAM = 'MATERIAL_ID_PARAM'
DB.TransactionStatus = _Ns()
DB.TransactionStatus.Committed = 'committed'
DB.IFailuresPreprocessor = object
DB.IFamilyLoadOptions = object
DB.BuiltInCategory = _BuiltInCategory
for _cls in (Category, Color, FilteredElementCollector, Material, SaveAsOptions, Transaction):
    setattr(DB, _cls.__name__, _cls)
DB.GroupTypeId, DB.SpecTypeId = GroupTypeId, SpecTypeId
revit = types.ModuleType('Autodesk.Revit')
revit.DB = DB
autodesk = types.ModuleType('Autodesk')
autodesk.Revit = revit
generic = types.ModuleType('System.Collections.Generic')
generic.List = _Any()
system = types.ModuleType('System')
collections_mod = types.ModuleType('System.Collections')
sys.modules.update({'Autodesk': autodesk, 'Autodesk.Revit': revit, 'Autodesk.Revit.DB': DB,
                    'System': system, 'System.Collections': collections_mod,
                    'System.Collections.Generic': generic})

from FamilyGen import builder  # noqa: E402
from Intelligence.family_schema import EXAMPLE_SCHEMA  # noqa: E402


# ── fake family document ─────────────────────────────────────────────────────

class Definition(object):
    def __init__(self, name, kind):
        self.Name = name
        self._spec = SPEC_OF.get(kind, ForgeTypeId('autodesk.spec:other-1.0.0'))

    def GetDataType(self):
        return self._spec


class FamilyParameter(object):
    def __init__(self, name, kind, group=None, instance=False):
        self.Definition = Definition(name, kind)
        self.kind, self.group, self.instance = kind, group, instance


class FamilyManager(object):
    def __init__(self, existing=()):
        self.Parameters = [FamilyParameter(n, k) for n, k in existing]
        self.CurrentType = None
        self.new_types, self.values, self.associations = [], {}, []

    def NewType(self, name):
        self.new_types.append(name)
        self.CurrentType = name

    def AddParameter(self, name, group, spec, instance):
        if any(p.Definition.Name == name for p in self.Parameters):
            raise ValueError('exists')
        kind = next(k for k, v in SPEC_OF.items() if v is spec)
        param = FamilyParameter(name, kind, group.TypeId, instance)
        self.Parameters.append(param)
        return param

    def Set(self, param, value):
        if self.CurrentType is None:
            raise RuntimeError('no current type')
        self.values[param.Definition.Name] = value

    def AssociateElementParameterToFamilyParameter(self, element_param, family_param):
        self.associations.append((element_param.owner, family_param.Definition.Name))


class ElementParam(object):
    def __init__(self, owner):
        self.owner = owner
        self.value = None

    def Set(self, value):
        self.value = value


class Form(object):
    def __init__(self, label):
        self.label = label
        self.Subcategory = None
        self.material_param = ElementParam(label)

    def get_Parameter(self, bip):
        return self.material_param if bip == 'MATERIAL_ID_PARAM' else None


class SubCategory(object):
    def __init__(self, name):
        self.Name = name


class Categories(object):
    def __init__(self, family_category):
        self.family_category = family_category

    def NewSubcategory(self, parent, name):
        sub = SubCategory(name)
        parent.SubCategories.append(sub)
        return sub


class FamilyDoc(object):
    def __init__(self, existing_params=()):
        self.elements = {}
        self.transactions = []
        self.FamilyManager = FamilyManager(existing_params)
        family_category = _Ns()
        family_category.SubCategories = [SubCategory('Hidden Lines')]
        self.OwnerFamily = _Ns()
        self.OwnerFamily.FamilyCategory = family_category
        self.Settings = _Ns()
        self.Settings.Categories = Categories(family_category)
        self.saved, self.closed, self.loaded_into = None, False, None
        self.IsFamilyDocument = True

    def GetElement(self, eid):
        return self.elements[eid.value]

    def SaveAs(self, path, options):
        self.saved = (path, options.OverwriteExistingFile)

    def Close(self, save):
        self.closed = True

    def LoadFamily(self, project, options):
        self.loaded_into = project
        return 'family'


class App(object):
    VersionNumber = "0000"          # no such Revit: never this PC's own templates

    def __init__(self, template_dir, doc):
        self.FamilyTemplatePath = template_dir
        self.doc = doc
        self.opened = []

    def NewFamilyDocument(self, template):
        self.opened.append(template)
        return self.doc


def fake_build_entry(self, geom, label):
    if geom.get('id') == 'Broken':
        return [], 'empty/invalid profile'
    return [Form(label)], None


class BuilderTests(unittest.TestCase):
    def setUp(self):
        self.templates = tempfile.mkdtemp()
        self.out = tempfile.mkdtemp()
        self._orig = builder.JsonFamilyBuilder._build_entry
        builder.JsonFamilyBuilder._build_entry = fake_build_entry

    def tearDown(self):
        builder.JsonFamilyBuilder._build_entry = self._orig

    def _template(self, name):
        open(os.path.join(self.templates, name), 'w').close()

    def test_materials_parameters_subcategories_and_association(self):
        doc = FamilyDoc(existing_params=[('Top Thickness', 'length'), ('Designer', 'text')])
        report = builder.build_into_document(doc, EXAMPLE_SCHEMA)
        fm = doc.FamilyManager
        self.assertEqual(doc.transactions[0].state, 'committed')
        self.assertEqual(fm.new_types, ['Side Table 500'])            # current type ensured
        self.assertEqual(sorted(report['materials_created']), ['Black Steel', 'Oak'])
        self.assertEqual(doc.elements['Oak'].Color.rgb, (0xB0, 0x80, 0x50))
        self.assertEqual(doc.elements['Black Steel'].Shininess, 90)
        self.assertEqual(sorted(report['material_parameters']), ['Frame Material', 'Top Material'])
        frame = next(p for p in fm.Parameters if p.Definition.Name == 'Frame Material')
        self.assertEqual((frame.kind, frame.group, frame.instance),
                         ('material', 'autodesk.parameter.group:materials-1.0.0', False))
        self.assertIs(fm.values['Top Material'].value, 'Oak')        # default = the material
        self.assertEqual(fm.associations, [('Top', 'Top Material'), ('Leg', 'Frame Material'),
                                           ('Base', 'Frame Material')])
        self.assertAlmostEqual(fm.values['Top Thickness'], 30 / 304.8)
        self.assertEqual(fm.values['Designer'], 'T3Lab')
        self.assertEqual(report['parameters_created'], [])
        self.assertEqual(report['subcategories'], ['Top', 'Legs'])
        self.assertEqual((report['built'], report['total'], report['skipped']), (3, 3, []))

    def test_missing_parameters_are_created_with_their_type(self):
        doc = FamilyDoc()
        schema = dict(EXAMPLE_SCHEMA)
        schema['parameters'] = [{'name': 'Seats', 'type': 'integer', 'value': 4, 'instance': True},
                                {'name': 'Leg Gap', 'value': 120}]
        report = builder.build_into_document(doc, schema)
        fm = doc.FamilyManager
        self.assertEqual(report['parameters_created'], ['Seats', 'Leg Gap'])
        seats = next(p for p in fm.Parameters if p.Definition.Name == 'Seats')
        self.assertEqual((seats.kind, seats.instance), ('integer', True))
        self.assertEqual(fm.values['Seats'], 4)
        self.assertAlmostEqual(fm.values['Leg Gap'], 120 / 304.8)

    def test_existing_non_material_parameter_is_not_hijacked(self):
        doc = FamilyDoc(existing_params=[('Top Material', 'text')])
        report = builder.build_into_document(doc, EXAMPLE_SCHEMA)
        self.assertIn('not a Material parameter', '\n'.join(report['warnings']))
        self.assertNotIn(('Top', 'Top Material'), doc.FamilyManager.associations)

    def test_rolled_back_commit_is_an_error(self):
        self._template('Metric Furniture.rft')
        doc = FamilyDoc()
        Transaction.refuse = True
        try:
            with self.assertRaises(builder.FamilyBuildError):
                builder.create_family(App(self.templates, doc), EXAMPLE_SCHEMA, self.out)
        finally:
            Transaction.refuse = False
        self.assertIsNone(doc.saved)
        self.assertTrue(doc.closed)

    def test_replaced_file_is_reported(self):
        self._template('Metric Furniture.rft')
        run = lambda: builder.create_family(  # noqa: E731
            App(self.templates, FamilyDoc()), EXAMPLE_SCHEMA, self.out)
        report = run()
        self.assertFalse(report['replaced'])
        open(report['saved_path'], 'w').close()
        report = run()
        self.assertTrue(report['replaced'])
        self.assertIn('replaced the file', '\n'.join(builder.report_lines(report)))

    def test_open_family_keeps_its_current_type(self):
        doc = FamilyDoc()
        fm = doc.FamilyManager
        fm.CurrentType, fm.Types, renamed = 'My Type', [], []
        fm.RenameCurrentType = renamed.append
        schema = dict(EXAMPLE_SCHEMA, types=[{'name': 'A', 'values': {}}])
        builder.build_into_document(doc, schema)
        self.assertEqual((renamed, fm.new_types), ([], ['A']))

    def test_clockwise_arc_is_created_and_reversed(self):
        made = []

        class FakeArc(object):
            @staticmethod
            def Create(center, r, a0, a1, ax, ay):
                if a0 >= a1:
                    raise ValueError('start must be less than end')
                made.append((a0, a1))
                return types.SimpleNamespace(CreateReversed=lambda: 'reversed')

        b = object.__new__(builder.JsonFamilyBuilder)
        b._json_point = lambda p, plane: p
        old, builder.Arc = builder.Arc, FakeArc
        try:
            arc = {'type': 'Arc', 'center': [0, 0, 0], 'radius': 10}
            self.assertEqual(b._json_curve(dict(arc, start_angle=1.5, end_angle=0.0),
                                           ('z', 0.0)), 'reversed')
            self.assertNotEqual(b._json_curve(dict(arc, start_angle=0.0, end_angle=1.5),
                                              ('z', 0.0)), 'reversed')
        finally:
            builder.Arc = old
        self.assertEqual(made, [(0.0, 1.5), (0.0, 1.5)])

    def test_invalid_schema_opens_no_document(self):
        doc = FamilyDoc()
        app = App(self.templates, doc)
        bad = dict(EXAMPLE_SCHEMA, family_category='Spaceship')
        with self.assertRaises(builder.FamilyBuildError) as ctx:
            builder.create_family(app, bad, self.out)
        self.assertIn('nothing was created', str(ctx.exception))
        self.assertEqual(app.opened, [])

    def test_create_save_load_close(self):
        self._template('Furniture.rft')
        doc = FamilyDoc()
        app = App(self.templates, doc)
        project = _Ns()
        project.IsFamilyDocument = False
        report = builder.create_family(app, EXAMPLE_SCHEMA, self.out, project_doc=project,
                                       load_into_project=True)
        self.assertEqual(app.opened, [os.path.join(self.templates, 'Furniture.rft')])
        self.assertEqual(doc.saved, (os.path.join(self.out, 'Side Table 500.rfa'), True))
        self.assertIs(doc.loaded_into, project)
        self.assertTrue(report['loaded'] and doc.closed)
        self.assertEqual(report['category'], 'Furniture')
        self.assertIn('Saved to:', '\n'.join(builder.report_lines(report)))

    def test_missing_template_uses_generic_model_and_says_so(self):
        self._template('Metric Generic Model.rft')
        doc = FamilyDoc()
        report = builder.create_family(App(self.templates, doc), EXAMPLE_SCHEMA, self.out)
        self.assertEqual(doc.OwnerFamily.FamilyCategory, 'category:OST_Furniture')
        self.assertIn('Generic Model template', report['warnings'][-1] + ' '.join(report['warnings']))

    def test_hosted_category_without_template_is_an_error(self):
        self._template('Generic Model.rft')
        schema = dict(EXAMPLE_SCHEMA, family_category='Door')
        app = App(self.templates, FamilyDoc())
        with self.assertRaises(builder.FamilyBuildError) as ctx:
            builder.create_family(app, schema, self.out)
        self.assertIn("'Door' family template", str(ctx.exception))
        self.assertEqual(app.opened, [])

    def test_nothing_built_rolls_back_and_saves_nothing(self):
        self._template('Furniture.rft')
        doc = FamilyDoc()
        schema = dict(EXAMPLE_SCHEMA)
        schema['geometry'] = [dict(EXAMPLE_SCHEMA['geometry'][0], id='Broken')]
        with self.assertRaises(builder.FamilyBuildError):
            builder.create_family(App(self.templates, doc), schema, self.out)
        self.assertEqual(doc.transactions[0].state, 'rolled back')
        self.assertIsNone(doc.saved)
        self.assertTrue(doc.closed)


# ── nested families (FamilyGen/nested.py) ────────────────────────────────────

structure = types.ModuleType('Autodesk.Revit.DB.Structure')
structure.StructuralType = _Ns()
structure.StructuralType.NonStructural = 'NonStructural'
sys.modules['Autodesk.Revit.DB.Structure'] = structure


class _Symbol(object):
    IsActive = False

    def Activate(self):
        self.IsActive = True


class _Family(object):
    def GetFamilySymbolIds(self):
        return [ElementId('symbol')]


class NestDoc(FamilyDoc):
    """A family document that takes nested families and instances."""

    def __init__(self, loadable=True):
        FamilyDoc.__init__(self)
        self.loadable, self.loaded_families, self.instances = loadable, [], []
        self.FamilyCreate = _Ns()
        self.FamilyCreate.NewFamilyInstance = lambda point, symbol, kind: self.instances.append(symbol)
        self.Regenerate = lambda: None

    def LoadFamily(self, target, options):
        if not target.loadable:
            return None
        target.elements['symbol'] = _Symbol()
        target.loaded_families.append(self)
        return _Family()


class NestApp(App):
    def __init__(self, template_dir, docs):
        App.__init__(self, template_dir, None)
        self.docs = list(docs)

    def NewFamilyDocument(self, template):
        self.opened.append(template)
        return self.docs.pop(0)


def _leg(instance, x):
    return {'id': instance + '_leg', 'type': 'Cylinder', 'start': [x, 0, 0], 'end': [x, 0, 400],
            'radius': 20, 'component': {'name': 'Leg', 'instance': instance, 'origin': [x, 0, 400]}}


NESTED_SCHEMA = {
    'schema_version': 2, 'family_name': 'Bench', 'family_category': 'Furniture', 'nested': True,
    'components': [{'name': 'Leg', 'parameters': [{'name': 'Leg length', 'type': 'length',
                                                   'value': 400}]}],
    'geometry': [{'id': 'Seat', 'type': 'Extrusion', 'extrusion_start': 400, 'extrusion_end': 430,
                  'profile': [{'type': 'Circle', 'center': [0, 0, 0], 'radius': 300}]},
                 _leg('leg_a', -200), _leg('leg_b', 200)],
}


class NestedTests(BuilderTests):
    def test_plan_one_family_per_component_placed_by_translation(self):
        from FamilyGen import nested
        host, comps, notes = nested.plan(NESTED_SCHEMA)
        self.assertEqual([g['id'] for g in host['geometry']], ['Seat'])
        self.assertEqual((len(comps), notes), (1, []))
        comp = comps[0]
        self.assertEqual(comp['at'], [[-200.0, 0.0, 400.0], [200.0, 0.0, 400.0]])
        inner = comp['schema']
        self.assertEqual((inner['family_name'], inner['family_category']), ('Bench - Leg', 'Furniture'))
        self.assertEqual(inner['geometry'][0]['start'], [0, 0, -400])     # part coordinates
        self.assertNotIn('component', inner['geometry'][0])
        names = [p['name'] for p in inner['parameters']]
        self.assertTrue(set(['Leg length', 'Width', 'Depth', 'Height', 'Description']) <= set(names))
        self.assertEqual(builder.validate_family_schema(inner)[0], [])
        self.assertIn('component', NESTED_SCHEMA['geometry'][1])           # input untouched
        self.assertEqual(nested.plan(dict(NESTED_SCHEMA, nested=False))[1], [])

    def test_parts_that_differ_are_not_one_family(self):
        from FamilyGen import nested
        short = _leg('leg_b', 200)
        short['end'] = [200, 0, 300]
        schema = dict(NESTED_SCHEMA, geometry=NESTED_SCHEMA['geometry'][:2] + [short])
        host, comps, notes = nested.plan(schema)
        self.assertEqual([len(c['at']) for c in comps], [1])
        self.assertIn('leg_b_leg', [g['id'] for g in host['geometry']])
        self.assertTrue(notes)

    def test_nested_families_are_built_loaded_and_placed(self):
        self._template('Furniture.rft')
        host, part = NestDoc(), NestDoc()
        report = builder.create_family(NestApp(self.templates, [host, part]), NESTED_SCHEMA, self.out)
        self.assertEqual(part.saved[0], os.path.join(self.out, 'Bench parts', 'Bench - Leg.rfa'))
        self.assertEqual(host.loaded_families, [part])
        self.assertEqual(len(host.instances), 2)
        self.assertTrue(host.elements['symbol'].IsActive)
        self.assertEqual(report['nested'], [{'family': 'Bench - Leg', 'instances': 2,
                                             'path': part.saved[0]}])
        self.assertEqual((report['built'], report['total']), (1, 1))       # the seat only
        self.assertNotIn('family_element', report)
        self.assertTrue(part.closed and host.closed)
        self.assertIn('Nested families: Bench - Leg x2', '\n'.join(builder.report_lines(report)))

    def test_a_nested_family_that_fails_is_built_flat_in_the_host(self):
        self._template('Furniture.rft')
        host, part = NestDoc(loadable=False), NestDoc()
        report = builder.create_family(NestApp(self.templates, [host, part]), NESTED_SCHEMA, self.out)
        self.assertEqual((report['nested'], report['built'], host.instances), ([], 3, []))
        self.assertIn("Nested family 'Leg' was not made", ' '.join(report['warnings']))


if __name__ == '__main__':
    unittest.main()
