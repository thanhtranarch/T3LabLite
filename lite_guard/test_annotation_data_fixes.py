# -*- coding: utf-8 -*-
"""Pure logic of the Annotation & Data tools (ManaSelect, AutoDimension, IFC-SG,
ManaContains, ManaPara, Dim Text): functions are cut out of the source and run
on fakes, no Revit.

Run: python3 lite_guard/test_annotation_data_fixes.py
"""
import ast
import io
import os
import re
import sys
import types
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)
from Snippets import param_transfer as pt       # noqa: E402
from Snippets import schedule_data as sd        # noqa: E402


def cut(path, *names, **scope):
    """Namespace holding the functions / classes `names` of a module."""
    with io.open(os.path.join(LIB, path), encoding='utf-8-sig') as f:
        tree = ast.parse(f.read())
    found = [n for n in ast.walk(tree)
             if isinstance(n, (ast.FunctionDef, ast.ClassDef)) and n.name in names]
    missing = set(names) - set(n.name for n in found)
    if missing:
        raise AssertionError('{} not in {}'.format(sorted(missing), path))
    for n in found:
        n.decorator_list = []
    ns = dict(scope)
    exec(compile(ast.Module(body=found, type_ignores=[]), path, 'exec'), ns)
    return ns


def eid(value):
    return NS(Value=value)


def eid_int(element_id):
    return element_id.Value


class V(object):
    """XYZ."""

    def __init__(self, x, y, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)

    def __add__(self, o):
        return V(self.X + o.X, self.Y + o.Y, self.Z + o.Z)

    def __sub__(self, o):
        return V(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def DotProduct(self, o):
        return self.X * o.X + self.Y * o.Y + self.Z * o.Z

    def GetLength(self):
        return self.DotProduct(self) ** 0.5

    def DistanceTo(self, o):
        return (self - o).GetLength()


class Segment(object):
    def __init__(self, a, b):
        self.ends = (a, b)

    def GetEndPoint(self, i):
        return self.ends[i]

    def Tessellate(self):
        return list(self.ends)


class Bindings(object):
    def __init__(self, pairs=()):
        self.pairs = list(pairs)
        self.inserted = []

    def ForwardIterator(self):
        pairs, state = self.pairs, {'i': -1}

        class It(object):
            Key = property(lambda s: pairs[state['i']][0])
            Current = property(lambda s: pairs[state['i']][1])

            def Reset(self):
                state['i'] = -1

            def MoveNext(self):
                state['i'] += 1
                return state['i'] < len(pairs)
        return It()

    def ReInsert(self, *args):
        return True


class ManaSelect(unittest.TestCase):
    def handler(self, owner=None):
        return cut('GUI/ManaSelectDialog.py', '_ActionHandler', IExternalEventHandler=object,
                   clr_namespace=lambda n: n)['_ActionHandler'](owner)

    def test_a_refresh_does_not_replace_a_waiting_delete(self):
        ran = []
        delete, refresh = (lambda: ran.append('delete')), (lambda: ran.append('refresh'))
        h = self.handler()
        for action in (delete, refresh, refresh):
            h.set_action(action)
        h.Execute(None)
        self.assertEqual(ran, ['delete', 'refresh'])
        h.Execute(None)
        self.assertEqual(len(ran), 2)

    def test_nothing_queued_runs_after_a_project_switch(self):
        ran = []
        owner = NS(_follow_active_document=lambda uiapp: True)
        h = self.handler(owner)
        h.set_action(lambda: ran.append(1))
        h.Execute(None)
        self.assertEqual(ran, [])
        self.assertFalse(owner._in_api_context)

    def test_switching_project_reloads_the_tree(self):
        follow = cut('GUI/ManaSelectDialog.py', '_follow_active_document',
                     same_doc=lambda a, b: a is b)['_follow_active_document']
        a, b, log = NS(Title='A'), NS(Title='B'), []
        win = NS(doc=a, uidoc=None, _doc_title='A', _title_of=lambda d: d.Title,
                 _reload_explore_impl=lambda: log.append('reload'), _set_status=log.append)
        self.assertFalse(follow(win, NS(ActiveUIDocument=NS(Document=a))))
        self.assertTrue(follow(win, NS(ActiveUIDocument=NS(Document=b))))
        self.assertIs(win.doc, b)
        self.assertEqual(log[0], 'reload')

    def test_pinned_and_missing_elements_are_left_out(self):
        model = {1: NS(Pinned=False), 2: NS(Pinned=True)}
        fn = cut('GUI/ManaSelectDialog.py', '_deletable')['_deletable']
        self.assertEqual(fn(NS(doc=NS(GetElement=model.get)), [1, 2, 3]), ([1], 1, 1))


class AutoDimension(unittest.TestCase):
    def test_views_that_share_a_name_all_stay_in_the_list(self):
        fn = cut('GUI/AutoDimensionDialog.py', '_view_labels', element_id_int=eid_int,
                 _VIEW_KINDS={'FloorPlan': 'Floor Plan'})['_view_labels']
        views = [NS(Name='L1', ViewType=t, Id=eid(i)) for i, t in
                 enumerate(('FloorPlan', 'CeilingPlan', 'FloorPlan'))]
        self.assertEqual(list(fn(views).values()), views)

    def test_a_two_reference_dimension_is_its_own_segment(self):
        fn = cut('GUI/AutoDimensionDialog.py', '_short_segments')['_short_segments']
        self.assertEqual(fn(NS(Segments=[], Value=0.5), 1.0), 1)
        self.assertEqual(fn(NS(Segments=[NS(Value=0.5), NS(Value=2.0)], Value=None), 1.0), 1)


class IfcSg(unittest.TestCase):
    def scope(self):
        class Target(object):
            def __init__(self, entity='', ok=True):
                self.entity, self.ok = entity, ok

        def write(target, value, use_type=True):
            if target.ok:
                target.entity = value
            return target.ok
        ns = cut('GUI/IFCSGDialog.py', '_write_ifc_target', 'write_ifc_row', '_same_entity',
                 'plan_auto_rows', _eid_int=eid_int, get_ifc_export_as=lambda t: t.entity,
                 set_ifc_export_as=write, get_ifc_predefined_type=lambda t: '',
                 set_ifc_predefined_type=lambda t, v: True, set_ifc_object_type=lambda t, v: True)
        return ns, Target

    def test_every_instance_is_written_and_a_refusal_shows(self):
        ns, Target = self.scope()
        items = [Target(), Target(), Target(ok=False)]
        row = NS(_type_elem=None, _items=[{'elem': t} for t in items])
        self.assertEqual(ns['write_ifc_row'](row, 'IfcWall', '', '', False),
                         (False, '2 of 3 instance(s)'))
        self.assertEqual([t.entity for t in items], ['IfcWall', 'IfcWall', ''])

    def test_a_type_parameter_counts_for_the_instance(self):
        def param(name, value):
            return NS(Definition=NS(Name=name), HasValue=True, StorageType='s',
                      AsString=lambda: value)
        ns = cut('GUI/IFCSGDialog.py', '_check_param_has_value', '_own_param_has_value',
                 _eid_int=eid_int, ElementId=NS(InvalidElementId=eid(-1)),
                 StorageType=NS(String='s', Integer='i', Double='d', ElementId='e'))
        def element(p, **more):
            return NS(LookupParameter=lambda name: p if p.Definition.Name == name else None, **more)
        door = element(param('Mark', ''), GetTypeId=lambda: eid(9))
        me = NS(_type_values={}, _own_param_has_value=ns['_own_param_has_value'],
                doc=NS(GetElement=lambda i: element(param('FireRating', '2h'))))
        self.assertEqual([ns['_check_param_has_value'](me, door, n)
                          for n in ('FireRating', 'Mark', 'Agency')], [True, False, False])

    def test_auto_assign_keeps_a_value_the_user_set(self):
        ns, Target = self.scope()
        mine, empty = Target('IfcSlab'), Target()
        row = NS(_type_elem=None, _items=[{'elem': mine}, {'elem': empty}])
        ns['write_ifc_row'](row, 'IfcWall', '', '', False, keep_existing=True)
        self.assertEqual((mine.entity, empty.entity), ('IfcSlab', 'IfcWall'))

    def test_a_type_two_components_claim_is_not_assigned(self):
        ns, _ = self.scope()

        def row(i, status='Not Set', entity=''):
            return NS(_items=[{'elem': NS(Id=eid(i))}], Status=status, Family='F',
                      TypeName=str(i), CurEntity=entity)
        both, alone = row(1), row(2)
        other = row(3, 'No Sub', 'IfcSlab')
        plan, shared, others = ns['plan_auto_rows'](
            [('Wall', 'IfcWall', [both, alone, other]), ('Parapet', 'IfcWall', [both])])
        self.assertEqual((plan, shared, others), ({'Wall': [alone]}, 1, 1))


class ManaContains(unittest.TestCase):
    P = 'GUI/ManaContainsDialog.py'

    def test_the_active_project_is_read_at_every_click(self):
        new = NS(doc=object(), uidoc=object())
        ns = cut(self.P, 'main', revit=new, doc='old', uidoc='old', show_error=lambda *a, **k: None,
                 ContainsManagerWindow=lambda *a: NS(ShowDialog=lambda: None), traceback=NS())
        try:
            ns['main']()
        except Exception:
            pass
        self.assertIs(ns['doc'], new.doc)

    def test_a_hole_is_outside_the_area(self):
        ns = cut(self.P, 'pt_in_poly', 'in_area_2d')
        outer = [(0, 0), (10, 0), (10, 10), (0, 10)]
        hole = [(4, 4), (6, 4), (6, 6), (4, 6)]
        self.assertTrue(ns['in_area_2d']((2, 2), [outer, hole]))
        self.assertFalse(ns['in_area_2d']((5, 5), [outer, hole]))

    def test_an_area_only_holds_its_own_storey(self):
        ns = cut(self.P, 'on_area_level')
        here, above = NS(level_id=1), NS(level_id=2)
        no_level = NS(level_id=None, bbox=NS(Min=V(0, 0, 20), Max=V(0, 0, 21)))
        storey = (1, 0.0, 10.0)
        self.assertEqual([ns['on_area_level'](e, storey) for e in (here, above, no_level)],
                         [True, False, False])

    def test_a_point_below_a_mass_is_outside(self):
        class Solid(object):
            def IntersectWithCurve(self, line, opts):       # solid fills z 10..20
                z = max(line.GetEndPoint(0).Z, 10.0)
                return NS(SegmentCount=1 if z < 20 else 0,
                          GetCurveSegment=lambda i: Segment(V(0, 0, z), V(0, 0, 20)))
        inside = cut(self.P, 'point_in_solid', XYZ=V, DB=NS(
            Line=NS(CreateBound=Segment),
            SolidCurveIntersectionOptions=lambda: NS()))['point_in_solid']
        self.assertEqual([inside(V(0, 0, z), Solid()) for z in (5, 15, 25)],
                         [False, True, False])

    def test_floors_bounding_a_room_come_from_its_faces(self):
        class Floor(object):
            pass
        infos = [NS(SpatialBoundaryElement=NS(HostElementId=eid(i)), SubfaceType=side)
                 for i, side in ((7, 'bottom'), (8, 'top'))]
        results = NS(GetGeometry=lambda: NS(Faces=['f']), GetBoundaryFaceInfo=lambda face: infos)
        ns = cut(self.P, 'get_boundary_elements', _eid_int=eid_int,
                 doc=NS(GetElement=lambda i: Floor()),
                 SpatialElementBoundaryOptions=lambda: NS(),
                 SpatialElementBoundaryLocation=NS(Finish=0),
                 DB=NS(Floor=Floor, SubfaceType=NS(Top='top'),
                       SpatialElementGeometryCalculator=lambda *a: NS(
                           CalculateSpatialElementGeometry=lambda room: results)))
        self.assertEqual(ns['get_boundary_elements'](NS()), {7})    # not the slab overhead

    def test_a_door_is_in_both_rooms_it_opens_to(self):
        fn = cut(self.P, 'rooms_served', _eid_int=eid_int)['rooms_served']
        self.assertEqual(fn(NS(FromRoom=NS(Id=eid(1)), ToRoom=None)), {1})
        self.assertEqual(fn(NS()), set())

    def probe_scope(self):
        """Probe and the checks, from source (decorators kept), counting the slow reads."""
        names = {'flat_box', 'near_box', 'Probe', 'LazyGeometry', 'check_element_in_room',
                 'check_element_in_space', 'check_element_in_spatial'}
        with io.open(os.path.join(LIB, self.P), encoding='utf-8-sig') as f:
            body = [n for n in ast.parse(f.read()).body if getattr(n, 'name', None) in names]
        self.assertEqual(len(body), len(names))
        reads = []

        def count(name, value):
            return lambda *a: reads.append(name) or value(*a)
        ns = dict(ROOMS='r', SPACES='s', AREAS='a', ZONES='z', MASSES='m', SCOPEBOXES='b',
                  _eid_int=eid_int, rooms_served=lambda e: set(),
                  get_check_points_3d=count('points', lambda e: [e.at]),
                  get_elem_bbox=lambda e: e.box,
                  get_boundary_elements=count('boundary', lambda e: {7}),
                  in_room=count('in_room', lambda room, p: p.X < 10))
        exec(compile(ast.Module(body=body, type_ignores=[]), self.P, 'exec'), ns)
        return ns, reads

    def test_boundaries_are_read_once_and_only_for_ticked_rooms(self):
        ns, reads = self.probe_scope()

        class Item(ns['LazyGeometry']):
            def __init__(self, i, x):
                self.spatial_type, self.element_id = 'r', i
                self.element = NS(box=NS(Min=V(x, 0, 0), Max=V(x + 10, 10, 10)))
        rooms = [Item(1, 0), Item(2, 500), Item(3, 900)]
        self.assertEqual(reads, [])                          # opening the window reads nothing
        chair = ns['Probe'](NS(Id=eid(5), at=V(5, 5, 1)))
        wall = ns['Probe'](NS(Id=eid(7), at=V(-50, 0, 0)))
        inside = ns['check_element_in_spatial']
        self.assertEqual([[inside(p, r) for r in rooms[:2]] for p in (chair, wall)],
                         [[True, False], [True, True]])      # 7 bounds the rooms
        self.assertEqual(reads.count('boundary'), 2)
        self.assertEqual(reads.count('points'), 1)           # one read per element, not per room
        self.assertEqual(reads.count('in_room'), 1)          # the far room was ruled out by its box

    def test_mass_box_is_in_model_coordinates(self):
        box = NS(Min=V(-1, -1, -1), Max=V(1, 1, 1),
                 Transform=NS(OfPoint=lambda p: V(p.X + 100, p.Y, p.Z)))
        fn = cut(self.P, 'get_solid_bbox', XYZ=V, DB=NS(BoundingBoxXYZ=lambda: NS()))
        out = fn['get_solid_bbox'](NS(GetBoundingBox=lambda: box))
        self.assertEqual((out.Min.X, out.Max.X), (99, 101))

    def test_a_rotated_scope_box_keeps_its_shape(self):
        inside = cut(self.P, 'point_in_frame')['point_in_frame']
        frame = (V(0, 0), [V(10, 10), V(-10, 10), V(0, 0, 10)])        # 45 degrees
        self.assertTrue(inside(V(0, 10, 5), frame))
        self.assertFalse(inside(V(9, 1, 5), frame))                    # in the straight box

    def test_overwriting_values_is_asked(self):
        asked = []
        ns = cut(self.P, 'confirm_overwrite', get_param_value=lambda e, n: e,
                 confirm=lambda text, **k: asked.append(text))
        self.assertTrue(ns['confirm_overwrite']([('', 'A'), ('A', 'A')], 'Comments', None))
        self.assertEqual(asked, [])
        self.assertFalse(ns['confirm_overwrite']([('x', 'A'), ('y', '')], 'Comments', None))
        self.assertIn('on 2 of 2', asked[0])
        self.assertIn('1 of them will be CLEARED', asked[0])


class ManaPara(unittest.TestCase):
    P = 'GUI/ManaParaDialog.py'

    def test_categories_the_dialog_does_not_list_stay_bound(self):
        cats = [NS(Id=eid(i)) for i in range(4)]
        fn = cut(self.P, '_split_categories', _eid_int=eid_int)['_split_categories']
        removed, kept = fn(cats[:3], [cats[0], cats[3]], [cats[0], cats[1], cats[3]])
        self.assertEqual((removed, kept), ([cats[1]], [cats[2]]))

    def adder(self, user_file=None, bound=()):
        made = []

        class Temp(object):
            def __init__(self, app):
                pass

            def __enter__(self):
                return NS(definition=lambda info, guid: made.append(
                    (info.name, guid, info.spec_id)) or 'def')

            def __exit__(self, *exc):
                return False
        spec = NS(TypeId='autodesk.spec:spec.string-2.0.0')
        bindings = Bindings(bound)
        inserted = []
        fake_pt = NS(_TempSharedFile=Temp, ParamInfo=pt.ParamInfo, _reinsert=lambda *a: True,
                     project_param_guid=pt.project_param_guid)

        class CategorySet(list):
            Size = property(len)
            Insert = list.append
            Contains = list.__contains__
        db = types.ModuleType('Autodesk.Revit.DB')
        db.CategorySet, db.InstanceBinding = CategorySet, lambda c: c
        db.Category = NS(GetCategory=lambda d, b: NS(AllowsBoundParameters=True))
        mods = {'Autodesk': types.ModuleType('Autodesk'),
                'Autodesk.Revit': types.ModuleType('Autodesk.Revit'), 'Autodesk.Revit.DB': db}
        saved = {k: sys.modules.get(k) for k in mods}
        sys.modules.update(mods)
        self.addCleanup(lambda: [sys.modules.__setitem__(k, v) if v else sys.modules.pop(k, None)
                                 for k, v in saved.items()])
        ns = cut(self.P, 'ParameterAdder', pt=fake_pt, CATEGORY_MAP={'Walls': 1},
                 DB=NS(SpecTypeId=NS(String=NS(Text=spec))),
                 _bind_param_insert=lambda d, defn, b, g: inserted.append(defn) or True)
        app = NS(SharedParametersFilename='mine.txt' if user_file else '',
                 OpenSharedParameterFile=lambda: user_file)
        return ns['ParameterAdder'](NS(ParameterBindings=bindings), app), made, inserted

    @staticmethod
    def req(name):
        return NS(name=name, selected=True, categories=['Walls'], group_pg='PG_IFC', status='')

    def test_same_name_gives_the_same_guid_in_every_project(self):
        guids = []
        for _ in range(2):
            adder, made, _ins = self.adder()
            self.assertEqual(adder.add_parameters([self.req('AGF_Name')])[0]['status'], 'OK')
            guids.append(made[0][1])
        self.assertEqual(guids[0], guids[1])

    def test_the_users_shared_parameter_file_wins(self):
        mine = 'aaaaaaaa-0000-4000-8000-000000000001'
        d = NS(Name='AGF_Name', GUID=mine, Visible=True, GetDataType=lambda: 'number')
        adder, made, _ins = self.adder(NS(Groups=[NS(Definitions=[d])]))
        adder.add_parameters([self.req('AGF_Name')])
        self.assertEqual(made, [('AGF_Name', mine, 'number')])

    def test_a_parameter_in_the_project_keeps_its_definition(self):
        cats = []
        existing = NS(Categories=NS(Contains=lambda c: False, Insert=cats.append))
        adder, made, inserted = self.adder(bound=[(NS(Name='AGF_Name'), existing)])
        self.assertEqual(adder.add_parameters([self.req('AGF_Name')])[0]['status'], 'UPDATED')
        self.assertEqual((made, inserted, len(cats)), ([], [], 1))

    def test_the_users_file_is_put_back_when_the_temporary_one_fails(self):
        app = NS(SharedParametersFilename='mine.txt', OpenSharedParameterFile=lambda: None)
        with self.assertRaises(Exception):
            with pt._TempSharedFile(app):
                pass
        self.assertEqual(app.SharedParametersFilename, 'mine.txt')


class ScheduleData(unittest.TestCase):
    def test_multi_line_text_is_not_a_change(self):
        fields = [{'name': 'Comments', 'can_edit': True}]
        self.assertEqual(sd.diff_rows('S', fields, {1: ['a\r\nb']}, [(1, {'Comments': 'a\nb'})]), [])
        self.assertEqual(len(sd.diff_rows('S', fields, {1: ['a\r\nb']},
                                          [(1, {'Comments': 'a\nc'})])), 1)

    def test_a_split_schedule_is_placed_once(self):
        def inst(segment, x):
            return NS(ScheduleId=eid(5), OwnerViewId=eid(1), Point=x, Rotation=None,
                      IsTitleblockRevisionSchedule=False, SegmentIndex=segment)

        def places(items):
            db = NS(ScheduleSheetInstance=1, FilteredElementCollector=lambda d: NS(
                OfClass=lambda c: items))
            return cut('Snippets/excel_table_revit.py', '_sheet_placements', DB=db,
                       eid_value=eid_int)['_sheet_placements'](None, eid(5))
        self.assertEqual([p[1:] for p in places([inst(1, 'b'), inst(0, 'a')])],
                         [('a', None, True)])
        self.assertEqual([p[1:] for p in places([inst(-1, 'a')])], [('a', None, False)])

    def test_a_type_parameter_is_recognised(self):
        elem = NS(GetTypeId=lambda: eid(9))
        self.assertTrue(sd._is_on_type(NS(Element=NS(Id=eid(9))), elem))
        self.assertFalse(sd._is_on_type(NS(Element=NS(Id=eid(1))), elem))


class DimText(unittest.TestCase):
    def dim(self, value, shape='Linear', refuse=False):
        class Dim(object):
            def __setattr__(self, name, v):
                if refuse:
                    raise ValueError('locked')
                object.__setattr__(self, name, v)
        d = Dim()
        for k, v in dict(Value=value, DimensionShape=shape, HasOneSegment=lambda: True,
                         Id=value, leader=1).items():
            object.__setattr__(d, k, v)
        para = NS(IsReadOnly=False, Set=lambda v: object.__setattr__(d, 'leader', v),
                  Definition=NS(Name='Fuehrungslinie'))
        object.__setattr__(d, 'get_Parameter', lambda bip: para)
        object.__setattr__(d, 'GetOrderedParameters', lambda: [para])
        return d

    def apply(self, dims, **kwargs):
        class Tx(object):
            def __init__(self, *a):
                self.on = False

            def Start(self):
                self.on = True

            def Commit(self):
                self.on = False

            RollBack = Commit

            def HasStarted(self):
                return True

            def HasEnded(self):
                return not self.on

            def __enter__(self):
                return self

            def __exit__(self, *exc):
                return False
        ns = cut('GUI/DimTextDialog.py', 'apply_dim_text', '_set_dim_text', '_turn_off_leader',
                 '_length_of', Transaction=Tx, SubTransaction=Tx, disposing=lambda t: t, doc=None,
                 committed=lambda t: t.Commit() is None, short_error=str,
                 BuiltInParameter=NS(DIM_LEADER=1))
        return ns['apply_dim_text'](dims, 'P', '', '', '', '', **kwargs)

    def test_only_what_passed_the_filter_is_counted_and_touched(self):
        big, small, angle = self.dim(5.0), self.dim(1.0), self.dim(6.0, 'Angular')
        out = self.apply([big, small, angle], leader_off=True, filter_fn=lambda v: v > 2)
        self.assertEqual(out, (1, 2, 0, []))
        self.assertEqual((big.leader, small.leader), (0, 1))

    def test_one_refusal_does_not_lose_the_others(self):
        good = self.dim(5.0)
        changed, _, _, refused = self.apply([self.dim(4.0, refuse=True), good])
        self.assertEqual((changed, len(refused), good.Prefix), (1, 1, 'P'))


class ManaAnno(unittest.TestCase):
    def test_discipline_is_a_word_not_three_letters(self):
        fn = cut('GUI/ManaAnnoDialog.py', '_discipline', re=re)['_discipline']
        for name, want in (('STR_DIM', 'STR'), ('Structural 2.5', 'STR'), ('Strip 2.5', 'ARC'),
                           ('District', 'ARC'), ('2.5 str', 'STR')):
            self.assertEqual(fn(name), want, name)

    def test_ai_fix_survives_revits_line_ends(self):
        fn = cut('GUI/ManaAnnoDialog.py', '_ai_fix_text')['_ai_fix_text']
        self.assertEqual(fn('WAL\rTYPE\r', 'WAL\nTYPE', 'WALL\nTYPE'), 'WALL\rTYPE\r')
        self.assertIsNone(fn('WALL\r', 'WALL', 'WALL'))
        self.assertIsNone(fn('WALL\r', 'another note', 'DOOR'))


if __name__ == '__main__':
    unittest.main()
