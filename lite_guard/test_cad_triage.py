# -*- coding: utf-8 -*-
"""core/cad_triage.py: CAD layers into keep / hide / ask per trade.

Run:  python lite_guard/test_cad_triage.py      (no Revit)
"""
import os
import sys

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from core import cad_triage as ct          # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


def row(layer, lines=50, closed=0, curves=None):
    return {'layer': layer, 'lines': lines, 'closed': closed,
            'curves': lines + closed if curves is None else curves}


print('[layer_kind]')
for name, want in (('A-WALL', 'wall'), ('A-WALL-DIMS', 'dimension'), ('S-COLS', 'column'),
                   ('A-DOOR', 'door'), ('A-GLAZ', 'window'), ('A-FURN', 'furniture'),
                   ('Tường xây', 'wall'), ('CUA-SO', 'window'), ('CUA DI', 'door'),
                   ('TRUC', 'grid'), ('Lưới trục', 'grid'), ('A-ANNO-TEXT', 'text'),
                   ('KT-TUONG', 'wall'), ('Defpoints', 'viewport'), ('0', ''),
                   ('Layer12', ''), ('M-DUCT-SUPP', 'duct'), ('E-LITE', 'electrical'),
                   ('FA-DETECTOR', 'fire'), ('COT', 'column'), ('DAM BTCT', 'beam'),
                   ('A-FLOR-ISLAND', 'slab'), ('NOI THAT', 'furniture')):
    check('{} -> {}'.format(name, want or 'unknown'), ct.layer_kind(name)[0] == want,
          ct.layer_kind(name))
check('a short word must be a whole token', ct.layer_kind('SCOTLAND')[0] == '')

print('[triage]')
rows = [row('A-WALL', 400), row('A-DOOR', 60), row('S-GRID', 12), row('A-FURN', 900),
        row('A-ANNO-DIMS', 300), row('0', 350), row('XX-MISC', 5), row('A-EMPTY', 0),
        row('E-LITE', 120), row('A-CLNG', 80), row('L-PLANT', 40)]
got = ct.triage(rows, 'fire_alarm')
by = dict((e['layer'], b) for b in ('keep', 'hide', 'ask') for e in got[b])
check('every layer is in exactly one bucket', sorted(by) == sorted(r['layer'] for r in rows), by)
check('base building kept', by['A-WALL'] == by['A-DOOR'] == by['S-GRID'] == 'keep')
check('ceiling kept for fire alarm', by['A-CLNG'] == 'keep')
check('furniture is asked, not hidden, for fire alarm', by['A-FURN'] == 'ask')
check('source dimensions hidden', by['A-ANNO-DIMS'] == 'hide')
check('a layer with no telling name is asked', by['0'] == 'ask' and by['XX-MISC'] == 'ask')
check('a big unnamed layer says how much it holds',
      '350' in [e for e in got['ask'] if e['layer'] == '0'][0]['why'])
check('empty layer hidden', by['A-EMPTY'] == 'hide')
check('planting hidden for fire alarm', by['L-PLANT'] == 'hide')
check('every entry has a reason', all(e['why'] for b in ('keep', 'hide', 'ask') for e in got[b]))
t = got['totals']
check('totals account for every curve', t['accounted'] and t['keep'] + t['hide'] + t['ask'] == t['all']
      == sum(r['curves'] for r in rows), t)
arch = dict((e['layer'], b) for b in ('keep', 'hide', 'ask')
            for e in ct.triage(rows, 'architecture')[b])
check('the trade changes the answer', arch['A-FURN'] == 'keep' and arch['E-LITE'] == 'hide'
      and arch['L-PLANT'] == 'ask', arch)

print('[content against the name]')
got = ct.triage([row('A-WALL', lines=2, closed=300), row('S-GRID', 900), row('S-COLS', 40, 0),
                 row('S-COLS-OK', 0, 24)], 'structure')
by = dict((e['layer'], (b, e['why'])) for b in ('keep', 'hide', 'ask') for e in got[b])
check('walls without lines are asked', by['A-WALL'][0] == 'ask' and 'straight' in by['A-WALL'][1])
check('900 curves on a grid layer are asked', by['S-GRID'][0] == 'ask')
check('columns without a closed shape are asked', by['S-COLS'][0] == 'ask')
check('columns with closed shapes are kept', by['S-COLS-OK'][0] == 'keep')

print('[errors]')
try:
    ct.triage(rows, 'gardening')
    check('unknown trade refused', False)
except ValueError as ex:
    check('unknown trade refused, trades listed', 'fire_alarm' in '{}'.format(ex))
check('no layers', ct.triage([], 'structure')['totals'] == {'keep': 0, 'hide': 0, 'ask': 0,
                                                            'all': 0, 'accounted': True})

print('\n{} failed'.format(len(FAILURES)) if FAILURES else '\nall passed')
sys.exit(1 if FAILURES else 0)
