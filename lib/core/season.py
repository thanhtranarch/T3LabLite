# -*- coding: utf-8 -*-
"""Which seasonal background shows, and its switch (docs/snow-theme.md): snow, and Tet
from 1 January. One answer for the T3 windows (GUI/Snow.py), Agent Studio and FamiGen
Studio. Standard library only: Agent Studio loads the copy deployed next to the bridge.
Test: python lite_guard/test_season.py.
"""
import datetime
import io
import json
import os

SEASON_ENV = 'T3LAB_SEASON'             # 'snow' / 'tet': look at a season before its day
TET_FROM = datetime.date(2027, 1, 1)    # owner, 2026-12-26: Tet releases itself on 1 January
# season -> its key in snow.json. One key each: snow turned off in December must not hide Tet.
KEYS = {'snow': 'on', 'tet': 'tet'}


def snow_file():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'T3LabAI', 'snow.json')


def read():
    try:
        with io.open(snow_file(), 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def season(today=None, environ=None):
    forced = (os.environ if environ is None else environ).get(SEASON_ENV, '').strip().lower()
    if forced in KEYS:
        return forced
    return 'tet' if (today or datetime.date.today()) >= TET_FROM else 'snow'


def is_on():
    """On until this season is turned off."""
    return read().get(KEYS[season()]) is not False


def _write(path, data):
    tmp = path + '.t3lab-tmp'
    with io.open(tmp, 'wb') as f:
        f.write(data)
    if os.path.exists(path):            # IronPython 2.7 has no os.replace
        os.remove(path)
    os.rename(tmp, path)


def restore(values, write=_write):
    """Take the switches of a setup file from another PC; False when nothing could be written."""
    values = values if isinstance(values, dict) else {}
    keep = dict((k, values[k]) for k in KEYS.values() if isinstance(values.get(k), bool))
    try:
        path = snow_file()
        if not os.path.isdir(os.path.dirname(path)):
            os.makedirs(os.path.dirname(path))
        data = read()
        data.update(keep, asked=True)
        write(path, json.dumps(data, sort_keys=True, ensure_ascii=False).encode('utf-8'))
        return True
    except (IOError, OSError):
        return False


def set_on(on, write=_write):
    """Save this season's switch and keep the other; False when it could not be written."""
    try:
        path = snow_file()
        if not os.path.isdir(os.path.dirname(path)):
            os.makedirs(os.path.dirname(path))
        data = read()
        data.update({KEYS[season()]: bool(on), 'asked': True})  # asked: an older T3Lab Lite still asks
        write(path, json.dumps(data, ensure_ascii=False).encode('utf-8'))
        return True
    except Exception:
        return False


def view():
    """What a page needs: {'season': 'snow' | 'tet', 'on': bool}."""
    return {'season': season(), 'on': is_on()}
