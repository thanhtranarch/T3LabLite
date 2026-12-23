# -*- coding: utf-8 -*-
"""
API keys at rest are wrapped with Windows DPAPI (lib/config/secret_store.py).

A fake protector stands in for System.Security.Cryptography.ProtectedData, so
this runs on any CPython 3 without .NET. Checks:
  * set_api_key stores "dpapi:..." and get_api_key returns the plaintext
  * a plaintext key from before DPAPI is migrated on its first read
  * no "dpapi:" value ever reaches a caller
  * without a protector, keys stay plaintext (dev boxes, other tests)
  * a blob another account wrote (unprotect fails) reads as None, not garbage

Run:  python3 lite_guard/test_settings_secrets.py
Exit code 0 = all pass.
"""
from __future__ import unicode_literals

import io
import json
import os
import sys
import tempfile

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_sec_')

from config import secret_store  # noqa: E402
from config import settings as CS  # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


def _xor(data):
    return bytes(b ^ 0x5A for b in bytearray(data))


FAKE = (lambda b: b'v1' + _xor(b), lambda b: _xor(b[2:]))


def _fresh(protector):
    os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_sec_')
    secret_store.set_protector(protector)
    CS.T3LabAISettings._instance = None
    return CS.T3LabAISettings()


def _file():
    with io.open(os.path.join(os.environ['APPDATA'], 'T3LabAI', 'settings.json'),
                 encoding='utf-8') as f:
        return json.load(f)


def test_round_trip():
    print('DPAPI: round trip')
    s = _fresh(FAKE)
    s.set_api_key('Claude', 'sk-ant-abc')
    stored = _file()['api_keys']['Claude']
    check('stored value is wrapped', stored.startswith('dpapi:'), stored)
    check('plaintext not on disk', 'sk-ant-abc' not in json.dumps(_file()))
    check('reads back as plaintext', s.get_api_key('Claude') == 'sk-ant-abc')
    CS.T3LabAISettings._instance = None
    check('a new instance reads it too',
          CS.T3LabAISettings().get_api_key('Claude') == 'sk-ant-abc')


def test_plaintext_migrates():
    print('DPAPI: plaintext from an older version is migrated on first read')
    s = _fresh(None)
    secret_store.set_protector(False)          # older build: no DPAPI
    s.set_api_key('OpenAI', 'sk-old')
    check('written as plaintext without a protector',
          _file()['api_keys']['OpenAI'] == 'sk-old')
    secret_store.set_protector(FAKE)           # upgrade
    check('a read returns the key', s.get_api_key('OpenAI') == 'sk-old')
    check('a read never rewrites the file (no write in the getter)',
          _file()['api_keys']['OpenAI'] == 'sk-old')
    CS.T3LabAISettings._instance = None        # next session starts
    s = CS.T3LabAISettings()
    check('session start wraps it on disk',
          _file()['api_keys']['OpenAI'].startswith('dpapi:'))
    check('still the key after migration', s.get_api_key('OpenAI') == 'sk-old')


def test_unreadable_blob():
    print('DPAPI: a blob from another account reads as None')
    s = _fresh(FAKE)
    s.set_api_key('Claude', 'sk-x')

    def boom(_):
        raise RuntimeError('Key not valid for use in specified state.')
    secret_store.set_protector((FAKE[0], boom))
    check('None, never the raw blob', s.get_api_key('Claude') is None)
    secret_store.set_protector(False)
    check('None without a protector', s.get_api_key('Claude') is None)


def test_empty_and_missing():
    print('DPAPI: empty / missing keys pass through')
    s = _fresh(FAKE)
    check('missing -> None', s.get_api_key('Nobody') is None)
    s.set_api_key('Claude', '')
    check('empty stays empty', _file()['api_keys']['Claude'] == '')
    check('empty reads empty', s.get_api_key('Claude') == '')


def test_protect_failure_is_reported():
    print('DPAPI: a protect() that throws stores plaintext AND says so')
    s = _fresh(FAKE)

    def boom(_):
        raise RuntimeError('DPAPI unavailable')
    secret_store.set_protector((boom, FAKE[1]))
    s.set_api_key('Claude', 'sk-plain')
    check('key not lost', s.get_api_key('Claude') == 'sk-plain')
    check('reason kept for the UI',
          'DPAPI unavailable' in (secret_store.last_protect_error() or ''))
    secret_store.set_protector(FAKE)
    s.set_api_key('Claude', 'sk-ok')
    check('cleared on the next good protect',
          secret_store.last_protect_error() is None)


def test_missing_dpapi_inside_revit_is_reported():
    print('[no DPAPI inside Revit -> plain text, but said]')
    s = _fresh(None)
    import types
    real_get, had = secret_store._get, sys.modules.get('System')
    secret_store._get = lambda: None
    sys.modules['System'] = types.ModuleType('System')
    try:
        s.set_api_key('sk-plain', 'OpenAI')
        check('reason kept', bool(secret_store.last_protect_error()))
    finally:
        secret_store._get = real_get
        sys.modules.pop('System')
        if had is not None:
            sys.modules['System'] = had


def test_bom_and_failed_save():
    print('[settings.json: a BOM is read; a refused write changes nothing]')
    s = _fresh(None)
    folder = os.path.join(os.environ['APPDATA'], 'T3LabAI')
    if not os.path.isdir(folder):
        os.makedirs(folder)
    with io.open(os.path.join(folder, 'settings.json'), 'wb') as f:
        f.write(b'\xef\xbb\xbf{"username": "An"}')
    CS.T3LabAISettings._instance = None
    s = CS.T3LabAISettings()
    check('BOM file kept its values', s.get_username() == 'An', s.get_username())
    real = CS.atomic_write
    CS.atomic_write = lambda *a: (_ for _ in ()).throw(IOError('locked'))
    try:
        check('refused save returns False', s.set_username('Binh') is False)
        check('and is not in effect', s.get_username() == 'An', s.get_username())
    finally:
        CS.atomic_write = real


def test_unreadable_source_and_env_fallback():
    print('keys: unreadable blob is named; env var is a read-only fallback')
    s = _fresh(FAKE)
    s.set_api_key('Claude', 'sk-x')
    check('source saved', s.api_key_source('Claude') == 'saved')

    def boom(_):
        raise RuntimeError('Key not valid for use in specified state.')
    secret_store.set_protector((FAKE[0], boom))
    check('source unreadable', s.api_key_source('Claude') == 'unreadable')
    secret_store.set_protector(FAKE)

    os.environ['OPENAI_API_KEY'] = 'sk-from-env'
    try:
        check('env var used when nothing is saved',
              s.get_api_key('OpenAI') == 'sk-from-env')
        check('source env', s.api_key_source('OpenAI') == 'env')
        check('env value never written', 'sk-from-env' not in json.dumps(_file()))
        s.set_api_key('OpenAI', 'sk-saved')
        check('a saved key wins over the env var',
              s.get_api_key('OpenAI') == 'sk-saved')
    finally:
        os.environ.pop('OPENAI_API_KEY', None)
    check('no env, nothing saved -> None', s.get_api_key('DeepSeek') is None)


def test_default_provider_consistent():
    print('settings: one default provider for seed and getter')
    s = _fresh(FAKE)
    check('seed is DEFAULT_PROVIDER',
          s.get_active_provider() == CS.DEFAULT_PROVIDER)
    s._settings.pop('active_provider', None)
    check('missing key falls back to the same value',
          s.get_active_provider() == CS.DEFAULT_PROVIDER)


if __name__ == '__main__':
    for _var in CS.API_KEY_ENV_VARS.values():   # a dev box's own keys
        os.environ.pop(_var, None)
    test_protect_failure_is_reported()
    test_missing_dpapi_inside_revit_is_reported()
    test_bom_and_failed_save()
    test_unreadable_source_and_env_fallback()
    test_default_provider_consistent()
    test_round_trip()
    test_plaintext_migrates()
    test_unreadable_blob()
    test_empty_and_missing()
    print()
    if FAILURES:
        print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
        sys.exit(1)
    print('all passed')
