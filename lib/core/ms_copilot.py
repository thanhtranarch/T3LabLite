# -*- coding: utf-8 -*-
"""Microsoft Copilot hosts of the T3Lab bridge (docs/agents/microsoft-copilot.md).

Deployed next to bridge.py (lib/bridge_deploy.py); stdlib only, bridge process.
- Windows Copilot: MCPB manifest for the on-device agent registry (`odr.exe`),
  whose `_meta.static_responses` the bridge then serves verbatim (ODR requires
  them to match the server).
- Copilot Studio / Microsoft 365 Copilot: cloud agents through serve-http and a
  tunnel. Data hub snapshots only (CLOUD_TOOLS), schema rewritten for Copilot
  Studio's known parser gaps, Entra ID bearer tokens verified here (RS256).
Test: dev/test_ms_copilot.py.
"""
import base64
import hashlib
import io
import json
import os
import struct
import subprocess
import time
import uuid
import zipfile
import zlib

WINDOWS_AGENT, STUDIO_AGENT, M365_AGENT = 'windows-copilot', 'copilot-studio', 'm365-copilot'
CLOUD_AGENTS = (STUDIO_AGENT, M365_AGENT)
# Cloud agents never reach the live model: snapshots, memory notes, paging.
CLOUD_TOOLS = ('t3lab_capabilities', 't3lab_hub', 't3lab_result')
CLOUD_HUB_ACTIONS = ('summary', 'memory', 'query', 'snapshot', 'diff')
MCPB_NAME = 't3lab-revit'
DATA_FOLDER = 'copilot'                 # %APPDATA%\T3LabAI\copilot
ENTRA_FILE = 'entra.json'
CLOUD_FILE = 'copilot_cloud.json'
API_KEY_HEADER = 'X-API-Key'            # Copilot Studio "API key" auth, Header type
MIN_WINDOWS_BUILD = 26220               # learn.microsoft.com/windows/ai/mcp (26220.7262)
ACCENT = (0xEA, 0x68, 0x0C)


# ─── Cloud scope ───────────────────────────────────────────────────────────

def cloud_refusal(name, arguments):
    """None when a cloud agent may make this call, else a refusal dict."""
    if name not in CLOUD_TOOLS:
        return {'error': '{} is not available to cloud Copilot agents: they read data hub '
                         'snapshots only (t3lab_hub).'.format(name),
                'error_code': 'tool_denied', 'retryable': False, 'nothing_ran': True}
    action = (arguments or {}).get('action') if name == 't3lab_hub' else None
    if action is not None and action not in CLOUD_HUB_ACTIONS:
        return {'error': 't3lab_hub action "{}" is not available to cloud Copilot agents '
                         '(allowed: {}).'.format(action, ', '.join(CLOUD_HUB_ACTIONS)),
                'error_code': 'tool_denied', 'retryable': False, 'nothing_ran': True}
    return None


# ─── Copilot Studio schema gaps (learn.microsoft.com mcp-troubleshooting) ──
# $ref inputs drop the tool, type arrays are rejected, an integer
# exclusiveMinimum throws FormatException, enums are read as strings anyway.

def studio_schema(schema, defs=None):
    """Copy of a JSON schema Copilot Studio can read."""
    if isinstance(schema, list):
        return [studio_schema(s, defs) for s in schema]
    if not isinstance(schema, dict):
        return schema
    if defs is None:
        defs = dict(schema.get('$defs') or {}, **(schema.get('definitions') or {}))
    ref = schema.get('$ref')
    if isinstance(ref, str):
        target = defs.get(ref.rsplit('/', 1)[-1])
        rest = dict((k, v) for k, v in schema.items() if k != '$ref')
        base = studio_schema(target, defs) if isinstance(target, dict) else {'type': 'object'}
        return dict(base, **studio_schema(rest, defs))
    out = {}
    for key, value in schema.items():
        if key in ('$defs', 'definitions', '$schema'):
            continue
        if key in ('exclusiveMinimum', 'exclusiveMaximum'):
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                continue
            step = 1 if isinstance(value, int) else 0
            out['minimum' if key == 'exclusiveMinimum' else 'maximum'] = (
                value + step if key == 'exclusiveMinimum' else value - step)
            continue
        if key == 'type' and isinstance(value, list):
            kinds = [t for t in value if t != 'null']
            out['type'] = kinds[0] if kinds else 'string'
            continue
        if key in ('properties', 'patternProperties') and isinstance(value, dict):
            out[key] = dict((k, studio_schema(v, defs)) for k, v in value.items())
            continue
        out[key] = studio_schema(value, defs) if isinstance(value, (dict, list)) else value
    return out


def studio_tools(tools):
    """tools/list entries for a cloud agent: schemas cleaned, outputSchema dropped."""
    out = []
    for tool in tools or []:
        if not isinstance(tool, dict):
            continue
        tool = dict(tool)
        tool.pop('outputSchema', None)
        if isinstance(tool.get('inputSchema'), dict):
            tool['inputSchema'] = studio_schema(tool['inputSchema'])
        out.append(tool)
    return out


# ─── Entra ID bearer tokens (Microsoft 365 Copilot / Copilot Studio OAuth) ─

_JWKS = {}          # tenant -> (fetched_at, {kid: (n, e)})
JWKS_TTL_S = 24 * 3600
CLOCK_SKEW_S = 300
_SHA256_PREFIX = bytes.fromhex('3031300d060960864801650304020105000420')


def _b64url(text):
    text = text if isinstance(text, bytes) else text.encode('ascii')
    return base64.urlsafe_b64decode(text + b'=' * (-len(text) % 4))


def _int(b64):
    return int.from_bytes(_b64url(b64), 'big')


def looks_like_jwt(token):
    return isinstance(token, str) and token.startswith('eyJ') and token.count('.') == 2


def rs256_valid(signing_input, signature, n, e):
    """PKCS#1 v1.5 SHA-256 signature check with Python ints (no crypto lib)."""
    k = (n.bit_length() + 7) // 8
    if len(signature) != k:
        return False
    em = pow(int.from_bytes(signature, 'big'), e, n).to_bytes(k, 'big')
    digest = _SHA256_PREFIX + hashlib.sha256(signing_input).digest()
    expected = b'\x00\x01' + b'\xff' * (k - len(digest) - 3) + b'\x00' + digest
    import hmac
    return hmac.compare_digest(em, expected)


def _fetch_jwks(tenant, urlopen=None):
    url = 'https://login.microsoftonline.com/{}/discovery/v2.0/keys'.format(tenant)
    if urlopen is None:
        import urllib.request
        urlopen = urllib.request.urlopen
    with urlopen(url, timeout=10) as resp:
        data = json.loads(resp.read().decode('utf-8'))
    return dict((k.get('kid'), (_int(k['n']), _int(k['e'])))
                for k in data.get('keys') or [] if k.get('kty') == 'RSA' and k.get('n'))


def _signing_key(tenant, kid, fetch):
    cached = _JWKS.get(tenant)
    fresh = cached and time.time() - cached[0] < JWKS_TTL_S
    if not fresh or kid not in cached[1]:          # key rotation: refetch once
        _JWKS[tenant] = (time.time(), fetch(tenant))
    return _JWKS[tenant][1].get(kid)


def load_entra(data_dir):
    """The owner's Entra settings, or None: {tenant_id, audiences, agents}."""
    try:
        with open(os.path.join(data_dir, ENTRA_FILE), encoding='utf-8-sig') as f:
            cfg = json.load(f)
    except (OSError, ValueError):
        return None
    if not isinstance(cfg, dict) or not cfg.get('tenant_id') or not cfg.get('audiences'):
        return None
    return cfg


def save_entra(data_dir, tenant_id, audiences, agents=None):
    cfg = {'tenant_id': tenant_id.strip(), 'audiences': [a.strip() for a in audiences if a.strip()],
           'agents': agents or {}}
    os.makedirs(data_dir, exist_ok=True)
    with open(os.path.join(data_dir, ENTRA_FILE), 'w', encoding='utf-8') as f:
        json.dump(cfg, f, indent=2)
    return cfg


def entra_agent(token, cfg, fetch=None, now=None):
    """Agent id for a valid Entra access token, else raises ValueError."""
    if not cfg:
        raise ValueError('Entra sign-in is not set up (bridge.py copilot entra).')
    parts = token.split('.')
    header, claims = json.loads(_b64url(parts[0])), json.loads(_b64url(parts[1]))
    if header.get('alg') != 'RS256':
        raise ValueError('unsupported token algorithm')
    tenant = cfg['tenant_id']
    key = _signing_key(tenant, header.get('kid'), fetch or _fetch_jwks)
    if not key or not rs256_valid((parts[0] + '.' + parts[1]).encode('ascii'),
                                  _b64url(parts[2]), key[0], key[1]):
        raise ValueError('token signature is not valid')
    now = time.time() if now is None else now
    if float(claims.get('exp', 0)) < now - CLOCK_SKEW_S:
        raise ValueError('token expired')
    if float(claims.get('nbf', 0)) > now + CLOCK_SKEW_S:
        raise ValueError('token not valid yet')
    if claims.get('iss') not in ('https://login.microsoftonline.com/{}/v2.0'.format(tenant),
                                 'https://sts.windows.net/{}/'.format(tenant)):
        raise ValueError('token from another issuer')
    if claims.get('tid') and claims['tid'] != tenant:
        raise ValueError('token from another tenant')
    aud = claims.get('aud')
    if aud not in cfg['audiences']:
        raise ValueError('token for another audience')
    client = claims.get('azp') or claims.get('appid') or ''
    agent = (cfg.get('agents') or {}).get(client) or M365_AGENT
    return agent if agent in CLOUD_AGENTS else M365_AGENT


# ─── Windows Copilot: MCPB manifest for the on-device registry ─────────────

def static_responses(init_result, tools):
    return {'initialize': init_result, 'tools/list': {'tools': tools}}


def mcpb_manifest(python, bridge, port, version, init_result, tools, manifest_path):
    """MCPB manifest.json for `odr.exe mcp add`; the bridge serves its
    static_responses (--static-manifest), so they always match."""
    init = dict(init_result, serverInfo={'name': MCPB_NAME, 'version': version})
    init.pop('instructions', None)
    return {
        'manifest_version': '0.3',
        'name': MCPB_NAME,
        'display_name': 'T3Lab Revit',
        'version': version,
        'description': 'Revit models open in T3Lab: elements, parameters, views and sheets.',
        'author': {'name': 'T3Lab'},
        'server': {
            'type': 'python',
            'entry_point': os.path.basename(bridge),
            'mcp_config': {
                'command': python,
                'args': ['-E', bridge, str(port), '--agent=' + WINDOWS_AGENT,
                         '--static-manifest=' + manifest_path],
                'env': {'PYTHONPATH': ''},
            },
        },
        'tools': [{'name': t['name'], 'description': (t.get('description') or '')[:200]}
                  for t in tools],
        '_meta': {'com.microsoft.windows': {'static_responses': static_responses(init, tools)}},
    }


def load_static(path):
    """static_responses of a manifest written by mcpb_manifest, or None."""
    try:
        with open(path, encoding='utf-8-sig') as f:
            data = json.load(f)
        found = data['_meta']['com.microsoft.windows']['static_responses']
        return found if 'initialize' in found and 'tools/list' in found else None
    except (OSError, ValueError, KeyError, TypeError):
        return None


def windows_build():
    try:
        import sys
        return sys.getwindowsversion().build
    except Exception:
        return 0


def odr_exe():
    """Path of odr.exe, or '' when this Windows has no agent registry."""
    import shutil
    found = shutil.which('odr.exe') or shutil.which('odr')
    if found:
        return found
    path = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'System32', 'odr.exe')
    return path if os.path.isfile(path) else ''


def odr(args, run=None, timeout=60):
    """(exit code, output) of `odr.exe <args>`; (127, reason) without odr."""
    exe = odr_exe()
    if not exe:
        return 127, ('odr.exe was not found: Windows MCP needs Windows 11 build {} or '
                     'later (Windows Insider).'.format(MIN_WINDOWS_BUILD))
    run = run or subprocess.run
    try:
        proc = run([exe] + list(args), capture_output=True, text=True, timeout=timeout)
    except Exception as ex:
        return 1, 'odr.exe failed: {}'.format(ex)
    return proc.returncode, ((proc.stdout or '') + (proc.stderr or '')).strip()


# ─── Copilot Studio: custom connector (Swagger 2.0) ────────────────────────

def split_url(public_url):
    """(host, base path) of an https URL ending in /mcp, or raises ValueError."""
    from urllib.parse import urlparse
    url = (public_url or '').strip().rstrip('/')
    if not url.endswith('/mcp'):
        url += '/mcp'
    parts = urlparse(url)
    if parts.scheme != 'https' or not parts.hostname:
        raise ValueError('The public address must be https://..., e.g. the Dev Tunnel URL.')
    base = parts.path[:-len('/mcp')] or '/'
    return parts.netloc, base, url


def studio_swagger(public_url):
    host, base, _url = split_url(public_url)
    return '\n'.join([
        "swagger: '2.0'",
        'info:',
        '  title: T3Lab Revit',
        '  description: Revit model snapshots from the T3Lab data hub (read only).',
        '  version: 1.0.0',
        'host: {}'.format(host),
        'basePath: {}'.format(base),
        'schemes:',
        '  - https',
        'securityDefinitions:',
        '  api_key:',
        '    type: apiKey',
        '    in: header',
        '    name: {}'.format(API_KEY_HEADER),
        'security:',
        '  - api_key: []',
        'paths:',
        '  /mcp:',
        '    post:',
        '      summary: T3Lab Revit data hub',
        '      x-ms-agentic-protocol: mcp-streamable-1.0',
        '      operationId: InvokeMCP',
        '      responses:',
        "        '200':",
        '          description: Success',
        ''])


# ─── Microsoft 365 Copilot: app package with an agent connector ────────────

def _png(width, height, pixel):
    """RGBA PNG bytes; pixel(x, y) -> (r, g, b, a)."""
    rows = b''.join(b'\x00' + b''.join(bytes(pixel(x, y)) for x in range(width))
                    for y in range(height))

    def chunk(kind, data):
        return (struct.pack('>I', len(data)) + kind + data +
                struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff))
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height,
                                                              8, 6, 0, 0, 0)) +
            chunk(b'IDAT', zlib.compress(rows, 9)) + chunk(b'IEND', b''))


def _ring(size, x, y):
    """True on a square ring 1/4 in from the edges, 1/8 wide."""
    a, b = size // 4, size - size // 4
    w = max(2, size // 8)
    inside = a <= x < b and a <= y < b
    hole = a + w <= x < b - w and a + w <= y < b - w
    return inside and not hole


def icons():
    """(color.png 192x192, outline.png 32x32 white on transparent)."""
    color = _png(192, 192, lambda x, y: (255, 255, 255, 255) if _ring(192, x, y)
                 else ACCENT + (255,))
    outline = _png(32, 32, lambda x, y: (255, 255, 255, 255) if _ring(32, x, y)
                   else (0, 0, 0, 0))
    return color, outline


def m365_manifest(public_url, app_id, auth, website='https://t3lab.space'):
    _host, _base, url = split_url(public_url)
    authorization = {'type': auth.get('type', 'None')}
    if auth.get('referenceId'):
        authorization['referenceId'] = auth['referenceId']
    return {
        '$schema': 'https://developer.microsoft.com/en-us/json-schemas/teams/v1.30/'
                   'MicrosoftTeams.schema.json',
        'manifestVersion': '1.30',
        'version': '1.0.0',
        'id': app_id,
        'developer': {'name': 'T3Lab', 'websiteUrl': website,
                      'privacyUrl': website, 'termsOfUseUrl': website},
        'name': {'short': 'T3Lab Revit', 'full': 'T3Lab Revit data hub'},
        'description': {
            'short': 'Ask about Revit models synced to the T3Lab data hub.',
            'full': ('Read-only answers from Revit model snapshots published by T3Lab: '
                     'counts, parameters, warnings and changes between snapshots.')},
        'icons': {'color': 'color.png', 'outline': 'outline.png'},
        'accentColor': '#EA680C',
        'agentConnectors': [{
            'id': 't3lab-revit',
            'displayName': 'T3Lab Revit',
            'description': 'Revit model snapshots: summary, query, diff (read only).',
            'toolSource': {'remoteMcpServer': {
                'mcpServerUrl': url,
                'authorization': authorization,
                'mcpToolDescription': {'file': 'toolDescription.json'}}},
        }],
    }


def m365_package(out_zip, public_url, tools, auth, app_id=None):
    """Write the app package zip; returns its manifest."""
    manifest = m365_manifest(public_url, app_id or str(uuid.uuid4()), auth)
    color, outline = icons()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('manifest.json', json.dumps(manifest, indent=2))
        z.writestr('toolDescription.json', json.dumps({'tools': studio_tools(tools)}, indent=2))
        z.writestr('color.png', color)
        z.writestr('outline.png', outline)
    folder = os.path.dirname(out_zip)
    if folder:
        os.makedirs(folder, exist_ok=True)
    with open(out_zip, 'wb') as f:
        f.write(buf.getvalue())
    return manifest
