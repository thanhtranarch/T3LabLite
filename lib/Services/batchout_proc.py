# -*- coding: utf-8 -*-
"""Child processes for BatchOut: the PDF post-processor and the second Revit.

CPython 3 (BatchOut window) and IronPython 2.7 (MCP server). A process is a plain
dict {'pid', 'started'}: the start time tells it from a later one with the same pid.
"""
from __future__ import unicode_literals

import os
import sys

IS_IRONPYTHON = sys.platform == 'cli'
CREATE_NO_WINDOW = 0x08000000
SW_SHOWMINNOACTIVE = 7          # minimised, keeps the user's window in front


def _net():
    """System.Diagnostics.Process, or None outside .NET (tests on Linux)."""
    try:
        import clr
        clr.AddReference('System')
        from System.Diagnostics import Process
        return Process
    except Exception:
        return None


def _quote(arg):
    return '"{}"'.format(arg) if ' ' in arg and not arg.startswith('"') else arg


def spawn(args, env=None, window='none'):
    """Start `args`; `env`: extra variables for the child only; window 'none'
    (console child) or 'minimised'. Returns the process dict."""
    if IS_IRONPYTHON:
        from System.Diagnostics import Process, ProcessStartInfo, ProcessWindowStyle
        info = ProcessStartInfo(args[0], ' '.join(_quote(a) for a in args[1:]))
        info.UseShellExecute = False
        if window == 'none':
            info.CreateNoWindow = True
        else:
            info.WindowStyle = ProcessWindowStyle.Minimized
        for key, value in (env or {}).items():
            info.EnvironmentVariables[key] = value
        child = Process.Start(info)
        return {'pid': int(child.Id), 'started': _started(child)}
    import subprocess
    child_env = dict(os.environ)
    child_env.update(env or {})
    kwargs = {}
    if os.name == 'nt':
        if window == 'none':
            kwargs['creationflags'] = CREATE_NO_WINDOW
        else:
            startup = subprocess.STARTUPINFO()
            startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startup.wShowWindow = SW_SHOWMINNOACTIVE
            kwargs['startupinfo'] = startup
    child = subprocess.Popen(args, env=child_env, stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **kwargs)
    _CHILDREN[child.pid] = child
    return {'pid': child.pid, 'started': _started(_find(child.pid))}


_CHILDREN = {}      # keeps Popen objects: exit status without .NET, no zombie warnings


def _started(process):
    try:
        return '{}'.format(process.StartTime.Ticks)
    except Exception:
        return ''


def _find(pid):
    process = _net()
    if process is None:
        return None
    try:
        return process.GetProcessById(int(pid))
    except Exception:
        return None


def _same(proc):
    """The live .NET process of this dict, or None (gone, or its pid was reused)."""
    found = _find(proc.get('pid') or 0)
    if found is None:
        return None
    try:
        if found.HasExited:
            return None
    except Exception:
        pass
    if proc.get('started') and _started(found) not in ('', proc['started']):
        return None
    return found


def alive(proc):
    if not proc or not proc.get('pid'):
        return False
    child = _CHILDREN.get(proc['pid'])
    if child is not None:
        return child.poll() is None
    return _same(proc) is not None


def cpu_seconds(proc):
    """Processor time used so far, or None when it cannot be read."""
    try:
        return float(_same(proc).TotalProcessorTime.TotalSeconds)
    except Exception:
        return None


def kill(proc):
    """True when the process is gone afterwards. Only ever the process this dict names."""
    try:
        child = _CHILDREN.get(proc['pid'])
        if child is not None:
            child.kill()
            child.wait(10)
        else:
            found = _same(proc)
            if found is not None:
                found.Kill()
                found.WaitForExit(10000)
    except Exception:
        pass
    return not alive(proc)


def own_executable():
    """Path of the program this code runs in (Revit.exe), or None."""
    try:
        return '{}'.format(_net().GetCurrentProcess().MainModule.FileName)
    except Exception:
        return None


def own_pid():
    try:
        return int(_net().GetCurrentProcess().Id)
    except Exception:
        return os.getpid()


def own_ram_mb():
    try:
        return float(_net().GetCurrentProcess().WorkingSet64) / 1048576.0
    except Exception:
        return None


def free_ram_mb():
    """Free physical memory, or None when it cannot be read."""
    try:
        import ctypes

        class Status(ctypes.Structure):
            _fields_ = [('dwLength', ctypes.c_ulong), ('dwMemoryLoad', ctypes.c_ulong)] + [
                (str(n), ctypes.c_ulonglong) for n in (
                    'total', 'free', 'totalPage', 'freePage', 'totalVirtual', 'freeVirtual',
                    'freeExtended')]
        status = Status()
        status.dwLength = ctypes.sizeof(Status)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
            return None
        return status.free / 1048576.0
    except Exception:
        return None
