"""Which process serves the app's port, so autostart.py restart / stop and app.py's start (free_port) can stop it.

netstat is asked first. On some PCs it now and then leaves the listening socket out (seen: port 5001 answering while
netstat listed nothing on it, so a restart stopped nothing and gave up), so PowerShell's Get-NetTCPConnection is
asked next, and last the processes running this folder's app.py (by their command line). Windows only; on anything
else every step finds nothing.
"""
import os
import re
import subprocess

NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)


def _run(args, timeout=20):
    """A command's output, or '' when it can't run (not on Windows, PowerShell missing, too slow)."""
    try:
        return subprocess.run(args, capture_output=True, text=True, timeout=timeout, stdin=subprocess.DEVNULL,
                              creationflags=NO_WINDOW).stdout or ''
    except (OSError, subprocess.SubprocessError, ValueError):
        return ''


def _powershell(command):
    return _run(['powershell', '-NoProfile', '-NonInteractive', '-Command', command])


def netstat_pids(port):
    """The processes netstat lists as listening on the port. A listening socket has no foreign address (0.0.0.0:0 /
    [::]:0); checking that instead of the word LISTENING works in any language."""
    pids = set()
    for line in _run(['netstat', '-ano', '-p', 'TCP']).splitlines():
        parts = line.split()
        if (len(parts) >= 5 and parts[0] == 'TCP' and parts[1].rsplit(':', 1)[-1] == str(port)
                and parts[2].rsplit(':', 1)[-1] == '0' and parts[-1].isdigit()):
            pids.add(int(parts[-1]))
    return pids - {0}


def socket_pids(port):
    """The owners of the port's listening socket as Get-NetTCPConnection sees them (no remote port)."""
    out = _powershell(f"Get-NetTCPConnection -LocalPort {int(port)} -ErrorAction SilentlyContinue | "
                      "Where-Object { $_.RemotePort -eq 0 } | ForEach-Object { $_.OwningProcess }")
    return {int(x) for x in out.split() if x.isdigit()} - {0}


def app_pids(base_dir):
    """This folder's app.py running: a Python process whose command line names app.py and this folder (its venv's
    python.exe, or app.py's full path). Another folder's copy of the app, or anything else, never matches."""
    out = _powershell("Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | "
                      "ForEach-Object { \"$($_.ProcessId)`t$($_.CommandLine)\" }")
    folder = os.path.normcase(os.path.abspath(base_dir)).rstrip('\\/')
    pids = set()
    for line in out.splitlines():
        pid, _, command = line.partition('\t')
        command = os.path.normcase(command)
        if (pid.strip().isdigit() and (folder + os.sep) in command
                and re.search(r'(^|[\s"\\/])app\.py"?(\s|$)', command)):
            pids.add(int(pid.strip()))
    return pids


def serving_pids(port, base_dir, exclude=()):
    """The processes to stop to free the app's port: netstat's, else Get-NetTCPConnection's, else this folder's
    app.py processes. exclude: processes never to stop (the caller itself and its parent)."""
    exclude = set(exclude)
    for find in (lambda: netstat_pids(port), lambda: socket_pids(port), lambda: app_pids(base_dir)):
        pids = find() - exclude
        if pids:
            return sorted(pids)
    return []
