"""Finding the process that serves the app's port (engine/core/app_process.py), for autostart.py restart / stop and
app.py's free_port: netstat first, then Get-NetTCPConnection, then this folder's app.py by command line. Windows'
answers are stood in for, so nothing real is looked up or stopped."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.core import app_process  # noqa: E402

FOLDER = r"C:\Users\sam\Warehouse_app"
NETSTAT = """
Active Connections

  Proto  Local Address          Foreign Address        State           PID
  TCP    127.0.0.1:5001         0.0.0.0:0              LISTENING       4242
  TCP    127.0.0.1:51530        127.0.0.1:5001         TIME_WAIT       0
  TCP    127.0.0.1:5002         0.0.0.0:0              LISTENING       777
"""
NETSTAT_WITHOUT_IT = """
  Proto  Local Address          Foreign Address        State           PID
  TCP    127.0.0.1:51530        127.0.0.1:5001         TIME_WAIT       0
"""
PROCESSES = "\n".join([
    rf"100	{FOLDER}\venv\Scripts\python.exe -u app.py",  # the venv's launcher
    rf"101	{FOLDER}\venv\Scripts\python.exe -u app.py",  # the interpreter it started
    rf"102	{FOLDER}\venv\Scripts\pythonw.exe {FOLDER}\autostart.py run",  # auto-start's runner: not the app
    r"103	C:\Python\python.exe C:\Other\Warehouse_app\app.py",  # another folder's copy
    rf"104	{FOLDER}\venv\Scripts\python.exe -m pytest",  # this folder, but not app.py
    rf"105	{FOLDER}\venv\Scripts\python.exe {FOLDER}\mapp.py",  # a file only ending in app.py
])


def _windows(monkeypatch, netstat='', sockets='', processes=''):
    def run(args, timeout=20):
        if args[0] == 'netstat':
            return netstat
        command = args[-1]
        return sockets if 'Get-NetTCPConnection' in command else processes if 'Win32_Process' in command else ''
    monkeypatch.setattr(app_process, '_run', run)


def test_netstat_is_asked_first_and_only_the_listening_socket_of_that_port_counts(monkeypatch):
    _windows(monkeypatch, NETSTAT, sockets="9999", processes=PROCESSES)
    assert app_process.netstat_pids(5001) == {4242}
    assert app_process.serving_pids(5001, FOLDER) == [4242]


def test_when_netstat_leaves_the_socket_out_get_nettcpconnection_finds_it(monkeypatch):
    _windows(monkeypatch, NETSTAT_WITHOUT_IT, sockets="\n4242\n", processes=PROCESSES)
    assert app_process.serving_pids(5001, FOLDER) == [4242]


def test_last_this_folders_app_py_by_its_command_line_and_nothing_else(monkeypatch):
    _windows(monkeypatch, NETSTAT_WITHOUT_IT, sockets="", processes=PROCESSES)
    assert app_process.app_pids(FOLDER) == {100, 101}
    assert app_process.serving_pids(5001, FOLDER) == [100, 101]


def test_the_caller_and_its_launcher_are_never_stopped(monkeypatch):
    _windows(monkeypatch, NETSTAT_WITHOUT_IT, sockets="", processes=PROCESSES)
    assert app_process.serving_pids(5001, FOLDER, exclude={100, 101}) == []
    _windows(monkeypatch, NETSTAT, processes=PROCESSES)
    assert app_process.serving_pids(5001, FOLDER, exclude={4242}) == [100, 101]  # netstat's only one was the caller


def test_nothing_found_anywhere_is_an_empty_list(monkeypatch):
    _windows(monkeypatch)
    assert app_process.serving_pids(5001, FOLDER) == []


def test_free_port_looks_further_only_when_the_port_is_really_taken(monkeypatch):
    import app as app_module
    _windows(monkeypatch, NETSTAT_WITHOUT_IT, sockets="4242", processes="")
    stopped = []
    monkeypatch.setattr(app_module.subprocess, "run", lambda args, **kw: stopped.append(args) or
                        type("R", (), {"returncode": 0, "stdout": "", "stderr": ""})())
    monkeypatch.setattr(app_module, "_port_taken", lambda port: False)
    app_module.free_port(5001)
    assert stopped == []  # the port is free: nobody is stopped
    taken = iter([True] + [False] * 60)
    monkeypatch.setattr(app_module, "_port_taken", lambda port: next(taken))
    app_module.free_port(5001)
    assert [a for a in stopped if a[0] == 'taskkill'] == [['taskkill', '/PID', '4242', '/T', '/F']]
