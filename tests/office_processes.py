"""Identify Office processes for the integration test preflight check."""

import os

import win32ts

OFFICE_PROCESS_NAMES = frozenset({"EXCEL.EXE", "WINWORD.EXE", "POWERPNT.EXE", "MSACCESS.EXE"})


def running_office_pids() -> dict[int, str]:
    """Map the process ID of each Office application in this Windows session to its image name."""
    own_session = win32ts.ProcessIdToSessionId(os.getpid())
    processes = win32ts.WTSEnumerateProcesses(win32ts.WTS_CURRENT_SERVER_HANDLE)
    return {
        pid: name.upper()
        for session, pid, name, _sid in processes
        if session == own_session and name.upper() in OFFICE_PROCESS_NAMES
    }
