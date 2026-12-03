#!/usr/bin/env python3
"""Shared local execution for CLI and MCP: PowerShell discovery, Office ownership and watchdog."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
import uuid
from pathlib import Path
from typing import Any, BinaryIO


SERVER_NAME = "mathtype-for-office"
SERVER_VERSION = "1.8.3"
# Absolute: main() leaves the folder the server was started in.
SCRIPT_PATH = Path(__file__).resolve().with_name("mathtype-word.ps1")
ENSURE_POWERSHELL_PATH = SCRIPT_PATH.with_name("ensure-pwsh.ps1")
# initialize-era MCP revisions this server implements, newest first. 2026-07-28 is absent on purpose.
SUPPORTED_PROTOCOL_VERSIONS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
WORD_COMMANDS_KEY = r"Software\Design Science\DSMT7\WordCommands"
# Same names and paths as $script:WarningPreferenceNames, $script:WarningJournalPath and the bridge mutex.
WARNING_PREFERENCE_NAMES = ("NoEqnNumWarningDlg", "NoInsertEqnRefDlg", "NoSlowUpdateEqnDlg")
WARNING_JOURNAL_PATH = (
    Path(os.environ.get("APPDATA") or Path.home()) / "MathTypeForWordAgent" / "warning-preferences.json"
)
BRIDGE_MUTEX_NAME = "Local\\MathTypeForWordAgentBridge"
RECOVERY_LOCK_WAIT_MILLISECONDS = 2000
WAIT_OBJECT_0 = 0
WAIT_ABANDONED = 0x80
JOB_OBJECT_EXTENDED_LIMIT_INFORMATION = 9
JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000
_BRIDGE_JOB: int | None = None
# One tool call waits this long for a PowerShell 7 install, then reports it as running, well inside Codex's 300 s
# default tool-call limit. The installer itself may take this long on a slow connection.
POWERSHELL_INSTALL_WAIT_SECONDS = 45
POWERSHELL_INSTALL_TIMEOUT_SECONDS = 20 * 60
POWERSHELL_VARIABLE = "MATHTYPE_WORD_POWERSHELL"
# Path arguments the tools take. The server works in the temp folder, whatever folder the client started it in, so a
# relative path would land somewhere the user does not expect.
PATH_ARGUMENTS = ("input_path", "document_path", "presentation_path", "drawing_path", "output_path", "manifest_path",
                  "validation_manifest_path", "omml_baseline_path", "candidates_path", "marks_path", "review_dir",
                  "render_report_path", "report_path")
_END_OF_INPUT = object()
MAX_MESSAGE_BYTES = 64 * 1024 * 1024  # a Content-Length beyond this is a framing error, not a message
POWERSHELL_INSTALL_FOLDER = r"%USERPROFILE%\.mathtype-for-word\PowerShell"  # ensure-pwsh.ps1's default InstallRoot
MANUAL_POWERSHELL_INSTALL = "winget install --id Microsoft.PowerShell --source winget --installer-type wix"
_powershell_install: dict[str, Any] = {"thread": None, "result": None, "notice": None}
_powershell_install_lock = threading.Lock()


def _log(message: str) -> None:
    print(f"[{SERVER_NAME}] {message}", file=sys.stderr, flush=True)


def _usable_powershell(path: str) -> bool:
    return Path(path).is_file() or shutil.which(path) is not None


def _powershell_7_on_path() -> str | None:
    """pwsh.exe on PATH when it is PowerShell 7 or later; PowerShell 6 also installs as pwsh.exe."""
    found = shutil.which("pwsh.exe")
    if not found:
        return None
    try:
        completed = subprocess.run(
            [found, "-NoLogo", "-NoProfile", "-NonInteractive", "-Command", "$PSVersionTable.PSVersion.Major"],
            capture_output=True, text=True, timeout=60, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        return found if int(completed.stdout.strip() or 0) >= 7 else None
    except (OSError, ValueError, subprocess.TimeoutExpired):  # subprocess boundary: an unusable pwsh.exe
        return None


def _known_powershell() -> str | None:
    """PowerShell 7 known without installing: a usable MATHTYPE_WORD_POWERSHELL, else PowerShell 7 on PATH."""
    configured = os.environ.get(POWERSHELL_VARIABLE)
    if configured and _usable_powershell(configured):
        return configured
    if configured:
        _log(f"ignoring {POWERSHELL_VARIABLE}={configured}: no such program")
        del os.environ[POWERSHELL_VARIABLE]
    found = _powershell_7_on_path()
    if found:
        os.environ[POWERSHELL_VARIABLE] = found  # background render jobs inherit it
    return found


def _install_notice(result: dict[str, Any]) -> str:
    return (
        f"PowerShell 7 was not installed, so mathtype-for-word installed PowerShell {result.get('version')} for the "
        f"current user in {result.get('folder')}, from {result.get('source')} (SHA-256 {result.get('sha256')} "
        "verified, signed by Microsoft). Only this plugin uses it; PATH and system settings are unchanged, and new "
        "releases of the plugin update it. Deleting that folder removes it."
    )


def _install_failure(result: dict[str, Any]) -> str:
    return (
        f"PowerShell 7 is required, and installing it automatically failed: {result.get('error')} Ask the user to "
        f"install PowerShell 7 with the MSI installer (`{MANUAL_POWERSHELL_INSTALL}`, administrator rights), then "
        "restart the agent."
    )


def _accept_installed_powershell(result: dict[str, Any]) -> None:
    os.environ[POWERSHELL_VARIABLE] = str(result["path"])  # background render jobs inherit it
    if result.get("installed"):
        _powershell_install["notice"] = _install_notice(result)
        _log(_powershell_install["notice"])


def _powershell_executable() -> str:
    """The pwsh.exe for every bridge call. The MCP server resolves it before a tool runs (_ensure_powershell); the
    job runner's command line resolves it here, installing PowerShell 7 synchronously when it is missing."""
    found = _known_powershell()
    if found:
        return found
    result = _run_ensure_powershell()
    if not result.get("ok"):
        raise RuntimeError(_install_failure(result))
    _accept_installed_powershell(result)
    return str(result["path"])


def _windows_powershell() -> str:
    # Windows PowerShell 5.1 ships with every supported Windows; the absolute path keeps PATH from substituting it.
    return str(Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe")


def _run_ensure_powershell() -> dict[str, Any]:
    command = [
        _windows_powershell(), "-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
        "-File", str(ENSURE_POWERSHELL_PATH),
    ]
    try:
        completed = _run_bridge(command, POWERSHELL_INSTALL_TIMEOUT_SECONDS)
    except (OSError, subprocess.TimeoutExpired) as exc:  # subprocess boundary
        return {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
    if completed.stderr.strip():
        _log(completed.stderr.strip())
    lines = [line.strip() for line in completed.stdout.splitlines() if line.strip()]
    try:
        return json.loads(lines[-1])
    except (IndexError, json.JSONDecodeError):
        # An execution policy that only allows signed scripts stops Windows PowerShell before the script prints JSON.
        detail = completed.stderr.strip().splitlines()[0] if completed.stderr.strip() else f"exit {completed.returncode}"
        return {"ok": False, "error": f"ensure-pwsh.ps1 returned no JSON ({detail})."}


def _install_powershell() -> None:
    _powershell_install["result"] = _run_ensure_powershell()


def _ensure_powershell() -> dict[str, Any] | None:
    """Find PowerShell 7 for the bridge, installing it for the current user when it is missing.

    Returns None when the bridge can run, otherwise the tool result to send instead. The install runs in a thread
    so a tool call never outlasts the client's time limit; a later call picks up its result. The call that sees a
    new install finish returns at once with the notice instead of also running the bridge, so the reply carrying
    the notice is never late enough for the client to drop it.
    """
    if _known_powershell():
        return None
    with _powershell_install_lock:
        if _powershell_install["thread"] is None:
            _log("PowerShell 7 is not on PATH; looking for it, and installing it when it is missing")
            _powershell_install["result"] = None
            _powershell_install["thread"] = threading.Thread(target=_install_powershell, daemon=True)
            _powershell_install["thread"].start()
        thread = _powershell_install["thread"]
    thread.join(POWERSHELL_INSTALL_WAIT_SECONDS)
    if thread.is_alive():
        return {
            "ok": False,
            "error": (
                f"PowerShell 7 is missing, so mathtype-for-word is installing PowerShell 7.6 LTS for the current "
                f"user into {POWERSHELL_INSTALL_FOLDER}, from the official release on GitHub (about 106 MB to "
                "download, about 300 MB on disk; no administrator rights, PATH unchanged). Tell the user, then call "
                "this tool again in a minute."
            ),
            "powershell": {"status": "installing"},
        }
    with _powershell_install_lock:
        result = _powershell_install["result"] or {"ok": False, "error": "the installer stopped without a result"}
        _powershell_install["thread"] = None  # a failed install is retried by the next call
    if not result.get("ok"):
        return {"ok": False, "error": _install_failure(result), "powershell": {"status": "failed"}}
    _accept_installed_powershell(result)
    if result.get("installed"):
        return {
            "ok": False,
            "error": "PowerShell 7 was just installed. Tell the user the notice, then call this tool again.",
            "powershell": {"status": "installed", "path": result.get("path"), "version": result.get("version")},
        }
    return None


def _default_timeout() -> int:
    return int(os.environ.get("MATHTYPE_OFFICE_TIMEOUT_SECONDS", os.environ.get("MATHTYPE_WORD_TIMEOUT_SECONDS", "240")))


def _restore_warning_preferences(preferences: dict[str, Any]) -> None:
    """Write the user's warning preferences back; None removes a value that did not exist before the run."""
    import winreg

    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, WORD_COMMANDS_KEY, 0, winreg.KEY_SET_VALUE) as key:
        for name in WARNING_PREFERENCE_NAMES:
            value = preferences.get(name)
            if value is None:
                try:
                    winreg.DeleteValue(key, name)
                except FileNotFoundError:
                    pass
            else:
                # MathType reads these as REG_SZ; a REG_DWORD value is ignored and its dialog appears.
                winreg.SetValueEx(key, name, 0, winreg.REG_SZ, str(value))


def _recover_warning_preferences() -> None:
    """After killing a render bridge, restore the values it journaled, holding the bridge lock meanwhile.

    The lock keeps this from undoing the temporary values of a bridge that started in the meantime; such a bridge
    already restored the journal itself when it took the lock.
    """
    if os.name != "nt":
        return
    import ctypes
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateMutexW.restype = wintypes.HANDLE
    kernel32.CreateMutexW.argtypes = (ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR)
    kernel32.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
    kernel32.ReleaseMutex.argtypes = (wintypes.HANDLE,)
    kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
    handle = kernel32.CreateMutexW(None, False, BRIDGE_MUTEX_NAME)
    if not handle:
        _log(f"could not open the bridge lock: {ctypes.WinError(ctypes.get_last_error())}")
        return
    try:
        if kernel32.WaitForSingleObject(handle, RECOVERY_LOCK_WAIT_MILLISECONDS) not in (WAIT_OBJECT_0, WAIT_ABANDONED):
            _log("bridge lock busy: its holder restored any warning-preference journal when it took the lock")
            return
        try:
            journal = json.loads(WARNING_JOURNAL_PATH.read_text(encoding="utf-8-sig"))
            _restore_warning_preferences(journal)
            WARNING_JOURNAL_PATH.unlink()
        except FileNotFoundError:
            pass  # the bridge never set temporary values, or already restored them
        except (OSError, ValueError) as exc:
            _log(f"could not restore MathType warning preferences from {WARNING_JOURNAL_PATH}: {exc}")
        finally:
            kernel32.ReleaseMutex(handle)
    finally:
        kernel32.CloseHandle(handle)


def _bind_to_server_lifetime(process: subprocess.Popen) -> None:
    """Windows keeps a child alive when its parent dies. A bridge that outlives this watchdog would hold the
    bridge lock for as long as its hidden Word hangs, so every bridge joins a kill-on-close job object."""
    global _BRIDGE_JOB
    if os.name != "nt":
        return
    import ctypes
    from ctypes import wintypes

    class BasicLimits(ctypes.Structure):
        _fields_ = [
            ("PerProcessUserTimeLimit", ctypes.c_int64), ("PerJobUserTimeLimit", ctypes.c_int64),
            ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
            ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
            ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD), ("SchedulingClass", wintypes.DWORD),
        ]

    class ExtendedLimits(ctypes.Structure):
        _fields_ = [
            ("BasicLimitInformation", BasicLimits), ("IoInfo", ctypes.c_ulonglong * 6),
            ("ProcessMemoryLimit", ctypes.c_size_t), ("JobMemoryLimit", ctypes.c_size_t),
            ("PeakProcessMemoryUsed", ctypes.c_size_t), ("PeakJobMemoryUsed", ctypes.c_size_t),
        ]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateJobObjectW.restype = wintypes.HANDLE
    kernel32.CreateJobObjectW.argtypes = (ctypes.c_void_p, wintypes.LPCWSTR)
    kernel32.SetInformationJobObject.argtypes = (wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD)
    kernel32.AssignProcessToJobObject.argtypes = (wintypes.HANDLE, wintypes.HANDLE)
    if _BRIDGE_JOB is None:
        job = kernel32.CreateJobObjectW(None, None)
        limits = ExtendedLimits()
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not job or not kernel32.SetInformationJobObject(
            job, JOB_OBJECT_EXTENDED_LIMIT_INFORMATION, ctypes.byref(limits), ctypes.sizeof(limits)
        ):
            _log(f"bridge job object unavailable: {ctypes.WinError(ctypes.get_last_error())}")
            return
        _BRIDGE_JOB = job  # held for this process's lifetime; the OS closes it, killing live bridges, on exit
    if not kernel32.AssignProcessToJobObject(_BRIDGE_JOB, int(process._handle)):
        _log(f"could not bind the bridge to the job object: {ctypes.WinError(ctypes.get_last_error())}")


def _run_bridge(command: list[str], timeout: int) -> subprocess.CompletedProcess:
    """subprocess.run with the bridge bound to this process's lifetime."""
    with subprocess.Popen(
        command,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    ) as process:
        _bind_to_server_lifetime(process)
        try:
            stdout, stderr = process.communicate(timeout=timeout)
        except subprocess.TimeoutExpired as exc:
            process.kill()
            exc.output, exc.stderr = process.communicate()
            raise
        except BaseException:
            process.kill()
            raise
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def _logged_pids(stderr: str) -> set[int]:
    """Office PIDs the bridge reported as launched by itself (every Word session it opened)."""
    return {int(pid) for pid in re.findall(r"\b(?:WORD|POWERPOINT|VISIO)_PID=(\d+)\b", stderr)}


def _has_visible_main_window(process_id: int) -> bool:
    """The bridge's Word/PowerPoint stay hidden; a visible main frame means the user opened a file in it.

    Dialogs are ignored on purpose: a MathType dialog in the hidden instance is the usual cause of a hang.
    """
    if os.name != "nt":
        return False
    import ctypes
    from ctypes import wintypes

    main_frame_classes = {"OpusApp", "PPTFrameClass", "screenClass", "VISIOA"}
    found = False

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def visit(window: int, _: int) -> bool:
        nonlocal found
        owner = wintypes.DWORD()
        ctypes.windll.user32.GetWindowThreadProcessId(window, ctypes.byref(owner))
        if owner.value != process_id or not ctypes.windll.user32.IsWindowVisible(window):
            return True
        class_name = ctypes.create_unicode_buffer(64)
        ctypes.windll.user32.GetClassNameW(window, class_name, len(class_name))
        found = class_name.value in main_frame_classes
        return not found

    ctypes.windll.user32.EnumWindows(visit, 0)
    return found


def _process_pids(executable_name: str) -> set[int]:
    if os.name != "nt":
        return set()
    try:
        import ctypes
        from ctypes import wintypes

        process_ids = (wintypes.DWORD * 4096)()
        bytes_returned = wintypes.DWORD()
        if not ctypes.windll.psapi.EnumProcesses(
            ctypes.byref(process_ids), ctypes.sizeof(process_ids), ctypes.byref(bytes_returned)
        ):
            return set()
        count = bytes_returned.value // ctypes.sizeof(wintypes.DWORD)
        matches: set[int] = set()
        for process_id in process_ids[:count]:
            handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, process_id)
            if not handle:
                continue
            try:
                capacity = wintypes.DWORD(32768)
                buffer = ctypes.create_unicode_buffer(capacity.value)
                if ctypes.windll.kernel32.QueryFullProcessImageNameW(
                    handle, 0, buffer, ctypes.byref(capacity)
                ) and Path(buffer.value).name.upper() == executable_name.upper():
                    matches.add(int(process_id))
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
        return matches
    except (AttributeError, OSError, ValueError):
        return set()


def _terminate_process_pid(process_id: int) -> bool:
    completed = subprocess.run(
        ["taskkill.exe", "/PID", str(process_id), "/T", "/F"],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    return completed.returncode == 0


def _cleanup_bridge_output(output_path: str | None, run_token: str) -> dict[str, Any]:
    if not output_path:
        return {"ok": True, "skipped": "No output path was supplied."}
    command = [
        _powershell_executable(),
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(SCRIPT_PATH),
        "-Action",
        "cleanup",
        "-OutputPath",
        output_path,
        "-RunToken",
        run_token,
    ]
    try:
        completed = subprocess.run(
            command,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=30,
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        return {"ok": False, "error": f"Cleanup bridge failed: {exc}"}
    lines = [line.strip() for line in completed.stdout.splitlines() if line.strip()]
    if not lines:
        return {"ok": False, "error": f"Cleanup bridge returned no JSON (exit {completed.returncode})."}
    try:
        return json.loads(lines[-1])
    except json.JSONDecodeError as exc:
        return {"ok": False, "error": f"Cleanup bridge returned invalid JSON: {exc}"}


def _invoke_bridge(action: str, arguments: dict[str, Any], timeout: int | None = None) -> dict[str, Any]:
    run_token = uuid.uuid4().hex
    command = [
        _powershell_executable(),
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(SCRIPT_PATH),
        "-Action",
        action,
        "-RunToken",
        run_token,
    ]
    mapping = {
        "input_path": "-InputPath",
        "document_path": "-InputPath",
        "presentation_path": "-InputPath",
        "drawing_path": "-InputPath",
        "output_path": "-OutputPath",
        "manifest_path": "-ManifestPath",
        "validation_manifest_path": "-ValidationManifestPath",
        "omml_baseline_path": "-OmmlBaselinePath",
        "candidates_path": "-OutputPath",
        "marks_path": "-MarksPath",
        "backend": "-Backend",
    }
    for key, switch in mapping.items():
        value = arguments.get(key)
        if value is not None and value != "":
            command.extend([switch, str(value)])
    if arguments.get("overwrite"):
        command.append("-Overwrite")
    if arguments.get("partial_manifest"):
        command.append("-PartialManifest")
    if arguments.get("preserve_existing_omml"):
        command.append("-PreserveExistingOmml")
    if arguments.get("anchor_numbers"):
        command.append("-AnchorNumbers")
    for key, switch in (("existing_number_fields", "-ExistingNumberFields"), ("existing_references", "-ExistingReferences")):
        if isinstance(arguments.get(key), int) and not isinstance(arguments.get(key), bool):
            command.extend([switch, str(arguments[key])])

    effective_timeout = max(timeout or 0, _default_timeout())
    word_pids_before = _process_pids("WINWORD.EXE")
    power_point_pids_before = _process_pids("POWERPNT.EXE")
    uses_visio = action in ("render-vsdx", "validate-vsdx", "probe-visio", "preview", "rebuild-vsdx", "repair-vsdx") or (
        action in ("create-equation-assets", "verify-equation-replacement") and
        any(str(arguments.get(key, "")).lower().endswith(".vsdx") for key in ("input_path", "output_path")))
    visio_pids_before = _process_pids("VISIO.EXE") if uses_visio else set()
    try:
        completed = _run_bridge(command, effective_timeout)
    except OSError as exc:  # subprocess boundary: PowerShell 7 vanished, or application control blocks it
        return {"ok": False, "action": action, "error": f"Could not start PowerShell 7 ({command[0]}): {exc}"}
    except subprocess.TimeoutExpired as exc:
        stderr = exc.stderr or ""
        if isinstance(stderr, bytes):
            stderr = stderr.decode("utf-8", errors="replace")
        new_word_pids = sorted(_process_pids("WINWORD.EXE") - word_pids_before)
        new_power_point_pids = sorted(_process_pids("POWERPNT.EXE") - power_point_pids_before)
        new_visio_pids = sorted(_process_pids("VISIO.EXE") - visio_pids_before) if uses_visio else []
        new_pids = {*new_word_pids, *new_power_point_pids, *new_visio_pids}
        # Terminate only live processes the bridge logged as its own. Office windows the user opened meanwhile
        # are new processes too, and a user file opened inside the bridge's instance makes its frame visible.
        bridge_pids = sorted(_logged_pids(stderr) & new_pids)
        in_use = [pid for pid in bridge_pids if _has_visible_main_window(pid)]
        terminated = [pid for pid in bridge_pids if pid not in in_use and _terminate_process_pid(pid)]
        left_running = sorted(new_pids - set(terminated))
        if left_running:
            _log(f"left new Office processes running (not proven to be the bridge's, or holding user files): {left_running}")
        if action in ("render", "update"):  # the only action that sets temporary MathType preferences
            _recover_warning_preferences()
        cleanup = _cleanup_bridge_output(arguments.get("output_path"), run_token)
        return {
            "ok": False,
            "action": action,
            "error": f"Word/MathType bridge timed out after {effective_timeout} seconds.",
            "bridge_office_pids": bridge_pids,
            "isolated_office_processes_terminated": terminated,
            "office_pids_with_user_windows": in_use,
            "new_office_pids_left_running": left_running,
            "new_word_pids_observed": new_word_pids,
            "new_powerpoint_pids_observed": new_power_point_pids,
            "new_visio_pids_observed": new_visio_pids,
            "temporary_file_cleanup": cleanup,
        }
    except BaseException:
        # Interrupted (e.g. Ctrl+C): the bridge was killed before its finally block could restore.
        if action in ("render", "update"):
            _recover_warning_preferences()
        raise
    if completed.stderr.strip():
        _log(completed.stderr.strip())
    lines = [line.strip() for line in completed.stdout.splitlines() if line.strip()]
    if not lines:
        return {
            "ok": False,
            "action": action,
            "error": f"Bridge returned no JSON (exit {completed.returncode}).",
        }
    try:
        result = json.loads(lines[-1])
    except json.JSONDecodeError as exc:
        return {
            "ok": False,
            "action": action,
            "error": f"Bridge returned invalid JSON: {exc}",
            "stdout": completed.stdout[-4000:],
        }
    if completed.returncode and result.get("ok", True):
        result["ok"] = False
        result["error"] = f"Bridge exited with code {completed.returncode}."
    owned = _logged_pids(completed.stderr) - word_pids_before - power_point_pids_before - visio_pids_before
    if owned:
        live = _process_pids("WINWORD.EXE") | _process_pids("POWERPNT.EXE") | _process_pids("VISIO.EXE")
        leftovers = [pid for pid in sorted(owned & live) if not _has_visible_main_window(pid)]
        ended = [pid for pid in leftovers if _terminate_process_pid(pid)]
        if ended:
            result["isolated_office_processes_terminated_after_exit"] = ended
    return result


def _refuse_during_render_job(action: str) -> dict[str, Any] | None:
    """A render job releases the bridge lock between chunks; another editing action taking it there would make
    the next chunk time out on the lock and fail the job."""
    if action not in ("render-pptx", "render-vsdx", "preview", "configure-defaults", "repair-vsdx", "inspect-word-numbering", "update",
                      "translate-mtef", "create-equation-assets", "verify-equation-replacement", "apply-existing-word-numbering"):
        return None
    import mathtype_batch

    try:
        mathtype_batch.refuse_concurrent_job()
    except RuntimeError as exc:
        return {"ok": False, "action": action, "error": str(exc)}
    return None
