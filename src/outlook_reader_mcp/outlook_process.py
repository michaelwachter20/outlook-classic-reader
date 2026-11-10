"""Is Outlook Classic running here, and is it Microsoft's? Checked before every attach.

The reader attaches only to an OUTLOOK.EXE that is already running in this Windows session, and only when every
OUTLOOK.EXE in the session is signed by Microsoft (Authenticode, checked with WinVerifyTrust without going online:
no revocation lookups, cached URLs only). It never starts Outlook.

    ok           Outlook Classic is running and signed by Microsoft
    not_running  no OUTLOOK.EXE in this session
    new_outlook  only New Outlook (olk.exe) is running: it has no COM interface to read
    unsigned     an OUTLOOK.EXE here isn't signed by Microsoft: the reader won't attach at all

Why every one: Windows' running-object table, which GetActiveObject asks, doesn't say which process registered
"Outlook.Application". Refusing when any OUTLOOK.EXE in the session isn't Microsoft's leaves one case open, a program
of another name registering itself as Outlook in your own session, which already means your account is compromised
(SECURITY.md).

Who uses it: bridge.py runs `check` before every attach and after a lost connection (and in watch_outlook); the codes
and MESSAGES go out unchanged in NotAvailable, export.py's error lines and Project Analyzer's "closed" handling
(analyzer/outlook.py CLOSED_CODES). It only reads Windows (process list, file signatures through kernel32, wintrust
and crypt32 by ctypes); it never opens Outlook or COM, and tests/test_static.py checks it imports neither the proxy
nor the bridge.
"""

from __future__ import annotations

import ctypes
import os
import sys
from ctypes import wintypes
from dataclasses import dataclass, field
from pathlib import Path

OUTLOOK, NEW_OUTLOOK = "outlook.exe", "olk.exe"
SIGNER = "Microsoft Corporation"
MESSAGES = {
    "not_running": "Outlook Classic is not running; open it and try again",
    "new_outlook": "New Outlook is running, and it can't be read: open Outlook Classic instead",
    "unsigned": "An OUTLOOK.EXE that isn't signed by Microsoft is running ({path}); the reader won't attach to Outlook",
}


@dataclass
class Status:
    """What `check` found: `code` (ok, not_running, new_outlook, unsigned), the plain `message` for the person, and the
    OUTLOOK.EXE process ids when ok."""

    code: str
    message: str = ""
    pids: list[int] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        """True when the reader may attach."""
        return self.code == "ok"


@dataclass
class Process:
    """One OUTLOOK.EXE or olk.exe in this session: its id, program name, and program file (None when Windows won't
    say, which `check` treats as unsigned)."""

    pid: int
    name: str
    path: str | None


def check(processes: list[Process] | None = None, signer=None) -> Status:
    """The state of Outlook Classic in this session. `processes` (this session's) and `signer` (path -> signer name
    or None) stand in for Windows in the tests."""
    processes = session_processes() if processes is None else processes
    signer = signer or signer_of
    outlooks = [p for p in processes if p.name.lower() == OUTLOOK]
    if not outlooks:
        code = "new_outlook" if any(p.name.lower() == NEW_OUTLOOK for p in processes) else "not_running"
        return Status(code, MESSAGES[code])
    for process in outlooks:
        if not process.path or signer(process.path) != SIGNER:
            return Status("unsigned", MESSAGES["unsigned"].format(path=process.path or f"process {process.pid}"))
    return Status("ok", "", [p.pid for p in outlooks])


# --- Windows -----------------------------------------------------------------------------------------------------

if sys.platform == "win32":
    _kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _wintrust = ctypes.WinDLL("wintrust", use_last_error=True)
    _crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)


class _PROCESSENTRY32W(ctypes.Structure):
    """Toolhelp's PROCESSENTRY32W, as Process32FirstW/NextW fill it."""

    _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD), ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t), ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD), ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", wintypes.LONG), ("dwFlags", wintypes.DWORD), ("szExeFile", wintypes.WCHAR * 260)]


def _session_of(pid: int) -> int | None:
    """The Windows session a process runs in (None when Windows won't say): only this user's session counts."""
    session = wintypes.DWORD()
    return session.value if _kernel32.ProcessIdToSessionId(wintypes.DWORD(pid), ctypes.byref(session)) else None


def _image_path(pid: int) -> str | None:
    """A process's program file, opened with the least right Windows has for asking (query limited information);
    None when it can't be opened or named."""
    handle = _kernel32.OpenProcess(0x1000, False, pid)   # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return None
    try:
        size = wintypes.DWORD(32768)
        buffer = ctypes.create_unicode_buffer(size.value)
        if _kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
            return buffer.value
        return None
    finally:
        _kernel32.CloseHandle(handle)


def session_processes() -> list[Process]:
    """OUTLOOK.EXE and olk.exe processes in this Windows session, with their program files. Raises OSError when
    Windows won't list the running programs. Windows only: the DLLs are loaded at import on win32 alone."""
    _kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    _kernel32.OpenProcess.restype = wintypes.HANDLE
    _kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    _kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                     ctypes.POINTER(wintypes.DWORD)]
    _kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    _kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    snapshot = _kernel32.CreateToolhelp32Snapshot(0x2, 0)   # TH32CS_SNAPPROCESS
    if not snapshot or snapshot == wintypes.HANDLE(-1).value:
        raise OSError(ctypes.get_last_error(), "can't list the running programs")
    mine = _session_of(os.getpid())
    found = []
    try:
        entry = _PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(entry)
        more = _kernel32.Process32FirstW(snapshot, ctypes.byref(entry))
        while more:
            name = entry.szExeFile
            if name.lower() in (OUTLOOK, NEW_OUTLOOK) and _session_of(entry.th32ProcessID) == mine:
                found.append(Process(entry.th32ProcessID, name, _image_path(entry.th32ProcessID)))
            more = _kernel32.Process32NextW(snapshot, ctypes.byref(entry))
    finally:
        _kernel32.CloseHandle(snapshot)
    return found


# The wintrust structures `_verify` needs, laid out as in the Windows SDK's WinTrust.h (only the leading fields of
# CRYPT_PROVIDER_CERT and CRYPT_PROVIDER_SGNR that are read here).
class _GUID(ctypes.Structure):
    _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD), ("Data3", wintypes.WORD),
                ("Data4", wintypes.BYTE * 8)]


class _WINTRUST_FILE_INFO(ctypes.Structure):
    _fields_ = [("cbStruct", wintypes.DWORD), ("pcwszFilePath", wintypes.LPCWSTR), ("hFile", wintypes.HANDLE),
                ("pgKnownSubject", ctypes.POINTER(_GUID))]


class _WINTRUST_DATA(ctypes.Structure):
    _fields_ = [("cbStruct", wintypes.DWORD), ("pPolicyCallbackData", ctypes.c_void_p),
                ("pSIPClientData", ctypes.c_void_p), ("dwUIChoice", wintypes.DWORD),
                ("fdwRevocationChecks", wintypes.DWORD), ("dwUnionChoice", wintypes.DWORD),
                ("pFile", ctypes.POINTER(_WINTRUST_FILE_INFO)), ("dwStateAction", wintypes.DWORD),
                ("hWVTStateData", wintypes.HANDLE), ("pwszURLReference", wintypes.LPCWSTR),
                ("dwProvFlags", wintypes.DWORD), ("dwUIContext", wintypes.DWORD),
                ("pSignatureSettings", ctypes.c_void_p)]


class _CRYPT_PROVIDER_CERT(ctypes.Structure):
    _fields_ = [("cbStruct", wintypes.DWORD), ("pCert", ctypes.c_void_p)]


# WINTRUST_ACTION_GENERIC_VERIFY_V2 {00AAC56B-CD44-11d0-8CC2-00C04FC295EE}
_VERIFY_V2 = _GUID(0x00AAC56B, 0xCD44, 0x11D0, (wintypes.BYTE * 8)(0x8C, 0xC2, 0x00, 0xC0, 0x4F, 0xC2, 0x95, 0xEE))
_WTD_UI_NONE, _WTD_REVOKE_NONE, _WTD_CHOICE_FILE = 2, 0, 1
_WTD_STATEACTION_VERIFY, _WTD_STATEACTION_CLOSE = 1, 2
_WTD_CACHE_ONLY_URL_RETRIEVAL = 0x1000
_CERT_NAME_SIMPLE_DISPLAY_TYPE = 4
_CERT_SHA1_HASH_PROP_ID = 3
# Microsoft's own code-signing roots (SHA-1 thumbprints). A signature naming "Microsoft Corporation" counts only when
# its chain ends at one of these, not at any root that happens to be trusted on this computer (one a person or a
# program added could vouch for any name).
MICROSOFT_ROOTS = {
    "8F43288AD272F3103B6FB1428485EA3014C0BCFE",   # Microsoft Root Certificate Authority 2011
    "3B1EFD3A66EA28B16697394703A72CA340A05BD5",   # Microsoft Root Certificate Authority 2010
    "CDD4EEAE6000AC7F40C3802C171E30148030C072",   # Microsoft Root Certificate Authority
    "A43489159A520F0D93D032CCAF37E7FE20A8B419",   # Microsoft Root Authority
}
_cache: dict[tuple[str, int, int], tuple[str, str] | None] = {}


class _CRYPT_PROVIDER_SGNR(ctypes.Structure):
    _fields_ = [("cbStruct", wintypes.DWORD), ("sftVerifyAsOf", wintypes.FILETIME), ("csCertChain", wintypes.DWORD),
                ("pasCertChain", ctypes.c_void_p)]


def signature(path: str) -> tuple[str, str] | None:
    """(the signer's name, its chain's root thumbprint) of a program file's valid Authenticode signature, or None when
    it isn't validly signed. Offline; cached by the file's size and time."""
    try:
        stat = Path(path).stat()
    except OSError:
        return None
    key = (str(path).lower(), stat.st_size, stat.st_mtime_ns)
    if key not in _cache:
        _cache[key] = _verify(str(path))
    return _cache[key]


def signer_of(path: str) -> str | None:
    """The signer's name when the file is validly signed through one of Microsoft's own roots ("Microsoft
    Corporation"); the name with what's wrong when the root isn't Microsoft's; None when it isn't validly signed."""
    found = signature(path)
    if not found:
        return None
    name, root = found
    return name if root in MICROSOFT_ROOTS else f"{name} (through a root that isn't Microsoft's, {root[:8]})"


def _verify(path: str) -> tuple[str, str] | None:
    """WinVerifyTrust on one file (generic Authenticode policy, no window, no revocation lookup, cached URLs only),
    then the leaf certificate's display name and the SHA-1 thumbprint of the chain's last (root) certificate. None for
    any failure. The state handle is always closed again (the `finally`), or wintrust would keep it."""
    _wintrust.WinVerifyTrust.argtypes = [wintypes.HANDLE, ctypes.POINTER(_GUID), ctypes.c_void_p]
    _wintrust.WinVerifyTrust.restype = wintypes.LONG
    _wintrust.WTHelperProvDataFromStateData.argtypes = [wintypes.HANDLE]
    _wintrust.WTHelperProvDataFromStateData.restype = ctypes.c_void_p
    _wintrust.WTHelperGetProvSignerFromChain.argtypes = [ctypes.c_void_p, wintypes.DWORD, wintypes.BOOL,
                                                         wintypes.DWORD]
    _wintrust.WTHelperGetProvSignerFromChain.restype = ctypes.POINTER(_CRYPT_PROVIDER_SGNR)
    _wintrust.WTHelperGetProvCertFromChain.argtypes = [ctypes.POINTER(_CRYPT_PROVIDER_SGNR), wintypes.DWORD]
    _wintrust.WTHelperGetProvCertFromChain.restype = ctypes.POINTER(_CRYPT_PROVIDER_CERT)
    _crypt32.CertGetNameStringW.argtypes = [ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                                            wintypes.LPWSTR, wintypes.DWORD]
    _crypt32.CertGetCertificateContextProperty.argtypes = [ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p,
                                                           ctypes.POINTER(wintypes.DWORD)]
    file_info = _WINTRUST_FILE_INFO(ctypes.sizeof(_WINTRUST_FILE_INFO), path, None, None)
    data = _WINTRUST_DATA()
    data.cbStruct = ctypes.sizeof(_WINTRUST_DATA)
    data.dwUIChoice, data.fdwRevocationChecks, data.dwUnionChoice = _WTD_UI_NONE, _WTD_REVOKE_NONE, _WTD_CHOICE_FILE
    data.pFile = ctypes.pointer(file_info)
    data.dwStateAction = _WTD_STATEACTION_VERIFY
    data.dwProvFlags = _WTD_CACHE_ONLY_URL_RETRIEVAL
    no_window = wintypes.HANDLE(-1)   # INVALID_HANDLE_VALUE: nobody to show a window to
    try:
        if _wintrust.WinVerifyTrust(no_window, ctypes.byref(_VERIFY_V2), ctypes.byref(data)) != 0:
            return None
        provider = _wintrust.WTHelperProvDataFromStateData(data.hWVTStateData)
        signer = _wintrust.WTHelperGetProvSignerFromChain(provider, 0, False, 0) if provider else None
        if not signer or not signer.contents.csCertChain:
            return None
        cert = _wintrust.WTHelperGetProvCertFromChain(signer, 0)
        root = _wintrust.WTHelperGetProvCertFromChain(signer, signer.contents.csCertChain - 1)
        if not cert or not cert.contents.pCert or not root or not root.contents.pCert:
            return None
        name = ctypes.create_unicode_buffer(512)
        _crypt32.CertGetNameStringW(cert.contents.pCert, _CERT_NAME_SIMPLE_DISPLAY_TYPE, 0, None, name, 512)
        size = wintypes.DWORD(20)
        thumb = (ctypes.c_ubyte * 20)()
        if not _crypt32.CertGetCertificateContextProperty(root.contents.pCert, _CERT_SHA1_HASH_PROP_ID, thumb,
                                                          ctypes.byref(size)):
            return None
        return (name.value, bytes(thumb[:size.value]).hex().upper()) if name.value else None
    finally:
        data.dwStateAction = _WTD_STATEACTION_CLOSE
        _wintrust.WinVerifyTrust(no_window, ctypes.byref(_VERIFY_V2), ctypes.byref(data))
