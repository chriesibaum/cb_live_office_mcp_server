"""Win32 parts of the daemon IPC (C1): a named pipe only the current user can open.

Imported on Windows only, through `ipc`. Plain ctypes, no pywin32.

- The pipe's DACL is protected and has a single ACE: full access for the
  current user's SID. Nobody else (not even another user's process running
  as administrator without taking ownership) gets a handle.
- `FILE_FLAG_FIRST_PIPE_INSTANCE` on the first instance: if another user
  created the name first, the daemon fails instead of serving next to it.
- `PIPE_REJECT_REMOTE_CLIENTS`: no SMB access from other machines.
- Both ends also compare the peer process's user SID with their own, so a
  shim never talks to a pipe some other user squatted.
"""

from __future__ import annotations

import asyncio
import ctypes
from asyncio import windows_events, windows_utils
from ctypes import wintypes

kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)

PIPE_ACCESS_DUPLEX = 0x00000003
FILE_FLAG_OVERLAPPED = 0x40000000
FILE_FLAG_FIRST_PIPE_INSTANCE = 0x00080000
PIPE_TYPE_MESSAGE = 0x4
PIPE_READMODE_MESSAGE = 0x2
PIPE_WAIT = 0x0
PIPE_REJECT_REMOTE_CLIENTS = 0x8
PIPE_UNLIMITED_INSTANCES = 255
NMPWAIT_WAIT_FOREVER = 0xFFFFFFFF
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
TOKEN_QUERY = 0x0008
TOKEN_USER_CLASS = 1  # TokenUser
SDDL_REVISION_1 = 1
SE_KERNEL_OBJECT = 6
DACL_SECURITY_INFORMATION = 0x4
INVALID_HANDLE_VALUE = wintypes.HANDLE(-1).value


class SECURITY_ATTRIBUTES(ctypes.Structure):
    _fields_ = [
        ("nLength", wintypes.DWORD),
        ("lpSecurityDescriptor", wintypes.LPVOID),
        ("bInheritHandle", wintypes.BOOL),
    ]


def _check(ok: object) -> None:
    if not ok:
        raise ctypes.WinError(ctypes.get_last_error())


kernel32.CreateNamedPipeW.argtypes = [
    wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,
    wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, ctypes.POINTER(SECURITY_ATTRIBUTES),
]
kernel32.CreateNamedPipeW.restype = wintypes.HANDLE
kernel32.GetNamedPipeClientProcessId.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.ULONG)]
kernel32.GetNamedPipeServerProcessId.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.ULONG)]
kernel32.GetCurrentProcess.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.LocalFree.argtypes = [wintypes.HLOCAL]
advapi32.OpenProcessToken.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.POINTER(wintypes.HANDLE)]
advapi32.GetTokenInformation.argtypes = [
    wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD),
]
advapi32.ConvertSidToStringSidW.argtypes = [wintypes.LPVOID, ctypes.POINTER(wintypes.LPWSTR)]
advapi32.ConvertStringSecurityDescriptorToSecurityDescriptorW.argtypes = [
    wintypes.LPCWSTR, wintypes.DWORD, ctypes.POINTER(wintypes.LPVOID), ctypes.POINTER(wintypes.ULONG),
]
advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW.argtypes = [
    wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, ctypes.POINTER(wintypes.LPWSTR), ctypes.POINTER(wintypes.ULONG),
]
advapi32.GetSecurityInfo.argtypes = [
    wintypes.HANDLE, ctypes.c_int, wintypes.DWORD, wintypes.LPVOID, wintypes.LPVOID,
    wintypes.LPVOID, wintypes.LPVOID, ctypes.POINTER(wintypes.LPVOID),
]
advapi32.GetSecurityInfo.restype = wintypes.DWORD


# --- users -------------------------------------------------------------------


def _token_user_sid(process: int) -> str:
    token = wintypes.HANDLE()
    _check(advapi32.OpenProcessToken(process, TOKEN_QUERY, ctypes.byref(token)))
    try:
        size = wintypes.DWORD()
        advapi32.GetTokenInformation(token, TOKEN_USER_CLASS, None, 0, ctypes.byref(size))
        buf = ctypes.create_string_buffer(size.value)
        _check(advapi32.GetTokenInformation(token, TOKEN_USER_CLASS, buf, size, ctypes.byref(size)))
        sid = ctypes.cast(buf, ctypes.POINTER(wintypes.LPVOID))[0]  # TOKEN_USER.User.Sid
        text = wintypes.LPWSTR()
        _check(advapi32.ConvertSidToStringSidW(sid, ctypes.byref(text)))
        try:
            return text.value
        finally:
            kernel32.LocalFree(text)
    finally:
        kernel32.CloseHandle(token)


_current_sid: str | None = None


def current_user_sid() -> str:
    global _current_sid
    if _current_sid is None:
        _current_sid = _token_user_sid(kernel32.GetCurrentProcess())
    return _current_sid


def process_user_sid(pid: int) -> str | None:
    """User SID of process `pid`, or None if it cannot be read."""
    process = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not process:
        return None
    try:
        return _token_user_sid(process)
    except OSError:
        return None
    finally:
        kernel32.CloseHandle(process)


def _pipe_peer_pid(handle: int, server: bool) -> int | None:
    pid = wintypes.ULONG()
    fn = kernel32.GetNamedPipeServerProcessId if server else kernel32.GetNamedPipeClientProcessId
    return pid.value if fn(handle, ctypes.byref(pid)) else None


def pipe_peer_is_same_user(handle: int, *, server: bool) -> bool:
    """Whether the process at the other end runs as the current user. Fails closed."""
    pid = _pipe_peer_pid(handle, server)
    return pid is not None and process_user_sid(pid) == current_user_sid()


# --- the pipe ----------------------------------------------------------------


def pipe_sddl() -> str:
    """Protected DACL: generic-all for the current user, nobody else."""
    return f"D:P(A;;GA;;;{current_user_sid()})"


class _SecurityAttributes:
    def __init__(self, sddl: str) -> None:
        self._sd = wintypes.LPVOID()
        _check(advapi32.ConvertStringSecurityDescriptorToSecurityDescriptorW(
            sddl, SDDL_REVISION_1, ctypes.byref(self._sd), None))
        self.struct = SECURITY_ATTRIBUTES(ctypes.sizeof(SECURITY_ATTRIBUTES), self._sd, False)

    def __del__(self) -> None:
        if self._sd:
            kernel32.LocalFree(self._sd)
            self._sd = wintypes.LPVOID()


def create_pipe(address: str, *, first: bool, attributes: _SecurityAttributes | None = None) -> int:
    """One overlapped server instance of `address`, user-only. Raises OSError."""
    attributes = attributes or _SecurityAttributes(pipe_sddl())
    flags = PIPE_ACCESS_DUPLEX | FILE_FLAG_OVERLAPPED | (FILE_FLAG_FIRST_PIPE_INSTANCE if first else 0)
    handle = kernel32.CreateNamedPipeW(
        address, flags,
        PIPE_TYPE_MESSAGE | PIPE_READMODE_MESSAGE | PIPE_WAIT | PIPE_REJECT_REMOTE_CLIENTS,
        PIPE_UNLIMITED_INSTANCES, windows_utils.BUFSIZE, windows_utils.BUFSIZE,
        NMPWAIT_WAIT_FOREVER, ctypes.byref(attributes.struct),
    )
    if handle in (None, 0, INVALID_HANDLE_VALUE):
        raise ctypes.WinError(ctypes.get_last_error())
    return handle


def handle_dacl(handle: int) -> str:
    """The DACL of a kernel object handle as SDDL (for checks and tests)."""
    sd = wintypes.LPVOID()
    err = advapi32.GetSecurityInfo(handle, SE_KERNEL_OBJECT, DACL_SECURITY_INFORMATION,
                                   None, None, None, None, ctypes.byref(sd))
    if err:
        raise ctypes.WinError(err)
    try:
        text = wintypes.LPWSTR()
        _check(advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW(
            sd, SDDL_REVISION_1, DACL_SECURITY_INFORMATION, ctypes.byref(text), None))
        try:
            return text.value
        finally:
            kernel32.LocalFree(text)
    finally:
        kernel32.LocalFree(sd)


class _UserPipeServer(windows_events.PipeServer):
    """asyncio's PipeServer, but every instance carries the user-only DACL."""

    def __init__(self, address: str) -> None:
        self._attributes = _SecurityAttributes(pipe_sddl())
        super().__init__(address)

    def _server_pipe_handle(self, first: bool) -> windows_utils.PipeHandle | None:
        if self.closed():
            return None
        pipe = windows_utils.PipeHandle(create_pipe(self._address, first=first, attributes=self._attributes))
        self._free_instances.add(pipe)
        return pipe


async def start_serving(protocol_factory, address: str) -> windows_events.PipeServer:
    """`ProactorEventLoop.start_serving_pipe` with the user-only server class.

    asyncio builds its PipeServer synchronously at the top of the coroutine,
    so swapping the class for that one step affects only this call.
    """
    loop = asyncio.get_running_loop()
    if not isinstance(loop, windows_events.ProactorEventLoop):
        raise RuntimeError("named pipes need the Proactor event loop")
    original = windows_events.PipeServer
    windows_events.PipeServer = _UserPipeServer  # type: ignore[misc]
    try:
        (server,) = await loop.start_serving_pipe(protocol_factory, address)
    finally:
        windows_events.PipeServer = original  # type: ignore[misc]
    return server
