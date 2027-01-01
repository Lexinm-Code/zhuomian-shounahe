# -*- coding: utf-8 -*-
"""Global mouse hook: detects a double click on empty desktop space.

    Installs a Windows low level mouse hook (WH_MOUSE_LL) in a background thread and uses
    WindowFromPoint + LVM_HITTEST to tell a click on a desktop icon from a click on empty
    desktop space; only a double click on empty space fires the callback.

    Note: the callback runs in the hook thread, so the main program should hop back to the
    main thread through a Qt signal."""
import ctypes
import os
import queue
import sys
import time
import threading
from ctypes import wintypes

import win32api
import win32con
import win32gui

# the hook module and the main program share one startup log, so the double click decision is recorded too
# when packed as an exe __file__ points into _internal/ (the PyInstaller extraction folder) and the log lands
# in that dependency folder, becoming a second file besides the one next to the exe. Here it follows the main program:
# frozen mode uses the exe folder, development mode uses the source folder.
if getattr(sys, "frozen", False):
    _HOOK_LOG_PATH = os.path.join(os.path.dirname(sys.executable), "startup.log")
else:
    _HOOK_LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "startup.log")


_LOG_QUEUE = queue.Queue()
_LOG_WRITER_STARTED = False


def _drain_log_queue():
    """Background writer: pulls the queued lines and appends them to the file, never inside the hook callback"""
    while True:
        content = _LOG_QUEUE.get()
        try:
            with open(_HOOK_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(content)
        except Exception:
            pass
        finally:
            _LOG_QUEUE.task_done()


def write_hook_log(content):
    """Queue one line for the writer thread.
        A low level mouse hook must return in well under a millisecond: any disk work inside the callback
        stalls the mouse input of the whole desktop, so the file is only ever touched from here."""
    global _LOG_WRITER_STARTED
    try:
        _LOG_QUEUE.put_nowait(f"[{time.strftime('%H:%M:%S')}] [鼠标钩子] {content}\n")
        if not _LOG_WRITER_STARTED:
            _LOG_WRITER_STARTED = True
            threading.Thread(target=_drain_log_queue, name="钩子日志", daemon=True).start()
    except Exception:
        pass

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

# --- ctypes signatures, so handles are not truncated on 64 bit ---
WH_MOUSE_LL = 14
WM_LBUTTONDOWN = 0x0201
WM_QUIT = 0x0012
LLMHF_INJECTED = 0x0001
GA_ROOT = 2
LVM_HITTEST = 0x1012  # LVM_FIRST + 18

PROCESS_VM_OPERATION = 0x0008
PROCESS_VM_READ = 0x0010
PROCESS_VM_WRITE = 0x0020
MEM_COMMIT_RESERVE = 0x3000
MEM_RELEASE = 0x8000
PAGE_READWRITE = 0x04

user32.SetWindowsHookExW.restype = wintypes.HHOOK
user32.SetWindowsHookExW.argtypes = [ctypes.c_int, ctypes.c_void_p, wintypes.HINSTANCE, wintypes.DWORD]
user32.UnhookWindowsHookEx.argtypes = [wintypes.HHOOK]
user32.CallNextHookEx.restype = ctypes.c_longlong
user32.CallNextHookEx.argtypes = [wintypes.HHOOK, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM]
user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
user32.PostThreadMessageW.argtypes = [wintypes.DWORD, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.SendMessageW.restype = ctypes.c_longlong
user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
kernel32.GetCurrentThreadId.restype = wintypes.DWORD
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.VirtualAllocEx.restype = ctypes.c_void_p
kernel32.VirtualAllocEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD, wintypes.DWORD]
kernel32.VirtualFreeEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD]
kernel32.WriteProcessMemory.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]
kernel32.ReadProcessMemory.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]


class Point(ctypes.Structure):
    _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]


class MouseStruct(ctypes.Structure):
    """MSLLHOOKSTRUCT"""
    _fields_ = [
        ("pt", Point),
        ("mouseData", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", ctypes.c_size_t),
    ]


class HitInfo(ctypes.Structure):
    """LVHITTESTINFO, it needs iGroup to have the full size.
        * Pitfall hit on 2026-11-05: the old layout only had pt/flags/iItem/iSubItem (20 bytes),
        but common controls since Windows Vista (the one explorer uses) write iGroup at byte 24,
        so with only 20 bytes the extra 4 bytes overwrite the heap and show up as random crashes.
        One spare int does not hurt old versions (they only write the first 20 bytes)."""
    _fields_ = [
        ("pt", Point),
        ("flags", wintypes.UINT),
        ("iItem", ctypes.c_int),
        ("iSubItem", ctypes.c_int),
        ("iGroup", ctypes.c_int),
    ]


HOOK_PROC_TYPE = ctypes.WINFUNCTYPE(ctypes.c_longlong, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM)


def _get_class_name(hwnd):
    buf = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


def _find_desktop_icon_list(top_hwnd):
    """Locate the SysListView32 window that holds the desktop icons under Progman/WorkerW"""
    def_view = win32gui.FindWindowEx(top_hwnd, None, "SHELLDLL_DefView", None)
    if def_view:
        return win32gui.FindWindowEx(def_view, None, "SysListView32", None)
    # wallpaper app case: the icon list may be moved under a WorkerW sibling of Progman
    progman = win32gui.FindWindow("Progman", None)
    if not progman:
        return None
    hwnd_child = 0
    while True:
        hwnd_child = win32gui.FindWindowEx(None, hwnd_child, "WorkerW", None)
        if not hwnd_child:
            return None
        def_view = win32gui.FindWindowEx(hwnd_child, None, "SHELLDLL_DefView", None)
        if def_view:
            return win32gui.FindWindowEx(def_view, None, "SysListView32", None)


def _is_desktop_blank(coord):
    """Check whether a screen coordinate is on empty space of the desktop icon area (not on an icon)"""
    try:
        hwnd = win32gui.WindowFromPoint((int(coord[0]), int(coord[1])))
        if not hwnd:
            return False
        top_hwnd = win32gui.GetAncestor(hwnd, GA_ROOT)
        if _get_class_name(top_hwnd) not in ("Progman", "WorkerW"):
            return False
        list_hwnd = _find_desktop_icon_list(top_hwnd)
        if not list_hwnd:
            # when the icon list cannot be found, fall back to anything on the desktop counting as empty
            return True
        # send a hit test to the explorer icon list across processes: hitting an icon item means it is not empty
        hit_info = HitInfo()
        hit_info.pt.x = int(coord[0])
        hit_info.pt.y = int(coord[1])
        pid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(list_hwnd, ctypes.byref(pid))
        process_handle = kernel32.OpenProcess(PROCESS_VM_OPERATION | PROCESS_VM_READ | PROCESS_VM_WRITE, False, pid.value)
        if not process_handle:
            return True
        try:
            remote_buf = kernel32.VirtualAllocEx(process_handle, None, ctypes.sizeof(hit_info), MEM_COMMIT_RESERVE, PAGE_READWRITE)
            if not remote_buf:
                return True
            try:
                bytes_written = ctypes.c_size_t()
                kernel32.WriteProcessMemory(process_handle, remote_buf, ctypes.byref(hit_info), ctypes.sizeof(hit_info), ctypes.byref(bytes_written))
                hit_result = user32.SendMessageW(list_hwnd, LVM_HITTEST, 0, remote_buf)
                kernel32.ReadProcessMemory(process_handle, remote_buf, ctypes.byref(hit_info), ctypes.sizeof(hit_info), ctypes.byref(bytes_written))
                return hit_result < 0  # -1 means no icon item was hit (empty space)
            finally:
                kernel32.VirtualFreeEx(process_handle, remote_buf, 0, MEM_RELEASE)
        finally:
            kernel32.CloseHandle(process_handle)
    except Exception:
        return False


class DesktopDoubleClickHook:
    """Install a low level mouse hook in a background thread and run callback(x, y) on a double click on empty desktop space"""

    def __init__(self, callback):
        self._callback = callback
        self._hook = None
        self._thread_id = 0
        self._last_press = None  # (time, x, y)
        self._proc = HOOK_PROC_TYPE(self._hook_proc)
        self._thread = threading.Thread(target=self._run, name="桌面双击钩子", daemon=True)
        # install state: None = not installed yet, True = ok, False = failed (the main program logs it)
        self.install_state = None

    def start(self):
        self._thread.start()

    def stop(self):
        if self._thread_id:
            user32.PostThreadMessageW(self._thread_id, WM_QUIT, 0, 0)
        if self._thread.is_alive():
            self._thread.join(timeout=2)

    def _run(self):
        self._thread_id = kernel32.GetCurrentThreadId()
        # low level hook callbacks run inside this process, so hMod can be None
        # (the value of GetModuleHandleW must not be passed: it is truncated to an invalid handle on 64 bit and the install fails with 126)
        self._hook = user32.SetWindowsHookExW(WH_MOUSE_LL, self._proc, None, 0)
        if not self._hook:
            # install failed: record the system error code (e.g. 126 = invalid handle, 1428 = broken hook chain)
            self.install_state = False
            write_hook_log(f"安装失败！错误码 {ctypes.get_last_error()}，双击桌面功能不可用")
            return
        self.install_state = True
        write_hook_log("安装成功，正在监听双击桌面空白处")
        message = wintypes.MSG()
        while user32.GetMessageW(ctypes.byref(message), None, 0, 0) > 0:
            user32.TranslateMessage(ctypes.byref(message))
            user32.DispatchMessageW(ctypes.byref(message))
        user32.UnhookWindowsHookEx(self._hook)
        self._hook = None

    def _hook_proc(self, n_code, message, l_param):
        try:
            if n_code == 0 and message == WM_LBUTTONDOWN:
                hit_info = MouseStruct.from_address(l_param)
                if not (hit_info.flags & LLMHF_INJECTED):
                    # only real mouse clicks are handled (simulated clicks are ignored, so nothing fires twice)
                    started = time.perf_counter()
                    self._analyze_press(hit_info)
                    # self check: this callback delays the mouse of the whole desktop, so a slow run is recorded
                    cost_ms = (time.perf_counter() - started) * 1000.0
                    if cost_ms > 3.0:
                        write_hook_log("单次判定耗时 %.1f ms，已经偏慢（会拖慢鼠标）" % cost_ms)
        except Exception as e:
            # a failure in the decision logic must be recorded, never swallowed silently like before
            import traceback as _tb
            write_hook_log("判定过程发生异常：" + "".join(_tb.format_exception(type(e), e, e.__traceback__)))
        return user32.CallNextHookEx(None, n_code, message, l_param)

    def _analyze_press(self, hit_info):
        current = (hit_info.time, hit_info.pt.x, hit_info.pt.y)
        previous = self._last_press
        self._last_press = current
        if not previous:
            return
        # the double click thresholds defined by the system: maximum interval in ms and maximum movement between the clicks (pixels)
        # note: GetDoubleClickTime lives in win32gui (not win32api, that module has no such function)
        interval = (current[0] - previous[0]) & 0xFFFFFFFF
        max_interval = win32gui.GetDoubleClickTime()
        dx = abs(current[1] - previous[1])
        dy = abs(current[2] - previous[2])
        max_dx = win32api.GetSystemMetrics(win32con.SM_CXDOUBLECLK)
        max_dy = win32api.GetSystemMetrics(win32con.SM_CYDOUBLECLK)
        # too slow or moved too far: that is two normal single clicks and nothing is logged (too common, avoids spam)
        if interval > max_interval:
            return
        if dx > max_dx or dy > max_dy:
            return
        # at this point the timing and the position are close enough to count as a double click; now confirm it is on empty desktop space
        is_blank = _is_desktop_blank((current[1], current[2]))
        if is_blank:
            write_hook_log(f"双击桌面空白处 坐标({current[1]},{current[2]}) → 通知主窗口")
            self._callback(current[1], current[2])
        # a double click somewhere else (Explorer, other windows, the taskbar) is the normal case and
        # stays silent: logging every one of them used to write a line per double click of the whole desktop
