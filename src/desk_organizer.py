# -*- coding: utf-8 -*-
"""Desktop organizer

    A floating box that collects desktop icons:
    - double click empty desktop space / the tray icon to show it; it hides automatically when the mouse leaves
    - the pin in the top right corner fixes the window (no auto hide, convenient for dragging icons in)
    - every icon dragged in is stored as a shortcut, the original file is never moved
    - a desktop shortcut dragged in is removed from the desktop, right clicking it restores it to the original place
    - categories are customizable (create / rename / delete) and icons can be dragged between them"""
import json
import os
import re
import shutil
import sys
import time
import ctypes
import traceback
from ctypes import wintypes

# ---------------- Startup log (used to diagnose slow or failed launches) ----------------
# the log file sits next to the program; every launch truncates and rewrites it, keeping only the latest run
# when frozen sys.frozen=True and the parent folder of sys.executable is the exe folder (where the user can see it)
if getattr(sys, 'frozen', False):
    _STARTUP_LOG_PATH = os.path.join(os.path.dirname(sys.executable), "startup.log")
else:
    _STARTUP_LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "startup.log")
# start point of this run (high resolution timer, precise to 0.01 s)
_START_PERF = time.perf_counter()


def write_startup_log(stage):
    """Write the current startup stage and the elapsed time to the log file, so a stall is easy to spot"""
    try:
        with open(_STARTUP_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%H:%M:%S')}] 已用 {time.perf_counter() - _START_PERF:5.2f} 秒  {stage}\n")
    except Exception:
        pass  # logging must never break startup, a failed write is skipped silently


def _log_crash(exc_type, exc_value, exc_tb):
    """pythonw has no console window, so when the program fails it just disappears and the reason is invisible;
        this writes the full crash information to the log file, which is the only way to debug it"""
    try:
        with open(_STARTUP_LOG_PATH, "a", encoding="utf-8") as f:
            f.write("！！！程序崩溃：\n")
            f.write("".join(traceback.format_exception(exc_type, exc_value, exc_tb)))
    except Exception:
        pass


# register the crash logger above as the global exception hook
sys.excepthook = _log_crash
# truncate the old log on every launch (opening once in write mode is enough), keep only this run
open(_STARTUP_LOG_PATH, "w", encoding="utf-8").close()
# first entry: the script has just started (no third party library is loaded yet)
write_startup_log("脚本开始执行")

from PyQt5.QtCore import (Qt, QRect, QSize, QTimer, QEvent, pyqtSignal, QMimeData,
                          QFileInfo, QAbstractNativeEventFilter)
write_startup_log("PyQt5.QtCore 加载完成")
from PyQt5.QtGui import (QColor, QCursor, QFont, QIcon, QImage, QImageReader,
                         QKeySequence, QDrag, QPainter, QPixmap, QGuiApplication)
from PyQt5.QtWidgets import (QApplication, QAction, QCheckBox, QDialog, QFrame,
                             QGridLayout, QHBoxLayout, QInputDialog, QLabel, QMenu,
                             QMessageBox, QPushButton, QKeySequenceEdit, QScrollArea,
                             QSpinBox, QStyle, QSystemTrayIcon, QSlider,
                             QToolButton, QVBoxLayout, QWidget, QFileIconProvider,
                             QStackedWidget, QLineEdit, QComboBox)
write_startup_log("PyQt5 界面库全部加载完成")

import win32api
import win32con
import win32com.client
import win32gui  # used for the coordinate math when resizing a frameless window by its edges
import winsound  # stdlib: plays Windows system sounds as audio feedback for the box icons
write_startup_log("win32 系统库加载完成")

from desktop_hook import DesktopDoubleClickHook
write_startup_log("鼠标钩子模块加载完成，开始建界面")

# ---------------- Constants and configuration ----------------

# program folder: when frozen (PyInstaller) sys.frozen=True and the exe lives in the parent of sys.executable;
# in development the sources are in src/, the project root is one level up and holds data and assets.
# note: when frozen PyInstaller points sys._MEIPASS at its temporary extraction folder (that is _internal/),
# that one must not be used; the parent of sys.executable is the place where the user keeps the exe.
if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(sys.executable)   # frozen: the folder that holds the exe
else:
    APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # in development: the project root
DATA_DIR = os.path.join(APP_DIR, "data")
# Legacy data folder of releases before the rename; migrated on first launch so nobody loses their box
LEGACY_DATA_DIR = os.path.join(APP_DIR, "收纳盒数据")
if not os.path.exists(DATA_DIR) and os.path.isdir(LEGACY_DATA_DIR):
    try:
        os.rename(LEGACY_DATA_DIR, DATA_DIR)
    except Exception:
        pass  # migration is best effort: a failure only means a fresh data folder is created

VERSION = "1.0.12"  # shown in the tray About dialog


def resource_path(file_name):
    """All resources live in assets/: when frozen they are looked up next to the exe or inside _internal,
        in development in the project root.
        Falls back to the folder next to the exe last, for the old flat layout."""
    candidates = [os.path.join(APP_DIR, "assets", file_name)]
    if getattr(sys, "frozen", False):
        candidates.append(os.path.join(getattr(sys, "_MEIPASS", APP_DIR), "assets", file_name))
    candidates.append(os.path.join(APP_DIR, file_name))
    for path in candidates:
        if os.path.exists(path):
            return path
    return candidates[0]
CONFIG_FILE = os.path.join(DATA_DIR, "配置.json")
DRAG_FORMAT = "application/x-shouna-tiaomu"
INVALID_CHARS = re.compile(r'[\\/:*?"<>|]')


def get_desktop_path():
    """Get the user desktop path through the Windows API (works with the OneDrive redirect).
        SHGetKnownFolderPath(FOLDERID_Desktop) is far more reliable than reading the registry or
        hard coding the path under C:\\Users - domain accounts and OneDrive synced desktops
        redirect the desktop somewhere else.
        Falls back to os.path.expanduser("~\\Desktop") when that fails."""
    try:
        import ctypes
        from ctypes import wintypes
        # GUID of FOLDERID_Desktop
        FOLDERID_Desktop = ctypes.GUID(
            0xB4BFCC3A, 0xDB2C, 0x4BC0,
            (0xA9, 0x47, 0x97, 0x1C, 0xAD, 0xF9, 0xB1, 0x90)
        )
        SHGetKnownFolderPath = ctypes.windll.shell32.SHGetKnownFolderPath
        SHGetKnownFolderPath.argtypes = [
            ctypes.POINTER(ctypes.GUID),  # rfid
            wintypes.DWORD,               # dwFlags
            wintypes.HANDLE,              # hToken
            ctypes.POINTER(wintypes.LPWSTR),  # ppszPath
        ]
        SHGetKnownFolderPath.restype = ctypes.c_long
        buf = wintypes.LPWSTR()
        hr = SHGetKnownFolderPath(ctypes.byref(FOLDERID_Desktop), 0, None, ctypes.byref(buf))
        if hr == 0 and buf.value:
            # release the memory allocated by CoTaskMemAlloc
            ctypes.windll.ole32.CoTaskMemFree(buf)
            return os.path.normpath(buf.value)
    except Exception:
        pass
    return os.path.normpath(os.path.expanduser("~\\Desktop"))


# resolve the desktop path at startup (the drag-in checks use it all the time)
DESKTOP_PATH = get_desktop_path()


def is_on_desktop(path):
    """判断一个绝对路径是否在桌面目录下（包括桌面子文件夹）。
    先 normpath 统一斜杠，再大小写不敏感比较前缀。"""
    if not DESKTOP_PATH or not path:
        return False
    path = os.path.normpath(os.path.abspath(path)).lower()
    desktop = DESKTOP_PATH.lower()
    # directly in the desktop root: C:\Users\xxx\Desktop\xxx -> True
    # or in a desktop sub folder: C:\Users\xxx\Desktop\New folder\xxx -> True
    return path == desktop or path.startswith(desktop + os.sep)


# ---------------- Autostart (implemented through the Windows registry) ----------------

# registry Run key: per user (HKCU), no admin rights needed, independent for every user
AUTOSTART_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
# registry value name (anything unique works)
AUTOSTART_VALUE_NAME = "桌面收纳盒"

def _get_startup_command():
    """Build the command line used for autostart.
        Note: a Run registry value is executed directly by the system (like CreateProcess),
        it never goes through cmd! The old cmd.exe /c start bat variant flashed a console window
        at login (the source of the mysterious popup after a reboot), and a value starting with
        start is not parsed at all by the Run key, so the exe variant never actually worked.
        Correct way: run the script with pythonw.exe in development (pythonw has no console,
        so nothing pops up at login); write the exe path directly when frozen."""
    if getattr(sys, 'frozen', False):
        # frozen: write the exe path straight into the registry, Windows can execute that itself
        return f'"{sys.executable}"'
    # in development: swap python.exe for pythonw.exe from the same folder and pass the script path
    interpreter = sys.executable
    if interpreter.lower().endswith("python.exe"):
        pythonw = os.path.join(os.path.dirname(interpreter), "pythonw.exe")
        if os.path.exists(pythonw):
            interpreter = pythonw
    script = os.path.abspath(__file__)
    return f'"{interpreter}" "{script}"'

def set_autostart(enabled):
    """Turn autostart on or off by writing or deleting a value under the HKCU Run key.
        Returns True on success and False on failure (logged, no dialog)."""
    try:
        import winreg  # Python stdlib
        # the 0 in OpenKey means KEY_READ, KEY_SET_VALUE additionally needs write access
        access = winreg.KEY_SET_VALUE if enabled else winreg.KEY_SET_VALUE
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
            if enabled:
                winreg.SetValueEx(key, AUTOSTART_VALUE_NAME, 0, winreg.REG_SZ, _get_startup_command())
            else:
                try:
                    winreg.DeleteValue(key, AUTOSTART_VALUE_NAME)
                except FileNotFoundError:
                    pass  # never set before, nothing to report
        return True
    except Exception:
        return False

def is_autostart_enabled():
    """Check the registry for an existing autostart entry. Returns True/False."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_REG_PATH, 0, winreg.KEY_READ) as key:
            try:
                winreg.QueryValueEx(key, AUTOSTART_VALUE_NAME)
                return True
            except FileNotFoundError:
                return False
    except Exception:
        return False

# default window size (a size changed in Settings or produced by edge resizing is remembered in the config)
DEFAULT_WIDTH = 320
DEFAULT_HEIGHT = 460
# smallest size the window may be resized to (anything smaller cannot show the content properly)
MIN_WIDTH = 260
MIN_HEIGHT = 320
# width of the band (physical pixels) that switches the mouse into resize mode at a window edge
RESIZE_BAND = 7
# default icon spacing (pixels): the gap between icons plus the page padding, changed with a slider in Settings
DEFAULT_SPACING = 6
# largest spacing the slider allows (beyond that it looks empty, 30 is already very sparse)
MAX_SPACING = 30
# fixed size of an icon button (the button of an icon inside the box)
ICON_BUTTON_WIDTH = 68
ICON_BUTTON_HEIGHT = 76
# the drawing size of the icon on the button and how many lines its name may use before the ellipsis
ICON_IMAGE_SIZE = 36
ICON_LABEL_LINES = 2

CONFIG = {}


def load_config():
    global CONFIG
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    CONFIG = {
        "固定": bool(data.get("固定", False)),
        # remembered window size, the default is used on first run
        "宽": int(data.get("宽", DEFAULT_WIDTH)),
        "高": int(data.get("高", DEFAULT_HEIGHT)),
        # icon spacing plus page padding (produced by the slider, clamped when read back)
        "图标间距": max(0, min(MAX_SPACING, int(data.get("图标间距", DEFAULT_SPACING)))),
        # sound feedback switch (hover ding / click tap / double click dong), on by default
        "音效": bool(data.get("音效", True)),
        # auto classify by type: incoming files are sorted by extension into documents/images/videos/music/apps/archives/other
        "自动分类": bool(data.get("自动分类", True)),
        # screen edge reveal: holding the mouse against the docked screen edge for about 0.3 s pops the box up (only that edge)
        "边缘唤出": bool(data.get("边缘唤出", True)),
        # color theme: dark / light / glass / ink / sand
        "主题": str(data.get("主题", "深色")),
        # desktop auto sort (tidy desktop): loose files appearing on the desktop are moved into the matching category,
        # so only the few icons the user keeps stay there - off by default, the user enables it in Settings
        "桌面自动收纳": bool(data.get("桌面自动收纳", False)),
        # no preset favorites any more: after the pinned favorites feature was removed it was just an empty label,
        # so the first launch seeds all/documents/images/videos/music/apps/archives/other instead
        "分类": data.get("分类") or [],
        # type categories are only seeded once: categories the user deletes later are never recreated
        "类型分类已预置": bool(data.get("类型分类已预置", False)),
    }
    for category in CONFIG["分类"]:
        category.setdefault("名称", "未命名")
        category.setdefault("条目", [])
    if not CONFIG["类型分类已预置"]:
        # first launch: build the constant All overview plus one category per type in the left column.
        # All is a virtual category (an aggregate view that stores no files) and always comes first
        if not any(c.get("虚拟") for c in CONFIG["分类"]):
            CONFIG["分类"].insert(0, {"名称": "全部", "条目": [], "虚拟": True})
        for type_name, _ext_group in TYPE_CATEGORY_TABLE:
            if not any(c["名称"] == type_name for c in CONFIG["分类"]):
                CONFIG["分类"].append({"名称": type_name, "条目": []})
        if not any(c["名称"] == "其他" for c in CONFIG["分类"]):
            CONFIG["分类"].append({"名称": "其他", "条目": []})
        for category in CONFIG["分类"]:
            try:
                os.makedirs(os.path.join(DATA_DIR, category["名称"]), exist_ok=True)
            except Exception:
                pass
        CONFIG["类型分类已预置"] = True
        save_config()
    # drop the stale type key from old configs: it used to decide whether a category lived in the
    # left column or in the top tab bar, navigation is a single left column now and nobody reads it
    for category in CONFIG["分类"]:
        category.pop("类型", None)


def save_config():
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(CONFIG, f, ensure_ascii=False, indent=2)


# ---------------- Single instance lock ----------------
# Qt QSharedMemory was used before, but once the process is killed (End task, a crash, a power cut)
# that Windows kernel object may never be released, and every later launch said
# the box is already running while the tray had no icon at all, so only a reboot could fix it.
# it is a lock file now: it only stores the pid of the current owner. On startup it is read:
#    the pid is still alive -> a second box really is running, refuse to start;
#    the pid is long gone -> that is a stale lock from last time, take it over and start normally.
LOCK_FILE = os.path.join(DATA_DIR, "运行锁.txt")


def is_process_alive(pid):
    """Probe whether a pid is really still running.
        0x1000 = PROCESS_QUERY_LIMITED_INFORMATION reaches other processes without admin rights.
        Looking only at OpenProcess is misleading: the process may be gone while something else (explorer,
        the parent that started it, Task Manager) still holds its handle, so the kernel object survives and
        OpenProcess succeeds - the stale lock turns into cannot open. So GetExitCodeProcess is asked too:
        only STILL_ACTIVE (259) proves that it is really alive."""
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    kernel = ctypes.windll.kernel32
    try:
        # handles are pointers on 64 bit systems, so restype must be declared; the default c_int would cut the high bits
        kernel.OpenProcess.restype = ctypes.c_void_p
        kernel.OpenProcess.argtypes = [ctypes.c_uint, ctypes.c_int, ctypes.c_uint]
        handle = kernel.OpenProcess(0x1000, False, pid)
        if not handle:
            return False
        try:
            exit_code = ctypes.c_ulong(0)
            kernel.GetExitCodeProcess.restype = ctypes.c_int
            kernel.GetExitCodeProcess.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
            if kernel.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return exit_code.value == 259   # 259 = STILL_ACTIVE
            return True   # the exit code cannot be read (permissions or other surprises), conservatively assume it is alive
        finally:
            kernel.CloseHandle(handle)
    except Exception:
        return False


def acquire_lock():
    """Take the lock by writing our own pid and return True; return False when another box really is running.
        Any failure of the lock mechanism itself (e.g. a read only data folder) lets us through - starting
        a second copy is better than locking the user out."""
    try:
        content = ""
        if os.path.exists(LOCK_FILE):
            try:
                with open(LOCK_FILE, "r", encoding="utf-8") as f:
                    content = f.read().strip()
            except Exception:
                content = ""
        holder = int(content) if content.isdigit() else 0
        if holder != os.getpid() and is_process_alive(holder):
            return False   # the other instance is alive: do not start
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(os.getpid()))
        return True
    except Exception:
        return True


def release_lock():
    """Delete the lock file on a clean exit; a lock owned by someone else (a different pid) is left alone."""
    try:
        if not os.path.exists(LOCK_FILE):
            return
        with open(LOCK_FILE, "r", encoding="utf-8") as f:
            content = f.read().strip()
        if content.isdigit() and int(content) == os.getpid():
            os.remove(LOCK_FILE)
    except Exception:
        pass


# ---------------- Sound feedback ----------------
# a crisp little ding: instead of the muffled system sounds a pure stdlib (wave+math) synth renders
# three short high plucked wav tones (exponential decay, clean tail, low volume) and winsound plays
# them asynchronously from memory - no UI stalls, no files on disk, independent of the system sound scheme,
# the volume is controlled by the synth parameters. Turning sound feedback off mutes everything.
_LAST_HOVER_AT = [0.0]  # hover throttle: no rattling when the pointer sweeps across a row of icons
_HOVER_MUTED_UNTIL = [0.0]  # phantom hover mute deadline: no hover sound is played before this moment
_PHANTOM_HOVER_MUTE_SEC = 0.45  # length of the mute window after the box pops up or the grid is rebuilt (seconds)


def _mute_hover_sound(seconds=None):
    """Mute the hover sound briefly after the box pops up or the icon grid is rebuilt, which cures the
        "a ding without moving the hand" case.

        The box pops up right under the mouse (popup() centers the window on the pointer), so the icons
        appear out of nowhere under the pointer and Qt sends a synthetic enterEvent to the new widget -
        that is not the user hovering, it is a phantom. rebuild_grid() replacing every widget is the same.
        A real hover happens later than those 0.45 s, so genuine hovers still make a sound and only the
        fake one produced by the system itself stays silent."""
    _HOVER_MUTED_UNTIL[0] = time.perf_counter() + (_PHANTOM_HOVER_MUTE_SEC if seconds is None else seconds)


def _synth_wav(freq, duration_ms, volume=0.18):
    """Synthesize a short plucked tone as mono 22050Hz 16bit bytes: fundamental plus octave overtone, exponential decay envelope"""
    import math
    import struct
    import wave
    import io as _io
    sample_rate = 22050
    buf = _io.BytesIO()
    with wave.open(buf, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(sample_rate)
        frames = bytearray()
        total = int(sample_rate * duration_ms / 1000.0)
        # short tones decay faster: keep only the ding, no humming tail
        decay = 40.0 if duration_ms <= 80 else 26.0
        for i in range(total):
            t = i / sample_rate
            envelope = math.exp(-t * decay)
            sample = (math.sin(2 * math.pi * freq * t) * 0.72 +
                    math.sin(2 * math.pi * freq * 2 * t) * 0.28)  # the octave overtone makes the timbre brighter
            value = int(sample * envelope * volume * 32767)
            frames += struct.pack("<h", max(-32767, min(32767, value)))
        w.writeframes(bytes(frames))
    return buf.getvalue()


# note: Windows PlaySound does not support the memory plus async combination (SND_MEMORY|SND_ASYNC fails),
# so the synthesized tones are written to wav files in the data folder at startup and played as file plus async.
SOUND_DIR = os.path.join(DATA_DIR, "音效")
_SOUND_SPECS = {
    "悬停": (1318.5, 90),   # E6: soft and bright ding
    "单击": (1568.0, 60),   # G6: shorter and crisper tap
    "双击": (1046.5, 140),  # C6: a fuller ding dong
}


def _prepare_sound_files():
    """Synthesize and write the wav files; existing ones are skipped (delete them and restart to re-tune the sound)"""
    os.makedirs(SOUND_DIR, exist_ok=True)
    for name, (freq, duration) in _SOUND_SPECS.items():
        file_path = os.path.join(SOUND_DIR, name + ".wav")
        if not os.path.exists(file_path):
            with open(file_path, "wb") as f:
                f.write(_synth_wav(freq, duration, volume=0.25))


try:
    _prepare_sound_files()
except Exception:
    pass  # if synthesis or writing fails, stay silent; never bother the user with a dialog


def _play_sound(name):
    if not CONFIG.get("音效", True):
        return
    file_path = os.path.join(SOUND_DIR, name + ".wav")
    if not os.path.exists(file_path):
        return
    try:
        # file plus async: returns at once without blocking the UI, a new sound cuts off the previous one
        winsound.PlaySound(file_path, winsound.SND_FILENAME | winsound.SND_ASYNC)
    except Exception:
        pass


def play_hover_sound():
    """Mouse hovers an icon: a soft ding, at most once every 0.18 s"""
    now = time.perf_counter()
    if now < _HOVER_MUTED_UNTIL[0]:
        return  # phantom hover: just popped up or just rebuilt, the pointer did not move so stay quiet
    if now - _LAST_HOVER_AT[0] < 0.18:
        return
    _LAST_HOVER_AT[0] = now
    _play_sound("悬停")


def play_click_sound():
    """Single click on an icon: one crisp short tap"""
    _play_sound("单击")


def play_double_click_sound():
    """Double click on an icon: a fuller ding dong"""
    _play_sound("双击")


# ---------------- Automatic classification by type ----------------

TYPE_CATEGORY_TABLE = [
    ("文档", (".txt", ".md", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx",
              ".pdf", ".rtf", ".csv")),
    ("图片", (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".ico", ".tiff", ".svg")),
    ("视频", (".mp4", ".mkv", ".avi", ".mov", ".flv", ".wmv", ".webm", ".mpg")),
    ("音乐", (".mp3", ".wav", ".flac", ".m4a", ".aac", ".ogg", ".mid")),
    ("软件", (".exe", ".lnk", ".msi", ".bat", ".cmd", ".url", ".appx", ".apk")),
    ("压缩包", (".zip", ".rar", ".7z", ".tar", ".gz", ".bz2")),
]


def classify_by_type(path):
    """Pick the automatic category for a path by its extension; folders and unknown types go to Other"""
    if os.path.isdir(path):
        return "其他"
    ext = os.path.splitext(path)[1].lower()
    for name, ext_group in TYPE_CATEGORY_TABLE:
        if ext in ext_group:
            return name
    return "其他"


def ensure_category(name):
    """Find a category by name in the config, create it on the spot when missing (including its folder), return the category dict"""
    category = next((c for c in CONFIG["分类"] if c["名称"] == name), None)
    if category is None:
        category = {"名称": name, "条目": []}
        CONFIG["分类"].append(category)
        try:
            os.makedirs(os.path.join(DATA_DIR, name), exist_ok=True)
        except Exception:
            pass
    return category


# ---------------- Shortcut and file helpers ----------------

_shell = None


def get_shell():
    global _shell
    if _shell is None:
        _shell = win32com.client.Dispatch("WScript.Shell")
    return _shell


def create_shortcut(lnk_path, target_path):
    """Create a shortcut at lnk_path pointing to target_path (the original file is untouched)"""
    s = get_shell().CreateShortCut(lnk_path)
    s.Targetpath = target_path
    if os.path.isdir(target_path):
        s.WorkingDirectory = target_path
    else:
        s.WorkingDirectory = os.path.dirname(target_path)
    s.save()


def shortcut_target(path):
    """Read the target of a .lnk / .url; returns an empty string for non shortcuts or when it cannot be read"""
    try:
        if path and os.path.exists(path) and path.lower().endswith((".lnk", ".url")):
            return get_shell().CreateShortcut(path).TargetPath or ""
    except Exception:
        pass
    return ""


def program_install_dir(path):
    """Derive the install folder of the program from the file behind this icon:
        for .lnk/.url resolve the target and take its parent folder; for .exe and friends take the parent directly.
        When the target is a folder (portable apps are often a whole folder) that folder is the install folder.
        Returns an empty string when nothing can be resolved (missing target / the empty target of a UWP app)."""
    if not path:
        return ""
    target = path
    if path.lower().endswith((".lnk", ".url")):
        target = shortcut_target(path)
        if not target:
            return ""
    if not os.path.exists(target):
        return ""
    if os.path.isdir(target):
        return target
    directory = os.path.dirname(target)
    return directory if directory and os.path.isdir(directory) else ""


def unique_path(path):
    """Append a counter when the path already exists, so nothing is overwritten"""
    if not os.path.exists(path):
        return path
    root, ext = os.path.splitext(path)
    seq_index = 1
    while True:
        new_path = f"{root}({seq_index}){ext}"
        if not os.path.exists(new_path):
            return new_path
        seq_index += 1


def unique_link_name(folder, base_name):
    return os.path.basename(unique_path(os.path.join(folder, base_name + ".lnk")))


def sanitize_name(name, fallback="未命名"):
    name = INVALID_CHARS.sub("", str(name)).strip()
    return name or fallback


# ---------------- Desktop auto sort (the tidy desktop switch in Settings) ----------------
# user report: Win11 desktop icons keep rearranging themselves - the new shell icon view on this machine
# refuses external positioning (LVM_SETITEMPOSITION32 always fails and reading positions returns (0,0)),
# so instead of fighting it the desktop is kept empty: new loose files go into the box automatically.

DESKTOP_SCAN_INTERVAL_MS = 5000   # look at the desktop every 5 s (it only acts while the switch is on)
DESKTOP_STABLE_SECONDS = 3          # only collect a file that has been untouched for 3 s, so downloads or saves in flight are left alone
DESKTOP_IGNORED = {"desktop.ini"}   # system placeholder file, collecting it would gain nothing


def is_organizer_entry(path):
    """The shortcut or program on the desktop that opens the box must never be collected automatically,
        otherwise it could not open itself any more (this almost happened once)."""
    name = os.path.basename(path).lower()
    if "start" in name:
        return True
    try:
        if name.endswith((".lnk", ".url")):
            target = (get_shell().CreateShortcut(path).TargetPath or "").lower()
            if target and ("start" in target or target.startswith(APP_DIR.lower())):
                return True
    except Exception:
        pass
    return False


def write_autosort_log(text):
    """Append a line to the desktop auto sort log in the data folder.
        Anything moved automatically must be traceable, otherwise the user thinks the file is lost."""
    try:
        with open(os.path.join(DATA_DIR, "桌面自动收纳日志.txt"), "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {text}\n")
    except Exception:
        pass


# ---------------- Icons ----------------

ICON_PROVIDER = QFileIconProvider()


def make_app_icon(text="收"):
    canvas = QPixmap(64, 64)
    canvas.fill(Qt.transparent)
    painter = QPainter(canvas)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor("#4f8cff"))
    painter.drawRoundedRect(4, 4, 56, 56, 16, 16)
    painter.setPen(QColor("#ffffff"))
    painter.setFont(QFont("Microsoft YaHei UI", 26, QFont.Bold))
    painter.drawText(canvas.rect(), Qt.AlignCenter, text)
    painter.end()
    return QIcon(canvas)


def _opaque_bounds(image):
    """Scan the alpha channel pixel by pixel and return the bounding box of the opaque content; the full rect when everything is opaque"""
    w, h = image.width(), image.height()
    left, top, right, bottom = w, h, -1, -1
    for y in range(h):
        for x in range(w):
            if (image.pixel(x, y) >> 24) & 0xFF:
                if x < left:
                    left = x
                if x > right:
                    right = x
                if y < top:
                    top = y
                if y > bottom:
                    bottom = y
    if right < 0:
        return image.rect()  # fully transparent fallback: treat it as having no padding
    return QRect(left, top, right - left + 1, bottom - top + 1)


def _normalize_icon(icon, edge_size=36):
    """Every system icon has a different native size and canvas padding, so scaling them directly looks uneven.
        Take the largest native image, crop the transparent padding and scale it to fill the size x size canvas."""
    try:
        sizes = icon.availableSizes()
        if not sizes:
            return icon
        # the display is only edge x edge (36), so the largest usable size is enough: the old code took the 256x256 one,
        # which made the intermediate bitmap and the per pixel padding scan (65k points) an order of magnitude dearer.
        # fall back to the largest size when nothing is 64 or smaller, so every icon still yields an image.
        usable = [s for s in sizes if s.width() <= 64 and s.height() <= 64]
        if usable:
            largest = max(usable, key=lambda s: s.width() * s.height())
        else:
            largest = max(sizes, key=lambda s: s.width() * s.height())
        pix = icon.pixmap(largest)
        if pix.isNull():
            return icon
        if not pix.hasAlphaChannel():
            return icon  # no alpha channel means a full bleed bitmap with no padding to crop
        image = pix.toImage().convertToFormat(QImage.Format_ARGB32)
        region = _opaque_bounds(image)
        if region.isEmpty() or region == image.rect():
            return icon  # fully transparent or already without padding: return it unchanged
        cropped = image.copy(region).scaled(edge_size, edge_size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        # the canvas uses QImage + drawImage: QPainter.drawPixmap fed with a QImage crashes natively
        canvas = QImage(edge_size, edge_size, QImage.Format_ARGB32)
        canvas.fill(Qt.transparent)
        painter = QPainter(canvas)
        painter.drawImage((edge_size - cropped.width()) // 2, (edge_size - cropped.height()) // 2, cropped)
        painter.end()
        return QIcon(QPixmap.fromImage(canvas))
    except Exception:
        return icon


def get_file_icon(path):
    try:
        image = ICON_PROVIDER.icon(QFileInfo(path))
        if not image.isNull():
            return _normalize_icon(image)
    except Exception:
        pass
    return QApplication.style().standardIcon(QStyle.SP_FileIcon)


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".ico", ".tiff"}


_THUMB_DECODE_LIMIT = 192  # _THUMB_DECODE_LIMIT = 192  # only 48 px are shown, 192 is 4x supersampling and indistinguishable from a full decode


def _decode_scaled(path):
    """Decode images at the small size needed for display instead of pulling the whole picture into memory.

        QPixmap(path) used to decode a full 1024x768 image (about 3 MB) only to shrink it to 48 px;
        here the decoder is asked for something within 192 px first - JPEG uses its built-in 1/2, 1/4, 1/8
        downscaling and PNG at least allocates a much smaller bitmap. Images below the limit are decoded
        as before, so nothing changes for them."""
    reader = QImageReader(path)
    size = reader.size()
    try:
        if size.isValid() and max(size.width(), size.height()) > _THUMB_DECODE_LIMIT:
            ratio = _THUMB_DECODE_LIMIT / float(max(size.width(), size.height()))
            reader.setScaledSize(QSize(max(1, int(size.width() * ratio)),
                                   max(1, int(size.height() * ratio))))
    except Exception:
        pass  # if setScaledSize refuses, decode at the original size; never risk losing the image because of it
    return reader.read()


_ICON_CACHE = {}        # path, mtime, size -> the computed QIcon
_ICON_CACHE_LIMIT = 1200  # clear the whole cache beyond this, so a long session cannot grow it forever


def _cache_key(path):
    """Path plus file fingerprint as key: replaced, renamed or moved files miss the cache and never show a stale icon"""
    try:
        info = os.stat(path)
        return (path, int(info.st_mtime), info.st_size)
    except OSError:
        return None


def get_display_icon(path):
    """Image files show a real thumbnail (scaled to 48 px), everything else uses the system icon.
        Only the original file stored in the box is handled here; .lnk shortcuts are not resolved (saves COM calls).
        Every path is computed once and cached: rebuild_grid caused by search / column change / drag in / rename
        no longer decodes, no longer asks the system for icons and no longer scans padding pixel by pixel."""
    key = _cache_key(path)
    if key is not None:
        cached = _ICON_CACHE.get(key)
        if cached is not None:
            return cached  # cache hit: not even the system icon lookup runs
    image = None
    try:
        ext = os.path.splitext(path)[1].lower()
        if ext in IMAGE_EXTENSIONS and os.path.isfile(path):
            small = _decode_scaled(path)
            if not small.isNull():
                scaled = small.scaled(48, 48, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                image = QIcon(QPixmap.fromImage(scaled))  # this PyQt5 build refuses a QImage in QIcon, it has to become a QPixmap first
    except Exception:
        image = None
    if image is None:
        image = get_file_icon(path)
    if key is not None and image is not None:
        if len(_ICON_CACHE) >= _ICON_CACHE_LIMIT:
            _ICON_CACHE.clear()  # limit guard: drop everything, the next round recomputes naturally
        _ICON_CACHE[key] = image
    return image


# ---------------- The icon button inside the box ----------------

def _wrap_icon_name_once(text, metrics, width, max_lines):
    """One greedy pass: fill line by line; returns (lines, truncated)"""
    ellipsis = "…"
    lines, buf, buf_w, idx = [], "", 0.0, 0
    while idx < len(text):
        ch = text[idx]
        w = metrics.horizontalAdvance(ch)
        if buf and buf_w + w > width:
            if len(lines) == max_lines - 1:
                break  # the last allowed line is already full: the rest becomes the ellipsis below
            cut = buf.rfind(" ")
            if cut > 0:
                lines.append(buf[:cut])   # break on the space, the word continues on the next line
                buf = buf[cut + 1:]
            else:
                lines.append(buf)
                buf = ""
            buf_w = metrics.horizontalAdvance(buf)
            continue
        buf += ch
        buf_w += w
        idx += 1
    else:
        lines.append(buf)
        return lines, False
    # too long for the allowed lines: keep as much as fits next to the ellipsis
    avail = width - metrics.horizontalAdvance(ellipsis)
    tail = buf
    while tail and metrics.horizontalAdvance(tail) > avail:
        tail = tail[:-1]
    lines.append(tail.rstrip() + ellipsis)
    return lines, True


def wrap_icon_name(text, metrics, width, max_lines=ICON_LABEL_LINES):
    """Wrap an icon name into at most max_lines lines of the given pixel width.
        Chinese breaks anywhere, English prefers the last space so a word stays whole;
        whatever does not fit ends with an ellipsis on the last line instead of being cut away.
        When the whole name fits, the lines are balanced: seven characters do not leave one lonely
        character on the second line."""
    text = str(text or "").strip()
    if not text:
        return [""]
    lines, truncated = _wrap_icon_name_once(text, metrics, width, max_lines)
    if truncated or len(lines) < 2:
        return lines
    # all of it fits: try a narrower wrap width and keep the narrowest one that still needs the same
    # number of lines, which splits the name more evenly between them
    balanced = lines
    for shrink in range(1, width):
        trial, trial_truncated = _wrap_icon_name_once(text, metrics, width - shrink, max_lines)
        if trial_truncated or len(trial) != len(lines):
            break
        balanced = trial
    return balanced


class BoxIcon(QToolButton):
    def __init__(self, main_window, page, entry, category=None):
        super().__init__()
        self.main_window = main_window
        self.page = page
        self.entry = entry
        # inside the All overview page the card belongs to a virtual category, but open/move/restore/delete
        # all need the real category of the entry, so every icon remembers its own
        self.owner = category or page.category
        self.setObjectName("盒内图标")
        # the button is painted by paintEvent itself (icon on top, name wrapped below), so the style
        # must not draw a text label: the full name is only kept for the tooltip and accessibility
        self.setIconSize(QSize(ICON_IMAGE_SIZE, ICON_IMAGE_SIZE))
        self.setFixedSize(QSize(ICON_BUTTON_WIDTH, ICON_BUTTON_HEIGHT))
        name = entry["名称"]
        self.setText(name)
        self.setToolTip(name)
        self._details_built = False  # hover details are built lazily: file info is only read on the first hover
        self.setIcon(get_display_icon(self.abs_path()))
        self.setCursor(Qt.PointingHandCursor)
        self.setAcceptDrops(True)  # the icon accepts drops itself: dropping onto another icon reorders
        self._press_pos = None
        self._click_sound_timer = None  # deferred click sound timer, dropped as soon as the gesture turns out to be a double click or a drag
        self._open_on_release = False  # opening is deferred to the mouse release, see mouseDoubleClickEvent

    def paintEvent(self, event):
        """Draw the icon button here instead of letting the style draw a single line of text:
            the icon sits on top, the name below is wrapped over up to two lines and only then elided,
            so a long program name stays readable instead of turning into seven characters plus an ellipsis."""
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)
        rect = self.rect()
        # hover / pressed background comes from the same theme colors the stylesheet would use
        if self.underMouse() or self.isDown():
            painter.setPen(Qt.NoPen)
            painter.setBrush(theme_color("图标悬停"))
            painter.drawRoundedRect(rect.adjusted(0, 0, -1, -1), 8, 8)
        size = self.iconSize()
        metrics = self.fontMetrics()
        # the icon sits on top and is positioned as if every name used all allowed lines, so icons of
        # one-line and two-line names stay on the same height inside the grid
        block = size.height() + 2 + ICON_LABEL_LINES * metrics.height()
        icon_y = max(2, (rect.height() - block) // 2)
        ratio = self.devicePixelRatioF()
        # ask for devicePixelRatio sized pixels so the icon stays sharp on a HiDPI screen
        pixmap = self.icon().pixmap(QSize(int(size.width() * ratio), int(size.height() * ratio)))
        pixmap.setDevicePixelRatio(ratio)
        icon_x = (rect.width() - size.width()) // 2
        painter.drawPixmap(icon_x, icon_y, pixmap)
        width = rect.width() - 6
        top = icon_y + size.height() + 2
        painter.setPen(theme_color("图标文字"))
        for i, line in enumerate(wrap_icon_name(self.text(), metrics, width)):
            painter.drawText(QRect(3, top + i * metrics.height(), width, metrics.height()),
                             Qt.AlignHCenter | Qt.AlignTop, line)

    def abs_path(self):
        return os.path.join(DATA_DIR, self.owner["名称"], self.entry["文件"])

    def _open_item(self):
        """Open the entry (double click or menu). Hide the box before launching:
            it is a top most window and would otherwise sit on top of the program or Explorer just opened and steal its focus."""
        if not self.main_window._pinned:
            self.main_window.hide()
        try:
            os.startfile(self.abs_path())
        except Exception:
            pass
        self.main_window.hide_after_open()

    def enterEvent(self, event):
        """Mouse hovers the icon: play the feedback sound; the first hover upgrades the tooltip to a file details card"""
        self.update()  # repaint for the hover background drawn by paintEvent
        play_hover_sound()
        if not self._details_built:
            self._details_built = True
            try:
                self.setToolTip(self._build_details())
            except Exception:
                pass
        super().enterEvent(event)

    def leaveEvent(self, event):
        """Mouse left the icon: drop the hover background drawn by paintEvent"""
        self.update()
        super().leaveEvent(event)

    def _build_details(self):
        """Hover details: name / size / modified time / shortcut target / original location.
            Computed only on the first hover, so building the grid stays fast."""
        row = ["<b>%s</b>" % self.entry.get("名称", "")]
        p = self.abs_path()
        if os.path.exists(p):
            st = os.stat(p)
            size = st.st_size
            if size > 1048576:
                size_text = "%.1f MB" % (size / 1048576)
            elif size > 1024:
                size_text = "%.1f KB" % (size / 1024)
            else:
                size_text = "%d B" % size
            row.append("大小：%s" % size_text)
            row.append("修改时间：" + time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime)))
            if p.lower().endswith(".lnk"):
                sc = get_shell().CreateShortcut(p)
                if sc.TargetPath:
                    row.append("目标：" + sc.TargetPath)
        if self.entry.get("原路径"):
            row.append("原位置：" + self.entry["原路径"])
        return "<br>".join(row)

    def _schedule_click_sound(self):
        """Delay the click sound by 0.16 s: when it turns out to be a double click the sound is dropped.
            Only the sound is delayed, the click itself is not slowed down at all."""
        self._cancel_click_sound()
        timer = QTimer(self)
        timer.setSingleShot(True)
        timer.timeout.connect(play_click_sound)
        self._click_sound_timer = timer
        timer.start(160)

    def _cancel_click_sound(self):
        """Confirm that this was a double click or a drag: drop the tap that has not played yet"""
        timer = self._click_sound_timer
        self._click_sound_timer = None
        if timer is not None:
            timer.stop()

    def mouseDoubleClickEvent(self, event):
        self._cancel_click_sound()  # a double click clicks once: drop the tap queued by the first press
        play_double_click_sound()
        # Never start the program here: a double click arrives on the second press, when the left button is
        # still held down. Hiding the top most box at that moment sends the following release to whatever
        # window sits under the pointer - and if that is an Explorer window, that one stray click lands in its
        # address bar and pops its path dropdown open. So wait for the release, then open.
        if event.button() == Qt.LeftButton:
            self._open_on_release = True
            return
        self._open_item()

    def mouseReleaseEvent(self, event):
        """The double click's release: button is up now, so it is safe to hide the box and launch"""
        super().mouseReleaseEvent(event)
        if self._open_on_release and event.button() == Qt.LeftButton:
            self._open_on_release = False
            self._press_pos = None
            self._open_item()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._press_pos = event.pos()
            # note: QMouseEvent of the local PyQt5 5.15.11 has no clickCount(), asking it raises an exception,
            # so the press count is never queried - the sound is always deferred by 0.16 s. On a real double
            # click the second press queues the tap again and the following mouseDoubleClickEvent drops it.
            self._schedule_click_sound()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._press_pos is None or not (event.buttons() & Qt.LeftButton):
            return
        if (event.pos() - self._press_pos).manhattanLength() < 12:
            return
        self._press_pos = None
        self._open_on_release = False  # turned into a drag: do not launch anything on release
        self._cancel_click_sound()  # this is a drag out to reorder, not a click: drop the queued tap
        drag = QDrag(self)
        data = QMimeData()
        data.setData(DRAG_FORMAT, json.dumps(
            {"源": self.owner["名称"], "文件": self.entry["文件"]},
            ensure_ascii=False).encode("utf-8"))
        drag.setMimeData(data)
        drag.setPixmap(self.icon().pixmap(32, 32))
        drag.exec_(Qt.MoveAction)

    def dragEnterEvent(self, event):
        """A box icon dragged in makes this icon a valid drop target"""
        if event.mimeData().hasFormat(DRAG_FORMAT):
            event.acceptProposedAction()

    def dropEvent(self, event):
        """Dropped onto this icon: place it before this one (once the child accepts, Qt does not forward it to the page)"""
        data = event.mimeData()
        if not data.hasFormat(DRAG_FORMAT):
            return
        try:
            payload = json.loads(bytes(data.data(DRAG_FORMAT)).decode("utf-8"))
        except Exception:
            return
        event.acceptProposedAction()
        self.main_window.move_entry(payload.get("源", ""), payload.get("文件", ""),
                          self.owner, target_file_name=self.entry["文件"])

    def contextMenuEvent(self, event):
        """Icon context menu: the usual Windows file operations live here"""
        menu = QMenu(self)
        menu.addAction("打开", self._open_item)
        menu.addSeparator()
        menu.addAction("📂 打开所在位置", self._open_folder)   # slot names are ASCII!
        menu.addAction("⚙ 打开程序所在安装目录", self._open_install_dir)  # slot names are ASCII!
        menu.addAction("📋 复制文件路径", self._copy_path)      # slot names are ASCII!
        menu.addAction("🗂 查看文件属性", self._show_properties)  # slot names are ASCII!
        menu.addSeparator()
        if self.entry.get("原路径"):
            menu.addAction("↩ 恢复到原来的位置",
                           lambda: self.main_window.restore_entry(self.owner, self.entry))
        else:
            menu.addAction("🗑 移除快捷方式",
                           lambda: self.main_window.restore_entry(self.owner, self.entry))
        menu.addAction("🗑 删除图标（进回收站）", self._delete_to_trash)  # slot names are ASCII!
        menu.exec_(event.globalPos())

    def _open_folder(self):
        """Open the containing folder in Explorer with the file selected (a Windows Shell feature).
            Hide the box first so the top most box cannot cover or steal focus from the Explorer window."""
        import subprocess
        p = self.abs_path()
        if not os.path.exists(p):
            return
        if not self.main_window._pinned:
            self.main_window.hide()
        try:
            # /select makes Explorer open the folder with that file selected
            subprocess.Popen(["explorer", "/select,", p])
        except Exception:
            os.startfile(os.path.dirname(p))

    def _open_install_dir(self):
        """Open the install folder of the program behind this icon (not the box folder, not the shortcut folder).
            The box may store a shortcut or the original file; both are resolved to the program first, then its parent."""
        import subprocess
        directory = ""
        for candidates in (self.abs_path(), self.entry.get("原路径") or ""):
            if candidates and os.path.exists(candidates):
                directory = program_install_dir(candidates)
                if directory:
                    break
        if not directory:
            QMessageBox.information(
                self, "打开程序所在安装目录",
                "「%s」对应不到具体程序，找不到它所在的安装目录。" % self.entry.get("名称", ""))
            return
        if not self.main_window._pinned:
            self.main_window.hide()
        try:
            subprocess.Popen(["explorer", directory])
        except Exception:
            try:
                os.startfile(directory)
            except Exception as e:
                QMessageBox.warning(self, "打开失败", str(e))

    def _delete_to_trash(self):
        """Delete icon = send that file to the recycle bin (it can be restored from there) and remove the entry.
            Uses the official SHFileOperationW + FOF_ALLOWUNDO, never an unrecoverable erase."""
        answer = QMessageBox.question(
            self, "删除图标",
            "要删除「%s」吗？\n文件会进回收站，后悔了可以去回收站找回。" % self.entry.get("名称", ""))
        if answer != QMessageBox.Yes:
            return
        p = self.abs_path()
        try:
            if os.path.exists(p):
                import ctypes.wintypes as wt

                class _SHFileOpStruct(ctypes.Structure):
                    _fields_ = [("hwnd", wt.HWND), ("wFunc", wt.UINT),
                                ("pFrom", ctypes.c_wchar_p), ("pTo", ctypes.c_wchar_p),
                                ("fFlags", ctypes.c_uint16),
                                ("fAnyOperationsAborted", wt.BOOL),
                                ("hNameMappings", ctypes.c_void_p),
                                ("lpszProgressTitle", ctypes.c_wchar_p)]

                op = _SHFileOpStruct()
                op.hwnd = None
                op.wFunc = 3                      # FO_DELETE
                op.pFrom = p + "\0\0"           # Windows expects the path to end with a double null character
                op.pTo = None
                op.fFlags = 0x40 | 0x10 | 0x4     # to the recycle bin + no system prompt + silent
                ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
            category = self.owner
            if self.entry in category["条目"]:
                category["条目"].remove(self.entry)
            save_config()
            self.main_window.refresh_all()
        except Exception as e:
            QMessageBox.warning(self, "删除失败", str(e))

    def _copy_path(self):
        """把文件路径复制到剪贴板"""
        real_path = self.entry.get("原路径") or self.abs_path()
        QApplication.clipboard().setText(real_path)

    def _show_properties(self):
        """Show details of the file or shortcut (name, path, size, times, shortcut target).
            ShellExecuteW with the properties verb is not used: with hwnd=0 it returns 31 and fails silently.
            Reading the filesystem metadata and showing an own dialog is 100% reliable."""
        import stat as _stat
        from PyQt5.QtWidgets import QDialog, QLabel, QVBoxLayout, QPushButton, QHBoxLayout
        from PyQt5.QtCore import Qt

        # prefer the original path (when known), otherwise show the shortcut path
        original_path = self.entry.get("原路径")
        boxed_file = self.abs_path()
        if original_path and os.path.exists(original_path):
            shown_path = original_path
        elif os.path.exists(boxed_file):
            shown_path = boxed_file
        else:
            return  # return when neither exists, nothing to show

        dlg = QDialog(None)
        dlg.setWindowFlags(Qt.Dialog | Qt.Window)
        dlg.setWindowTitle("文件属性")
        dlg.setMinimumWidth(420)
        row = QVBoxLayout(dlg)

        # separate the info rows with divider lines
        def add_row(title, value):
            l = QLabel(f"<b>{title}：</b> {value}")
            l.setStyleSheet("background: transparent;")
            l.setWordWrap(True)
            l.setTextInteractionFlags(Qt.TextSelectableByMouse)  # the text can be selected and copied
            row.addWidget(l)

        add_row("图标名称", self.entry.get("名称", ""))
        row.addWidget(QLabel(""))  # empty spacer line

        # type detection: look at the real extension stored in the box (the original file was moved in)
        boxed_ext = os.path.splitext(self.entry.get("文件", ""))[1].lower()
        if boxed_ext == ".lnk":
            add_row("类型", "桌面收纳盒创建的快捷方式 (.lnk)")
        else:
            add_row("类型", f"原始文件（原扩展名：{boxed_ext or '无'}）")

        add_row("盒子里的位置", f"<code>{boxed_file}</code>")
        if original_path:
            add_row("原始位置（可恢复到这里）", f"<code>{original_path}</code>")

        if os.path.exists(shown_path):
            st = os.stat(shown_path)
            size = st.st_size
            if size > 1024 * 1024:
                size_text = f"{size / 1024 / 1024:.1f} MB ({size} 字节)"
            elif size > 1024:
                size_text = f"{size / 1024:.1f} KB ({size} 字节)"
            else:
                size_text = f"{size} 字节"
            add_row("文件大小", size_text)
            add_row("创建时间", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_ctime)))
            add_row("修改时间", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime)))

        # for shortcuts (.lnk) also resolve the target path
        if shown_path.lower().endswith(".lnk") and os.path.exists(shown_path):
            try:
                shell = win32com.client.Dispatch("WScript.Shell")
                sc = shell.CreateShortcut(shown_path)
                if sc.TargetPath:
                    add_row("快捷方式目标", f"<code>{sc.TargetPath}</code>")
                if sc.Arguments:
                    add_row("启动参数", f"<code>{sc.Arguments}</code>")
                if sc.WorkingDirectory:
                    add_row("工作目录", f"<code>{sc.WorkingDirectory}</code>")
            except Exception:
                pass

        row.addStretch()
        button_row = QHBoxLayout()
        button_row.addStretch()
        close_button = QPushButton("关闭")
        close_button.clicked.connect(dlg.accept)
        button_row.addWidget(close_button)
        row.addLayout(button_row)

        dlg.exec_()


# ---------------- Category page (only the icon grid and drops; the name and add/rename/delete live on the left column buttons) ----------------

class CategoryPage(QWidget):
    """One page per category, responsible only for showing the icon grid of that category and accepting drops.
        The category name is shown by the left column button, rename and delete live in its context menu.
        Icons flow from the top left, a cell background makes the grid visible and the spacing is configurable."""

    def __init__(self, main_window, category):
        super().__init__()
        self.main_window = main_window
        self.category = category
        self.virtual = bool(category.get("虚拟"))  # the All overview page: an aggregated view that stores no files
        self.setAcceptDrops(True)

        # outer layout: keep the grid at the top (icons start top left, the space below stays empty)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # icon grid: every box icon button laid out in rows and columns, more columns as the window widens
        self.grid = QGridLayout()
        self.apply_spacing()  # set spacing and margin from the config
        layout.addLayout(self.grid)
        layout.addStretch(1)  # key! keeps the grid at the very top and leaves the extra space below empty

        self._last_columns = None  # remember the column count used last time, no reflow when the width did not change (anti flicker)
        self.rebuild_grid()

    def apply_spacing(self):
        """Apply the icon spacing from the config to the grid margins and spacing.
            margin = icon spacing + 4 (a little breathing room inside the page),
            the spacing between icons is the icon spacing itself."""
        s = max(0, int(CONFIG.get("图标间距", DEFAULT_SPACING)))
        self.grid.setContentsMargins(s + 4, s + 4, s + 4, s + 4)
        self.grid.setSpacing(s)

    def _current_columns(self):
        """Compute how many icons fit in one row from the real page width:
            every icon occupies (icon width + spacing) pixels, so divide the width left after the margins by the cell width."""
        s = max(0, int(CONFIG.get("图标间距", DEFAULT_SPACING)))
        available_width = self.width() - 2 * (s + 4)
        cell_width = ICON_BUTTON_WIDTH + s
        columns = max(3, available_width // cell_width)
        return int(columns)

    def _rows_and_cell(self):
        """Return (columns, rows, cell_width, cell_height, margin) for the current page size and entry count.
            Both the cell painting and the content height calculation go through here, so they never disagree."""
        s = max(0, int(CONFIG.get("图标间距", DEFAULT_SPACING)))
        margin = s + 4
        columns = self._current_columns()
        cell_width = ICON_BUTTON_WIDTH + s
        cell_height = ICON_BUTTON_HEIGHT + s
        if self.virtual:
            entry_count = sum(len(c["条目"]) for c in CONFIG["分类"] if not c.get("虚拟"))
        else:
            entry_count = len(self.category["条目"])
        rows = max(3, (entry_count + columns - 1) // columns)
        return columns, rows, cell_width, cell_height, margin

    def content_height(self):
        """Total height the icon grid needs: this is the page minimum height, the page no longer
            asks the window to be taller than the user wants it (a scroll area handles the overflow)"""
        _columns, rows, _cw, cell_height, margin = self._rows_and_cell()
        return margin * 2 + rows * cell_height

    def minimumSizeHint(self):
        """The width is never demanded here: the page always takes the width it is given and reflows its columns,
            only the height of the icon rows is reported, so the box stays freely resizable."""
        return QSize(0, self.content_height())

    def resizeEvent(self, event):
        """Fired when the window is resized: reflow the icons when the column count changed"""
        super().resizeEvent(event)
        columns = self._current_columns()
        if columns != self._last_columns:
            self.rebuild_grid()
        else:
            self.updateMinimumHeight()
        self.update()  # repaint the cell background (cell lines always fill the new size)

    def updateMinimumHeight(self):
        """Tell the surrounding scroll area how tall the grid is now (row count may have changed with the width)"""
        height = self.content_height()
        if self.minimumHeight() != height:
            self.setMinimumHeight(height)
            self.updateGeometry()

    def rebuild_grid(self):
        """Clear every icon button of the grid and lay them out again for the current entries and column count.
            Key: setColumnStretch(0) keeps the columns from stretching and setAlignment pins the grid to the top left,
            so each cell really has the size computed by hand and the cell lines match.
            Important fix: when clearing, w.setParent(None) must run before deleteLater() -
            deleteLater only marks for deletion and the widget stays in the Qt object tree, so rebuilding right after
            leaves the old buttons on screen and the new ones overlap them!
            setParent(None) detaches from the parent widget tree at once (no more painting, no findChildren hits),
            and deleteLater then lets the Qt event loop release the memory."""
        self.apply_spacing()  # sync the latest spacing on every rebuild
        columns = self._current_columns()
        self._last_columns = columns
        # clear the old content (and the old stretch settings)
        while self.grid.count():
            item = self.grid.takeAt(0)
            w = item.widget()
            if w:
                w.setParent(None)  # <- key! detach from the parent at once so new and old buttons cannot overlap
                w.deleteLater()
        # no column stretches (stretch=0), fixed widths are used
        for col in range(columns):
            self.grid.setColumnStretch(col, 0)
        # align the whole grid to the top left instead of spreading it out
        self.grid.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        # every item is an (entry, real category) pair; the All overview aggregates all real categories
        if self.virtual:
            entry_list = [(t, c) for c in CONFIG["分类"] if not c.get("虚拟")
                        for t in c["条目"]]
        else:
            entry_list = [(t, self.category) for t in self.category["条目"]]
        # search filter: only show icons whose name contains the keyword
        filter_text = getattr(self.main_window, "search_text", "").strip().lower()
        if filter_text:
            entry_list = [p for p in entry_list
                        if filter_text in str(p[0].get("名称", "")).lower()]
        if entry_list:
            for idx, (entry, owner) in enumerate(entry_list):
                self.grid.addWidget(BoxIcon(self.main_window, self, entry, owner),
                                    idx // columns, idx % columns)
        else:
            hint = QLabel("把桌面图标拖到这里" if not filter_text else "没有匹配的图标")
            hint.setObjectName("提示文字")
            hint.setAlignment(Qt.AlignCenter)
            hint.setStyleSheet("color: #6a7386; font-size: 9pt;")
            # the empty hint spans the whole row (all columns)
            self.grid.addWidget(hint, 0, 0, 1, columns)
        _mute_hover_sound()  # the whole grid gets new widgets = a source of phantom enter events, mute those too
        self.updateMinimumHeight()  # row count may have changed: tell the scroll area the new content height
        self.update()  # repaint the cell lines after the icons were rebuilt

    def paintEvent(self, event):
        """Paint a faint cell background on the page so every icon cell is obvious.
            Because the QGridLayout no longer stretches (setColumnStretch=0) the button positions are exact:
            widget center = margin + i*(button width+spacing) + button width/2"""
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        color = QColor(255, 255, 255, 22)  # a very faint white that does not distract from the icons
        painter.setPen(color)

        columns, total_rows, cell_width, cell_height, margin = self._rows_and_cell()

        # vertical lines: each one is aligned with the center of an icon button
        for i in range(columns):
            center_x = margin + i * cell_width + ICON_BUTTON_WIDTH // 2
            if center_x > self.width():
                break
            painter.drawLine(int(center_x), int(margin),
                          int(center_x), int(margin + total_rows * cell_height))
        # horizontal lines: each one is aligned with the center of an icon button
        for j in range(total_rows):
            center_y = margin + j * cell_height + ICON_BUTTON_HEIGHT // 2
            if center_y > self.height():
                break
            painter.drawLine(int(margin), int(center_y),
                          int(margin + columns * cell_width), int(center_y))

    # --- Drag and drop: accepts external files and moving icons inside the box ---

    def dragEnterEvent(self, event):
        data = event.mimeData()
        if data.hasFormat(DRAG_FORMAT):
            event.acceptProposedAction()
        elif data.hasUrls() and any(u.isLocalFile() for u in data.urls()):
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        event.acceptProposedAction()

    def dropEvent(self, event):
        data = event.mimeData()
        if data.hasFormat(DRAG_FORMAT):
            try:
                payload = json.loads(bytes(data.data(DRAG_FORMAT)).decode("utf-8"))
            except Exception:
                return
            event.acceptProposedAction()
            target = self.category
            if self.virtual:
                # All is an overview, not a real category: dropping on its empty space appends to the entry own category
                target = next((c for c in CONFIG["分类"]
                             if c["名称"] == payload.get("源", "")), None)
                if target is None:
                    return
            self.main_window.move_entry(payload.get("源", ""), payload.get("文件", ""), target)
        elif data.hasUrls():
            path = [u.toLocalFile() for u in data.urls() if u.isLocalFile()]
            if path:
                event.acceptProposedAction()
                self.main_window.drag_in(self.category, path)


def monitor_rect(hwnd):
    """Full rect of the monitor that owns hwnd (physical pixels).
        * Pitfall hit on 2026-11-17: win32api.GetMonitorInfo returns a dict (keys Monitor/Work/Flags),
        the old code indexed it as a tuple with [0], the KeyError was swallowed by except -> the fullscreen
        check always returned False, so the box popped up while a borderless game ran and stole its focus."""
    monitor = win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST)
    return win32api.GetMonitorInfo(monitor)["Monitor"]


def visible_window_rect(hwnd):
    """The rect a window really shows. The DWM extended frame excludes the invisible shadow Windows adds,
        which is the only way to measure borderless game windows correctly; falls back to GetWindowRect."""
    rect = wintypes.RECT()
    try:
        result = ctypes.windll.dwmapi.DwmGetWindowAttribute(
            hwnd, 9,  # DWMWA_EXTENDED_FRAME_BOUNDS
            ctypes.byref(rect), ctypes.sizeof(rect))
        if result == 0 and rect.right > rect.left and rect.bottom > rect.top:
            return (rect.left, rect.top, rect.right, rect.bottom)
    except Exception:
        pass
    return win32gui.GetWindowRect(hwnd)


def is_fullscreen_foreground():
    """The foreground window covers its whole monitor -> treat it as a game fullscreen / borderless game / fullscreen video.
        A normal maximized window does not count (it leaves the taskbar visible and is smaller than the screen),
        so everyday edge reveal keeps working."""
    try:
        hwnd = win32gui.GetForegroundWindow()
        if not hwnd:
            return False
        screen = monitor_rect(hwnd)
        window = visible_window_rect(hwnd)
        screen_width, screen_height = screen[2] - screen[0], screen[3] - screen[1]
        window_width, window_height = window[2] - window[0], window[3] - window[1]
        # 4 px tolerance: borderless game windows are often one or two pixels narrower or shorter (DWM rounding, scaling)
        return window_width >= screen_width - 4 and window_height >= screen_height - 4
    except Exception:
        return False


# ---------------- Main window ----------------

class OrganizerWindow(QWidget):
    # Signal names must be ASCII (a Qt meta object system limitation)
    show_request = pyqtSignal()
    # the global mouse hook that watches for a double click on empty desktop space (None = switched off)
    desktop_hook = None

    def set_desktop_hook(self, enabled):
        """Install or remove the desktop double click hook while the program is running, so the switch in the
            settings dialog takes effect at once. With the hook removed the program takes no part at all in the
            mouse input of the system, which is also the first thing to try when some other window behaves oddly."""
        if enabled:
            if self.desktop_hook is None:
                self.desktop_hook = DesktopDoubleClickHook(lambda x, y: self.show_request.emit())
                self.desktop_hook.start()
        elif self.desktop_hook is not None:
            try:
                self.desktop_hook.stop()
            except Exception:
                pass
            self.desktop_hook = None

    def __init__(self):
        super().__init__()
        self._pinned = False
        # whether the mouse ever entered the window: right after opening from the tray the pointer is still on the tray,
        # auto hide only arms after the pointer entered and then left, otherwise a fresh popup would vanish immediately
        self._mouse_entered = False
        self._drag_offset = None
        self.setWindowTitle("桌面收纳盒")
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Tool | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground)
        # no hard coded width: only a minimum is set, the initial size comes from the config
        self.setMinimumSize(MIN_WIDTH, MIN_HEIGHT)
        self.resize(CONFIG["宽"], CONFIG["高"])

        root = QFrame(self)
        root.setObjectName("根窗口")
        root.installEventFilter(self)  # the whole root frame is draggable (the event filter skips interactive widgets)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(root)

        inner = QVBoxLayout(root)
        inner.setContentsMargins(14, 12, 14, 12)
        inner.setSpacing(8)

        # title bar
        header = QHBoxLayout()
        title = QLabel("桌面收纳盒")
        title.setObjectName("标题文字")
        title.installEventFilter(self)  # dragging the title bar moves the window
        self.pin_button = QToolButton()
        self.pin_button.setObjectName("固定钮")
        self.pin_button.setText("📌 固定")
        self.pin_button.setCheckable(True)
        self.pin_button.setCursor(Qt.PointingHandCursor)
        self.pin_button.setToolTip("固定后窗口不再自动隐藏，方便往里拖图标")
        self.pin_button.toggled.connect(self._on_pin_toggled)
        # settings button: between pin and close, it opens the settings dialog
        self.settings_button = QToolButton()
        self.settings_button.setObjectName("固定钮")  # reuse the existing button style
        self.settings_button.setText("⚙️")
        self.settings_button.setCursor(Qt.PointingHandCursor)
        self.settings_button.setToolTip("设置：窗口大小 / 图标间距滑杆 / 配色 / 桌面自动收纳")
        self.settings_button.clicked.connect(self._show_settings)  # slot name must be ASCII!

        # sponsor button: a discreet grey icon that turns colorful on hover
        self.sponsor_button = QToolButton()
        self.sponsor_button.setObjectName("赞助钮")
        self.sponsor_button.setText("☕")
        self.sponsor_button.setCursor(Qt.PointingHandCursor)
        self.sponsor_button.setToolTip("如果本工具帮到了您，可以请作者喝杯咖啡 ❤️")
        self.sponsor_button.clicked.connect(self._show_support)  # slot name must be ASCII!

        close_button = QToolButton()
        close_button.setObjectName("关闭钮")
        close_button.setText("✕")
        close_button.setCursor(Qt.PointingHandCursor)
        close_button.setToolTip("隐藏（托盘里随时可以唤出）")
        close_button.clicked.connect(self.hide)
        header.addWidget(title)
        header.addStretch()
        header.addWidget(self.pin_button)
        header.addWidget(self.settings_button)
        header.addWidget(self.sponsor_button)  # sponsor (discreet grey, colorful on hover)
        header.addWidget(close_button)
        inner.addLayout(header)

        hint = QLabel("把桌面图标拖进分类 · 双击图标打开 · 右键图标可恢复/移除")
        hint.setObjectName("提示文字")
        hint.setWordWrap(True)
        inner.addWidget(hint)

        # search filter box: typing filters the icons of every category page live, Esc or the x clears it
        self.search_text = ""
        self.search_box = QLineEdit()
        self.search_box.setObjectName("搜索框")
        self.search_box.setPlaceholderText("搜索图标…")
        self.search_box.setClearButtonEnabled(True)
        self.search_box.textChanged.connect(self._on_search)  # slot name must be ASCII!
        inner.addWidget(self.search_box)

        # the category navigation is one single column (on the left): the + New button is pinned on top, then
        # all / preset type categories / user categories are stacked downwards
        body_row = QHBoxLayout()
        body_row.setContentsMargins(0, 2, 0, 0)
        body_row.setSpacing(6)

        # left column: QToolButtons with horizontal text stacked downwards (a vertical QTabBar overlapped text, dropped)
        self.sidebar_container = QWidget()
        self.sidebar_container.setObjectName("类型侧栏")
        sidebar_column = QVBoxLayout(self.sidebar_container)
        sidebar_column.setContentsMargins(0, 0, 0, 0)
        sidebar_column.setSpacing(4)

        # the + new category button: pinned at the top of this column, right above the All button
        self.new_button = QToolButton()
        self.new_button.setObjectName("新建分类")
        self.new_button.setText("＋ 新建")
        self.new_button.setCursor(Qt.PointingHandCursor)
        self.new_button.setToolTip("新建一个自己的分类，建好就排在这列下面")
        self.new_button.clicked.connect(self._add_category)  # slot name must be ASCII!
        sidebar_column.addWidget(self.new_button)

        # all category buttons live in this sub layout: a refresh rebuilds only it and never touches the + above
        self._category_column = QVBoxLayout()
        self._category_column.setContentsMargins(0, 0, 0, 0)
        self._category_column.setSpacing(4)
        sidebar_column.addLayout(self._category_column)
        sidebar_column.addStretch(1)  # trailing stretch: the buttons always stack from the top
        self._sidebar_buttons = []   # rebuilt by refresh_all
        body_row.addWidget(self.sidebar_container)

        right_column = QVBoxLayout()
        right_column.setSpacing(4)

        # QStackedWidget: only one category page is visible at a time
        self.page_stack = QStackedWidget()
        self.page_stack.setObjectName("分类页面栈")
        right_column.addWidget(self.page_stack, 1)

        body_row.addLayout(right_column)
        inner.addLayout(body_row)

        # auto hide: poll whether the mouse left the window
        self._autohide_timer = QTimer(self)
        self._autohide_timer.setInterval(100)  # 100 ms polling: edge reveal triggers after about 0.3 s
        self._autohide_timer.timeout.connect(self._check_autohide)
        self._autohide_timer.start()

        # for screen edge reveal: consecutive edge hits (about 0.3 s), piggybacking on the hide timer
        self._edge_hits = 0
        # which screen edge the user docked the window to (top/left/right), edge reveal only honours those
        self._docked_edges = set()
        # single column navigation: page stack index = config category index, the map converts button numbers
        self._sidebar_map = []

        # desktop auto sort: the tray reference is filled in by main() once the tray exists; the scanner ticks
        # every 5 s and the real switch check lives in _scan_desktop (it returns at once while the switch is off)
        self.tray = None
        self._desktop_seen = {}   # desktop path -> (size, mtime, first seen at)
        self._autosort_timer = QTimer(self)
        self._autosort_timer.setInterval(DESKTOP_SCAN_INTERVAL_MS)
        self._autosort_timer.timeout.connect(self._scan_desktop)  # slot name must be ASCII!
        self._autosort_timer.start()

        self.show_request.connect(self.toggle)  # mouse hook thread -> main thread
        self.refresh_all()
        if CONFIG["固定"]:
            self.pin_button.setChecked(True)

    # --- Refresh and auto hide ---

    def refresh_all(self):
        """Rebuild the left column of category buttons and all pages: from top to bottom there are
            All / preset type categories / user categories (the + New button is not rebuilt and stays on top).
            The page stack order always matches the config category list, button numbers are translated through _sidebar_map."""
        previous_index = self.page_stack.currentIndex()
        # clear the page stack (old pages are released by deleteLater)
        while self.page_stack.count():
            w = self.page_stack.widget(0)
            self.page_stack.removeWidget(w)
            if w:
                w.setParent(None)  # same as rebuild_grid: detach at once so old pages cannot linger
                w.deleteLater()
        # clear the left column buttons
        for button in self._sidebar_buttons:
            button.setParent(None)
            button.deleteLater()
        self._sidebar_buttons = []
        self._sidebar_map = []  # left column button number -> category index
        for index, category in enumerate(CONFIG["分类"]):
            page = CategoryPage(self, category)
            self.page_stack.addWidget(self._wrap_scroll(page))
            # count: the All overview is the sum of all real categories
            if category.get("虚拟"):
                count = sum(len(c["条目"]) for c in CONFIG["分类"] if not c.get("虚拟"))
            else:
                count = len(category["条目"])
            # a button with horizontal text, clicking it switches the category; right click renames or deletes (All is an overview and cannot be deleted)
            button = QToolButton()
            button.setObjectName("类型侧栏钮")
            button.setText(f"{category['名称']} ({count})")
            button.setCheckable(True)
            button.setCursor(Qt.PointingHandCursor)
            button.clicked.connect(lambda _=False, i=index: self._switch_category(i))  # slot name must be ASCII!
            if category.get("虚拟"):
                button.setToolTip("所有分类的总览，拖文件到这里会自动按类型归类")
            else:
                button.setToolTip("右键可重命名或删除")
                button.setContextMenuPolicy(Qt.CustomContextMenu)
                button.customContextMenuRequested.connect(
                    lambda _p, i=index: self._on_side_menu(i))
            self._category_column.addWidget(button)
            self._sidebar_buttons.append(button)
            self._sidebar_map.append(index)
        # try to stay on the category that was open (the old index may be gone, then move to a neighbour)
        if self.page_stack.count():
            self._switch_category(max(0, min(previous_index, self.page_stack.count() - 1)))

    def _wrap_scroll(self, page):
        """Put a category page inside a scroll area.
            Why: the page reports only the height of its icon rows, never the width, so the box can be dragged
            to any size the user wants; icons that do not fit scroll instead of pushing the window bigger."""
        scroll = QScrollArea()
        scroll.setObjectName("分类滚动区")
        scroll.setWidgetResizable(True)          # the page always takes the viewport width
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)  # narrow window = fewer columns, not a side scrollbar
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.viewport().setAutoFillBackground(False)
        scroll.setWidget(page)
        return scroll

    def page_at(self, index):
        """The CategoryPage at a stack index (every page sits inside its own scroll area)"""
        holder = self.page_stack.widget(index)
        if isinstance(holder, QScrollArea):
            return holder.widget()
        return holder

    def _switch_category(self, index):
        """Single entry point for switching category: flip the page and highlight the matching left column button"""
        if index < 0 or index >= self.page_stack.count():
            return
        self.page_stack.setCurrentIndex(index)
        for idx, button in enumerate(self._sidebar_buttons):
            button.setChecked(index == self._sidebar_map[idx])

    def _on_side_menu(self, index):
        """Context menu of a left column category button: rename / delete"""
        menu = QMenu(self)
        menu.addAction("重命名分类…", lambda: self._rename_category(index))
        menu.addAction("删除分类…", lambda: self._delete_category(index))
        menu.addAction("新建分类…", self._add_category)  # slot name must be ASCII!
        menu.exec_(QCursor.pos())

    def _rename_category(self, index):
        """Rename the category at the given index: check for duplicates, rename the folder, refresh"""
        category = CONFIG["分类"][index]
        old_name = category["名称"]
        text, ok = QInputDialog.getText(self, "重命名分类", "新的分类名称：", text=old_name)
        if not ok:
            return
        new_name = sanitize_name(text, old_name)
        if new_name == old_name:
            return
        if any(c["名称"] == new_name for c in CONFIG["分类"]):
            QMessageBox.warning(self, "重命名失败", "已存在同名分类")
            return
        try:
            old_folder = os.path.join(DATA_DIR, old_name)
            if os.path.exists(old_folder):
                os.rename(old_folder, os.path.join(DATA_DIR, new_name))
        except Exception as e:
            QMessageBox.warning(self, "重命名失败", str(e))
            return
        category["名称"] = new_name
        save_config()
        self.refresh_all()

    def _delete_category(self, index):
        """Delete the category at the given index: restorable icons go back, other shortcuts are removed; then refresh"""
        category = CONFIG["分类"][index]
        restorable = sum(1 for t in category["条目"] if t.get("原路径"))
        message = f"确定删除分类「{category['名称']}」吗？"
        if category["条目"]:
            message += f"\n\n其中 {restorable} 个图标将移回原来的位置，其余快捷方式将被删除。"
        if QMessageBox.question(self, "删除分类", message) != QMessageBox.Yes:
            return
        for entry in list(category["条目"]):
            self.restore_entry(category, entry, refresh=False)
        shutil.rmtree(os.path.join(DATA_DIR, category["名称"]), ignore_errors=True)
        CONFIG["分类"].pop(index)  # drop this category (pop is cheaper than remove and removal is by index here)
        save_config()
        self.refresh_all()

    def _check_autohide(self):
        if not self.isVisible():
            self._check_edge_trigger()
            return
        if self._pinned:
            return
        # the mouse never entered the window yet (just opened from the tray, pointer still on the tray): do not hide
        if not self._mouse_entered:
            return
        if QApplication.activePopupWidget() is not None or QApplication.activeModalWidget() is not None:
            return
        if QApplication.mouseButtons() != Qt.NoButton:  # dragging / button held
            return
        area = self.frameGeometry().adjusted(-6, -6, 6, 6)
        if not area.contains(QCursor.pos()):
            self.hide()

    def _update_docked_edges(self):
        """Called after the user drops the window: remember which screen edge it is docked to (top/left/right, 12 px tolerance).
            Edge reveal only answers on docked edges - no docked edge means no trigger (as the user asked)."""
        self._docked_edges = set()
        screen = QGuiApplication.screenAt(self.frameGeometry().center()) or QGuiApplication.primaryScreen()
        geo = screen.availableGeometry()
        window = self.frameGeometry()
        if window.top() - geo.top() <= 12:
            self._docked_edges.add("上")
        if window.left() - geo.left() <= 12:
            self._docked_edges.add("左")
        if geo.right() - window.right() <= 12:
            self._docked_edges.add("右")

    def _check_edge_trigger(self):
        """While the window is hidden, holding the mouse against the docked screen edge pops the box up after about 0.3 s.
            Only the edges the user docked to are honoured (_docked_edges): docked to the top means the top edge only, etc.;
            the bottom edge always belongs to the taskbar;
            with several monitors the work area of the monitor under the pointer is used; a held mouse button never triggers (avoids accidental hits);
            a fullscreen foreground window (game / fullscreen video) keeps it quiet, focus is never stolen."""
        if not CONFIG.get("边缘唤出", True):
            self._edge_hits = 0
            return
        if QApplication.mouseButtons() != Qt.NoButton:
            self._edge_hits = 0
            return
        if is_fullscreen_foreground():
            self._edge_hits = 0
            return
        if not self._docked_edges:
            self._edge_hits = 0
            return  # the window was never docked to an edge: edge reveal stays off until the user drags it once
        pos = QCursor.pos()
        screen = QGuiApplication.screenAt(pos) or QGuiApplication.primaryScreen()
        geo = screen.availableGeometry()
        # only the docked edges count; the bottom edge always belongs to the taskbar
        on_edge = (("上" in self._docked_edges and pos.y() <= geo.top() + 2) or
                ("左" in self._docked_edges and pos.x() <= geo.left() + 2) or
                ("右" in self._docked_edges and pos.x() >= geo.right() - 2))
        if on_edge:
            self._edge_hits += 1
            if self._edge_hits >= 3:  # 100 ms polling, 3 ticks is about 0.3 s
                self._edge_hits = 0
                self.popup()
        else:
            self._edge_hits = 0

    # --- Showing and pinning ---

    def toggle(self):
        if self.isVisible():
            if not self._pinned:
                self.hide()
            else:
                self.raise_()
                self.activateWindow()
        else:
            self.popup()

    def popup(self):
        # reset the flag on every popup: auto hide only arms once the mouse really entered the window
        self._mouse_entered = False
        screen = QGuiApplication.screenAt(QCursor.pos()) or QGuiApplication.primaryScreen()
        geo = screen.availableGeometry()
        # apply the remembered size, but never larger than the available area of the current screen (small screens)
        width = max(MIN_WIDTH, min(CONFIG["宽"], geo.width()))
        height = max(MIN_HEIGHT, min(CONFIG["高"], geo.height()))
        self.resize(width, height)
        x = QCursor.pos().x() - width // 2
        y = QCursor.pos().y() - height // 2
        x = max(geo.left() + 4, min(x, geo.right() - width - 4))
        y = max(geo.top() + 4, min(y, geo.bottom() - height - 4))
        self.move(x, y)
        _mute_hover_sound()  # the box pops up right under the pointer, mute the phantom hover sound Qt sends to the new icons
        self.show()
        self.raise_()
        self.activateWindow()

    def _on_search(self, text):
        """The search text changed: remember the keyword and rebuild the grid of every category page (filtering happens inside)"""
        self.search_text = text or ""
        for i in range(self.page_stack.count()):
            page = self.page_at(i)  # the pages sit inside scroll areas now
            if isinstance(page, CategoryPage):
                page._last_columns = None
                page.rebuild_grid()

    def _show_settings(self):
        """Open the settings dialog from the gear button in the title bar.
            parent=self: the dialog belongs to the main window (follows its position, blocks interaction while modal).
            Key: after creation setWindowFlags overrides the transparent and frameless attributes of the main window -
            keep only the normal Dialog | Window flags, never inherit FramelessWindowHint/WA_TranslucentBackground."""
        dialog = SettingsDialog(self, self)  # parent = the main window
        # force the window flags again: drop FramelessWindowHint and WindowStaysOnTopHint,
        # add the normal Dialog flag so it has a border, is visible and opaque
        dialog.setWindowFlags(Qt.Dialog | Qt.Window)
        # position: to the right of the main window, tight against it; when there is no room on the right, use the left
        main_rect = self.frameGeometry()
        settings_width = dialog.sizeHint().width()
        if settings_width <= 0:
            settings_width = 420
        settings_height = dialog.sizeHint().height()
        if settings_height <= 0:
            settings_height = 380
        screen_width = QGuiApplication.primaryScreen().availableGeometry().width()
        # assume the right side first
        x = main_rect.right() + 4
        y = main_rect.top()
        if x + settings_width > screen_width:  # no room on the right -> place it on the left
            x = main_rect.left() - settings_width - 4
        dialog.move(x, y)
        dialog.exec_()

    def _show_support(self):
        """Open the sponsor dialog from the coffee button in the title bar.
            Same as the settings dialog: parent=None plus setWindowFlags so the transparent and frameless attributes are not inherited."""
        dialog = SponsorDialog()
        dialog.setWindowFlags(Qt.Dialog | Qt.Window)
        dialog.exec_()

    def _on_pin_toggled(self, checked):
        self._pinned = checked
        self.pin_button.setText("📌 已固定" if checked else "📌 固定")
        CONFIG["固定"] = checked
        save_config()

    def hide_after_open(self):
        if not self._pinned:
            QTimer.singleShot(500, self._hide_delayed)

    def _hide_delayed(self):
        if not self._pinned:
            self.hide()

    def enterEvent(self, event):
        # the mouse entered the window: remember it, from now on leaving the window auto hides
        self._mouse_entered = True
        super().enterEvent(event)

    def hideEvent(self, event):
        # when the window hides (auto hide, the x button, a double click) store the current size in the config,
        # so the next popup shows the size the user dragged out
        CONFIG["宽"] = self.width()
        CONFIG["高"] = self.height()
        save_config()
        super().hideEvent(event)

    @staticmethod
    def _to_signed16(value):
        """Coordinates in Windows messages are 16 bit signed integers, convert them here (they can be negative on multi monitor setups)"""
        return value - 0x10000 if value >= 0x8000 else value

    def nativeEvent(self, event_type, message):
        """Take over the low level Windows window messages to implement resizing a frameless window by its edges.

            How it works: while the mouse moves over the window Windows keeps sending WM_NCHITTEST asking
            which part of the window the mouse is over. We check whether the mouse is near an edge and
            answer left / bottom right / top ..., then Windows turns the pointer into a double arrow and
            takes over the whole drag-resize for us (native feel, exactly like a normal window)."""
        WM_NCHITTEST = 0x0084  # the message Windows sends to ask which part of the window the mouse hits
        # the eight hit codes: telling Windows the part lets it decide the resize direction
        HTLEFT, HTRIGHT, HTTOP, HTBOTTOM = 10, 11, 12, 15
        HTTOPLEFT, HTTOPRIGHT, HTBOTTOMLEFT, HTBOTTOMRIGHT = 13, 14, 16, 17
        if event_type == b"windows_generic_MSG":
            msg = wintypes.MSG.from_address(int(message))
            if msg.message == WM_NCHITTEST:
                # low 16 bits of lParam = screen X of the mouse, high 16 bits = screen Y
                screen_x = self._to_signed16(msg.lParam & 0xFFFF)
                screen_y = self._to_signed16((msg.lParam >> 16) & 0xFFFF)
                # convert to coordinates relative to the top left corner of this window
                client_x, client_y = win32gui.ScreenToClient(int(self.winId()), (screen_x, screen_y))
                width, height = self.width(), self.height()
                # check whether the mouse is inside the band (RESIZE_BAND pixels) of one of the four edges
                near_left = client_x < RESIZE_BAND
                near_right = client_x >= width - RESIZE_BAND
                near_top = client_y < RESIZE_BAND
                near_bottom = client_y >= height - RESIZE_BAND
                hit = 0  # 0 = not on an edge, let Qt treat it as a normal client area
                if near_top and near_left:
                    hit = HTTOPLEFT
                elif near_top and near_right:
                    hit = HTTOPRIGHT
                elif near_bottom and near_left:
                    hit = HTBOTTOMLEFT
                elif near_bottom and near_right:
                    hit = HTBOTTOMRIGHT
                elif near_top:
                    hit = HTTOP
                elif near_bottom:
                    hit = HTBOTTOM
                elif near_left:
                    hit = HTLEFT
                elif near_right:
                    hit = HTRIGHT
                if hit:
                    # return (True, hit code): tell Qt that this message was handled and the result is this part
                    return True, hit
        return super().nativeEvent(event_type, message)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            # Esc clears the search box first, only then hides the window
            if getattr(self, "search_text", ""):
                self.search_box.clear()
                return
            if not self._pinned:
                self.hide()
        super().keyPressEvent(event)

    def eventFilter(self, obj, event):
        """The whole root frame is draggable, but these widgets need their own interaction, so the drag logic must not swallow them:
            - QToolButton (pin / close / + new / category buttons)
            - the box icons (drag, double click to open)
            - QScrollArea / QStackedWidget (scrolling pages)"""
        if event.type() == QEvent.MouseButtonPress and event.button() == Qt.LeftButton:
            # interactive widget whitelist: a left press on these does not drag the window
            if isinstance(obj, (QToolButton, QScrollArea, QStackedWidget,
                                QDialog, QLineEdit, QComboBox, QSpinBox)):
                return super().eventFilter(obj, event)
            name = obj.objectName() if hasattr(obj, 'objectName') else ""
            if name == "盒内图标":  # the icon button has its own drag logic
                return super().eventFilter(obj, event)
            self._drag_offset = event.globalPos() - self.frameGeometry().topLeft()
            return True
        if event.type() == QEvent.MouseMove and self._drag_offset is not None \
                and event.buttons() & Qt.LeftButton:
            self.move(event.globalPos() - self._drag_offset)
            return True
        if event.type() == QEvent.MouseButtonRelease:
            if self._drag_offset is not None:
                self._update_docked_edges()  # only follows manual window drags: whichever edge was touched is the honoured one
            self._drag_offset = None
        return super().eventFilter(obj, event)

    # --- Drag in / move / restore ---

    def drag_in(self, category, paths, silent=False):
        """Collect an external file into a category.
            silent=True is used by the background desktop auto sort: failures do not pop a dialog (once every 5 s would be awful),
            they only write a line to the desktop auto sort log.
            Key rules (changed on 2026-10-11 on user request):
            - the source is on the desktop (whatever the extension) -> move the original into the box and remember its path for restore
            - the source is elsewhere (start menu, downloads folder) -> create a shortcut in the box, never touch the original
            .lnk/.url files are moved as they are (a shortcut already points elsewhere)."""
        folder = os.path.join(DATA_DIR, category["名称"])
        os.makedirs(folder, exist_ok=True)
        success_count = 0
        for path in paths:
            path = os.path.normpath(path)
            if not os.path.exists(path):
                continue
            if category.get("虚拟"):
                # dropping on the All overview page = default drop target: classify by type automatically;
                # when the type has no category, use the first real category (usually documents)
                category = next((c for c in CONFIG["分类"]
                             if not c.get("虚拟")
                             and c["名称"] == classify_by_type(path)),
                            None) or next((c for c in CONFIG["分类"]
                                           if not c.get("虚拟")), category)
                folder = os.path.join(DATA_DIR, category["名称"])
                os.makedirs(folder, exist_ok=True)
            elif CONFIG.get("自动分类", True):
                # auto classify by type: only place into a category that already exists;
                # when that type category was never created, use the current category and never invent a new one
                hit = next((c for c in CONFIG["分类"]
                             if c["名称"] == classify_by_type(path)), None)
                if hit is not None and hit is not category:
                    category = hit
                    folder = os.path.join(DATA_DIR, category["名称"])
                    os.makedirs(folder, exist_ok=True)
            base_name = sanitize_name(os.path.splitext(os.path.basename(path))[0], "图标")
            try:
                lnk_name = unique_link_name(folder, base_name)
                target = os.path.join(folder, lnk_name)

                if is_on_desktop(path):
                    # ===== dragged in from the desktop -> the file is really moved into the box =====
                    if path.lower().endswith((".lnk", ".url")):
                        # .lnk/.url: move the file itself into the box
                        shutil.move(path, target)
                    else:
                        # a normal file (.exe/.txt/.jpg ...): **the file itself is moved in as well**
                        # renaming it to a .lnk suffix is pointless (it is not a shortcut),
                        # so the original file is moved and keeps its own extension
                        # first build a non conflicting target name (no .lnk suffix logic here - the original name is wanted)
                        original_name = os.path.basename(path)
                        real_target = os.path.join(folder, unique_path(target + ".bak"))  # placeholder, never used
                        # move it directly under the original name (the base name plus .lnk from unique_link_name is useless, build a unique original name by hand)
                        real_target = os.path.join(folder, unique_path(os.path.join(folder, original_name)))
                        shutil.move(path, real_target)
                        target = real_target  # update the reference used below
                        # the link name becomes the original name too (the box stores the file itself, not a .lnk)
                        lnk_name = original_name

                    original_path = path  # remember the original location, right click can restore it
                else:
                    # ===== dragged in from elsewhere (not the desktop) -> only a shortcut is created, the original is untouched =====
                    if path.lower().endswith((".lnk", ".url")):
                        shutil.copy2(path, target)
                    else:
                        create_shortcut(target, path)
                    original_path = ""  # never moved, so restoring only deletes the copy inside the box

            except Exception as e:
                if silent:
                    write_autosort_log(f"收失败：{path} —— {type(e).__name__}: {e}")
                    continue
                QMessageBox.warning(self, "收纳失败", f"{path}\n{e}")
                continue
            category["条目"].append({"名称": base_name, "文件": lnk_name, "原路径": original_path})
            success_count += 1
        if success_count:
            save_config()
            self.refresh_all()

    def _scan_desktop(self):
        """Scanner of the desktop auto sort (the tidy desktop switch in Settings).
            Returns at once while the switch is off, so it costs almost nothing.
            It only collects loose files: folders, the system desktop.ini placeholder
            and the shortcut that opens the box itself are never touched."""
        if not CONFIG.get("桌面自动收纳", False):
            if self._desktop_seen:
                self._desktop_seen.clear()
            return
        desktop = get_desktop_path()
        now = time.time()
        try:
            listing = os.listdir(desktop)
        except Exception:
            return
        pending = []
        seen = set()
        for name in listing:
            full_path = os.path.normpath(os.path.join(desktop, name))
            seen.add(full_path)
            if name in DESKTOP_IGNORED or os.path.isdir(full_path):
                continue
            if is_organizer_entry(full_path):
                continue
            try:
                file_stat = os.stat(full_path)
            except Exception:
                self._desktop_seen.pop(full_path, None)
                continue
            key = (file_stat.st_size, file_stat.st_mtime)
            prev = self._desktop_seen.get(full_path)
            if prev is None or prev[0] != key[0] or prev[1] != key[1]:
                # just seen, or still being written (size/mtime changed) -> restart the timer and do not race a download
                self._desktop_seen[full_path] = (key[0], key[1], now)
                continue
            if now - prev[2] < DESKTOP_STABLE_SECONDS:
                continue
            pending.append(full_path)
        # forget files the user deleted or moved away, so the watch table cannot grow forever
        for gone in [p for p in self._desktop_seen if p not in seen]:
            self._desktop_seen.pop(gone, None)
        if not pending:
            return

        drop_target = next((c for c in CONFIG["分类"] if c.get("虚拟")), None) \
            or next((c for c in CONFIG["分类"]), None)
        if drop_target is None:
            return
        names = [os.path.basename(p) for p in pending]
        self.drag_in(drop_target, pending, silent=True)
        for p in pending:
            self._desktop_seen.pop(p, None)
        collected = [n for n in names if not os.path.exists(os.path.join(desktop, n))]
        if not collected:
            return
        write_autosort_log(f"自动收纳 {len(collected)} 个：{'、'.join(collected)}")
        play_double_click_sound()  # the automation must be audible, so the user notices the desktop got cleaner again
        if self.tray is not None:
            summary = "、".join(collected[:3]) + ("…" if len(collected) > 3 else "")
            try:
                self.tray.showMessage("桌面收纳盒", f"已自动收纳 {len(collected)} 个：{summary}",
                                      QSystemTrayIcon.Information, 3000)
            except Exception:
                pass

    def move_entry(self, source_name, file_name, target_category, target_file_name=None):
        """Move an entry from its source category to the target category.
            target_file_name: passed when dropping onto an icon, the entry is placed before it (drag sorting);
            omitted it goes to the end of the category. Within one category the call is a pure reorder without disk changes."""
        source_category = next((c for c in CONFIG["分类"] if c["名称"] == source_name), None)
        if source_category is None:
            return
        entry = next((t for t in source_category["条目"] if t["文件"] == file_name), None)
        if entry is None:
            return
        if source_name == target_category["名称"]:
            if file_name == target_file_name:
                return  # dropped onto itself, nothing to do
            items = source_category["条目"]
            source_index = next((i for i, t in enumerate(items) if t["文件"] == file_name), None)
            target_index = next((i for i, t in enumerate(items)
                           if t["文件"] == target_file_name), None) if target_file_name else None
            if target_index is None:
                # dropped on empty space: move it to the end of this category
                items.remove(entry)
                items.append(entry)
            else:
                # dropped on an icon: swap the two icons.
                # (inserting before the target did nothing when the target was the direct neighbour,
                #  which looked like the second drag is ignored; swapping always changes something)
                items[source_index], items[target_index] = items[target_index], items[source_index]
            save_config()
            self.refresh_all()
            return
        target_folder = os.path.join(DATA_DIR, target_category["名称"])
        os.makedirs(target_folder, exist_ok=True)
        try:
            new_name = unique_link_name(target_folder, os.path.splitext(file_name)[0])
            shutil.move(os.path.join(DATA_DIR, source_name, file_name),
                        os.path.join(target_folder, new_name))
        except Exception as e:
            QMessageBox.warning(self, "移动失败", str(e))
            return
        entry["文件"] = new_name
        source_category["条目"].remove(entry)
        target_index = next((i for i, t in enumerate(target_category["条目"])
                       if t["文件"] == target_file_name), None) if target_file_name else None
        if target_index is None:
            target_category["条目"].append(entry)
        else:
            target_category["条目"].insert(target_index, entry)
        save_config()
        self.refresh_all()

    def restore_entry(self, category, entry, refresh=True):
        """Restore the original location when one is recorded, otherwise delete the shortcut"""
        lnk = os.path.join(DATA_DIR, category["名称"], entry["文件"])
        original = entry.get("原路径") or ""
        try:
            if original:
                shutil.move(lnk, unique_path(original))
            else:
                os.remove(lnk)
            category["条目"].remove(entry)
            if refresh:
                save_config()
                self.refresh_all()
        except Exception as e:
            QMessageBox.warning(self, "操作失败", str(e))

    # --- Category management ---

    def _add_category(self):  # add_group renamed to ASCII (PyQt5 slot names must be ASCII)
        existing = {c["名称"] for c in CONFIG["分类"]}
        seq_index = 1
        while f"新分类{seq_index}" in existing:
            seq_index += 1
        text, ok = QInputDialog.getText(self, "新建分类", "分类名称：", text=f"新分类{seq_index}")
        if not ok:
            return
        name = sanitize_name(text, "未命名")
        if name in existing:
            QMessageBox.warning(self, "创建失败", "已存在同名分类")
            return
        os.makedirs(os.path.join(DATA_DIR, name), exist_ok=True)
        CONFIG["分类"].append({"名称": name, "条目": []})
        save_config()
        # after the refresh the new category sits at the bottom of the left column, switch to it so icons can be dragged in
        self.refresh_all()
        self._switch_category(len(CONFIG["分类"]) - 1)


# ---------------- Settings dialog ----------------

class SettingsDialog(QDialog):
    """The single settings dialog of the box: window size + icon spacing + appearance + tidy desktop.
        Every setting takes effect as soon as Apply is pressed; OK applies automatically and closes."""

    def __init__(self, parent, main_window):
        super().__init__(parent)
        self.main_window = main_window
        self.setWindowTitle("收纳盒设置")
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        # ---------- Group 1: window size ----------
        group1 = QLabel("📐 窗口大小")
        group1.setStyleSheet("font-weight: 600;")
        layout.addWidget(group1)

        width_row = QHBoxLayout()
        width_row.addWidget(QLabel("宽度："))
        self.width_input = QSpinBox()
        self.width_input.setRange(MIN_WIDTH, 3840)
        self.width_input.setSingleStep(10)
        self.width_input.setValue(CONFIG["宽"])
        width_row.addWidget(self.width_input)
        width_row.addWidget(QLabel("像素"))
        width_row.addStretch()
        layout.addLayout(width_row)

        height_row = QHBoxLayout()
        height_row.addWidget(QLabel("高度："))
        self.height_input = QSpinBox()
        self.height_input.setRange(MIN_HEIGHT, 2160)
        self.height_input.setSingleStep(10)
        self.height_input.setValue(CONFIG["高"])
        height_row.addWidget(self.height_input)
        height_row.addWidget(QLabel("像素"))
        height_row.addStretch()
        layout.addLayout(height_row)

        # ---------- Group 2: icon spacing (a slider, live while dragging, no numbers to type) ----------
        group2 = QLabel("🔢 图标间距")
        group2.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group2)

        spacing_row = QHBoxLayout()
        spacing_row.addWidget(QLabel("紧"))
        self.spacing_slider = QSlider(Qt.Horizontal)
        self.spacing_slider.setObjectName("间距滑杆")
        self.spacing_slider.setRange(0, MAX_SPACING)
        self.spacing_slider.setSingleStep(1)
        self.spacing_slider.setPageStep(2)
        self.spacing_slider.setValue(max(0, min(MAX_SPACING, int(CONFIG.get("图标间距", DEFAULT_SPACING)))))
        self.spacing_slider.setToolTip("按住滑块左右拖：图标之间的距离立刻跟着变，松手就存下来\n"
                                 "往左挤到 0（图标挨在一起），往右最多 30（格子之间很空）")
        spacing_row.addWidget(self.spacing_slider, 1)
        spacing_row.addWidget(QLabel("松"))
        # the value label sits to the right of the slider and refreshes while dragging, so nobody has to count cells
        self.spacing_value_label = QLabel(f"{self.spacing_slider.value()} 像素")
        self.spacing_value_label.setMinimumWidth(52)
        self.spacing_value_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        spacing_row.addWidget(self.spacing_value_label)
        layout.addLayout(spacing_row)
        # note: Qt connect cannot wire a method with a non ASCII name directly (UnicodeEncodeError), wrap it in a lambda
        self.spacing_slider.valueChanged.connect(lambda value: self._on_spacing_changed(value))

        # ---------- Group 3: autostart ----------
        group3 = QLabel("🚀 开机自启动")
        group3.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group3)

        self.autostart_check = QCheckBox("开机时自动启动收纳盒（放在系统托盘）")
        self.autostart_check.setChecked(CONFIG.get("开机自启", is_autostart_enabled()))
        self.autostart_check.setToolTip(
            "开启后 Windows 登录时会自动启动本程序（藏在托盘里，不会挡事）。\n"
            "用的是系统注册表 HKCU\\Run 项，不需要管理员权限，随时可以关掉。"
        )
        layout.addWidget(self.autostart_check)

        # ---------- Group 4: sound feedback ----------
        group4 = QLabel("🔔 音效提示")
        group4.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group4)

        self.sound_check = QCheckBox("盒内图标悬停 / 点击时播放声音")
        self.sound_check.setChecked(bool(CONFIG.get("音效", True)))
        self.sound_check.setToolTip(
            "鼠标移到图标上会轻响一声，单击一声短音，双击一声重音。\n"
            "觉得吵就取消勾选，立即生效。"
        )
        layout.addWidget(self.sound_check)

        # ---------- Group 5: classification ----------
        group5 = QLabel("🗂 归类")
        group5.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group5)

        self.auto_type_check = QCheckBox("按类型自动归类（拖入文件时自动分进对应分类）")
        self.auto_type_check.setChecked(bool(CONFIG.get("自动分类", True)))
        self.auto_type_check.setToolTip("拖入文件时：如果你已经建了 文档/图片/视频/音乐/软件/压缩包/其他 这些分类，\n会按后缀自动分进对应分类；没建就不动（不会自己冒出新分类标签）\n不想被自动分就取消勾选")
        layout.addWidget(self.auto_type_check)

        # ---------- Group 6: appearance and reveal ----------
        group6 = QLabel("🎨 外观与唤出")
        group6.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group6)

        theme_row = QHBoxLayout()
        theme_row.addWidget(QLabel("配色主题："))
        self.theme_combo = QComboBox()
        self.theme_combo.addItems(list(THEME_COLORS.keys()))
        self.theme_combo.setCurrentText(str(CONFIG.get("主题", "深色")))
        self.theme_combo.setToolTip("五套配色：深色 / 浅色 / 玻璃 / 青墨 / 暖沙，切换立即生效")
        self.theme_combo.currentTextChanged.connect(lambda name: self._on_theme_changed(name))
        theme_row.addWidget(self.theme_combo)
        theme_row.addStretch()
        layout.addLayout(theme_row)

        self.dc_check = QCheckBox("双击桌面空白处唤出收纳盒（全局鼠标钩子）")
        self.dc_check.setToolTip(
            "关掉以后本程序不再安装全局鼠标钩子，鼠标操作完全不经过它（排查「用着用着别的窗口怪怪的」时可以先关掉它试试）。\n"
            "关掉后唤出方式：左键单击任务栏托盘图标，或者用下面那条「鼠标顶住屏幕边唤出」。\n"
            "开关立刻生效，不用重启。"
        )
        self.dc_check.setChecked(bool(CONFIG.get("双击唤出", True)))
        layout.addWidget(self.dc_check)

        self.edge_check = QCheckBox("鼠标顶住窗口停靠的屏幕边约 0.3 秒，自动唤出收纳盒")
        self.edge_check.setToolTip("把窗口拖到屏幕上/左/右边贴住，唤出就只响应那一条边；\n没贴边则不触发，下边缘永远留给任务栏；\n游戏或全屏应用在前台时自动安静，不抢焦点。")
        self.edge_check.setChecked(bool(CONFIG.get("边缘唤出", True)))
        layout.addWidget(self.edge_check)

        # ---------- Group 7: tidy desktop ----------
        group7 = QLabel("🧹 美化桌面")
        group7.setStyleSheet("font-weight: 600; margin-top: 8px;")
        layout.addWidget(group7)

        self.autosort_check = QCheckBox("桌面自动收纳（桌面上出现新文件就自动搬进盒子对应分类）")
        self.autosort_check.setChecked(bool(CONFIG.get("桌面自动收纳", False)))
        self.autosort_check.setToolTip(
            "打开以后：桌面上散落的文件（截图、下载的东西、文档）会被自动搬进盒子，\n"
            "按后缀分好类，桌面就一直干干净净——再也不会「图标越用越乱」。\n"
            "（Win11 新版桌面的图标位置由系统自己管，外面改不了，所以这里靠「少留东西」来保持整齐。）\n\n"
            "不会碰这些东西：桌面上的文件夹、桌面自带占位文件、还有能打开收纳盒的那个快捷方式。\n"
            "搬走的都记在 data\\桌面自动收纳日志.txt，盒子里右键图标还能「恢复到原位置」。\n"
            "不想用就取消勾选，立刻停止，已经收进来的东西仍留在盒子里。"
        )
        layout.addWidget(self.autosort_check)

        # ---------- Button row ----------
        layout.addStretch(1)
        row = QHBoxLayout()
        reset_button = QPushButton("恢复默认")
        reset_button.clicked.connect(self._reset_all)  # slot name must be ASCII!
        apply_button = QPushButton("应用")
        apply_button.clicked.connect(self._apply_all)  # slot name must be ASCII!
        ok = QPushButton("确定")
        cancel_button = QPushButton("取消")
        ok.clicked.connect(self._confirm)  # slot name must be ASCII!
        cancel_button.clicked.connect(self.reject)
        row.addWidget(reset_button)
        row.addStretch()
        row.addWidget(apply_button)
        row.addWidget(ok)
        row.addWidget(cancel_button)
        layout.addLayout(row)

    def _on_spacing_changed(self, value):
        """Slider dragged: apply the new spacing to every category page at once and update the label on the right.
            Only the grids are re-laid out, icon buttons are not rebuilt, so dragging stays responsive without flicker."""
        s = max(0, min(MAX_SPACING, int(value)))
        CONFIG["图标间距"] = s
        self.spacing_value_label.setText(f"{s} 像素")
        main_window = self.main_window
        if main_window is None:
            return
        for i in range(main_window.page_stack.count()):
            page = main_window.page_at(i)  # the pages sit inside scroll areas now
            if isinstance(page, CategoryPage):
                page.apply_spacing()
                # the spacing changed, so the column count may change too; only reflow when it really did (avoids jitter)
                if page._current_columns() != page._last_columns:
                    page.rebuild_grid()
        save_config()

    def _on_theme_changed(self, name):
        """Picking a theme in the combo re-skins and stores it immediately, so a UI only change is not lost on restart"""
        if not name:
            return
        CONFIG["主题"] = name
        QApplication.instance().setStyleSheet(build_stylesheet())
        save_config()

    def _apply_all(self):
        """Write the window size, icon spacing and autostart into the config and apply them at once"""
        # window size
        CONFIG["宽"] = int(self.width_input.value())
        CONFIG["高"] = int(self.height_input.value())
        self.main_window.resize(CONFIG["宽"], CONFIG["高"])

        # icon spacing (the slider already applied and stored it live, confirm once more here)
        self._on_spacing_changed(self.spacing_slider.value())
        self.main_window.refresh_all()

        # sound switch (a global config entry, effective at once, no restart)
        CONFIG["音效"] = self.sound_check.isChecked()

        # classification / edge reveal (both are config entries, effective at once)
        CONFIG["自动分类"] = self.auto_type_check.isChecked()
        CONFIG["边缘唤出"] = self.edge_check.isChecked()

        # desktop double click: the global mouse hook is installed / removed right here, no restart needed
        CONFIG["双击唤出"] = self.dc_check.isChecked()
        self.main_window.set_desktop_hook(CONFIG["双击唤出"])

        # tidy desktop: the desktop auto sort switch (the scanner reads it every 5 s, enabling it starts work at once)
        CONFIG["桌面自动收纳"] = self.autosort_check.isChecked()

        # re-skin: when the theme changed, push the whole stylesheet again, effective at once
        new_theme = self.theme_combo.currentText()
        if new_theme != CONFIG.get("主题", "深色"):
            CONFIG["主题"] = new_theme
            QApplication.instance().setStyleSheet(build_stylesheet())
        self.main_window.refresh_all()  # changes such as the stacking order show up in the grid immediately

        # autostart (writes the registry)
        autostart = self.autostart_check.isChecked()
        CONFIG["开机自启"] = autostart
        if not set_autostart(autostart):
            # writing the registry failed (rare): warn, but never block saving
            QMessageBox.warning(self, "开机自启",
                                "注册表写入失败，开机自启可能没设上。\n"
                                "可以打开「任务管理器 → 启动」手动管理。")

        save_config()
        return True

    def _confirm(self):
        """OK button: apply first and close only when that succeeded"""
        if self._apply_all():
            self.accept()

    def _reset_all(self):
        """Reset everything to the defaults"""
        self.width_input.setValue(DEFAULT_WIDTH)
        self.height_input.setValue(DEFAULT_HEIGHT)
        self.spacing_slider.setValue(DEFAULT_SPACING)
        # autostart is off by default
        self.autostart_check.setChecked(False)
        # sound feedback is on by default
        self.sound_check.setChecked(True)
        # classification/appearance defaults: auto classify on, edge reveal on, dark theme
        self.auto_type_check.setChecked(True)
        self.edge_check.setChecked(True)
        self.dc_check.setChecked(True)
        self.theme_combo.setCurrentText("深色")
        # tidy desktop is off by default (it touches the user desktop, so the user has to enable it)
        self.autosort_check.setChecked(False)
        self._apply_all()


# ---------------- Tray ----------------

class TrayIcon(QSystemTrayIcon):
    def __init__(self, main_window):
        super().__init__(make_app_icon(), main_window)
        self.main_window = main_window
        self.setToolTip("桌面收纳盒")
        menu = QMenu()
        action_show = QAction("显示 / 隐藏收纳盒", menu)
        action_show.triggered.connect(main_window.toggle)
        action_settings = QAction("设置…", menu)
        action_settings.triggered.connect(self.open_settings)
        action_quit = QAction("退出", menu)
        action_quit.triggered.connect(QApplication.quit)
        menu.addAction(action_show)
        menu.addSeparator()
        menu.addAction(action_settings)
        menu.addSeparator()
        action_sponsor = QAction("☕ 赞助开发…", menu)
        action_sponsor.triggered.connect(self.show_support)  # slot name must be ASCII!
        menu.addAction(action_sponsor)
        action_about = QAction("ℹ️ 关于此插件…", menu)
        action_about.triggered.connect(self.show_about)  # slot name must be ASCII!
        menu.addAction(action_about)
        menu.addSeparator()
        menu.addAction(action_quit)
        self.setContextMenu(menu)
        self.activated.connect(self._on_activated)
        self.show()

    def _on_activated(self, reason):
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self.main_window.toggle()

    def open_settings(self):
        """Tray menu Settings: make the main window visible first (its title bar holds the settings button),
            then reuse _show_settings of the main window (it handles top most and transparency inheritance correctly)."""
        if not self.main_window.isVisible():
            self.main_window.popup()
        # call the settings dialog method of the main window, no second implementation is needed here
        self.main_window._show_settings()

    def show_about(self):
        """Tray menu About: show only the program name, version, developer and contact mail.
            Note: the first argument of about must be a QWidget or None - passing the tray object
            (QSystemTrayIcon is not a widget) made the click fail silently without any dialog."""
        QMessageBox.about(None, "关于 桌面收纳盒",
            f"<b>桌面收纳盒</b><br>版本：{VERSION}<br>"
            "开发者：Lexinm-Code（GitHub）<br>"
            "联系邮箱：326495489@qq.com")

    def show_support(self):
        """Tray menu Sponsor: show a dialog with the WeChat and Alipay QR code images.
            The images live in the assets folder, fixed names wechat.png and alipay.png.
            A missing image shows a friendly hint instead of crashing."""
        dlg = SponsorDialog()
        dlg.exec_()


# ---------------- Sponsor dialog ----------------

class SponsorDialog(QDialog):
    """Dialog opened by the tray menu entry Sponsor.
        Shows the two QR code images (WeChat + Alipay) with a thank you text.
        The image paths are relative to the assets folder: wechat.png and alipay.png."""

    def __init__(self):
        super().__init__(None)
        self.setWindowFlags(Qt.Dialog | Qt.Window)
        self.setWindowTitle("☕ 支持开发")
        self.setMinimumWidth(480)
        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(20, 20, 20, 16)

        # top title
        title = QLabel("❤️ 感谢您的支持！")
        title.setStyleSheet("font-size: 13pt; font-weight: 700; color: #ff7a8a; background: transparent;")
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        # top description
        description = QLabel(
            "这个小工具从构思到上线，敲了几千行代码，<br>"
            "踩了无数坑才稳定下来。<br>"
            "如果它帮到了您，<b>一杯咖啡</b>就是对我最大的鼓励~"
        )
        description.setStyleSheet("font-size: 9.5pt; color: #c9d1e0; background: transparent;")
        description.setWordWrap(True)
        description.setAlignment(Qt.AlignCenter)
        layout.addWidget(description)

        # QR code area
        layout.addSpacing(4)
        qr_row = QHBoxLayout()
        qr_row.setSpacing(16)

        # WeChat
        wechat_column = QVBoxLayout()
        wechat_column.setSpacing(6)
        wechat_label = QLabel("💬 微信")
        wechat_label.setStyleSheet("font-weight: 600; color: #07C160; background: transparent; font-size: 10pt;")
        wechat_label.setAlignment(Qt.AlignCenter)
        wechat_column.addWidget(wechat_label)
        wechat_image = self._load_qr_image("wechat.png")
        wechat_column.addWidget(wechat_image, alignment=Qt.AlignCenter)
        qr_row.addLayout(wechat_column)

        # Alipay
        alipay_column = QVBoxLayout()
        alipay_column.setSpacing(6)
        alipay_label = QLabel("🔵 支付宝")
        alipay_label.setStyleSheet("font-weight: 600; color: #1677FF; background: transparent; font-size: 10pt;")
        alipay_label.setAlignment(Qt.AlignCenter)
        alipay_column.addWidget(alipay_label)
        alipay_image = self._load_qr_image("alipay.png")
        alipay_column.addWidget(alipay_image, alignment=Qt.AlignCenter)
        qr_row.addLayout(alipay_column)

        layout.addLayout(qr_row)

        # bottom slogan
        layout.addSpacing(4)
        slogan = QLabel("— 本软件永久免费，赞助纯属自愿 —")
        slogan.setStyleSheet("color: #6a7386; font-size: 8.5pt; background: transparent;")
        slogan.setAlignment(Qt.AlignCenter)
        layout.addWidget(slogan)

        # close button
        button_row = QHBoxLayout()
        button_row.addStretch()
        close_button = QPushButton("好的，谢谢")
        close_button.setFixedWidth(120)
        close_button.clicked.connect(self.accept)
        button_row.addWidget(close_button)
        layout.addLayout(button_row)

    def _load_qr_image(self, file_name):
        """Load a QR code image from assets/.
            When frozen it looks next to the exe in assets/, then _internal/assets/, then the old flat root;
            in development it looks in the project root assets/. Nothing found -> a placeholder hint is shown."""
        image_path = resource_path(file_name)
        if os.path.exists(image_path):
            pix = QPixmap(image_path)
            if not pix.isNull():
                # scale proportionally, at most 180x180
                pix = pix.scaled(180, 180, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                lbl = QLabel()
                lbl.setPixmap(pix)
                lbl.setStyleSheet(
                    "background: #fff; border-radius: 8px; padding: 4px;"
                    "border: 1px solid #3a3f4e;"
                )
                return lbl
        # image missing -> show a placeholder hint
        placeholder = QLabel(f"（{file_name} 未找到）")
        placeholder.setStyleSheet(
            "background: #22242c; color: #8d97ab; border: 1px dashed #444; "
            "border-radius: 6px; padding: 20px; font-size: 8pt;"
        )
        placeholder.setFixedSize(180, 180)
        placeholder.setAlignment(Qt.AlignCenter)
        return placeholder


# ---------------- Styles ----------------

# ---------------- Styles (theme skins) ----------------
# the stylesheet is a template plus color variables: @@colorname@@ placeholders are replaced by build_stylesheet() using the theme config.
# changing the theme in Settings reloads the QApplication stylesheet, so the whole UI re-skins at once.

THEME_COLORS = {
    "深色": {
        "根背景": "rgba(30,32,40,244)", "根边框": "rgba(255,255,255,30)",
        "标题文字": "#eef1f7", "提示文字": "#8d97ab", "弱文字": "#9aa4b8",
        "按钮文字": "#c9d0dd", "按钮背景": "rgba(255,255,255,22)", "按钮悬停": "rgba(255,255,255,40)",
        "强调色": "#4f8cff", "强调底": "rgba(79,140,255,70)", "强调微底": "rgba(79,140,255,30)",
        "图标文字": "#e5e9f2", "图标悬停": "rgba(255,255,255,28)",
        "新建底": "rgba(255,255,255,10)", "新建边框": "rgba(255,255,255,45)",
        "标签底": "rgba(255,255,255,10)", "标签悬停": "rgba(255,255,255,18)",
        "栈底": "rgba(255,255,255,8)", "滚动条": "rgba(255,255,255,70)",
        "弹层底": "#2b2e37", "弹层字": "#e6e9f0", "弹层边框": "rgba(255,255,255,35)",
        "输入底": "#22242c", "输入边框": "rgba(255,255,255,40)",
        "对话框按钮": "#3a3f4c", "分隔线": "rgba(255,255,255,28)", "反白": "#ffffff",
    },
    "浅色": {
        "根背景": "rgba(244,246,251,244)", "根边框": "rgba(0,0,0,30)",
        "标题文字": "#1f2430", "提示文字": "#6a7386", "弱文字": "#5a6275",
        "按钮文字": "#3a4152", "按钮背景": "rgba(0,0,0,14)", "按钮悬停": "rgba(0,0,0,28)",
        "强调色": "#2f6fe4", "强调底": "rgba(47,111,228,45)", "强调微底": "rgba(47,111,228,20)",
        "图标文字": "#262b36", "图标悬停": "rgba(0,0,0,20)",
        "新建底": "rgba(0,0,0,6)", "新建边框": "rgba(0,0,0,40)",
        "标签底": "rgba(0,0,0,8)", "标签悬停": "rgba(0,0,0,16)",
        "栈底": "rgba(0,0,0,6)", "滚动条": "rgba(0,0,0,45)",
        "弹层底": "#f2f5fa", "弹层字": "#232837", "弹层边框": "rgba(0,0,0,30)",
        "输入底": "#ffffff", "输入边框": "rgba(0,0,0,30)",
        "对话框按钮": "#dde3ee", "分隔线": "rgba(0,0,0,20)", "反白": "#ffffff",
    },
    "玻璃": {
        "根背景": "rgba(24,28,40,150)", "根边框": "rgba(255,255,255,70)",
        "标题文字": "#f4f7ff", "提示文字": "#c2cbdc", "弱文字": "#c8d2e4",
        "按钮文字": "#e2e8f4", "按钮背景": "rgba(255,255,255,34)", "按钮悬停": "rgba(255,255,255,58)",
        "强调色": "#57a0ff", "强调底": "rgba(87,160,255,80)", "强调微底": "rgba(87,160,255,40)",
        "图标文字": "#eef2fa", "图标悬停": "rgba(255,255,255,40)",
        "新建底": "rgba(255,255,255,16)", "新建边框": "rgba(255,255,255,70)",
        "标签底": "rgba(255,255,255,16)", "标签悬停": "rgba(255,255,255,28)",
        "栈底": "rgba(255,255,255,14)", "滚动条": "rgba(255,255,255,90)",
        "弹层底": "#262b38", "弹层字": "#eef2fa", "弹层边框": "rgba(255,255,255,50)",
        "输入底": "rgba(255,255,255,30)", "输入边框": "rgba(255,255,255,60)",
        "对话框按钮": "#3b4150", "分隔线": "rgba(255,255,255,40)", "反白": "#ffffff",
    },
    "青墨": {
        "根背景": "rgba(20,38,36,242)", "根边框": "rgba(120,220,200,40)",
        "标题文字": "#e6f7f1", "提示文字": "#8fb4ab", "弱文字": "#9fc3b8",
        "按钮文字": "#cfe8e0", "按钮背景": "rgba(140,230,210,24)", "按钮悬停": "rgba(140,230,210,44)",
        "强调色": "#2fbf9f", "强调底": "rgba(47,191,159,80)", "强调微底": "rgba(47,191,159,36)",
        "图标文字": "#e8f5ef", "图标悬停": "rgba(140,230,210,30)",
        "新建底": "rgba(140,230,210,12)", "新建边框": "rgba(140,230,210,45)",
        "标签底": "rgba(140,230,210,12)", "标签悬停": "rgba(140,230,210,22)",
        "栈底": "rgba(140,230,210,10)", "滚动条": "rgba(160,240,220,70)",
        "弹层底": "#1d3532", "弹层字": "#e6f2ee", "弹层边框": "rgba(140,230,210,40)",
        "输入底": "#162926", "输入边框": "rgba(140,230,210,45)",
        "对话框按钮": "#2c4a45", "分隔线": "rgba(140,230,210,28)", "反白": "#ffffff",
    },
    "暖沙": {
        "根背景": "rgba(250,243,232,244)", "根边框": "rgba(160,120,60,40)",
        "标题文字": "#3d2f1e", "提示文字": "#94806a", "弱文字": "#8a7458",
        "按钮文字": "#5a4630", "按钮背景": "rgba(150,110,60,16)", "按钮悬停": "rgba(150,110,60,32)",
        "强调色": "#c47b2c", "强调底": "rgba(196,123,44,45)", "强调微底": "rgba(196,123,44,22)",
        "图标文字": "#40332a", "图标悬停": "rgba(150,110,60,22)",
        "新建底": "rgba(150,110,60,10)", "新建边框": "rgba(150,110,60,40)",
        "标签底": "rgba(150,110,60,10)", "标签悬停": "rgba(150,110,60,20)",
        "栈底": "rgba(150,110,60,8)", "滚动条": "rgba(150,110,60,50)",
        "弹层底": "#faf3e8", "弹层字": "#3d2f1e", "弹层边框": "rgba(150,110,60,40)",
        "输入底": "#ffffff", "输入边框": "rgba(150,110,60,45)",
        "对话框按钮": "#eadfce", "分隔线": "rgba(150,110,60,26)", "反白": "#ffffff",
    },
}


def parse_style_color(text, fallback):
    """Turn the color strings used inside STYLE_TEMPLATE (#rrggbb / rgb(r,g,b) / rgba(r,g,b,a)) into a QColor,
        so widgets that paint themselves keep the same colors as the stylesheet."""
    try:
        value = str(text).strip()
        match = re.match(r"rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*(?:,\s*([\d.]+)\s*)?\)$", value)
        if match:
            red, green, blue = (int(float(match.group(i))) for i in (1, 2, 3))
            alpha = int(float(match.group(4))) if match.group(4) is not None else 255
            return QColor(red, green, blue, max(0, min(255, alpha)))
        color = QColor(value)  # #rrggbb and #aarrggbb go through QColor directly
        if color.isValid():
            return color
    except Exception:
        pass
    return QColor(fallback)


def theme_color(key, fallback="#e5e9f2"):
    """Read one color of the active theme (the same keys THEME_COLORS and STYLE_TEMPLATE use)"""
    palette = THEME_COLORS.get(CONFIG.get("主题", "深色"), THEME_COLORS["深色"])
    return parse_style_color(palette.get(key, fallback), fallback)


STYLE_TEMPLATE = """
QWidget { font-family: "Microsoft YaHei UI"; }
#根窗口 { background: @@根背景@@; border: 1px solid @@根边框@@; border-radius: 14px; }
#标题文字 { color: @@标题文字@@; font-size: 11pt; font-weight: 600; background: transparent; }
#提示文字 { color: @@提示文字@@; font-size: 8pt; background: transparent; }
QToolButton#固定钮, QToolButton#关闭钮 {
    color: @@按钮文字@@; background: @@按钮背景@@; border: none;
    border-radius: 6px; padding: 3px 8px; font-size: 9pt;
}
QToolButton#固定钮:hover, QToolButton#关闭钮:hover { background: @@按钮悬停@@; }
QToolButton#固定钮:checked { background: @@强调色@@; color: @@反白@@; }
/* sponsor button: discreet, colorful on hover */
QToolButton#赞助钮 {
    color: @@提示文字@@; background: transparent; border: none;
    border-radius: 6px; padding: 2px 4px; font-size: 10pt;
}
QToolButton#赞助钮:hover { color: #ff7a8a; background: @@按钮背景@@; }
QToolButton#盒内图标 {
    background: transparent; border: none; border-radius: 8px;
    color: @@图标文字@@; font-size: 8pt; padding: 3px 1px;
}
QToolButton#盒内图标:hover { background: @@图标悬停@@; }
/* the + New button: same size as the category buttons below, a dashed border says you can add one here */
QToolButton#新建分类 {
    color: @@弱文字@@; background: @@新建底@@; border: 1px dashed @@新建边框@@;
    border-radius: 8px; padding: 5px 10px; font-size: 9pt; text-align: left;
}
QToolButton#新建分类:hover { color: @@反白@@; border-color: @@强调色@@; background: @@强调微底@@; }
QWidget#类型侧栏 { background: transparent; }
QToolButton#类型侧栏钮 {
    color: @@弱文字@@; background: @@标签底@@; border: none;
    border-radius: 8px; padding: 5px 10px; font-size: 9pt;
}
QToolButton#类型侧栏钮:hover { color: @@标题文字@@; background: @@标签悬停@@; }
QToolButton#类型侧栏钮:checked {
    color: @@反白@@; background: @@强调底@@; border-left: 2px solid @@强调色@@;
}
QStackedWidget#分类页面栈 { background: @@栈底@@; border-radius: 10px; }
QScrollArea { border: none; background: transparent; }
QScrollArea > QWidget > QWidget { background: transparent; }
QScrollBar:vertical { background: transparent; width: 6px; margin: 2px 1px; }
QScrollBar::handle:vertical { background: @@滚动条@@; border-radius: 3px; min-height: 30px; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: none; border: none; height: 0; width: 0; }
/* search box */
QLineEdit#搜索框 {
    background: @@输入底@@; color: @@图标文字@@; border: 1px solid @@输入边框@@;
    border-radius: 8px; padding: 4px 8px; font-size: 9pt;
}
QLineEdit#搜索框:focus { border-color: @@强调色@@; }
QMenu { background: @@弹层底@@; color: @@弹层字@@; border: 1px solid @@弹层边框@@; border-radius: 8px; padding: 4px; }
QMenu::item { padding: 6px 20px; border-radius: 6px; }
QMenu::item:selected { background: @@强调色@@; color: @@反白@@; }
QMenu::separator { height: 1px; background: @@分隔线@@; margin: 4px 8px; }
QMessageBox, QInputDialog, QDialog { background: @@弹层底@@; color: @@弹层字@@; }
QMessageBox QLabel, QInputDialog QLabel, QDialog QLabel { color: @@弹层字@@; background: transparent; }
QMessageBox QPushButton, QInputDialog QPushButton, QDialog QPushButton, QMessageBox QCheckBox, QDialog QCheckBox {
    background: @@对话框按钮@@; color: @@弹层字@@; border: none; border-radius: 6px; padding: 5px 16px;
}
QMessageBox QPushButton:hover, QInputDialog QPushButton:hover, QDialog QPushButton:hover { background: @@强调色@@; }
QCheckBox { color: @@弹层字@@; background: transparent; spacing: 6px; }
QKeySequenceEdit { background: @@输入底@@; color: @@弹层字@@; border: 1px solid @@输入边框@@; border-radius: 6px; padding: 4px; }
QSpinBox { background: @@输入底@@; color: @@弹层字@@; border: 1px solid @@输入边框@@; border-radius: 6px; padding: 3px 6px; }
QSpinBox::up-button, QSpinBox::down-button { width: 18px; background: @@对话框按钮@@; border: none; }
QSpinBox::up-button:hover, QSpinBox::down-button:hover { background: @@强调色@@; }
QComboBox { background: @@输入底@@; color: @@弹层字@@; border: 1px solid @@输入边框@@; border-radius: 6px; padding: 4px 8px; }
QComboBox::drop-down { border: none; width: 22px; }
QComboBox QAbstractItemView { background: @@弹层底@@; color: @@弹层字@@; selection-background-color: @@强调色@@; border: 1px solid @@弹层边框@@; }
QInputDialog QLineEdit { background: @@输入底@@; color: @@弹层字@@; border: 1px solid @@输入边框@@; border-radius: 6px; padding: 4px; }
QSlider::groove:horizontal { height: 6px; background: @@输入底@@; border: 1px solid @@输入边框@@; border-radius: 3px; }
QSlider::sub-page:horizontal { background: @@强调色@@; border: 1px solid @@输入边框@@; border-radius: 3px; }
QSlider::handle:horizontal { width: 14px; height: 14px; margin: -6px 0; border-radius: 8px; background: @@弹层底@@; border: 2px solid @@强调色@@; }
QSlider::handle:horizontal:hover { background: @@强调色@@; }
QSlider::handle:horizontal:pressed { background: @@强调色@@; }
"""


def build_stylesheet():
    """Build the final stylesheet for the configured theme; an unknown theme name falls back to dark"""
    colors = THEME_COLORS.get(CONFIG.get("主题", "深色"), THEME_COLORS["深色"])
    style = STYLE_TEMPLATE
    for key, value in colors.items():
        style = style.replace("@@" + key + "@@", value)
    return style


# ---------------- Entry point ----------------

def main():
    write_startup_log("进入 main()")
    # --- DPI awareness: must be declared before any window is created ---
    # make this process use physical pixel coordinates. Otherwise, with display scaling (e.g. 125%),
    # the coordinates reported by the mouse hook and the ones used for window checks disagree and double click to show starts missing
    # SetProcessDPIAware was verified with a diagnostic script (it uses the single machine wide scaling level)
    ctypes.windll.user32.SetProcessDPIAware()
    write_startup_log("DPI 感知声明完成")

    # let Qt scale the UI by DPI: crisp on high DPI screens, normal size
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)

    app = QApplication(sys.argv)
    write_startup_log("Qt 主程序对象创建完成")
    app.setQuitOnLastWindowClosed(False)
    app.setWindowIcon(make_app_icon())

    # prevent a second launch: check whether the pid stored in the lock file is still alive (see acquire_lock)
    if not acquire_lock():
        # a box is already running (the x button only hides it, the process stays in the tray, so it is not closed)
        write_startup_log("锁文件里的进程还活着，确认已有实例在运行，本次启动退出")
        QMessageBox.information(None, "桌面收纳盒", "收纳盒已经在运行了（看右下角托盘，双击它就能唤出）")
        return
    write_startup_log("抢到单实例锁（之前的残留死锁会被自动接管）")

    first_run = not os.path.exists(CONFIG_FILE)
    load_config()
    # the stylesheet must be applied after loading the config: otherwise startup uses the default dark theme of an empty config
    # and the stored theme (light/glass/ink/sand) never applies, which looks like the skin is lost after a restart
    app.setStyleSheet(build_stylesheet())

    # autostart self repair: when a registry entry exists, rewrite it with the real current path on every launch.
    # 1) the old command was "cmd.exe /c start bat", which flashed a console at login - cleaned up right here;
    # 2) switching between the dev script and the exe, or moving the program folder, leaves a stale Run value that is corrected too.
    if is_autostart_enabled():
        set_autostart(True)

    main_window = OrganizerWindow()
    tray = TrayIcon(main_window)
    main_window.tray = tray  # desktop auto sort pops a tray balloon after collecting files
    write_startup_log("主窗口和托盘图标创建完成")

    # global mouse hook: double clicking empty desktop space shows the box (the callback crosses back through a signal)
    main_window.set_desktop_hook(bool(CONFIG.get("双击唤出", True)))
    hook = main_window.desktop_hook
    # the hook installs in its own thread, wait up to 1 s for the result and log it
    if hook is not None:
        for _ in range(20):
            if hook.install_state is not None:
                break
            time.sleep(0.05)
        if hook.install_state:
            write_startup_log("确认：鼠标钩子安装成功，双击桌面功能可用")
        else:
            write_startup_log("警告：鼠标钩子安装失败，双击桌面将无反应（详见上面的错误码）")
    else:
        write_startup_log("双击桌面唤出已在设置里关闭，本次不安装鼠标钩子")

    write_startup_log("主窗口和托盘图标创建完成")

    # the mouse hook installs itself in desktop_hook.py; double clicking empty desktop space shows the box

    def _on_quit():  # cleanup on exit
        try:
            if main_window.desktop_hook is not None:
                main_window.desktop_hook.stop()
        except Exception:
            pass
        release_lock()  # drop our own lock so the next launch is not mistaken for a second instance

    app.aboutToQuit.connect(_on_quit)

    write_startup_log("进入事件循环（托盘图标此刻应该可见）")

    # once started, delete the startup log after 5 s (it only exists to diagnose "it does not open",
    # it is useless in normal runs and clutters the folder). Failing to delete it is fine, never break the program.
    QTimer.singleShot(5000, lambda: (os.remove(_STARTUP_LOG_PATH) if os.path.exists(_STARTUP_LOG_PATH) else None))

    if first_run:
        save_config()
        main_window.popup()
        tray.showMessage("桌面收纳盒",
                         "双击桌面空白处唤出；右上角图钉可固定窗口",
                         QSystemTrayIcon.Information, 5000)

    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
