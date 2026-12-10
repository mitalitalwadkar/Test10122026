#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 SYSTEM WATCH DOG  -  Computer Activity Tracker
================================================================================
 A 100% offline desktop application that:
   * tracks the active window / program and the time spent on each one
   * watches Documents / Desktop / Downloads for file activity
   * writes a timestamped log file
   * produces a Text report and a Word (.docx) report
   * runs quietly in the system tray

 Everything is stored locally in:   <your home folder>/ActivityTracker/
 NOTHING is ever sent over the network. (The only network use is the one-time
 "pip install" of missing libraries on first run.)

 Run:   python System_Watch_Dog.py

 Code layout
   1. Dependency installation   (auto "pip install" of missing libraries)
   2. Configuration settings
   3. Helper functions          (duration formatting, folder opening)
   4. Active-window detection   (Windows / macOS / Linux)
   5. File monitoring           (watchdog + filtering rules)
   6. Activity tracking engine  (timer, statistics, logging)
   7. Report generation         (.txt and .docx)
   8. PyQt5 graphical interface (window, tables, tray icon)
   9. Entry point
================================================================================
"""

# ==============================================================================
# 1. DEPENDENCY INSTALLATION
# ------------------------------------------------------------------------------
# Runs BEFORE any third-party import. For every required library we try to
# import it; if that fails we call "python -m pip install <package>" using the
# same interpreter that is running this script.
# ==============================================================================
import importlib
import subprocess
import sys

# (import name, pip package name, required?)
REQUIRED_PACKAGES = [
    ("PyQt5", "PyQt5", True),            # graphical interface
    ("psutil", "psutil", True),          # process names for windows
    ("watchdog", "watchdog", True),      # file-system events
    ("docx", "python-docx", True),       # Word report
]
# Optional extras (failure is not fatal)
if sys.platform.startswith("win"):
    # Lets us read the address-bar URL of Chrome / Edge / Firefox / Brave.
    REQUIRED_PACKAGES.append(("uiautomation", "uiautomation", False))


def _pip_install(package):
    """Install one package with pip. Returns True on success."""
    attempts = [
        [sys.executable, "-m", "pip", "install", package],
        [sys.executable, "-m", "pip", "install", "--user", package],
        [sys.executable, "-m", "pip", "install", "--break-system-packages", package],
    ]
    for cmd in attempts:
        try:
            if subprocess.call(cmd) == 0:
                return True
        except Exception:
            pass
    return False


def ensure_dependencies():
    """Check every required library and auto-install the missing ones."""
    for import_name, pip_name, required in REQUIRED_PACKAGES:
        try:
            importlib.import_module(import_name)
        except ImportError:
            print("[System Watch Dog] Missing library '%s' - installing..." % pip_name)
            ok = _pip_install(pip_name)
            importlib.invalidate_caches()
            if ok:
                print("[System Watch Dog] Installed %s" % pip_name)
            elif required:
                print("[System Watch Dog] ERROR: could not install %s. "
                      "Install it manually:  pip install %s" % (pip_name, pip_name))
                sys.exit(1)
            else:
                print("[System Watch Dog] Optional library %s not installed "
                      "(some features disabled)." % pip_name)


ensure_dependencies()

# ------------------------------------------------------------------------------
# Standard + third-party imports (safe now that dependencies are present)
# ------------------------------------------------------------------------------
import os
import re
import time
import threading
import subprocess as sp
from datetime import datetime
from pathlib import Path

import psutil
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

from PyQt5.QtCore import Qt, QObject, QTimer, pyqtSignal
from PyQt5.QtGui import QIcon, QPixmap, QPainter, QColor, QFont
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QLabel, QTableWidget, QTableWidgetItem, QHeaderView, QPlainTextEdit,
    QGroupBox, QSystemTrayIcon, QMenu, QAction, QAbstractItemView, QSplitter,
    QMessageBox,
)

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ==============================================================================
# 2. CONFIGURATION SETTINGS
# ==============================================================================
APP_TITLE = "Computer Activity Tracker"
HOME = Path.home()

# All logs and reports live here (local only).
DATA_DIR = HOME / "ActivityTracker"

# How often (milliseconds) the active window is sampled. 1 second is light on
# CPU and accurate enough for usage statistics.
POLL_INTERVAL_MS = 1000
# How often the GUI tables refresh.
UI_REFRESH_MS = 1000

# Folders to watch. Only folders that exist are used. OneDrive-redirected
# folders are included because Windows often moves Documents/Desktop there.
WATCH_FOLDER_CANDIDATES = [
    HOME / "Documents", HOME / "Desktop", HOME / "Downloads",
    HOME / "OneDrive" / "Documents", HOME / "OneDrive" / "Desktop",
]

# --- File filtering rules -----------------------------------------------------
# Any path containing one of these folder names is ignored.
IGNORED_DIR_NAMES = {
    "appdata", "temp", "tmp", "cache", ".cache", "caches", "__pycache__",
    "node_modules", ".git", ".svn", ".idea", ".vscode", "venv", ".venv",
    "$recycle.bin", "system volume information", "windows", "winsxs",
    "programdata", "library", "activitytracker", "recovery", ".trash",
}
# Files with these extensions are temporary / system files.
IGNORED_EXTENSIONS = {
    ".tmp", ".temp", ".crdownload", ".part", ".partial", ".download",
    ".swp", ".swo", ".lock", ".lnk", ".ini", ".sys", ".dll", ".bak",
    ".ds_store", ".db-journal", ".thumbs",
}
# Exact file names to ignore.
IGNORED_FILE_NAMES = {"desktop.ini", "thumbs.db", "ntuser.dat", ".ds_store"}

# --- Window filtering rules ---------------------------------------------------
# System processes / shell components that are not "meaningful user programs".
IGNORED_PROCESSES = {
    "svchost", "csrss", "dwm", "winlogon", "services", "lsass", "smss",
    "fontdrvhost", "sihost", "ctfmon", "searchhost", "searchui", "searchapp",
    "shellexperiencehost", "startmenuexperiencehost", "lockapp", "textinputhost",
    "runtimebroker", "taskhostw", "dllhost", "conhost", "systemsettingsbroker",
    "securityhealthsystray", "widgets", "loginwindow", "windowserver",
    "dock", "systemuiserver", "controlcenter", "notificationcenter",
}
IGNORED_TITLES = {"", "program manager", "task switching", "task view",
                  "windows default lock screen", "start", "search",
                  "new notification", "system tray overflow window."}

# Track this program's own window? (False = ignore our own GUI)
TRACK_OWN_WINDOW = False

# Friendly names for common programs (process name -> display name).
FRIENDLY_NAMES = {
    "chrome": "Google Chrome", "msedge": "Microsoft Edge", "firefox": "Mozilla Firefox",
    "brave": "Brave Browser", "opera": "Opera", "vivaldi": "Vivaldi",
    "excel": "Microsoft Excel", "winword": "Microsoft Word",
    "powerpnt": "Microsoft PowerPoint", "outlook": "Microsoft Outlook",
    "onenote": "Microsoft OneNote", "code": "Visual Studio Code",
    "explorer": "File Explorer", "notepad": "Notepad", "teams": "Microsoft Teams",
    "acrord32": "Adobe Acrobat Reader", "acrobat": "Adobe Acrobat",
    "tally": "Tally", "tallyprime": "TallyPrime", "whatsapp": "WhatsApp",
    "zoom": "Zoom", "spotify": "Spotify", "vlc": "VLC Media Player",
    "python": "Python", "pythonw": "Python", "cmd": "Command Prompt",
    "powershell": "PowerShell", "windowsterminal": "Windows Terminal",
}
BROWSER_PROCESSES = {"chrome", "msedge", "firefox", "brave", "opera", "vivaldi"}


# ==============================================================================
# 3. HELPER FUNCTIONS
# ==============================================================================
def now_str():
    """Current time as 'YYYY-MM-DD HH:MM:SS' (used in every log entry)."""
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def fmt_duration(seconds):
    """Human readable duration: 45s, 5m 12s, 1h 02m 05s."""
    seconds = int(round(seconds))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return "%dh %02dm %02ds" % (h, m, s)
    if m:
        return "%dm %02ds" % (m, s)
    return "%ds" % s


def open_folder(path):
    """Open a folder in the operating system's file manager."""
    path = str(path)
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa
        elif sys.platform == "darwin":
            sp.Popen(["open", path])
        else:
            sp.Popen(["xdg-open", path])
    except Exception:
        pass


# ==============================================================================
# 4. ACTIVE-WINDOW DETECTION
# ------------------------------------------------------------------------------
# HOW PROGRAM TRACKING WORKS
#   Every second the engine asks the OS "which window has the focus?".
#   Windows : user32.GetForegroundWindow -> window title + process id (ctypes),
#             psutil turns the process id into the program name.
#   macOS   : AppleScript (System Events) returns app name + front window title.
#   Linux   : xdotool returns window title + pid (needs xdotool installed).
#   The result is {app, title, pid, hwnd}. System components are filtered out.
#   For browsers, a background thread reads the address bar (Windows only,
#   through the 'uiautomation' library) so the visited URL can be recorded.
#   Office programs (Excel/Word/...) already show the open file name in the
#   window title, e.g. "Budget.xlsx - Excel", so no extra work is needed.
# ==============================================================================
def _clean_app_name(proc_name):
    base = proc_name.lower()
    if base.endswith(".exe"):
        base = base[:-4]
    return base


def _friendly(base):
    return FRIENDLY_NAMES.get(base, base[:1].upper() + base[1:] if base else "Unknown")


def get_active_window():
    """Return dict(app, base, title, pid, hwnd) for the focused window, or None."""
    try:
        if sys.platform.startswith("win"):
            return _active_window_windows()
        if sys.platform == "darwin":
            return _active_window_mac()
        return _active_window_linux()
    except Exception:
        return None


def _active_window_windows():
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return None
    length = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buf, length + 1)
    title = buf.value.strip()
    pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    try:
        proc_name = psutil.Process(pid.value).name()
    except Exception:
        return None
    base = _clean_app_name(proc_name)
    # Modern (UWP) apps are hosted by ApplicationFrameHost; use the title as name.
    if base == "applicationframehost" and title:
        return {"app": title, "base": base, "title": title,
                "pid": pid.value, "hwnd": int(hwnd)}
    return {"app": _friendly(base), "base": base, "title": title,
            "pid": pid.value, "hwnd": int(hwnd)}


def _active_window_mac():
    script = ('tell application "System Events"\n'
              'set p to first application process whose frontmost is true\n'
              'set n to name of p\n'
              'try\nset t to name of front window of p\non error\nset t to ""\nend try\n'
              'return n & "|||" & t\nend tell')
    out = sp.check_output(["osascript", "-e", script], timeout=2).decode().strip()
    name, _, title = out.partition("|||")
    base = name.lower()
    return {"app": FRIENDLY_NAMES.get(base, name), "base": base, "title": title.strip(),
            "pid": 0, "hwnd": 0}


def _active_window_linux():
    title = sp.check_output(["xdotool", "getactivewindow", "getwindowname"],
                            timeout=2, stderr=sp.DEVNULL).decode().strip()
    pid = int(sp.check_output(["xdotool", "getactivewindow", "getwindowpid"],
                              timeout=2, stderr=sp.DEVNULL).decode().strip())
    base = _clean_app_name(psutil.Process(pid).name())
    return {"app": _friendly(base), "base": base, "title": title, "pid": pid, "hwnd": 0}


def is_meaningful(win):
    """Filter out system processes and shell windows (ignored in statistics)."""
    if not win:
        return False
    if win["base"] in IGNORED_PROCESSES:
        return False
    if win["title"].lower() in IGNORED_TITLES and win["base"] != "explorer":
        return False
    if win["title"].lower() in IGNORED_TITLES and win["base"] == "explorer":
        return False   # desktop / taskbar focus, not a File Explorer window
    if not TRACK_OWN_WINDOW and win["pid"] == os.getpid():
        return False
    return True


def read_browser_url(hwnd, base):
    """Best-effort: read the URL from the browser address bar (Windows only)."""
    if not sys.platform.startswith("win"):
        return ""
    try:
        import uiautomation as auto
        with auto.UIAutomationInitializerInThread():
            window = auto.ControlFromHandle(hwnd)
            for name in ("Address and search bar", "Search or enter address",
                         "Address bar"):
                edit = window.EditControl(Name=name, searchDepth=14)
                if edit.Exists(0, 0):
                    return edit.GetValuePattern().Value or ""
    except Exception:
        pass
    return ""


# ==============================================================================
# 5. FILE MONITORING
# ------------------------------------------------------------------------------
# HOW FILE MONITORING WORKS
#   The 'watchdog' library asks the operating system to notify us whenever a
#   file or folder changes inside the watched folders (recursively). Each
#   notification is run through should_ignore(); surviving events are passed
#   to the engine as (action, path). Four actions are recorded:
#   created, modified, deleted, moved (a rename is a move).
#   Events arrive on a watchdog thread; a Qt signal hands them safely to the
#   GUI thread so the interface never freezes.
# ==============================================================================
def should_ignore(path, root=None):
    """Return True if the path is a system/temp/hidden file or lives in an
    ignored (temp / cache / OS) folder. Only the part of the path BELOW the
    watched folder (root) is checked for ignored folder names."""
    p = Path(path)
    name = p.name
    if not name:
        return True
    # Hidden files or names starting with a special character (. ~ $ # etc.)
    if not name[0].isalnum():
        return True
    if name.lower() in IGNORED_FILE_NAMES:
        return True
    if p.suffix.lower() in IGNORED_EXTENSIONS:
        return True
    # Any parent folder that is temp / cache / OS / hidden?
    parts = p.parts[:-1]
    if root:
        try:
            parts = p.relative_to(root).parts[:-1]
        except ValueError:
            pass
    for part in parts:
        low = part.lower()
        if low in IGNORED_DIR_NAMES:
            return True
        if low.startswith(".") and len(low) > 1:
            return True
    return False


class _FileHandler(FileSystemEventHandler):
    """Translates raw watchdog events into filtered (action, path) callbacks."""

    def __init__(self, emit, root):
        super().__init__()
        self._emit = emit
        self._root = root
        self._recent = {}          # (action, path) -> last time, for de-duplication

    def _send(self, action, path):
        key = (action, path)
        now = time.monotonic()
        if now - self._recent.get(key, 0) < 1.0:     # same event within 1s = noise
            return
        self._recent[key] = now
        if len(self._recent) > 2000:
            self._recent.clear()
        self._emit(action, path)

    def _bad(self, path):
        return should_ignore(path, self._root)

    def on_created(self, event):
        if not self._bad(event.src_path):
            self._send("created", event.src_path)

    def on_modified(self, event):
        # Folder "modified" events are just noise; only report files.
        if not event.is_directory and not self._bad(event.src_path):
            self._send("modified", event.src_path)

    def on_deleted(self, event):
        if not self._bad(event.src_path):
            self._send("deleted", event.src_path)

    def on_moved(self, event):
        src_bad, dst_bad = self._bad(event.src_path), self._bad(event.dest_path)
        if dst_bad:
            return
        if src_bad:
            # temp file renamed to the real name = an application "Save"
            self._send("modified", event.dest_path)
        else:
            self._send("moved", "%s  ->  %s" % (event.src_path, event.dest_path))


class FileMonitor:
    """Owns the watchdog Observer."""

    def __init__(self, emit):
        self._emit = emit
        self._observer = None
        self.folders = []

    def start(self):
        self.folders = [str(p) for p in WATCH_FOLDER_CANDIDATES if p.exists()]
        self._observer = Observer()
        for folder in self.folders:
            try:
                handler = _FileHandler(self._emit, folder)
                self._observer.schedule(handler, folder, recursive=True)
            except Exception:
                pass
        self._observer.daemon = True
        self._observer.start()

    def stop(self):
        if self._observer:
            try:
                self._observer.stop()
                self._observer.join(timeout=2)
            except Exception:
                pass
            self._observer = None


# ==============================================================================
# 6. ACTIVITY TRACKING ENGINE
# ------------------------------------------------------------------------------
# HOW USAGE STATISTICS ARE CALCULATED
#   A QTimer fires every POLL_INTERVAL_MS. On each tick:
#     1. dt = time since previous tick (monotonic clock, immune to clock changes)
#     2. dt is ADDED to the program (and window title) that was active
#     3. the active window is read again; if the program/title changed, the
#        finished segment is logged ("PROGRAM USAGE") and the change is logged
#        ("WINDOW CHANGE"), and the new window becomes the current segment.
#   Total tracked time = sum of all program totals, so
#       percentage = program_total / total_tracked_time * 100
#   Ignored (system) windows add no time to anything.
# ==============================================================================
class ActivityLogger:
    """Writes timestamped lines to ActivityTracker/activity_log_<stamp>.log"""

    def __init__(self):
        self.path = None
        self._fh = None

    def open_new(self):
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.path = DATA_DIR / ("activity_log_%s.log" % stamp)
        self._fh = open(self.path, "a", encoding="utf-8", buffering=1)

    def write(self, category, message):
        line = "[%s] %-14s %s" % (now_str(), category, message)
        if self._fh:
            try:
                self._fh.write(line + "\n")
            except Exception:
                pass
        return line

    def close(self):
        if self._fh:
            try:
                self._fh.close()
            except Exception:
                pass
            self._fh = None


class ActivityEngine(QObject):
    log_line = pyqtSignal(str)                 # text for the live log panel
    window_changed = pyqtSignal(str, str)      # app, title
    file_event_added = pyqtSignal(str, str, str)   # time, action, path
    tracking_changed = pyqtSignal(bool)
    _file_raw = pyqtSignal(str, str)           # thread-safe bridge from watchdog

    def __init__(self):
        super().__init__()
        self.logger = ActivityLogger()
        self.tracking = False
        self.start_time = None
        self.end_time = None
        self.usage = {}            # app -> {"total": sec, "titles": {title: sec}}
        self.file_events = []      # (time, action, path)
        self._current = None       # (app, title) currently in focus
        self._current_win = None
        self._segment_start = 0.0  # monotonic time current segment began
        self._last_tick = 0.0
        self._url_cache = {}       # (app, title) -> url
        self._url_pending = set()
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._tick)
        self._monitor = FileMonitor(lambda a, p: self._file_raw.emit(a, p))
        self._file_raw.connect(self._on_file_event)

    # ---- helpers ------------------------------------------------------------
    def _log(self, category, message):
        self.log_line.emit(self.logger.write(category, message))

    # ---- start / stop -------------------------------------------------------
    def start(self):
        if self.tracking:
            return
        self.usage.clear()
        self.file_events.clear()
        self._url_cache.clear()
        self._current = None
        self.start_time = datetime.now()
        self.end_time = None
        self.logger.open_new()
        self.tracking = True
        self._monitor.start()
        self._last_tick = time.monotonic()
        self._timer.start(POLL_INTERVAL_MS)
        self._log("TRACKING", "Tracking STARTED")
        self._log("TRACKING", "Watching folders: %s" % ", ".join(self._monitor.folders))
        self.tracking_changed.emit(True)

    def stop(self):
        if not self.tracking:
            return
        self._tick()                         # book the last partial second
        self._close_segment("tracking stopped")
        self._timer.stop()
        self._monitor.stop()
        self.tracking = False
        self.end_time = datetime.now()
        self._log("TRACKING", "Tracking STOPPED")
        self.logger.close()
        self.tracking_changed.emit(False)

    # ---- the heart of the tracker --------------------------------------------
    def _tick(self):
        now = time.monotonic()
        dt = now - self._last_tick
        self._last_tick = now

        # 1) credit elapsed time to whatever was active until now
        if self._current:
            app, title = self._current
            entry = self.usage.setdefault(app, {"total": 0.0, "titles": {}})
            entry["total"] += dt
            shown = self._display_title(app, title)
            entry["titles"][shown] = entry["titles"].get(shown, 0.0) + dt

        # 2) look at the window that is active now
        win = get_active_window()
        if win and is_meaningful(win):
            key = (win["app"], win["title"])
            if key != self._current:
                self._close_segment("switched window")
                self._current = key
                self._current_win = win
                self._segment_start = now
                self._log("WINDOW CHANGE", "%s | %s" % key)
                self.window_changed.emit(*key)
            self._maybe_fetch_url(win)
        else:
            if self._current:
                self._close_segment("no meaningful window")
                self._current = None
                self.window_changed.emit("(none)", "")

    def _close_segment(self, reason):
        """Log how long the previous window was used (program usage event)."""
        if self._current:
            secs = time.monotonic() - self._segment_start
            app, title = self._current
            self._log("PROGRAM USAGE", "%s used for %s | %s"
                      % (app, fmt_duration(secs), self._display_title(app, title)))

    def _display_title(self, app, title):
        url = self._url_cache.get((app, title), "")
        return "%s  <%s>" % (title, url) if url else title

    def _maybe_fetch_url(self, win):
        """Read browser URL in a background thread (UI automation can be slow)."""
        if win["base"] not in BROWSER_PROCESSES or not win["hwnd"]:
            return
        key = (win["app"], win["title"])
        if key in self._url_cache or key in self._url_pending:
            return
        self._url_pending.add(key)

        def work():
            url = read_browser_url(win["hwnd"], win["base"])
            self._url_cache[key] = url
            self._url_pending.discard(key)
            if url:
                self._log_threadsafe("BROWSER URL", "%s -> %s" % (win["title"], url))

        threading.Thread(target=work, daemon=True).start()

    def _log_threadsafe(self, category, message):
        # signals are thread-safe; file write is a single line so it is fine
        self._log(category, message)

    # ---- file events -----------------------------------------------------------
    def _on_file_event(self, action, path):
        if not self.tracking:
            return
        ts = now_str()
        self.file_events.append((ts, action, path))
        self._log("FILE " + action.upper(), path)
        self.file_event_added.emit(ts, action, path)

    # ---- statistics ----------------------------------------------------------
    def total_tracked(self):
        return sum(v["total"] for v in self.usage.values())

    def summary(self):
        """List of dicts sorted by highest usage:
        {app, seconds, percent, duration, titles:[(title, secs), ...]}"""
        total = self.total_tracked() or 1e-9
        rows = []
        for app, v in self.usage.items():
            titles = sorted(v["titles"].items(), key=lambda kv: kv[1], reverse=True)
            rows.append({"app": app, "seconds": v["total"],
                         "percent": v["total"] / total * 100.0,
                         "duration": fmt_duration(v["total"]), "titles": titles})
        rows.sort(key=lambda r: r["seconds"], reverse=True)
        return rows

    def snapshot(self):
        """Everything a report needs, frozen at this moment."""
        end = self.end_time or datetime.now()
        start = self.start_time or end
        return {"start": start, "end": end,
                "duration_seconds": (end - start).total_seconds(),
                "tracked_seconds": self.total_tracked(),
                "usage": self.summary(),
                "file_events": list(self.file_events),
                "log_path": str(self.logger.path) if self.logger.path else ""}


# ==============================================================================
# 7. REPORT GENERATION
# ------------------------------------------------------------------------------
# Both reports are produced from the same snapshot() dictionary and saved in
# the ActivityTracker folder with a timestamped file name.
#   Text report : plain .txt  - times, usage summary, file activity list
#   Word report : .docx via python-docx - summary table, usage table with
#                 visual bars (block characters sized by percentage), per-
#                 program window titles, and a file activity table.
# ==============================================================================
BAR_WIDTH = 20


def usage_bar(percent):
    filled = int(round(percent / 100.0 * BAR_WIDTH))
    return "█" * filled + "░" * (BAR_WIDTH - filled)


def _stamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def generate_text_report(snap):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    path = DATA_DIR / ("activity_report_%s.txt" % _stamp())
    L = []
    L.append("=" * 78)
    L.append("COMPUTER ACTIVITY REPORT  (System Watch Dog)")
    L.append("=" * 78)
    L.append("Tracking start time : %s" % snap["start"].strftime("%Y-%m-%d %H:%M:%S"))
    L.append("Tracking end time   : %s" % snap["end"].strftime("%Y-%m-%d %H:%M:%S"))
    L.append("Total duration      : %s" % fmt_duration(snap["duration_seconds"]))
    L.append("Tracked app time    : %s" % fmt_duration(snap["tracked_seconds"]))
    L.append("")
    L.append("PROGRAM USAGE SUMMARY (highest usage first)")
    L.append("-" * 78)
    if not snap["usage"]:
        L.append("  No program usage recorded.")
    for r in snap["usage"]:
        L.append("%-32s %12s %7.1f%%  %s" % (r["app"][:32], r["duration"],
                                             r["percent"], usage_bar(r["percent"])))
        for title, secs in r["titles"][:10]:
            L.append("      - %s  (%s)" % (title[:100], fmt_duration(secs)))
    L.append("")
    L.append("FILE ACTIVITY (%d events)" % len(snap["file_events"]))
    L.append("-" * 78)
    if not snap["file_events"]:
        L.append("  No file activity recorded.")
    for ts, action, p in snap["file_events"]:
        L.append("[%s] %-9s %s" % (ts, action.upper(), p))
    L.append("")
    if snap["log_path"]:
        L.append("Log file: %s" % snap["log_path"])
    path.write_text("\n".join(L), encoding="utf-8")
    return path


def _shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _header_row(table, headers):
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(text)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade(cell, "185E8C")


def generate_word_report(snap):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    path = DATA_DIR / ("activity_report_%s.docx" % _stamp())
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    title = doc.add_heading("Computer Activity Report", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph("Generated by System Watch Dog (offline, local data only)")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # --- Session summary -------------------------------------------------------
    doc.add_heading("Session Summary", level=1)
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for k, v in [
        ("Tracking start", snap["start"].strftime("%d %b %Y, %H:%M:%S")),
        ("Tracking end", snap["end"].strftime("%d %b %Y, %H:%M:%S")),
        ("Total duration", fmt_duration(snap["duration_seconds"])),
        ("Time in tracked programs", fmt_duration(snap["tracked_seconds"])),
        ("Programs used", str(len(snap["usage"]))),
        ("File events", str(len(snap["file_events"]))),
    ]:
        row = t.add_row().cells
        row[0].text = k
        row[0].paragraphs[0].runs[0].bold = True
        _shade(row[0], "E8F1F8")
        row[1].text = v

    # --- Program usage with visual bars -----------------------------------------
    doc.add_heading("Program Usage Statistics", level=1)
    if snap["usage"]:
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        _header_row(t, ["Program", "Time", "Share", "Usage indicator"])
        for r in snap["usage"]:
            c = t.add_row().cells
            c[0].text = r["app"]
            c[1].text = r["duration"]
            c[2].text = "%.1f%%" % r["percent"]
            c[3].text = ""
            run = c[3].paragraphs[0].add_run(usage_bar(r["percent"]))
            run.font.color.rgb = RGBColor(0x18, 0x5E, 0x8C)
            run.font.size = Pt(9)
        doc.add_heading("Windows / Pages Used per Program", level=2)
        for r in snap["usage"]:
            p = doc.add_paragraph()
            p.add_run("%s  (%s)" % (r["app"], r["duration"])).bold = True
            for ttl, secs in r["titles"][:10]:
                doc.add_paragraph("%s  -  %s" % (ttl, fmt_duration(secs)),
                                  style="List Bullet")
    else:
        doc.add_paragraph("No program usage was recorded.")

    # --- File activity -----------------------------------------------------------
    doc.add_heading("File Activity Log", level=1)
    if snap["file_events"]:
        t = doc.add_table(rows=1, cols=3)
        t.style = "Table Grid"
        _header_row(t, ["Time", "Action", "Path"])
        for ts, action, p in snap["file_events"]:
            c = t.add_row().cells
            c[0].text = ts
            c[1].text = action.capitalize()
            c[2].text = p
            for cell in c:
                for par in cell.paragraphs:
                    for run in par.runs:
                        run.font.size = Pt(9)
    else:
        doc.add_paragraph("No file activity was recorded.")

    doc.save(str(path))
    return path


def generate_reports(snap):
    """Create both reports; returns (txt_path, docx_path)."""
    return generate_text_report(snap), generate_word_report(snap)


# ==============================================================================
# 8. PyQt5 GRAPHICAL INTERFACE
# ==============================================================================
def make_app_icon():
    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor("#185E8C"))
    p.setPen(Qt.NoPen)
    p.drawEllipse(4, 4, 56, 56)
    p.setBrush(QColor("white"))
    p.drawEllipse(20, 20, 24, 24)
    p.setBrush(QColor("#185E8C"))
    p.drawEllipse(28, 28, 8, 8)
    p.end()
    return QIcon(pm)


class MainWindow(QMainWindow):
    def __init__(self, engine):
        super().__init__()
        self.engine = engine
        self.setWindowTitle(APP_TITLE)
        self.setWindowIcon(make_app_icon())
        self.resize(1100, 780)
        self._quitting = False
        self._build_ui()
        self._build_tray()

        engine.log_line.connect(self._append_log)
        engine.window_changed.connect(self._on_window_changed)
        engine.file_event_added.connect(self._add_file_row)
        engine.tracking_changed.connect(self._on_tracking_changed)

        self._ui_timer = QTimer(self)
        self._ui_timer.timeout.connect(self._refresh_usage)
        self._ui_timer.start(UI_REFRESH_MS)
        self._on_tracking_changed(False)

    # ---- layout ---------------------------------------------------------------
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        # top row: buttons + status
        top = QHBoxLayout()
        self.btn_start = QPushButton("Start Tracking")
        self.btn_stop = QPushButton("Stop Tracking")
        self.btn_report = QPushButton("Generate Reports")
        self.btn_folder = QPushButton("Open Log Folder")
        for b in (self.btn_start, self.btn_stop, self.btn_report, self.btn_folder):
            b.setMinimumHeight(34)
            top.addWidget(b)
        top.addStretch(1)
        self.lbl_status = QLabel()
        f = QFont()
        f.setBold(True)
        f.setPointSize(11)
        self.lbl_status.setFont(f)
        top.addWidget(self.lbl_status)
        root.addLayout(top)

        self.btn_start.clicked.connect(self.engine.start)
        self.btn_stop.clicked.connect(self._stop_and_report)
        self.btn_report.clicked.connect(self._generate_reports)
        self.btn_folder.clicked.connect(lambda: (DATA_DIR.mkdir(parents=True, exist_ok=True),
                                                 open_folder(DATA_DIR)))

        # live active window
        box = QGroupBox("Currently active")
        bl = QVBoxLayout(box)
        self.lbl_active = QLabel("Program: -")
        self.lbl_title = QLabel("Window: -")
        self.lbl_title.setWordWrap(True)
        bl.addWidget(self.lbl_active)
        bl.addWidget(self.lbl_title)
        root.addWidget(box)

        # tables
        split = QSplitter(Qt.Vertical)

        g1 = QGroupBox("Program usage statistics")
        l1 = QVBoxLayout(g1)
        self.tbl_usage = QTableWidget(0, 4)
        self.tbl_usage.setHorizontalHeaderLabels(["Program", "Time spent", "% of total",
                                                  "Window titles used (hover for list)"])
        self._style_table(self.tbl_usage, stretch_col=3)
        l1.addWidget(self.tbl_usage)
        split.addWidget(g1)

        g2 = QGroupBox("File activity")
        l2 = QVBoxLayout(g2)
        self.tbl_files = QTableWidget(0, 3)
        self.tbl_files.setHorizontalHeaderLabels(["Time", "Action", "Path"])
        self._style_table(self.tbl_files, stretch_col=2)
        l2.addWidget(self.tbl_files)
        split.addWidget(g2)

        g3 = QGroupBox("Live log")
        l3 = QVBoxLayout(g3)
        self.txt_log = QPlainTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(2000)       # keeps memory small
        self.txt_log.setStyleSheet("font-family: Consolas, monospace; font-size: 9pt;")
        l3.addWidget(self.txt_log)
        split.addWidget(g3)

        split.setSizes([260, 220, 200])
        root.addWidget(split, 1)

    @staticmethod
    def _style_table(tbl, stretch_col):
        tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
        tbl.setAlternatingRowColors(True)
        tbl.verticalHeader().setVisible(False)
        hdr = tbl.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(stretch_col, QHeaderView.Stretch)

    # ---- system tray --------------------------------------------------------------
    def _build_tray(self):
        self.tray = None
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return
        self.tray = QSystemTrayIcon(make_app_icon(), self)
        self.tray.setToolTip("System Watch Dog")
        menu = QMenu()
        a_show = QAction("Show window", self)
        a_start = QAction("Start tracking", self)
        a_stop = QAction("Stop tracking", self)
        a_quit = QAction("Quit", self)
        a_show.triggered.connect(self._restore)
        a_start.triggered.connect(self.engine.start)
        a_stop.triggered.connect(self._stop_and_report)
        a_quit.triggered.connect(self._quit)
        for a in (a_show, a_start, a_stop):
            menu.addAction(a)
        menu.addSeparator()
        menu.addAction(a_quit)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(self._tray_activated)
        self.tray.show()

    def _tray_activated(self, reason):
        if reason == QSystemTrayIcon.DoubleClick:       # double click restores window
            self._restore()

    def _restore(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    # ---- slots ------------------------------------------------------------------
    def _on_tracking_changed(self, active):
        if active:
            self.lbl_status.setText("●  TRACKING ACTIVE")
            self.lbl_status.setStyleSheet("color: #1a9c3c;")
        else:
            self.lbl_status.setText("●  TRACKING STOPPED")
            self.lbl_status.setStyleSheet("color: #c0392b;")
            self.lbl_active.setText("Program: -")
            self.lbl_title.setText("Window: -")
        self.btn_start.setEnabled(not active)
        self.btn_stop.setEnabled(active)
        if self.tray:
            self.tray.setToolTip("System Watch Dog - %s" %
                                 ("tracking" if active else "stopped"))

    def _on_window_changed(self, app, title):
        self.lbl_active.setText("Program: %s" % app)
        self.lbl_title.setText("Window: %s" % (title or "-"))

    def _append_log(self, line):
        self.txt_log.appendPlainText(line)

    def _add_file_row(self, ts, action, path):
        tbl = self.tbl_files
        row = tbl.rowCount()
        tbl.insertRow(row)
        for col, text in enumerate((ts, action.capitalize(), path)):
            tbl.setItem(row, col, QTableWidgetItem(text))
        if row > 5000:                       # keep the table light
            tbl.removeRow(0)
        tbl.scrollToBottom()

    def _refresh_usage(self):
        """Repaint the usage table from the engine's running statistics."""
        rows = self.engine.summary()
        tbl = self.tbl_usage
        tbl.setRowCount(len(rows))
        for i, r in enumerate(rows):
            top_titles = [t for t, _ in r["titles"][:10]]
            first = top_titles[0] if top_titles else ""
            summary = "%s%s" % (first, "  (+%d more)" % (len(r["titles"]) - 1)
                                if len(r["titles"]) > 1 else "")
            cells = (r["app"], r["duration"], "%.1f%%" % r["percent"], summary)
            for c, text in enumerate(cells):
                item = QTableWidgetItem(text)
                if c == 3:
                    item.setToolTip("\n".join(top_titles))
                tbl.setItem(i, c, item)

    def _generate_reports(self):
        if self.engine.start_time is None:
            QMessageBox.information(self, APP_TITLE, "Nothing to report yet - start tracking first.")
            return
        txt, docx = generate_reports(self.engine.snapshot())
        self._append_log("[%s] REPORT         Saved %s and %s" % (now_str(), txt.name, docx.name))
        if self.tray:
            self.tray.showMessage(APP_TITLE, "Reports saved in %s" % DATA_DIR,
                                  QSystemTrayIcon.Information, 4000)

    def _stop_and_report(self):
        if self.engine.tracking:
            self.engine.stop()
            self._generate_reports()          # reports are created automatically on stop

    # ---- closing / minimise-to-tray --------------------------------------------
    def closeEvent(self, event):
        if not self._quitting and self.engine.tracking and self.tray:
            event.ignore()
            self.hide()                       # keep tracking in the background
            self.tray.showMessage(APP_TITLE, "Still tracking in the background. "
                                  "Double-click the tray icon to reopen.",
                                  QSystemTrayIcon.Information, 3000)
            return
        self._quit()
        event.accept()

    def _quit(self):
        self._quitting = True
        if self.engine.tracking:
            self._stop_and_report()
        if self.tray:
            self.tray.hide()
        QApplication.quit()


# ==============================================================================
# 9. ENTRY POINT
# ==============================================================================
def main():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)      # tray keeps the app alive
    engine = ActivityEngine()
    window = MainWindow(engine)
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
