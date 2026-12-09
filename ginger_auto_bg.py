"""
GingerBitmapPro Task Puller  (v1.0.0)
-------------------------------------
Pulls tasks for one or more Ginger IDs, tracks the time per task and exports reports.

How it works (per ID):
  1. Switches Ginger's own "Toogle Auto Download" on through Windows UI Automation, so the Ginger
     window does not have to come to the front (a classic Ctrl+D / "Yes" retry mode is the fallback).
  2. When Ginger's "Downloading" window appears the task is pulled: you get an alert and, in team
     mode, the other IDs pause.
  3. The task timer starts when the download window closes and stops at Ginger's exact "Submiting"
     window; the pullers then resume.

Needs Windows 10/11 and Python 3.8+ with:   pip install pywinauto      (not needed for the .exe)
Hotkeys (changeable in Settings): Start all Ctrl+Alt+G, Stop all Ctrl+Alt+S, Tracker Ctrl+Alt+T.
Task timing + counts are saved to ginger_history.json; "Export Excel" makes a report.
"""

import ctypes
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import ttk, messagebox
from tkinter import font as tkfont
from ctypes import wintypes

IS_WINDOWS = sys.platform.startswith("win")
APP_VERSION = "1.0.0"
# Where feedback e-mails go. Put the team's address here (e.g. "team@example.com").
# Leave it empty to only save the feedback file for the user to send manually.
FEEDBACK_EMAIL = ""
VK_CONTROL, VK_MENU, VK_SPACE, VK_RETURN = 0x11, 0x12, 0x20, 0x0D
KEYEVENTF_KEYUP = 0x0002
SW_RESTORE = 9


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


CONFIG_PATH = os.path.join(app_dir(), "ginger_ids.json")


# --------------------------------------------------------------------------
# Idle detection: seconds since the USER last touched the mouse / keyboard.
# Windows also counts keys injected by this tool as "input", so the tool
# records its own bursts and ignores them.
# --------------------------------------------------------------------------
class LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("dwTime", wintypes.DWORD)]


class IdleMonitor:
    MASK = 0xFFFFFFFF
    PAD_BEFORE, PAD_AFTER = 100, 400      # ms of tolerance around our own bursts

    def __init__(self, get_tick=None, get_last_input=None):
        if get_tick is None:
            k32 = ctypes.WinDLL("kernel32")
            u32 = ctypes.WinDLL("user32")
            k32.GetTickCount.restype = wintypes.DWORD

            def get_tick():
                return k32.GetTickCount()

            def get_last_input():
                info = LASTINPUTINFO()
                info.cbSize = ctypes.sizeof(info)
                return info.dwTime if u32.GetLastInputInfo(ctypes.byref(info)) else None
        self.tick, self._last = get_tick, get_last_input
        self.mu = threading.Lock()
        self.own = []                 # (start_tick, end_tick) of our injected input
        self.user_tick = None         # last tick we believe came from the user

    def mark_own(self, start, end):
        with self.mu:
            self.own = (self.own + [(start, end)])[-30:]

    def _is_own(self, li):
        for s, e in self.own:
            d = (li - s) & self.MASK
            if d >= 0x80000000:
                d -= 0x100000000
            if -self.PAD_BEFORE <= d <= ((e - s) & self.MASK) + self.PAD_AFTER:
                return True
        return False

    def idle_seconds(self):
        li = self._last()
        if li is None:
            return 1e9
        with self.mu:
            if not self._is_own(li):
                self.user_tick = li
            ut = self.user_tick
        if ut is None:
            return 1e9                # no user input seen at all
        return ((self.tick() - ut) & self.MASK) / 1000.0


# --------------------------------------------------------------------------
# Windows layer
# --------------------------------------------------------------------------
class WinBackend:
    def __init__(self):
        self.user32 = ctypes.WinDLL("user32", use_last_error=True)
        u = self.user32
        self.EnumProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        u.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        u.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        u.SetForegroundWindow.argtypes = [wintypes.HWND]
        u.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
        u.IsWindowVisible.argtypes = [wintypes.HWND]
        u.IsIconic.argtypes = [wintypes.HWND]
        u.GetForegroundWindow.restype = wintypes.HWND
        self.idle = IdleMonitor()

    def list_windows(self):
        out = []

        def cb(hwnd, _):
            if self.user32.IsWindowVisible(hwnd):
                buf = ctypes.create_unicode_buffer(512)
                self.user32.GetWindowTextW(hwnd, buf, 512)
                if buf.value:
                    pid = wintypes.DWORD()
                    self.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                    out.append((hwnd, buf.value, pid.value))
            return True

        self.user32.EnumWindows(self.EnumProc(cb), 0)
        return out

    def foreground(self):
        return self.user32.GetForegroundWindow()

    def focus(self, hwnd):
        if self.user32.IsIconic(hwnd):
            self.user32.ShowWindow(hwnd, SW_RESTORE)
        t0 = self.idle.tick()
        self.user32.keybd_event(VK_MENU, 0, 0, 0)  # Alt tap lets focus switch succeed
        self.user32.keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, 0)
        self.idle.mark_own(t0, self.idle.tick())
        self.user32.SetForegroundWindow(hwnd)
        time.sleep(0.15)

    def _tap(self, vk, ctrl=False):
        t0 = self.idle.tick()
        try:
            self._tap_inner(vk, ctrl)
        finally:
            self.idle.mark_own(t0, self.idle.tick())

    def _tap_inner(self, vk, ctrl):
        k = self.user32.keybd_event
        if ctrl:
            k(VK_CONTROL, 0, 0, 0)
        k(vk, 0, 0, 0)
        time.sleep(0.03)
        k(vk, 0, KEYEVENTF_KEYUP, 0)
        if ctrl:
            k(VK_CONTROL, 0, KEYEVENTF_KEYUP, 0)

    def post_key(self, hwnd, vk):
        """Send a key press straight to a window's message queue (no focus needed)."""
        scan = self.user32.MapVirtualKeyW(vk, 0)
        self.user32.PostMessageW(hwnd, 0x0100, vk, 0x00000001 | (scan << 16))   # WM_KEYDOWN
        time.sleep(0.03)
        self.user32.PostMessageW(hwnd, 0x0101, vk, 0xC0000001 | (scan << 16))   # WM_KEYUP

    def ctrl_d(self): self._tap(ord("D"), ctrl=True)
    def space(self): self._tap(VK_SPACE)
    def enter(self): self._tap(VK_RETURN)

    def beep(self):
        """One short notification sound (like a message ping)."""
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONASTERISK)
        except Exception:
            try:
                winsound.Beep(1175, 250)
            except Exception:
                pass


# --------------------------------------------------------------------------
# UI Automation helpers.
# Ginger's "Acquire" click does not return while its modal Warning is open, so
# each ID gets its own helper PROCESS for Acquire, and one shared helper clicks
# "Yes". That way Yes is never stuck behind a waiting Acquire click.
# --------------------------------------------------------------------------
class Job:
    def __init__(self, name):
        self.name = name
        self.ev = threading.Event()
        self.ok = False
        self.val = None


def helper_main():
    """Runs inside a helper process: reads '<jobid> <cmd> <hwnd>' lines on stdin."""
    try:
        from pywinauto.controls.uiawrapper import UIAWrapper
        from pywinauto.uia_element_info import UIAElementInfo
    except Exception as e:
        print("FATAL " + repr(e), flush=True)
        return

    def find(hwnd, match):
        for c in UIAWrapper(UIAElementInfo(hwnd)).descendants():
            if c.element_info.control_type == "Button":
                n = (c.element_info.name or "").replace("&", "").strip().lower()
                if match(n):
                    return c
        return None

    cache = {}

    def click_acquire(hwnd):
        btn = cache.get(hwnd)
        if btn is None:
            btn = find(hwnd, lambda n: n.startswith("acquire new task"))
            if btn is None:
                raise RuntimeError("Acquire button not found")
            cache[hwnd] = btn
        try:
            btn.invoke()
        except Exception:
            cache.pop(hwnd, None)
            raise

    def click_yes(hwnd):
        btn = find(hwnd, lambda n: n in ("yes", "ok"))
        if btn is None:
            raise RuntimeError("Yes button not found")
        btn.invoke()

    def toggle_autodl(hwnd):
        key = ("ad", hwnd)
        btn = cache.get(key)
        if btn is None:
            btn = find(hwnd, lambda n: "autodownload" in "".join(ch for ch in n if ch.isalnum()))
            if btn is None:
                raise RuntimeError("Auto Download button not found")
            cache[key] = btn
        try:
            btn.invoke()
        except Exception:
            cache.pop(key, None)
            raise

    def describe(hwnd):
        texts, btns = [], []
        for c in UIAWrapper(UIAElementInfo(hwnd)).descendants():
            n = (c.element_info.name or "").strip()
            if not n:
                continue
            ct = c.element_info.control_type
            if ct == "Text":
                texts.append(n)
            elif ct == "Button":
                btns.append(n)
        return "TEXT=" + " / ".join(texts)[:300] + " | BUTTONS=" + ", ".join(btns)[:120]

    cmds = {"click_acquire": click_acquire, "click_yes": click_yes,
            "toggle_autodl": toggle_autodl, "describe": describe}
    print("READY", flush=True)
    while True:
        line = sys.stdin.readline()
        if not line:
            return
        try:
            jid, cmd, hwnd = line.split()
        except ValueError:
            continue
        try:
            res = cmds[cmd](int(hwnd))
            print(f"{jid} OK" + (f" {res}".replace("\n", " ") if res else ""), flush=True)
        except Exception as e:
            print(f"{jid} ERR {e!r}".replace("\n", " "), flush=True)


class UiaHelper:
    def __init__(self):
        cmd = [sys.executable]
        if not getattr(sys, "frozen", False):
            cmd.append(os.path.abspath(__file__))
        cmd.append("--uia-helper")
        self.p = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                  stderr=subprocess.DEVNULL, text=True, bufsize=1,
                                  creationflags=0x08000000 if IS_WINDOWS else 0)
        self.jobs = {}
        self.n = 0
        self.err = None
        self.ready = threading.Event()
        self.mu = threading.Lock()
        threading.Thread(target=self._read, daemon=True).start()

    def _read(self):
        try:
            for line in self.p.stdout:
                line = line.strip()
                if line == "READY":
                    self.ready.set()
                elif line.startswith("FATAL"):
                    self.err = line
                    self.ready.set()
                else:
                    jid, _, rest = line.partition(" ")
                    job = self.jobs.pop(jid, None)
                    if job:
                        job.ok = rest.startswith("OK")
                        job.val = rest
                        job.ev.set()
        except Exception:
            pass
        self.err = self.err or "helper exited"
        self.ready.set()
        for job in list(self.jobs.values()):
            job.val = "helper exited"
            job.ev.set()

    def submit(self, name, hwnd):
        job = Job(name)
        if self.err:
            job.val = self.err
            job.ev.set()
            return job
        with self.mu:
            self.n += 1
            jid = str(self.n)
            self.jobs[jid] = job
        try:
            self.p.stdin.write(f"{jid} {name} {int(hwnd)}\n")
            self.p.stdin.flush()
        except Exception as e:
            self.jobs.pop(jid, None)
            job.val = repr(e)
            job.ev.set()
        return job

    def close(self):
        try:
            self.p.kill()
        except Exception:
            pass


class UiaPool:
    def __init__(self):
        self.yes = UiaHelper()
        self.per_id = {}
        self.mu = threading.Lock()

    def start(self):
        self.yes.ready.wait(40)
        return self.yes.err if (self.yes.err or not self.yes.ready.is_set()) else None

    def submit(self, name, hwnd, key):
        if name in ("click_yes", "describe"):          # quick jobs: shared helper
            return self.yes.submit(name, hwnd)
        with self.mu:
            h = self.per_id.get(key)
            if h is None or h.err:
                h = self.per_id[key] = UiaHelper()
        h.ready.wait(40)
        return h.submit(name, hwnd)

    def release(self, key):
        """Drop an ID's helper (also frees it if Ginger is holding a click open)."""
        with self.mu:
            h = self.per_id.pop(key, None)
        if h:
            h.close()

    def close(self):
        with self.mu:
            hs = list(self.per_id.values()) + [self.yes]
            self.per_id.clear()
        for h in hs:
            h.close()


SUBMIT_TITLE = "submiting"     # Ginger's window title (sic), matched EXACTLY (case-insensitive)


def is_submit_window(title):
    return title.strip().lower() == SUBMIT_TITLE


# --------------------------------------------------------------------------
# Automation logic (one Automator per Ginger ID, all share one key_lock)
# --------------------------------------------------------------------------
class Automator:
    def __init__(self, backend, log, ginger_id, key_lock, uia=None, dialog_title="Warning",
                 busy_title="Downloading", own_pid=None, allow_kb=True, idle_secs=0, immediate=False):
        self.immediate = immediate     # first attempt ignores the idle wait (auto-resume)
        self.saw_window = False        # True when a real 'Downloading' window was seen
        self._stale_done = False
        self.allow_kb = allow_kb
        self.idle_secs = idle_secs
        self.idle = getattr(backend, "idle", None)
        self.b = backend
        self.log = log
        self.id = str(ginger_id).strip()
        self.lock = key_lock
        self.uia = uia
        self.dialog_title = dialog_title.lower()
        self.busy_title = busy_title.lower()
        self.own_pid = own_pid

    def _wait_stale(self, pid, stop):
        """After an auto-resume, a leftover 'Downloading' window of the previous task must not count."""
        if not self.immediate or self._stale_done:
            return
        self._stale_done = True
        if self.scan(pid)[1]:
            self.log("Old Downloading window still open - waiting for it to close")
            end = time.time() + 15
            while self.scan(pid)[1] and time.time() < end and not stop.is_set():
                stop.wait(0.3)

    def find_main(self):
        skip = (self.dialog_title, self.busy_title)
        for hwnd, title, pid in self.b.list_windows():
            if pid == self.own_pid or title.strip().lower() in skip:
                continue
            if self.id in title:
                return hwnd, pid
        return None

    def scan(self, pid):
        """(warning_hwnd, downloading_hwnd) of this Ginger process."""
        dlg = dl = None
        for hwnd, title, p in self.b.list_windows():
            if p != pid:
                continue
            t = title.strip().lower()
            if t == self.dialog_title:
                dlg = hwnd
            elif t == self.busy_title:
                dl = hwnd
        return dlg, dl

    def find_dialog(self, pid):
        return self.scan(pid)[0]

    def _focus(self, hwnd):
        for _ in range(3):
            self.b.focus(hwnd)
            if self.b.foreground() == hwnd:
                return True
            time.sleep(0.2)
        return False

    def has_submitting(self, pid):
        """True while Ginger shows its exact 'Submiting' window."""
        return any(p == pid and is_submit_window(t) for _, t, p in self.b.list_windows())

    def _cleanup_dialog(self):
        """When stopped/paused, don't leave a Warning dialog open in that Ginger window."""
        try:
            found = self.find_main()
            if found and self.find_dialog(found[1]):
                self._dismiss(found[1])
        except Exception:
            pass

    def _user_busy(self):
        if self.immediate:
            return False
        return bool(self.idle_secs and self.idle and self.idle.idle_seconds() < self.idle_secs)

    def _wait_idle(self, stop):
        """Block until you have been idle for idle_secs. False if stopped meanwhile."""
        if not self._user_busy():
            return True
        self.log(f"You are active - waiting until idle for {self.idle_secs:g}s")
        while not stop.is_set():
            if not self._user_busy():
                self.log("Idle - continuing")
                return True
            stop.wait(0.25)
        return False

    def _keyboard_acquire(self, main):
        """True = sent, False = could not focus, None = you became active (try later)."""
        with self.lock:
            if self._user_busy():
                return None
            if not self._focus(main):
                return False
            self.b.ctrl_d()
            return True

    def _wait_closed(self, pid, secs):
        end = time.time() + secs
        while time.time() < end:
            if self.find_dialog(pid) is None:
                return True
            time.sleep(0.05)
        return self.find_dialog(pid) is None

    def _dismiss(self, pid):
        """
        Close the 'Warning' dialog, least intrusive method first:
          1) post a Space key straight to the dialog (no focus needed)
          2) UI Automation click on Yes (separate helper process)
          3) post Enter
          4) real keyboard keys (only if 'Keyboard fallback' is on)
        """
        dlg = self.find_dialog(pid)
        if dlg is None:
            return True
        self.b.post_key(dlg, VK_SPACE)
        if self._wait_closed(pid, 0.5):
            self.log("Yes via posted Space (background)")
            return True
        if self.uia and self.find_dialog(pid):
            self.uia.submit("click_yes", dlg, self.id)
            if self._wait_closed(pid, 1.5):
                self.log("Yes clicked via UI Automation (background)")
                return True
        dlg = self.find_dialog(pid)
        if dlg is None:
            return True
        self.b.post_key(dlg, VK_RETURN)
        if self._wait_closed(pid, 0.5):
            self.log("Yes via posted Enter (background)")
            return True
        if not self.allow_kb:
            self.log("Could not close the warning in background (keyboard fallback is off)")
            return False
        self.log("Background Yes did not work, using real keyboard")
        with self.lock:
            dlg = self.find_dialog(pid)
            if dlg is None:
                return True
            if not self._focus(dlg):
                return False
            self.b.space()
            time.sleep(0.4)
            if self.find_dialog(pid) is None:
                return True
            if self._focus(self.find_dialog(pid) or dlg):
                self.b.enter()
                time.sleep(0.4)
            return self.find_dialog(pid) is None

    def run(self, stop, wait_for_warning=5.0, retry_delay=0.5, max_attempts=0):
        try:
            res = self._run(stop, wait_for_warning, retry_delay, max_attempts)
            if res[0] == "stopped":
                self._cleanup_dialog()
            return res
        finally:
            if self.uia:
                self.uia.release(self.id)   # frees a click Ginger may still hold open

    def _run(self, stop, wait_for_warning, retry_delay, max_attempts):
        """Returns (reason, attempts): downloading | stopped | max | error"""
        attempts = 0
        fails = 0
        unconfirmed = 0
        while not stop.is_set():
            found = self.find_main()
            if not found:
                self.log("ERROR: no Ginger window with this ID found")
                return "error", attempts
            main, pid = found
            if self.has_submitting(pid):               # Ginger is busy submitting: wait
                self.log("Ginger is submitting - waiting...")
                while self.has_submitting(pid) and not stop.is_set():
                    stop.wait(0.2)
                continue
            self._wait_stale(pid, stop)
            dlg, dl = self.scan(pid)
            if dl and attempts == 0:
                self.log("Already downloading. Stopped.")
                self.saw_window = True
                return "downloading", 0
            if dlg and not self._dismiss(pid):
                fails += 1
                if fails >= 10:
                    self.log("ERROR: cannot close the warning dialog")
                    return "error", attempts
                continue
            if max_attempts and attempts >= max_attempts:
                self.log(f"Reached max attempts ({max_attempts})")
                return "max", attempts

            # ---- wait for a quiet moment, then press "Acquire New Task"
            if not self._wait_idle(stop):
                break
            job = None
            if self.uia:
                job = self.uia.submit("click_acquire", main, self.id)
            else:
                kb = self._keyboard_acquire(main)
                if kb is None:
                    continue                      # you became active: wait for idle again
                if not kb:
                    fails += 1
                    if fails >= 10:
                        self.log("ERROR: cannot bring the Ginger window to front")
                        return "error", attempts
                    self.log("Could not focus window, retrying...")
                    stop.wait(1.0)
                    continue
            attempts += 1
            fails = 0
            self.immediate = False
            self.log(f"Attempt {attempts}: Acquire New Task" + (" (background)" if job else " (keyboard)"))

            # ---- watch for Warning / Downloading
            deadline = time.time() + wait_for_warning
            state = None
            while not stop.is_set():
                dlg, dl = self.scan(pid)
                if dlg:
                    state = "warn"
                    break
                if dl:
                    state = "dl"
                    break
                if job and job.ev.is_set() and not job.ok:
                    self.log(f"Background click failed ({job.val}); using keyboard")
                    job = None
                    self.uia = None            # stay on keyboard mode from now on
                    if not self.allow_kb:
                        self.log("ERROR: background click failed and keyboard fallback is off")
                        return "error", attempts
                    if not self._keyboard_acquire(main):
                        state = "retry"
                        break
                    deadline = time.time() + wait_for_warning
                if time.time() > deadline:
                    break
                time.sleep(0.05)
            if stop.is_set():
                break

            if state == "retry":
                stop.wait(1.0)
                continue
            if state == "warn":
                self.log("Warning -> clicking Yes")
                if not self._dismiss(pid):
                    fails += 1
                    if fails >= 10:
                        self.log("ERROR: could not close the warning dialog")
                        return "error", attempts
                stop.wait(retry_delay)
                continue
            if state == "dl":
                self.log("Downloading window detected. Stopped.")
                self.saw_window = True
                return "downloading", attempts

            # timed out with nothing visible
            if job and not (job.ev.is_set() and job.ok):
                unconfirmed += 1
                self.log("Click not confirmed yet, retrying...")
                if unconfirmed >= 5:
                    if not self.allow_kb:
                        self.log("ERROR: background clicking unreliable and keyboard fallback is off")
                        return "error", attempts
                    self.log("Background clicking unreliable -> switching to keyboard mode")
                    self.uia = None
                stop.wait(retry_delay)
                continue
            self.log("No warning -> task is downloading. Stopped.")
            return "downloading", attempts
        return "stopped", attempts


# --------------------------------------------------------------------------
# Pull tasks with Ginger's OWN "Toogle Auto Download" (clicked in the background)
# --------------------------------------------------------------------------
class NativeRunner(Automator):
    """
    Ginger's button state cannot be read, so the tool keeps its own record in
    ad_state[id]: True = we believe Auto Download is ON in that Ginger window.
    """
    toggle_wait = 4.0

    def __init__(self, *a, ad_state=None, stay_on=True, **kw):
        super().__init__(*a, **kw)
        self.ad_state = ad_state if ad_state is not None else {}
        self.stay_on = stay_on
        self._seen, self._desc = set(), []

    def _toggle(self, main):
        """Click Ginger's toggle once. False only if the click itself failed."""
        job = self.uia.submit("toggle_autodl", main, self.id)
        end = time.time() + self.toggle_wait
        while time.time() < end and not job.ev.is_set():
            time.sleep(0.05)
        if job.ev.is_set():
            if not job.ok:
                self.log(f"ERROR: could not click Auto Download ({job.val})")
                return False
            return True
        self.log("Auto Download click still pending (a Ginger dialog may be open) - continuing")
        return True

    def _report_windows(self, pid):
        """Log (never touch) any unexpected Ginger window, together with its text."""
        known = (self.dialog_title, self.busy_title, SUBMIT_TITLE)
        for hwnd, title, p in self.b.list_windows():
            if p != pid or hwnd in self._seen:
                continue
            if title.strip().lower() in known or self.id in title:
                continue
            self._seen.add(hwnd)
            self.log(f"Ginger window appeared: {title!r}")
            self._desc.append((self.uia.submit("describe", hwnd, self.id), title))
        for item in list(self._desc):
            job, title = item
            if job.ev.is_set():
                self._desc.remove(item)
                self.log(f"  {title!r}: {job.val}" if job.ok else f"  {title!r}: could not read ({job.val})")

    def run(self, stop, wait_for_warning=5.0, retry_delay=0.5, max_attempts=0):
        try:
            return self._native(stop)
        finally:
            if self.uia:
                self.uia.release(self.id)

    def _native(self, stop):
        """Returns (reason, attempts): downloading | stopped | error"""
        found = self.find_main()
        if not found:
            self.log("ERROR: no Ginger window with this ID found")
            return "error", 0
        main, pid = found
        if not self.uia:
            self.log("ERROR: Auto Download mode needs pywinauto (pip install pywinauto)")
            return "error", 0
        self._wait_stale(pid, stop)
        if self.scan(pid)[1]:
            self.log("Already downloading. Stopped.")
            self.saw_window = True
            return "downloading", 0
        while self.has_submitting(pid) and not stop.is_set():      # Ginger is busy submitting
            stop.wait(0.2)

        if self.ad_state.get(self.id):
            self.log("Ginger Auto Download is already ON - watching")
        else:
            if not self._toggle(main):
                return "error", 0
            self.ad_state[self.id] = True
            self.log("Ginger Auto Download turned ON (background) - waiting for a task")

        while not stop.is_set():
            found = self.find_main()
            if not found:
                self.log("ERROR: the Ginger window disappeared")
                return "error", 1
            main, pid = found
            dlg, dl = self.scan(pid)
            if dl:
                self.ad_state[self.id] = bool(self.stay_on)    # assumption, see class doc
                self.log("Downloading window detected - task pulled. Stopped.")
                self.saw_window = True
                return "downloading", 1
            if dlg:                                            # unexpected warning: close it
                self._dismiss(pid)
            self._report_windows(pid)
            stop.wait(0.2)

        # paused / stopped while still waiting for a task -> switch Auto Download OFF again
        found = self.find_main()
        if found and self.ad_state.get(self.id):
            if self._toggle(found[0]):
                self.ad_state[self.id] = False
                self.log("Ginger Auto Download turned OFF (paused)")
        return "stopped", 1


# --------------------------------------------------------------------------
# A pulled task is only "started" once its Downloading window has CLOSED.
# Also filters false pulls (no Downloading window ever seen / Warning came back).
# --------------------------------------------------------------------------
def detect_ginger_ids(wins, own_pid=None):
    """Ginger IDs of all open Ginger windows, from titles like 'ginger-2025   User:10051964(Labeler) ...'."""
    ids = []
    for hwnd, title, pid in wins:
        if pid == own_pid or "ginger" not in title.lower():
            continue
        m = re.search(r"User:\s*([A-Za-z0-9_.\-]+)", title)
        if m and m.group(1) not in ids:
            ids.append(m.group(1))
    return ids


def map_pids(wins, ids, own_pid):
    """pid -> Ginger ID, from the title of each Ginger process's main window."""
    pid2id = {}
    for hwnd, title, pid in wins:
        t = title.strip().lower()
        if pid == own_pid or is_submit_window(title) or t in ("warning", "downloading"):
            continue
        for gid in ids:
            if gid in title:
                pid2id[pid] = gid
    return pid2id


class PullMonitor:
    CONFIRM = 1.5      # seconds the Downloading window must stay gone
    NOSEE = 4.0        # seconds to wait for a Downloading window that was never seen

    def __init__(self):
        self.p = {}
        self.lock = threading.Lock()

    def add(self, gid, ts, seen):
        with self.lock:
            self.p[gid] = {"ts": ts, "seen": bool(seen), "gone": None}

    def drop(self, gid):
        with self.lock:
            return self.p.pop(gid, None) is not None

    def clear(self):
        with self.lock:
            self.p.clear()

    def poll(self, wins, ids, own_pid, now):
        """-> [("started", gid, time_download_ended) | ("false", gid, reason)]"""
        with self.lock:
            if not self.p:
                return []
            pid2id = map_pids(wins, ids, own_pid)
            mapped = set(pid2id.values())
            dl = {pid2id[p] for _, t, p in wins if p in pid2id and t.strip().lower() == "downloading"}
            warn = {pid2id[p] for _, t, p in wins if p in pid2id and t.strip().lower() == "warning"}
            ev = []
            for gid, st in list(self.p.items()):
                if gid in dl:
                    st["seen"], st["gone"] = True, None
                    continue
                if gid not in mapped:               # Ginger window not visible right now: just wait
                    st["gone"] = None
                    continue
                if not st["seen"]:
                    if now - st["ts"] >= self.NOSEE:
                        del self.p[gid]
                        ev.append(("false", gid, "no Downloading window was ever seen"))
                    continue
                if gid in warn:
                    del self.p[gid]
                    ev.append(("false", gid, "the Warning dialog came back"))
                    continue
                if st["gone"] is None:
                    st["gone"] = now
                elif now - st["gone"] >= self.CONFIRM:
                    del self.p[gid]
                    ev.append(("started", gid, st["gone"]))
            return ev


class PullWatcher(threading.Thread):
    def __init__(self, backend, monitor, get_ids, on_event, own_pid, interval=0.25):
        super().__init__(daemon=True)
        self.b, self.m, self.get_ids, self.on_event = backend, monitor, get_ids, on_event
        self.own_pid, self.interval = own_pid, interval

    def run(self):
        while True:
            try:
                if self.m.p:
                    for ev in self.m.poll(self.b.list_windows(), [i for i in self.get_ids() if i],
                                          self.own_pid, time.time()):
                        self.on_event(ev)
            except Exception:
                pass
            time.sleep(self.interval)


# --------------------------------------------------------------------------
# Watches for Ginger's exact "Submiting" window
# --------------------------------------------------------------------------
class SubmitWatcher(threading.Thread):
    def __init__(self, backend, get_ids, on_submit, own_pid, interval=0.25):
        super().__init__(daemon=True)
        self.b, self.get_ids, self.on_submit = backend, get_ids, on_submit
        self.own_pid, self.interval = own_pid, interval
        self.seen = set()

    def poll(self):
        wins = self.b.list_windows()
        ids = [i for i in self.get_ids() if i]
        pid2id = {}
        for hwnd, title, pid in wins:
            if pid == self.own_pid or is_submit_window(title) or \
                    title.strip().lower() in ("warning", "downloading"):
                continue
            for gid in ids:
                if gid in title:
                    pid2id[pid] = gid
        subs = {h: pid2id[p] for h, t, p in wins
                if is_submit_window(t) and p in pid2id}
        new = [g for h, g in subs.items() if h not in self.seen]
        self.seen = set(subs)
        for g in dict.fromkeys(new):
            self.on_submit(g)

    def run(self):
        while True:
            try:
                self.poll()
            except Exception:
                pass
            time.sleep(self.interval)


# --------------------------------------------------------------------------
# Task tracking: time per task + number of completed tasks (saved to disk)
# A task starts when Ginger's "Downloading" window shows up for an ID and is
# completed when that ID's exact "Submiting" window appears.
# --------------------------------------------------------------------------
HISTORY_PATH = os.path.join(app_dir(), "ginger_history.json")


def fmt_dur(sec):
    sec = max(0, int(round(sec)))
    return "%d:%02d:%02d" % (sec // 3600, sec % 3600 // 60, sec % 60)


class TaskTracker:
    """Task timers. A running task keeps {"start", "acc", "since"}: `acc` is the time already counted,
    `since` the start of the current counting stretch (None = timer paused, e.g. Ginger window closed)."""

    def __init__(self, path=HISTORY_PATH, clock=time.time):
        self.path, self.clock = path, clock
        self.active = {}          # ginger id -> {"start": t, "acc": seconds, "since": t | None}
        self.done = []            # {"id", "start", "end", "seconds", "paused"}
        self.pending = {}         # pulled, still downloading (not saved): id -> pull time
        self._hb = clock()
        self.load()

    # --- events
    def start(self, gid, ts=None):
        if not gid or gid in self.active:
            return False
        ts = ts if ts is not None else self.clock()
        self.active[gid] = {"start": ts, "acc": 0.0, "since": ts}
        self.save()
        return True

    def pause(self, gid, ts=None):
        st = self.active.get(gid)
        if st is None or st["since"] is None:
            return False
        ts = ts if ts is not None else self.clock()
        st["acc"] += max(0.0, ts - st["since"])
        st["since"] = None
        self.save()
        return True

    def resume(self, gid, ts=None):
        st = self.active.get(gid)
        if st is None or st["since"] is not None:
            return False
        st["since"] = ts if ts is not None else self.clock()
        self.save()
        return True

    def is_paused(self, gid):
        st = self.active.get(gid)
        return st is not None and st["since"] is None

    def complete(self, gid, ts=None):
        st = self.active.get(gid)
        if st is None:
            return None
        end = ts if ts is not None else self.clock()
        secs = self._elapsed(st, end)
        del self.active[gid]
        rec = {"id": gid, "start": st["start"], "end": end, "seconds": secs,
               "paused": max(0.0, (end - st["start"]) - secs)}
        self.done.append(rec)
        self.save()
        return rec

    def clear(self):
        self.active.clear()
        self.done.clear()
        self.pending.clear()
        self.save()

    # --- numbers
    @staticmethod
    def _elapsed(st, now):
        return st["acc"] + (max(0.0, now - st["since"]) if st["since"] is not None else 0.0)

    def elapsed(self, gid):
        st = self.active.get(gid)
        return None if st is None else self._elapsed(st, self.clock())

    def _today(self, rec):
        return time.strftime("%Y-%m-%d", time.localtime(rec["end"])) == time.strftime("%Y-%m-%d")

    def count(self, gid=None, today=False):
        return sum(1 for r in self.done
                   if (gid is None or r["id"] == gid) and (not today or self._today(r)))

    def last(self, gid):
        for r in reversed(self.done):
            if r["id"] == gid:
                return r["seconds"]
        return None

    def average(self, gid=None):
        s = [r["seconds"] for r in self.done if gid is None or r["id"] == gid]
        return sum(s) / len(s) if s else None

    # --- storage
    def save(self):
        try:
            self._hb = self.clock()
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"active": self.active, "done": self.done, "hb": self._hb}, f)
            os.replace(tmp, self.path)
        except Exception:
            pass

    def heartbeat(self, every=20.0):
        """Remember that the app was alive (so time while the app was closed is not counted)."""
        if self.clock() - self._hb >= every and self.active:
            self.save()

    def load(self):
        try:
            with open(self.path, encoding="utf-8") as f:
                d = json.load(f)
            hb = float(d.get("hb") or os.path.getmtime(self.path))
            act = {}
            for k, v in d.get("active", {}).items():
                if isinstance(v, dict):                       # current format
                    st = {"start": float(v["start"]), "acc": float(v.get("acc", 0.0)),
                          "since": None if v.get("since") is None else float(v["since"])}
                else:                                         # old format: just the start time
                    st = {"start": float(v), "acc": 0.0, "since": float(v)}
                if st["since"] is not None:                   # app was closed: count only up to the last heartbeat
                    st["acc"] += max(0.0, hb - st["since"])
                    st["since"] = None                        # resumes when the Ginger window is seen
                act[str(k)] = st
            self.active = act
            self.done = [{"id": str(r["id"]), "start": float(r["start"]), "end": float(r["end"]),
                          "seconds": float(r["seconds"]), "paused": float(r.get("paused", 0.0))}
                         for r in d.get("done", [])]
        except Exception:
            self.active, self.done = {}, []

    # --- report rows (used by the Excel export)
    def report_sheets(self):
        stamp = lambda t, f: time.strftime(f, time.localtime(t))
        tasks = [["#", "Ginger ID", "Date", "Started", "Finished", "Time spent", "Seconds",
                  "Paused (Ginger closed)"]]
        for n, r in enumerate(self.done, 1):
            tasks.append([n, r["id"], stamp(r["start"], "%Y-%m-%d"), stamp(r["start"], "%H:%M:%S"),
                          stamp(r["end"], "%H:%M:%S"), fmt_dur(r["seconds"]), round(r["seconds"], 1),
                          fmt_dur(r.get("paused", 0.0))])
        ids = sorted({r["id"] for r in self.done} | set(self.active))
        summ = [["Ginger ID", "Tasks completed", "Completed today", "Total time", "Average per task",
                 "Fastest", "Slowest", "In progress"]]
        for gid in ids:
            s = [r["seconds"] for r in self.done if r["id"] == gid]
            el = self.elapsed(gid)
            prog = "no"
            if el is not None:
                prog = "yes (%s so far%s)" % (fmt_dur(el), ", paused" if self.is_paused(gid) else "")
            summ.append([gid, len(s), self.count(gid, today=True), fmt_dur(sum(s)),
                         fmt_dur(sum(s) / len(s)) if s else "-", fmt_dur(min(s)) if s else "-",
                         fmt_dur(max(s)) if s else "-", prog])
        allt = [r["seconds"] for r in self.done]
        summ.append(["ALL IDs", len(allt), self.count(today=True), fmt_dur(sum(allt)),
                     fmt_dur(sum(allt) / len(allt)) if allt else "-", fmt_dur(min(allt)) if allt else "-",
                     fmt_dur(max(allt)) if allt else "-", ""])
        return [("Summary", summ, [14, 17, 17, 13, 17, 11, 11, 24]),
                ("Tasks", tasks, [6, 14, 12, 11, 11, 12, 10, 22])]


class WindowGuard:
    """Pauses a running task timer while its Ginger window is gone (Ginger sometimes closes by itself)
    and resumes it when the window is back. Debounced so a flicker does not count."""
    GONE = 2.0        # seconds the window must be missing before the timer pauses
    BACK = 1.0        # seconds it must be back before the timer resumes

    def __init__(self):
        self.miss, self.back = {}, {}

    def poll(self, wins, ids, running, paused, own_pid, now):
        """running / paused: ids whose timer is counting / paused.
        -> [("gone", gid, t) | ("back", gid, t)]"""
        present = set(map_pids(wins, ids, own_pid).values())
        ev = []
        for gid in list(running) + list(paused):
            if gid in present:
                self.miss.pop(gid, None)
                if gid in paused:
                    t0 = self.back.setdefault(gid, now)
                    if now - t0 >= self.BACK:
                        self.back.pop(gid, None)
                        ev.append(("back", gid, t0))
            else:
                self.back.pop(gid, None)
                if gid in running:
                    t0 = self.miss.setdefault(gid, now)
                    if now - t0 >= self.GONE:
                        self.miss.pop(gid, None)
                        ev.append(("gone", gid, t0))
        for d in (self.miss, self.back):                # forget IDs that no longer have a timer
            for gid in [g for g in d if g not in running and g not in paused]:
                del d[gid]
        return ev


class GuardWatcher(threading.Thread):
    def __init__(self, backend, guard, get_ids, get_state, on_event, own_pid, interval=0.5):
        super().__init__(daemon=True)
        self.b, self.g, self.get_ids, self.get_state = backend, guard, get_ids, get_state
        self.on_event, self.own_pid, self.interval = on_event, own_pid, interval

    def run(self):
        while True:
            try:
                running, paused = self.get_state()
                if running or paused:
                    for ev in self.g.poll(self.b.list_windows(), [i for i in self.get_ids() if i],
                                          running, paused, self.own_pid, time.time()):
                        self.on_event(ev)
            except Exception:
                pass
            time.sleep(self.interval)


def _xml(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def _col(n):
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def write_xlsx(path, sheets):
    """Minimal .xlsx writer (no extra packages). sheets = [(name, rows, col_widths)]; row 0 = header."""
    import zipfile
    parts = {}
    parts["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                  for i in range(1, len(sheets) + 1)) + '</Types>')
    parts["_rels/.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    parts["xl/workbook.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join(f'<sheet name="{_xml(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _, _) in enumerate(sheets, 1))
        + '</sheets></workbook>')
    parts["xl/_rels/workbook.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                  for i in range(1, len(sheets) + 1))
        + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>')
    parts["xl/styles.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF4C6EF5"/><bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>')
    for i, (name, rows, widths) in enumerate(sheets, 1):
        x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
             'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>']
        for c, w in enumerate(widths):
            x.append(f'<col min="{c + 1}" max="{c + 1}" width="{w}" customWidth="1"/>')
        x.append('</cols><sheetData>')
        for r, row in enumerate(rows, 1):
            x.append(f'<row r="{r}">')
            for c, v in enumerate(row):
                ref, st = f"{_col(c)}{r}", (' s="1"' if r == 1 else "")
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    x.append(f'<c r="{ref}"{st}><v>{v}</v></c>')
                else:
                    x.append(f'<c r="{ref}"{st} t="inlineStr"><is><t>{_xml(v)}</t></is></c>')
            x.append('</row>')
        x.append('</sheetData></worksheet>')
        parts[f"xl/worksheets/sheet{i}.xml"] = "".join(x)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


# --------------------------------------------------------------------------
# Global hotkeys (work while any other app is in front)
# --------------------------------------------------------------------------
HK_STOP, HK_START, HK_TRACKER = 1, 2, 3
HK_DEFAULTS = {HK_START: "Ctrl+Alt+G", HK_STOP: "Ctrl+Alt+S", HK_TRACKER: "Ctrl+Alt+T"}
_MODS = {"ctrl": 0x2, "control": 0x2, "alt": 0x1, "shift": 0x4, "win": 0x8}
_NAMED = {"space": 0x20, "enter": 0x0D, "esc": 0x1B, "tab": 0x09, "home": 0x24, "end": 0x23,
          "insert": 0x2D, "delete": 0x2E, "pageup": 0x21, "pagedown": 0x22}


def parse_hotkey(text):
    """'Ctrl+Alt+S' -> (modifiers, vk), or None when invalid. A modifier is required."""
    mods, vk = 0, None
    for part in [p.strip().lower() for p in (text or "").split("+") if p.strip()]:
        if part in _MODS:
            mods |= _MODS[part]
        elif vk is None and len(part) == 1 and part.isalnum():
            vk = ord(part.upper())
        elif vk is None and part in _NAMED:
            vk = _NAMED[part]
        elif vk is None and part[0] == "f" and part[1:].isdigit() and 1 <= int(part[1:]) <= 12:
            vk = 0x70 + int(part[1:]) - 1
        else:
            return None
    if vk is None or not mods:
        return None
    return mods, vk


class HotkeyManager(threading.Thread):
    """Owns the hotkeys on one thread (Windows needs register + message loop on the same thread)."""

    def __init__(self, on_fire, log):
        super().__init__(daemon=True)
        self.on_fire, self.log = on_fire, log
        self.pending = queue.Queue()
        self.stop_evt = threading.Event()

    def set(self, hid, text):
        spec = parse_hotkey(text)
        if spec is None:
            return False
        self.pending.put((hid, spec, text))
        return True

    def run(self):
        user32 = ctypes.WinDLL("user32")
        msg = wintypes.MSG()
        active = set()
        while not self.stop_evt.is_set():
            try:
                while True:
                    hid, (mods, vk), text = self.pending.get_nowait()
                    if hid in active:
                        user32.UnregisterHotKey(None, hid)
                        active.discard(hid)
                    if user32.RegisterHotKey(None, hid, mods | 0x4000, vk):
                        active.add(hid)
                    else:
                        self.log(f"Hotkey {text} could not be registered (already used by another program?)")
            except queue.Empty:
                pass
            while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 1):
                if msg.message == 0x0312:
                    self.on_fire(int(msg.wParam))
            time.sleep(0.05)
        for hid in active:
            user32.UnregisterHotKey(None, hid)


# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------
# --------------------------------------------------------------------------
# Look & feel: "aurora glass" (painted by hand, no extra packages needed)
# --------------------------------------------------------------------------
FONT = "Segoe UI"
BASE = "#c5d0f7"                                   # window background
CARD, CARD_EDGE, CARD_HI = "#eef1fd", "#cdd5f6", "#ffffff"
BORDER, BORDER_DARK = "#d6dcf5", "#bfc9ef"
TEXT, MUTED = "#1b2340", "#5d6890"
ACCENT, ACCENT_H = "#4c6ef5", "#3b5bdb"
GREEN, GREEN_H = "#1fa463", "#198a53"
RED, RED_H = "#e0525a", "#c7424a"
LOGBG, LOG_EDGE, LOG_HI, LOGFG = "#1d2442", "#56649f", "#44508a", "#e3e8ff"
DISABLED_BG, DISABLED_FG = "#dfe4f4", "#a0a9c8"
SHADOW = "#27306b"
# soft glowing orbs behind the glass: (x frac, y frac, radius frac of max(W,H), colour)
ORBS = [(0.93, 0.05, 0.36, "#ff9ccd"), (0.03, 0.58, 0.34, "#63d8ff"), (0.62, 1.02, 0.30, "#9b8cff")]

SCALE = [1.0]
SCALABLES = []                 # widgets that redraw themselves when the scale changes


def sp(n):
    """Scale a pixel size by the current UI scale."""
    return int(round(n * SCALE[0]))


def blend(c1, c2, t):
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(int(round(x + (y - x) * t)) for x, y in zip(a, b))


class Fonts:
    pass


F = Fonts()
FONT_SPECS = {
    "ui": (FONT, 10, "normal"), "ui_b": (FONT, 10, "bold"), "small": (FONT, 9, "normal"),
    "small_b": (FONT, 9, "bold"), "tiny_b": (FONT, 8, "bold"), "h1": (FONT, 19, "bold"),
    "h2": (FONT, 11, "bold"), "sub": (FONT, 10, "normal"), "entry": (FONT, 11, "normal"),
    "mono": ("Consolas", 9, "normal"), "logo": (FONT, 17, "bold"), "info": (FONT, 9, "bold"),
}


def init_fonts(root):
    for k, (fam, size, weight) in FONT_SPECS.items():
        setattr(F, k, tkfont.Font(root=root, family=fam, size=size, weight=weight))


def apply_scale(f):
    SCALE[0] = f
    for k, (fam, size, weight) in FONT_SPECS.items():
        getattr(F, k).configure(size=max(7, int(round(size * f))))


def rr_points(x1, y1, x2, y2, r):
    return [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
            x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]


def round_rect(cv, x1, y1, x2, y2, r, **kw):
    return cv.create_polygon(rr_points(x1, y1, x2, y2, r), smooth=True, **kw)


class PillButton(tk.Canvas):
    """Rounded pill button with hover colour and a muted disabled look."""

    def __init__(self, parent, text, command=None, bg=ACCENT, fg="#ffffff", hover=None,
                 width_chars=None, outline=None, font_name="ui_b", padx=14, pady=6):
        super().__init__(parent, bg=parent.cget("bg"), highlightthickness=0, cursor="hand2")
        self._gx_text, self._gx_cmd, self._gx_bg, self._gx_fg = text, command, bg, fg
        self._gx_hover, self._gx_wc, self._gx_outline = hover or bg, width_chars, outline
        self._gx_fn, self._gx_px, self._gx_py = font_name, padx, pady
        self._gx_enabled, self._gx_hov = True, False
        self._draw()
        self.bind("<Enter>", lambda e: self._set_hover(True))
        self.bind("<Leave>", lambda e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._click)
        SCALABLES.append(self)

    def _colors(self):
        if not self._gx_enabled:
            return DISABLED_BG, DISABLED_FG, DISABLED_BG
        fill = self._gx_hover if self._gx_hov else self._gx_bg
        return fill, self._gx_fg, (self._gx_outline or fill)

    def _draw(self):
        f = getattr(F, self._gx_fn)
        tw = f.measure(self._gx_text)
        if self._gx_wc:
            tw = max(tw, f.measure("0") * self._gx_wc)
        w = int(tw + 2 * sp(self._gx_px))
        h = int(f.metrics("linespace") + 2 * sp(self._gx_py))
        tk.Canvas.configure(self, width=w, height=h)
        self.delete("all")
        fill, fg, out = self._colors()
        self._gx_shape = round_rect(self, 1, 1, w - 1, h - 1, (h - 2) / 2, fill=fill, outline=out)
        self._gx_label = self.create_text(w / 2, h / 2, text=self._gx_text, fill=fg, font=f)
        self._gx_pw, self._gx_ph = w, h

    def _recolor(self):
        fill, fg, out = self._colors()
        self.itemconfigure(self._gx_shape, fill=fill, outline=out)
        self.itemconfigure(self._gx_label, fill=fg)
        tk.Canvas.configure(self, cursor="hand2" if self._gx_enabled else "arrow")

    def _set_hover(self, on):
        self._gx_hov = on
        self._recolor()

    def _click(self, event):
        if self._gx_enabled and 0 <= event.x < self._gx_pw and 0 <= event.y < self._gx_ph and self._gx_cmd:
            self._gx_cmd()

    def rescale(self):
        self._draw()

    def configure(self, cnf=None, **kw):
        redraw = False
        if "state" in kw:
            self._gx_enabled = kw.pop("state") != "disabled"
            self._gx_hov = False
            self._recolor()
        if "text" in kw:
            self._gx_text = kw.pop("text")
            redraw = True
        if "command" in kw:
            self._gx_cmd = kw.pop("command")
        if redraw:
            self._draw()
        if cnf or kw:
            tk.Canvas.configure(self, cnf, **kw)

    config = configure


class InfoButton(tk.Canvas):
    """Small round 'i' button."""

    def __init__(self, parent, command, bg=CARD):
        super().__init__(parent, bg=bg, highlightthickness=0, cursor="hand2")
        self._gx_cmd = command
        self._draw()
        self.bind("<Enter>", lambda e: self._paint(True))
        self.bind("<Leave>", lambda e: self._paint(False))
        self.bind("<ButtonRelease-1>", lambda e: self._gx_cmd())
        SCALABLES.append(self)

    def _draw(self):
        n = max(18, sp(22))
        tk.Canvas.configure(self, width=n, height=n)
        self.delete("all")
        self._gx_po = self.create_oval(1, 1, n - 1, n - 1, fill="#e3e9ff", outline="#b9c6f5")
        self._gx_pt = self.create_text(n / 2, n / 2, text="i", fill=ACCENT, font=F.info)

    def _paint(self, hover):
        self.itemconfigure(self._gx_po, fill=ACCENT if hover else "#e3e9ff")
        self.itemconfigure(self._gx_pt, fill="#ffffff" if hover else ACCENT)

    def rescale(self):
        self._draw()


class StatusPill(tk.Canvas):
    """Coloured status badge; .set(text) picks the colour from the wording."""

    def __init__(self, parent):
        super().__init__(parent, bg=parent.cget("bg"), highlightthickness=0)
        self._gx_text, self._gx_pc = "Idle", ("#e9edf8", "#5b6475")
        self._draw()
        SCALABLES.append(self)

    def _draw(self):
        f = F.small_b
        w = int(f.measure("0") * 24 + 2 * sp(10))
        h = int(f.metrics("linespace") + 2 * sp(5))
        tk.Canvas.configure(self, width=w, height=h)
        self.delete("all")
        round_rect(self, 1, 1, w - 1, h - 1, (h - 2) / 2, fill=self._gx_pc[0], outline=self._gx_pc[0])
        self.create_text(w / 2, h / 2, text=self._gx_text, fill=self._gx_pc[1], font=f)

    def set(self, text):
        t = text.lower()
        if t.startswith("downloading"):
            c = ("#d3f5e1", "#15703a")
        elif t.startswith("paused"):
            c = ("#ffefc9", "#8f5a00")
        elif t.startswith(("error", "max")):
            c = ("#fbdcdc", "#a82222")
        elif t.startswith(("running", "stopping", "auto download")):
            c = ("#dbe7ff", "#1b49b8")
        else:
            c = ("#e9edf8", "#5b6475")
        self._gx_text, self._gx_pc = text, c
        self._draw()

    def rescale(self):
        self._draw()


class GlassCard:
    """Frosted rounded panel living on the main canvas (shadow + edge + highlight)."""

    def __init__(self, canvas, fill=CARD, edge=CARD_EDGE, hi=CARD_HI, padx=16, pady=14):
        self.c = canvas
        self.inner = tk.Frame(canvas, bg=fill)
        self.body = tk.Frame(self.inner, bg=fill)
        self.padx, self.pady = padx, pady
        self.shadow = [round_rect(canvas, 0, 0, 1, 1, 1, fill=blend(BASE, SHADOW, a), outline="")
                       for a in (0.05, 0.10)]
        self.card = round_rect(canvas, 0, 0, 1, 1, 1, fill=fill, outline=edge)
        self.hi = round_rect(canvas, 0, 0, 1, 1, 1, fill="", outline=hi)
        self.win = canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.visible = True
        self.apply_padding()

    def apply_padding(self):
        self.body.pack_forget()
        self.body.pack(fill="both", expand=True, padx=sp(self.padx), pady=sp(self.pady))

    @staticmethod
    def radius():
        return max(8, sp(16))

    def inset(self):
        return int(self.radius() * 0.3) + 2

    def req_height(self):
        return self.inner.winfo_reqheight() + 2 * self.inset()

    def place(self, x, y, w, h):
        c, r, i = self.c, self.radius(), self.inset()
        c.coords(self.shadow[0], *rr_points(x + 1, y + sp(7), x + w - 1, y + h + sp(7), r + 4))
        c.coords(self.shadow[1], *rr_points(x + 1, y + sp(3), x + w - 1, y + h + sp(3), r + 2))
        c.coords(self.card, *rr_points(x, y, x + w, y + h, r))
        c.coords(self.hi, *rr_points(x + 2, y + 2, x + w - 2, y + h - 2, max(4, r - 2)))
        c.coords(self.win, x + i, y + i)
        c.itemconfigure(self.win, width=max(10, w - 2 * i), height=max(10, h - 2 * i))

    def set_visible(self, on):
        self.visible = on
        st = "normal" if on else "hidden"
        for item in (*self.shadow, self.card, self.hi, self.win):
            self.c.itemconfigure(item, state=st)

    def rescale(self):
        self.apply_padding()


def setup_style(root):
    root.configure(bg=BASE)
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    st.configure(".", font=F.ui, background=CARD, foreground=TEXT)
    st.configure("TFrame", background=CARD)
    st.configure("TLabel", background=CARD, foreground=TEXT)
    st.configure("TCheckbutton", background=CARD, foreground=TEXT, focuscolor=CARD)
    st.map("TCheckbutton", background=[("active", CARD)])
    st.configure("TEntry", fieldbackground="#ffffff", foreground=TEXT, insertcolor=TEXT,
                 bordercolor=BORDER_DARK, lightcolor=BORDER_DARK, darkcolor=BORDER_DARK,
                 padding=(6, 4))
    st.map("TEntry", bordercolor=[("focus", ACCENT)], lightcolor=[("focus", ACCENT)],
           darkcolor=[("focus", ACCENT)], fieldbackground=[("disabled", "#e8ecf8")],
           foreground=[("disabled", MUTED)])
    st.configure("Log.Vertical.TScrollbar", background="#2f3960", troughcolor=LOGBG,
                 bordercolor=LOGBG, lightcolor="#2f3960", darkcolor="#2f3960",
                 arrowcolor="#8d96ab", relief="flat")


class IdRow:
    def __init__(self, app, parent, ginger_id=""):
        self.app = app
        self.thread = None
        self.auto_state = None      # None | "paused" | "pulled"  (team mode)
        self.held = False           # paused by the Pause button
        self.gid = ""
        self.stop_evt = threading.Event()
        self.frame = tk.Frame(parent, bg=CARD)
        self.frame.pack(fill="x", pady=3)
        self.v_id = tk.StringVar(value=ginger_id)
        self.entry = ttk.Entry(self.frame, textvariable=self.v_id, width=16, font=F.entry)
        self.entry.pack(side="left", padx=(0, 10))
        self.start_btn = PillButton(self.frame, "Start", self.start, GREEN, "#ffffff", GREEN_H, width_chars=7)
        self.stop_btn = PillButton(self.frame, "Stop", self.stop, RED, "#ffffff", RED_H, width_chars=7)
        self.stop_btn.configure(state="disabled")
        self.start_btn.pack(side="left", padx=(0, 6))
        self.stop_btn.pack(side="left")
        self.status = StatusPill(self.frame)
        self.status.pack(side="left", padx=12)
        PillButton(self.frame, "\u2715", self.remove, CARD, MUTED, "#fbdcdf",
                   font_name="small", padx=8, pady=3).pack(side="right")

    @property
    def running(self):
        return self.thread is not None and self.thread.is_alive()

    def start(self, auto_resume=False):
        if self.running:
            return
        gid = self.v_id.get().strip()
        if not gid:
            self.app.log("Enter a Ginger ID first")
            return
        if sum(1 for r in self.app.rows if r.running and r.v_id.get().strip() == gid):
            return
        cfg = self.app.read_settings()
        if cfg is None:
            return
        native = bool(self.app.v_native.get())
        uia = self.app.get_uia(force=native)
        if native and uia is None:
            self.app.log(f"[{gid}] ERROR: Auto Download mode needs pywinauto (pip install pywinauto)")
            return
        self.stop_evt.clear()
        self.auto_state = None
        self.held = False
        self.gid = gid
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.entry.configure(state="disabled")
        self.status.set("Auto Download: waiting" if native else "Running...")
        log = lambda m, g=gid: self.app.log(f"[{g}] {m}")
        if native:
            auto = NativeRunner(self.app.backend, log, gid, self.app.key_lock, uia=uia,
                                own_pid=os.getpid(), allow_kb=self.app.v_kb.get(),
                                ad_state=self.app.ad_state, stay_on=self.app.v_stay.get(),
                                immediate=auto_resume)
        else:
            auto = Automator(self.app.backend, log, gid, self.app.key_lock, uia=self.app.get_uia(),
                             own_pid=os.getpid(), allow_kb=self.app.v_kb.get(),
                             idle_secs=cfg[3], immediate=auto_resume)
        self.app.log(f"[{gid}] " + ("Resumed (Submitting detected)" if auto_resume else "Started"))

        def work():
            try:
                res = auto.run(self.stop_evt, *cfg[:3])
            except Exception as e:
                self.app.log(f"[{gid}] ERROR: {e!r}")
                res = ("error", 0)
            if res[0] == "downloading":
                self.app.q.put(("pulled", (gid, time.time(), auto.saw_window)))
                self.app.on_pulled(self)          # team mode: pause the others right away
            self.app.q.put(("done", (self, gid, res)))

        self.thread = threading.Thread(target=work, daemon=True)
        self.thread.start()

    def stop(self):
        self.auto_state = None      # manual stop: never auto-resumed
        self.held = False
        if self.running:
            self.stop_evt.set()
            self.status.set("Stopping...")

    def remove(self):
        self.stop_evt.set()
        self.frame.destroy()
        if self in self.app.rows:
            self.app.rows.remove(self)
        self.app.save_ids()
        self.app.relayout()

    def _resolve(self, reason, attempts, group_on):
        """Status text for a finished run; also sets the team-mode state."""
        if reason == "downloading":
            self.auto_state = "pulled" if group_on else None
            return f"DOWNLOADING ({attempts}x)"
        if reason == "stopped" and self.held:
            return "Paused (by you)"
        if reason == "stopped" and self.auto_state == "paused":
            return "Paused (resumes on Submit)"
        self.auto_state = None
        return {
            "stopped": f"Stopped ({attempts}x)",
            "max": f"Max reached ({attempts}x)",
            "error": "Error (see log)",
        }.get(reason, reason)

    def finished(self, reason, attempts):
        try:
            self.start_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
            self.entry.configure(state="normal")
            self.status.set(self._resolve(reason, attempts, self.app._group_on))
        except tk.TclError:
            pass  # row was removed


class TrackerWindow:
    """Separate always-on-top task tracker: adjustable transparency and size."""
    BASE = {"head": 8, "cell": 11, "cell_b": 11, "big": 17, "small": 9}

    def __init__(self, app, alpha=90, scale=100, topmost=True):
        self.app = app
        self.win = tk.Toplevel(app.root)
        self.win.title("Task Tracker")
        self.win.configure(bg=LOGBG)
        self.win.protocol("WM_DELETE_WINDOW", self.hide)
        self.alpha = max(30, min(100, int(alpha)))
        self.scale = max(70, min(220, int(scale)))
        self.v_top = tk.BooleanVar(value=bool(topmost))
        self.fonts = {}
        for k, size in self.BASE.items():
            bold = k in ("head", "cell_b", "big")
            self.fonts[k] = tkfont.Font(root=self.win, family=FONT, size=size,
                                        weight="bold" if bold else "normal")
        self.grid = tk.Frame(self.win, bg=LOGBG)
        self.grid.pack(fill="both", expand=True, padx=14, pady=(12, 4))
        self.total = tk.Label(self.win, text="", font=self.fonts["big"], bg=LOGBG, fg="#7bf0ae", anchor="w")
        self.total.pack(fill="x", padx=14)
        self.sub = tk.Label(self.win, text="", font=self.fonts["small"], bg=LOGBG, fg="#9fb0e8", anchor="w")
        self.sub.pack(fill="x", padx=14, pady=(0, 6))
        tk.Frame(self.win, bg=LOG_EDGE, height=1).pack(fill="x", padx=10)
        ctl = tk.Frame(self.win, bg=LOGBG)
        ctl.pack(fill="x", padx=14, pady=6)
        sl = dict(orient="horizontal", showvalue=False, length=90, bg=LOGBG, troughcolor="#3a4577",
                  highlightthickness=0, bd=0, fg=LOGFG, activebackground=ACCENT)
        tk.Label(ctl, text="Opacity", font=self.fonts["small"], bg=LOGBG, fg=LOGFG).grid(row=0, column=0, sticky="w")
        self.s_alpha = tk.Scale(ctl, from_=30, to=100, command=self._on_alpha, **sl)
        self.s_alpha.set(self.alpha)
        self.s_alpha.grid(row=0, column=1, padx=(6, 12))
        tk.Label(ctl, text="Size", font=self.fonts["small"], bg=LOGBG, fg=LOGFG).grid(row=0, column=2, sticky="w")
        self.s_scale = tk.Scale(ctl, from_=70, to=220, command=self._on_scale, **sl)
        self.s_scale.set(self.scale)
        self.s_scale.grid(row=0, column=3, padx=(6, 0))
        tk.Checkbutton(ctl, text="Always on top", variable=self.v_top, command=self._apply_top,
                       font=self.fonts["small"], bg=LOGBG, fg=LOGFG, selectcolor="#2b3563",
                       activebackground=LOGBG, activeforeground=LOGFG, bd=0,
                       highlightthickness=0).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self.pause_btn = PillButton(ctl, "Pause all pullers", app.toggle_pause, "#ffb84d", "#3b2a00",
                                    "#ffc76e", font_name="small", padx=12, pady=4)
        self.pause_btn.grid(row=2, column=0, columnspan=4, sticky="w", pady=(8, 0))
        btns = tk.Frame(ctl, bg=LOGBG)
        btns.grid(row=1, column=2, columnspan=2, sticky="e", pady=(4, 0))
        PillButton(btns, "Excel", app.export_report, ACCENT, "#ffffff", ACCENT_H,
                   font_name="small", padx=10, pady=3).pack(side="left", padx=(0, 6))
        PillButton(btns, "Clear", app.clear_history, "#dde4fb", "#46537f", "#cbd5f8",
                   font_name="small", padx=10, pady=3).pack(side="left")
        self.sig = None
        self.cells = {}
        self._apply_alpha()
        self._apply_scale()
        self._apply_top()
        self.refresh()
        self.win.after(500, self._tick)

    # --- window state
    def _apply_alpha(self):
        try:
            self.win.attributes("-alpha", self.alpha / 100.0)
        except tk.TclError:
            pass

    def _apply_scale(self):
        for k, size in self.BASE.items():
            self.fonts[k].configure(size=max(6, int(round(size * self.scale / 100.0))))
        try:
            self.win.geometry("")           # shrink / grow to fit the new size
        except tk.TclError:
            pass

    def _apply_top(self):
        try:
            self.win.attributes("-topmost", bool(self.v_top.get()))
        except tk.TclError:
            pass
        self.app.save_ids()

    def _on_alpha(self, v):
        self.alpha = int(float(v))
        self._apply_alpha()
        self.app.save_ids()

    def _on_scale(self, v):
        self.scale = int(float(v))
        self._apply_scale()
        self.app.save_ids()

    def settings(self):
        return {"alpha": self.alpha, "scale": self.scale, "topmost": bool(self.v_top.get())}

    def visible(self):
        try:
            return self.win.state() != "withdrawn"
        except tk.TclError:
            return False

    def show(self):
        self.win.deiconify()
        self.win.lift()
        self.refresh()

    def hide(self):
        self.win.withdraw()

    def toggle(self):
        self.hide() if self.visible() else self.show()

    # --- content
    def _tick(self):
        try:
            if self.visible():
                self.refresh()
            self.win.after(500, self._tick)
        except tk.TclError:
            pass

    def _rebuild(self, ids):
        for w in self.grid.winfo_children():
            w.destroy()
        self.cells = {}
        heads = ("Ginger ID", "Status", "Task time", "Done", "Last")
        for c, h in enumerate(heads):
            tk.Label(self.grid, text=h.upper(), font=self.fonts["head"], bg=LOGBG, fg="#8fa0d8",
                     anchor="w").grid(row=0, column=c, sticky="w", padx=(0, 14), pady=(0, 4))
        if not ids:
            tk.Label(self.grid, text="Add a Ginger ID in the main window", font=self.fonts["small"],
                     bg=LOGBG, fg="#9fb0e8").grid(row=1, column=0, columnspan=5, sticky="w")
        for r, gid in enumerate(ids, 1):
            row = []
            for c in range(5):
                lbl = tk.Label(self.grid, text="", font=self.fonts["cell_b" if c in (0, 2) else "cell"],
                               bg=LOGBG, fg=LOGFG, anchor="w")
                lbl.grid(row=r, column=c, sticky="w", padx=(0, 14), pady=2)
                row.append(lbl)
            self.cells[gid] = row

    def _row_state(self, gid):
        tr = self.app.tracker
        el = tr.elapsed(gid)
        row = next((r for r in self.app.rows if r.v_id.get().strip() == gid), None)
        if el is not None:
            if tr.is_paused(gid):
                return "Ginger closed - paused", "#ffd98a", fmt_dur(el)
            return "Working on task", "#7bf0ae", fmt_dur(el)
        if gid in tr.pending:
            return "Downloading task...", "#9cc0ff", "-"
        if row is not None and row.running:
            return "Pulling...", "#9cc0ff", "-"
        if row is not None and (row.held or row.auto_state == "paused"):
            return "Paused", "#ffd98a", "-"
        return "Idle", "#9fb0e8", "-"

    def refresh(self):
        tr = self.app.tracker
        ids = []
        for r in self.app.rows:
            g = r.v_id.get().strip()
            if g and g not in ids:
                ids.append(g)
        for g in tr.active:
            if g not in ids:
                ids.append(g)
        if tuple(ids) != self.sig:
            self.sig = tuple(ids)
            self._rebuild(ids)
        for gid in ids:
            status, color, timer = self._row_state(gid)
            last = tr.last(gid)
            vals = (gid, status, timer, str(tr.count(gid)), fmt_dur(last) if last is not None else "-")
            for c, (lbl, v) in enumerate(zip(self.cells[gid], vals)):
                lbl.configure(text=v)
            self.cells[gid][1].configure(fg=color)
        want = "Resume all pullers" if self.app.global_pause else "Pause all pullers"
        if self.pause_btn._gx_text != want:
            self.pause_btn.configure(text=want)
        avg = tr.average()
        self.total.configure(text=f"Completed: {tr.count()}")
        self.sub.configure(text=("PULLERS PAUSED   •   " if self.app.global_pause else "") +
                                f"Today: {tr.count(today=True)}   •   Average: "
                                f"{fmt_dur(avg) if avg is not None else '-'} per task")


# --------------------------------------------------------------------------
# Feedback helpers
# --------------------------------------------------------------------------
LOG_DISCLAIMER = (
    "Notice: the log is a text record of what this app did in this session. It can contain your "
    "Ginger ID(s), the titles of your Ginger windows (which may show project names), timestamps "
    "and file paths. Only include it if you are comfortable sharing that with the team. "
    "Use Preview to see exactly what will be sent.")


def mask_log_text(text, ids):
    """Hide Ginger IDs and the Windows user name."""
    for n, gid in enumerate(sorted({i for i in ids if i}, key=len, reverse=True), 1):
        text = text.replace(gid, f"ID-{n}")
    user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    if len(user) >= 3:
        text = text.replace(user, "<user>")
    return text


def build_feedback_text(app, category, message, contact, include_logs, mask):
    import platform
    ids = [r.v_id.get().strip() for r in app.rows]
    lines = ["GingerBitmapPro Task Puller - feedback", "=" * 40,
             f"App version : {APP_VERSION}",
             f"Sent        : {time.strftime('%Y-%m-%d %H:%M:%S')}",
             f"System      : {platform.platform()}",
             f"Type        : {category}",
             f"Contact     : {contact or '(not given)'}", "",
             "---- Message ----", message or "(empty)", "",
             "---- App settings ----"]
    lines += [f"{k} = {v.get()}" for k, v in app.settings_vars.items()]
    lines.append(f"hotkeys = {', '.join(app.hk_good.values())}")
    lines.append(f"Ginger IDs configured: {len([i for i in ids if i])}")
    if include_logs:
        log = "\n".join(app.log_lines[-1500:])
        try:
            with open(os.path.join(app_dir(), "ginger_error.log"), encoding="utf-8") as f:
                err = f.read()[-6000:]
        except Exception:
            err = ""
        if err:
            log += "\n\n---- ginger_error.log (last part) ----\n" + err
        if mask:
            log = mask_log_text(log, ids)
        lines += ["", "---- Activity log (included by the user) ----", log or "(log is empty)"]
    else:
        lines += ["", "(Log not included.)"]
    return "\n".join(lines) + "\n"


def save_feedback(text):
    folder = os.path.join(app_dir(), "feedback")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, time.strftime("feedback_%Y%m%d_%H%M%S.txt"))
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    return path


def open_mail_draft(category, message, path):
    """Opens the default mail app with a draft (the saved file must be attached by hand)."""
    if not FEEDBACK_EMAIL:
        return False
    try:
        import urllib.parse
        import webbrowser
        body = (message[:1200] + ("..." if len(message) > 1200 else "") +
                f"\n\n(Full details are in the attached file: {os.path.basename(path)})")
        url = "mailto:%s?subject=%s&body=%s" % (
            FEEDBACK_EMAIL, urllib.parse.quote(f"Task Puller feedback v{APP_VERSION}: {category}"),
            urllib.parse.quote(body))
        return bool(webbrowser.open(url))
    except Exception:
        return False


def reveal_file(path):
    """Show the saved file in Explorer."""
    try:
        if IS_WINDOWS:
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
    except Exception:
        pass


class FeedbackWindow:
    """Feedback form. Nothing is sent automatically: the text is saved to a file and an e-mail draft
    is opened (or you can copy it). Logs are included only if you tick the box and confirm."""
    CATEGORIES = ("Bug / something broke", "Idea / feature request", "Question", "Other")

    def __init__(self, app):
        self.app = app
        self.win = tk.Toplevel(app.root)
        self.win.title("Send feedback")
        self.win.configure(bg=BASE)
        try:
            self.win.resizable(False, False)
            self.win.transient(app.root)
            if app.icons:
                self.win.iconphoto(False, *[app.icons[k] for k in sorted(app.icons, reverse=True)])
        except Exception:
            pass
        self.win.protocol("WM_DELETE_WINDOW", self.hide)
        self.win.bind("<Escape>", lambda e: self.hide())
        outer = tk.Frame(self.win, bg=CARD, highlightbackground=CARD_EDGE, highlightthickness=1)
        outer.pack(padx=14, pady=14, fill="both", expand=True)
        body = tk.Frame(outer, bg=CARD)
        body.pack(padx=sp(18), pady=sp(14), fill="both", expand=True)

        tk.Label(body, text="Send feedback", font=F.h2, bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(body, text="Tell us what to fix or add. It helps us improve the app.", font=F.small,
                 bg=CARD, fg=MUTED).pack(anchor="w", pady=(0, 8))
        row = tk.Frame(body, bg=CARD)
        row.pack(fill="x")
        ttk.Label(row, text="Type").pack(side="left")
        self.v_cat = tk.StringVar(value=self.CATEGORIES[0])
        ttk.Combobox(row, textvariable=self.v_cat, values=self.CATEGORIES, state="readonly",
                     width=24).pack(side="left", padx=(8, 0))
        ttk.Label(body, text="What happened / what would you like?").pack(anchor="w", pady=(8, 2))
        self.msg = tk.Text(body, height=7, width=52, wrap="word", font=F.ui, relief="flat",
                           highlightthickness=1, highlightbackground=BORDER_DARK, padx=6, pady=4)
        self.msg.pack(fill="x")
        ttk.Label(body, text="Your name or e-mail (optional, if you want a reply)").pack(anchor="w", pady=(8, 2))
        self.v_contact = tk.StringVar(value="")
        ttk.Entry(body, textvariable=self.v_contact, font=F.ui).pack(fill="x")

        tk.Frame(body, bg=BORDER, height=1).pack(fill="x", pady=10)
        self.v_logs = tk.BooleanVar(value=False)
        self.v_mask = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text="Include my activity log (helps us find the problem)",
                        variable=self.v_logs, command=self._logs_changed).pack(anchor="w")
        self.mask_cb = ttk.Checkbutton(body, text="Hide my Ginger IDs and Windows user name in the log",
                                       variable=self.v_mask, command=self._logs_changed)
        self.notice = tk.Label(body, text=LOG_DISCLAIMER, font=F.small, bg="#fff4d6", fg="#6b4e00",
                               justify="left", wraplength=sp(420), padx=10, pady=8)
        self.btnrow = tk.Frame(body, bg=CARD)
        self.btnrow.pack(fill="x", pady=(12, 0))
        PillButton(self.btnrow, "Send", self.send, ACCENT, "#ffffff", ACCENT_H, width_chars=8).pack(side="right")
        PillButton(self.btnrow, "Copy", self.copy, CARD, ACCENT, "#e1e8ff", outline=ACCENT,
                   width_chars=6).pack(side="right", padx=(0, 8))
        PillButton(self.btnrow, "Preview", self.preview, CARD, ACCENT, "#e1e8ff", outline=ACCENT,
                   width_chars=7).pack(side="right", padx=(0, 8))
        try:
            self.win.geometry("+%d+%d" % (app.root.winfo_rootx() + 50, app.root.winfo_rooty() + 50))
        except Exception:
            pass

    def _logs_changed(self):
        try:
            if self.v_logs.get():
                self.mask_cb.pack(anchor="w", pady=(4, 0), before=self.btnrow)
                self.notice.pack(fill="x", pady=(8, 0), before=self.btnrow)
            else:
                self.mask_cb.pack_forget()
                self.notice.pack_forget()
            self.win.geometry("")
        except tk.TclError:
            pass

    def visible(self):
        try:
            return self.win.state() != "withdrawn"
        except tk.TclError:
            return False

    def show(self):
        self.win.deiconify()
        self.win.lift()

    def hide(self):
        self.win.withdraw()

    def message(self):
        return self.msg.get("1.0", "end").strip()

    def build(self):
        return build_feedback_text(self.app, self.v_cat.get(), self.message(), self.v_contact.get().strip(),
                                   self.v_logs.get(), self.v_mask.get())

    def preview(self):
        win = tk.Toplevel(self.win)
        win.title("Exactly what will be sent")
        txt = tk.Text(win, width=90, height=28, wrap="word", font=F.mono)
        sb = ttk.Scrollbar(win, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.insert("1.0", self.build())
        txt.configure(state="disabled")

    def copy(self):
        if not self._check():
            return
        self.win.clipboard_clear()
        self.win.clipboard_append(self.build())
        messagebox.showinfo("Copied", "Your feedback was copied. Paste it into a message to the team.",
                            parent=self.win)

    def _check(self):
        if len(self.message()) < 5:
            messagebox.showinfo("Send feedback", "Please write a short message first.", parent=self.win)
            return False
        if self.v_logs.get() and not messagebox.askyesno(
                "Include logs?", LOG_DISCLAIMER + "\n\nInclude the log in your feedback?", parent=self.win):
            return False
        return True

    def send(self):
        if not self._check():
            return
        try:
            path = save_feedback(self.build())
        except Exception as e:
            messagebox.showerror("Send feedback", f"Could not save the feedback file:\n{e}", parent=self.win)
            return
        opened = open_mail_draft(self.v_cat.get(), self.message(), path)
        if FEEDBACK_EMAIL and opened:
            note = (f"Your e-mail app opened with a draft to {FEEDBACK_EMAIL}.\n\n"
                    f"Please attach this file and press Send:\n{path}")
        else:
            note = (f"Your feedback was saved to:\n{path}\n\n"
                    "Please send that file to the person who gave you this app.")
        self.app.log(f"Feedback saved: {path}")
        reveal_file(path)
        messagebox.showinfo("Thank you!", note, parent=self.win)
        self.msg.delete("1.0", "end")
        self.hide()


class SettingsWindow:
    """Separate window with all the parameters (they are saved when you change them)."""

    def __init__(self, app):
        self.app = app
        self.win = tk.Toplevel(app.root)
        self.win.title("Settings")
        self.win.configure(bg=BASE)
        try:
            self.win.resizable(False, False)
            self.win.transient(app.root)
            if app.icons:
                self.win.iconphoto(False, *[app.icons[k] for k in sorted(app.icons, reverse=True)])
        except Exception:
            pass
        self.win.protocol("WM_DELETE_WINDOW", self.hide)
        self.win.bind("<Escape>", lambda e: self.hide())
        outer = tk.Frame(self.win, bg=CARD, highlightbackground=CARD_EDGE, highlightthickness=1)
        outer.pack(padx=14, pady=14, fill="both", expand=True)
        set_in = tk.Frame(outer, bg=CARD)
        set_in.pack(padx=sp(18), pady=sp(14), fill="both", expand=True)

        sh = tk.Frame(set_in, bg=CARD)
        sh.pack(fill="x", pady=(0, 8))
        tk.Label(sh, text="Settings", font=F.h2, bg=CARD, fg=TEXT).pack(side="left")
        tk.Label(sh, text="shared by all IDs", font=F.small, bg=CARD, fg=MUTED).pack(
            side="left", padx=(8, 0), pady=(2, 0))
        InfoButton(sh, lambda: app.show_info(self.win), CARD).pack(side="right")

        grid = tk.Frame(set_in, bg=CARD)
        grid.pack(fill="x")
        for i, (label, var) in enumerate([
                ("Wait for warning after Ctrl+D (sec)", app.v_wait),
                ("Pause between attempts (sec)", app.v_delay),
                ("Max attempts per ID (0 = unlimited)", app.v_max),
                ("Wait until I'm idle for (sec, 0 = off)", app.v_idle)]):
            ttk.Label(grid, text=label).grid(row=i, column=0, sticky="w", pady=3)
            ttk.Entry(grid, textvariable=var, width=8, justify="center", font=F.ui).grid(
                row=i, column=1, sticky="e", pady=3)
        grid.columnconfigure(0, weight=1)

        hk = tk.Frame(set_in, bg=CARD)
        hk.pack(fill="x", pady=(6, 0))
        for i, (hid, label) in enumerate([(HK_START, "Hotkey: Start all"), (HK_STOP, "Hotkey: Stop all"),
                                          (HK_TRACKER, "Hotkey: show / hide Task Tracker")]):
            ttk.Label(hk, text=label).grid(row=i, column=0, sticky="w", pady=3)
            ent = ttk.Entry(hk, textvariable=app.v_hk[hid], width=14, justify="center", font=F.ui)
            ent.grid(row=i, column=1, sticky="e", pady=3)
            ent.bind("<Return>", lambda e, h=hid: app.apply_hotkey(h))
            ent.bind("<FocusOut>", lambda e, h=hid: app.apply_hotkey(h))
        hk.columnconfigure(0, weight=1)

        tk.Frame(set_in, bg=BORDER, height=1).pack(fill="x", pady=10)
        chk = tk.Frame(set_in, bg=CARD)
        chk.pack(fill="x")
        for text, var in (("Sound alert", app.v_sound), ("Popup alert", app.v_popup),
                          ("Background mode", app.v_bg), ("Keyboard fallback", app.v_kb)):
            ttk.Checkbutton(chk, text=text, variable=var).pack(side="left", padx=(0, 16))
        chk2 = tk.Frame(set_in, bg=CARD)
        chk2.pack(fill="x", pady=(6, 0))
        ttk.Checkbutton(chk2, text="Pull with Ginger's Auto Download", variable=app.v_native).pack(
            side="left", padx=(0, 16))
        ttk.Checkbutton(chk2, text="Auto Download stays ON after a pull", variable=app.v_stay).pack(side="left")
        ttk.Checkbutton(set_in, text="Team mode (2+ IDs: pause others after a pull, resume on Submiting)",
                        variable=app.v_group).pack(anchor="w", pady=(6, 0))
        foot = tk.Frame(set_in, bg=CARD)
        foot.pack(fill="x", pady=(12, 0))
        PillButton(foot, "Done", self.hide, ACCENT, "#ffffff", ACCENT_H, width_chars=8).pack(side="right")
        PillButton(foot, "Send feedback", app.show_feedback, CARD, ACCENT, "#e1e8ff",
                   outline=ACCENT).pack(side="right", padx=(0, 8))
        tk.Label(foot, text="Changes are saved automatically.", font=F.small, bg=CARD, fg=MUTED).pack(
            side="left")
        try:
            self.win.geometry("+%d+%d" % (app.root.winfo_rootx() + 40, app.root.winfo_rooty() + 40))
        except Exception:
            pass

    def visible(self):
        try:
            return self.win.state() != "withdrawn"
        except tk.TclError:
            return False

    def show(self):
        self.win.deiconify()
        self.win.lift()
        try:
            self.win.focus_force()
        except tk.TclError:
            pass

    def hide(self):
        self.app.apply_all_hotkeys()
        self.win.withdraw()
        self.app.save_ids()

    def refit(self):
        try:
            self.win.geometry("")
        except tk.TclError:
            pass


def load_icons(root):
    """PhotoImages of the embedded icon, {pixel size: image}. Never raises (the icon is optional)."""
    icons = {}
    for size, data in ICON_PNG_B64.items():
        try:
            icons[size] = tk.PhotoImage(master=root, data=data)
        except Exception:
            pass
    return icons


def nearest_icon(icons, px):
    if not icons:
        return None
    return icons[min(icons, key=lambda k: abs(k - px))]


class App:
    def __init__(self, root):
        self.root = root
        root.title("GingerBitmapPro Task Puller")
        self.q = queue.Queue()
        self.key_lock = threading.Lock()
        self.rows = []
        self.ad_state = {}         # id -> do we believe Ginger's Auto Download is ON?
        self.cfg = self._read_cfg()
        self.tracker = TaskTracker()
        self.pull = PullMonitor()
        self.guard = WindowGuard()
        self.guard_state = ([], [])
        self.global_pause = False
        self.log_lines = []
        self.feedback_win = None
        self.tracker_win = None
        self.hotkeys = None
        saved_hk = self.cfg.get("hotkeys", {}) if isinstance(self.cfg.get("hotkeys"), dict) else {}
        self.hk_good = {h: (saved_hk.get(str(h)) if parse_hotkey(saved_hk.get(str(h))) else d)
                        for h, d in HK_DEFAULTS.items()}
        self.v_hk = {h: tk.StringVar(value=t) for h, t in self.hk_good.items()}
        self._done_text = None
        self.ids_cache = []        # snapshots for other threads (Tk vars are not thread-safe)
        self._group_on = False
        self.backend = WinBackend() if IS_WINDOWS else None

        init_fonts(root)
        setup_style(root)
        self.icons = load_icons(root)
        try:
            if self.icons:
                root.iconphoto(True, *[self.icons[k] for k in sorted(self.icons, reverse=True)])
        except Exception:
            pass
        import re
        win = self.cfg.get("window")
        m = re.fullmatch(r"(\d{3,4})x(\d{3,4})", win) if isinstance(win, str) else None
        root.geometry(f"{max(470, int(m.group(1)))}x{max(430, int(m.group(2)))}" if m else "600x560")
        root.minsize(470, 430)
        self.settings_win = None
        self._save_job = None
        self.zoom = 1.0
        self._layout_job = None
        self._laying_out = False
        self._bg_size = None
        self._need_ps = 520.0          # content height at scale 1.0 (updated every layout)
        cv = tk.Canvas(root, bg=BASE, highlightthickness=0)
        cv.pack(fill="both", expand=True)
        self.canvas = cv

        # ---- header (drawn straight on the glass background)
        self.logo_img = cv.create_image(0, 0, anchor="nw")
        self._logo_px = None
        self.h_title = cv.create_text(0, 0, text="GingerApp Tasks Puller", anchor="nw", fill=TEXT, font=F.h1)
        self.h_sub = cv.create_text(0, 0, text="Input your Ginger ID you are logged on.",
                                    anchor="nw", fill=MUTED, font=F.sub)
        self.settings_btn = PillButton(cv, "\u2699  Settings", self.show_settings, CARD, ACCENT, "#e1e8ff",
                                       outline=ACCENT, pady=5)
        self.settings_item = cv.create_window(0, 0, window=self.settings_btn, anchor="ne")

        # ---- IDs card
        self.ids_card = GlassCard(cv)
        ids_in = self.ids_card.body
        tk.Label(ids_in, text="GINGER IDs", font=F.tiny_b, bg=CARD, fg=MUTED).pack(anchor="w", pady=(0, 6))
        self.rows_frame = tk.Frame(ids_in, bg=CARD)
        self.rows_frame.pack(fill="x")
        bar = tk.Frame(ids_in, bg=CARD)
        bar.pack(fill="x", pady=(10, 0))
        PillButton(bar, "+ Add ID", lambda: self.add_row(), CARD, ACCENT, "#e1e8ff",
                   outline=ACCENT, pady=5).pack(side="left")
        PillButton(bar, "Detect IDs", self.detect_ids, CARD, ACCENT, "#e1e8ff",
                   outline=ACCENT, pady=5).pack(side="left", padx=(8, 0))
        PillButton(bar, "Stop All", self.stop_all, RED, "#ffffff", RED_H, width_chars=9).pack(side="right")
        PillButton(bar, "Start All", self.start_all, GREEN, "#ffffff", GREEN_H,
                   width_chars=9).pack(side="right", padx=(0, 8))
        bar2 = tk.Frame(ids_in, bg=CARD)
        bar2.pack(fill="x", pady=(8, 0))
        PillButton(bar2, "Task Tracker", self.toggle_tracker, CARD, ACCENT, "#e1e8ff",
                   outline=ACCENT, pady=5).pack(side="left")
        PillButton(bar2, "Export Excel", self.export_report, CARD, ACCENT, "#e1e8ff",
                   outline=ACCENT, pady=5).pack(side="left", padx=(8, 0))
        self.lbl_done = tk.Label(bar2, text="", font=F.small_b, bg=CARD, fg=MUTED)
        self.lbl_done.pack(side="right")

        # ---- settings values (edited in the Settings window, saved automatically)
        st = self.cfg.get("settings", {}) if isinstance(self.cfg.get("settings"), dict) else {}
        sv = lambda k, d: tk.StringVar(value=str(st.get(k, d)))
        bv = lambda k, d: tk.BooleanVar(value=bool(st.get(k, d)))
        self.v_wait, self.v_delay = sv("wait", "5.0"), sv("delay", "0.5")
        self.v_max, self.v_idle = sv("max", "0"), sv("idle", "1.0")
        self.v_sound, self.v_popup = bv("sound", True), bv("popup", True)
        self.v_bg, self.v_kb = bv("bg", False), bv("kb", True)
        self.v_group, self.v_native, self.v_stay = bv("group", True), bv("native", True), bv("stay", True)
        self.settings_vars = {"wait": self.v_wait, "delay": self.v_delay, "max": self.v_max,
                              "idle": self.v_idle, "sound": self.v_sound, "popup": self.v_popup,
                              "bg": self.v_bg, "kb": self.v_kb, "group": self.v_group,
                              "native": self.v_native, "stay": self.v_stay}
        for v in self.settings_vars.values():
            v.trace_add("write", lambda *a: self._save_soon())

        # ---- Log
        self.log_title = cv.create_text(0, 0, text="Log", anchor="w", fill=TEXT, font=F.h2)
        ghost = dict(bg="#dde4fb", fg="#46537f", hover="#cbd5f8", font_name="small", padx=10, pady=3)
        self.clear_btn = PillButton(cv, "Clear", self.clear_log, **ghost)
        self.hide_btn = PillButton(cv, "Hide", self.toggle_log, **ghost)
        self.fb_btn = PillButton(cv, "Feedback", self.show_feedback, **ghost)
        self.fb_win = cv.create_window(0, 0, window=self.fb_btn, anchor="ne")
        self.clear_win = cv.create_window(0, 0, window=self.clear_btn, anchor="ne")
        self.hide_win = cv.create_window(0, 0, window=self.hide_btn, anchor="ne")
        self.log_visible = True
        self.log_card = GlassCard(cv, fill=LOGBG, edge=LOG_EDGE, hi=LOG_HI, padx=8, pady=6)
        self.logf = self.log_card.body
        self.logbox = tk.Text(self.logf, height=6, width=40, state="disabled", wrap="word",
                              font=F.mono, bg=LOGBG, fg=LOGFG, insertbackground=LOGFG,
                              relief="flat", highlightthickness=0, padx=8, pady=6)
        sb = ttk.Scrollbar(self.logf, command=self.logbox.yview, style="Log.Vertical.TScrollbar")
        self.logbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.logbox.pack(side="left", fill="both", expand=True)
        for tag, color in (("err", "#ff8f8f"), ("ok", "#7bf0ae"), ("warn", "#ffd98a"), ("info", "#9cc0ff")):
            self.logbox.tag_configure(tag, foreground=color)
        self.footer = cv.create_text(0, 0, anchor="nw", fill=MUTED, font=F.small, text=self._footer_text())

        # scaling / layout hooks
        cv.bind("<Configure>", lambda e: self.relayout())
        root.bind("<Control-MouseWheel>", lambda e: self.change_zoom(0.1 if e.delta > 0 else -0.1))
        root.bind("<Control-plus>", lambda e: self.change_zoom(0.1))
        root.bind("<Control-equal>", lambda e: self.change_zoom(0.1))
        root.bind("<Control-minus>", lambda e: self.change_zoom(-0.1))
        root.bind("<Control-0>", lambda e: self.change_zoom(0, reset=True))

        for gid in self.load_ids() or [""]:
            self.add_row(gid, save=False)

        if not IS_WINDOWS:
            self.log("This tool only works on Windows (where Ginger runs).")
        else:
            self.hotkeys = HotkeyManager(lambda hid: self.q.put(("hotkey", hid)), self.log)
            self.hotkeys.start()
            for hid, text in self.hk_good.items():
                self.hotkeys.set(hid, text)
            PullWatcher(self.backend, self.pull, lambda: self.ids_cache,
                        lambda ev: self.q.put(("pullev", ev)), os.getpid()).start()
            GuardWatcher(self.backend, self.guard, lambda: self.ids_cache, lambda: self.guard_state,
                         lambda ev: self.q.put(("guard", ev)), os.getpid()).start()
            SubmitWatcher(self.backend, lambda: self.ids_cache,
                          lambda gid: self.q.put(("submitting", (gid, time.time()))), os.getpid()).start()
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self._pump)
        if IS_WINDOWS and not self.load_ids():
            root.after(700, lambda: self.detect_ids(auto=True))     # first run: fill in the IDs for you
        if self.cfg.get("tracker_open"):
            root.after(300, self.toggle_tracker)

    # --- layout / scaling
    def relayout(self):
        if self._layout_job is None:
            self._layout_job = self.root.after(12, self._do_layout)

    def change_zoom(self, delta, reset=False):
        self.zoom = 1.0 if reset else max(0.7, min(1.8, round(self.zoom + delta, 2)))
        self.relayout()

    def _draw_orbs(self, W, H):
        c = self.canvas
        c.delete("orb")
        n = 22
        for fx, fy, fr, col in ORBS:
            cx, cy, R = fx * W, fy * H, fr * max(W, H)
            for k in range(n):
                r = R * (1 - k / n)
                c.create_oval(cx - r, cy - r, cx + r, cy + r, outline="", tags="orb",
                              fill=blend(BASE, col, 0.80 * ((k + 1) / n) ** 1.8))
        c.tag_lower("orb")

    def _do_layout(self):
        self._layout_job = None
        if self._laying_out:
            return
        self._laying_out = True
        try:
            c = self.canvas
            W, H = c.winfo_width(), c.winfo_height()
            if W < 100 or H < 100:
                return
            # fit the content to BOTH width and height (never below 0.85 -> window grows instead)
            fit = max(0.85, min(2.2, W / 560.0, H / self._need_ps))
            f = round(max(0.7, min(2.6, fit * self.zoom)), 2)
            if f != SCALE[0]:
                apply_scale(f)
                for w in list(SCALABLES):
                    try:
                        w.rescale()
                    except tk.TclError:
                        SCALABLES.remove(w)
                for card in (self.ids_card, self.log_card):
                    card.apply_padding()
                if self.settings_win is not None:
                    self.settings_win.refit()
            self.root.update_idletasks()

            pad, gap = sp(18), sp(12)
            cw = W - 2 * pad
            y = pad
            # header
            lh1, lh2 = F.h1.metrics("linespace"), F.sub.metrics("linespace")
            hh = lh1 + lh2 + sp(4)
            ico = nearest_icon(self.icons, hh)
            if ico is not None:
                if self._logo_px != id(ico):
                    self._logo_px = id(ico)
                    c.itemconfigure(self.logo_img, image=ico)
                lw = ico.width()
                c.coords(self.logo_img, pad + (hh - lw) / 2, y + (hh - lw) / 2)
                hh = max(hh, lw)
            c.coords(self.settings_item, W - pad, y + max(0, (hh - self.settings_btn.winfo_reqheight()) / 2))
            tx = pad + hh + sp(12)
            c.coords(self.h_title, tx, y)
            c.coords(self.h_sub, tx, y + lh1 + sp(2))
            y += hh + gap
            for card in (self.ids_card,):
                h = card.req_height()
                card.place(pad, y, cw, h)
                y += h + gap
            # log header row
            rh = max(self.clear_btn.winfo_reqheight(), F.h2.metrics("linespace"))
            c.coords(self.log_title, pad, y + rh / 2)
            c.coords(self.clear_win, W - pad, y)
            c.coords(self.hide_win, W - pad - self.clear_btn.winfo_reqwidth() - sp(8), y)
            c.coords(self.fb_win, W - pad - self.clear_btn.winfo_reqwidth() - self.hide_btn.winfo_reqwidth()
                     - sp(16), y)
            y += rh + sp(6)
            fh = F.small.metrics("linespace") * 2
            log_min = sp(110)
            need = int(y + (log_min + sp(8) if self.log_visible else 0) + fh + pad)
            self._need_ps = need / SCALE[0]
            if self.log_visible:
                log_h = max(log_min, H - y - pad - fh - sp(8))
                self.log_card.place(pad, y, cw, log_h)
                y += log_h + sp(8)
            c.coords(self.footer, pad, y)
            if H < need - 1:                       # content does not fit: grow the window
                self.root.geometry(f"{self.root.winfo_width()}x{need}")
            if self._bg_size != (W, H):
                self._bg_size = (W, H)
                self._draw_orbs(W, H)
        finally:
            self._laying_out = False

    # --- rows / config
    def add_row(self, gid="", save=True):
        self.rows.append(IdRow(self, self.rows_frame, gid))
        if save:
            self.save_ids()
        self.relayout()

    def _read_cfg(self):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                d = json.load(f)
            return d if isinstance(d, dict) else {}
        except Exception:
            return {}

    def detect_ids(self, auto=False):
        """Add every Ginger ID found in the titles of the open Ginger windows."""
        if not self.backend:
            if not auto:
                self.log("Detecting IDs only works on Windows.")
            return
        try:
            found = detect_ginger_ids(self.backend.list_windows(), os.getpid())
        except Exception as e:
            self.log(f"ERROR: could not scan the open windows: {e!r}")
            return
        if not found:
            if not auto:
                self.log("No Ginger window found. Open GingerBitmapPro and sign in first.")
            return
        have = {r.v_id.get().strip() for r in self.rows}
        new = [i for i in found if i not in have]
        if not new:
            if not auto:
                self.log("All open Ginger IDs are already in the list.")
            return
        for gid in new:
            blank = next((r for r in self.rows if not r.v_id.get().strip() and not r.running), None)
            if blank is not None:
                blank.v_id.set(gid)
            else:
                self.add_row(gid, save=False)
        self.save_ids()
        self._refresh_group()
        self.relayout()
        self.log(f"Detected {len(new)} Ginger ID(s): {', '.join(new)}")

    def load_ids(self):
        return [str(x) for x in self.cfg.get("ids", [])]

    def save_ids(self):
        """Saves the IDs plus hotkeys and tracker look (same file as before)."""
        try:
            self.cfg["ids"] = [r.v_id.get().strip() for r in self.rows if r.v_id.get().strip()]
            self.cfg["hotkeys"] = {str(h): t for h, t in self.hk_good.items()}
            self.cfg["settings"] = {k: v.get() for k, v in self.settings_vars.items()}
            try:
                if self.root.state() == "normal":
                    self.cfg["window"] = f"{self.root.winfo_width()}x{self.root.winfo_height()}"
            except Exception:
                pass
            if self.tracker_win is not None:
                self.cfg["tracker"] = self.tracker_win.settings()
                self.cfg["tracker_open"] = self.tracker_win.visible()
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f)
        except Exception:
            pass

    def _save_soon(self):
        """Debounced save while typing in the Settings window."""
        if self._save_job is None:
            self._save_job = self.root.after(500, self._flush_save)

    def _flush_save(self):
        self._save_job = None
        self.save_ids()

    def show_settings(self):
        if self.settings_win is None:
            self.settings_win = SettingsWindow(self)
        self.settings_win.show()

    def apply_all_hotkeys(self):
        for hid in list(self.v_hk):
            self.apply_hotkey(hid)

    # --- hotkeys
    def _footer_text(self):
        h = self.hk_good
        return (f"Hotkeys:  Start all {h[HK_START]}   \u2022   Stop all {h[HK_STOP]}   \u2022   "
                f"Tracker {h[HK_TRACKER]}\n"
                "The tool pauses while you are working   \u2022   Ctrl + mouse wheel to zoom")

    def apply_hotkey(self, hid):
        text = self.v_hk[hid].get().strip()
        if text == self.hk_good[hid]:
            return
        if parse_hotkey(text) is None:
            self.log(f"Invalid hotkey '{text}'. Use a modifier plus a key, e.g. Ctrl+Alt+S or Ctrl+Shift+F9")
            self.v_hk[hid].set(self.hk_good[hid])
            return
        norm = parse_hotkey(text)
        if any(o != hid and parse_hotkey(t) == norm for o, t in self.hk_good.items()):
            self.log(f"Hotkey '{text}' is already used by another action")
            self.v_hk[hid].set(self.hk_good[hid])
            return
        self.hk_good[hid] = text
        if self.hotkeys is not None:
            self.hotkeys.set(hid, text)
        self.canvas.itemconfigure(self.footer, text=self._footer_text())
        self.log(f"Hotkey set: {text}")
        self.save_ids()

    def on_hotkey(self, hid):
        if hid == HK_STOP:
            self.stop_all()
        elif hid == HK_START:
            self.start_all()
        elif hid == HK_TRACKER:
            self.toggle_tracker()

    # --- tracker / report
    def toggle_tracker(self):
        if self.tracker_win is None:
            t = self.cfg.get("tracker", {}) if isinstance(self.cfg.get("tracker"), dict) else {}
            self.tracker_win = TrackerWindow(self, t.get("alpha", 90), t.get("scale", 100),
                                             t.get("topmost", True))
            self.save_ids()
        else:
            self.tracker_win.toggle()
            self.save_ids()

    def clear_history(self):
        if messagebox.askyesno("Clear history", "Delete all completed-task history and running timers?",
                               parent=self.root):
            self.tracker.clear()
            self.pull.clear()
            self.log("Task history cleared")
            if self.tracker_win is not None:
                self.tracker_win.refresh()

    def export_report(self):
        from tkinter import filedialog
        tr = self.tracker
        if not tr.done and not tr.active:
            messagebox.showinfo("Export report", "No tasks tracked yet.", parent=self.root)
            return
        path = filedialog.asksaveasfilename(
            parent=self.root, title="Save report", defaultextension=".xlsx",
            initialfile=time.strftime("Ginger_Report_%Y-%m-%d.xlsx"),
            filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            write_xlsx(path, tr.report_sheets())
            self.log(f"Report saved: {path}")
        except Exception as e:
            self.log(f"ERROR: could not save the report: {e!r}")
            messagebox.showerror("Export report", f"Could not save the report:\n{e}", parent=self.root)

    def read_settings(self):
        try:
            return (float(self.v_wait.get()), float(self.v_delay.get()),
                    int(self.v_max.get()), max(0.0, float(self.v_idle.get())))
        except ValueError:
            self.log("Please enter valid numbers in Settings.")
            return None

    def start_all(self):
        self.save_ids()
        self.global_pause = False
        for r in list(self.rows):
            r.start()

    def stop_all(self):
        self.global_pause = False
        for r in self.rows:
            r.stop()

    def pause_all(self):
        """Pause every puller (remembers which ones to restart on Resume)."""
        if self.global_pause:
            return
        self.global_pause = True
        n = 0
        for r in self.rows:
            if r.running:
                r.held, r.auto_state = True, None
                r.stop_evt.set()
                n += 1
            elif r.auto_state in ("paused", "pulled"):
                r.held = True
        self.log(f"All pullers paused ({n} were running)")

    def resume_all(self):
        if not self.global_pause:
            return
        self.global_pause = False
        tr = self.tracker
        busy = bool(tr.active or tr.pending)
        n = 0
        for r in list(self.rows):
            if not r.held:
                continue
            r.held = False
            rg = r.v_id.get().strip()
            if r.running or not rg or rg in tr.active or rg in tr.pending:
                continue                      # that ID is working on a task: resumes on Submiting
            if busy and self._group_on:
                r.auto_state = "paused"
                r.status.set("Paused (resumes on Submit)")
            else:
                r.start()
                n += 1
        self.log(f"Pullers resumed ({n} started)")

    def toggle_pause(self):
        self.resume_all() if self.global_pause else self.pause_all()

    def get_uia(self, force=False):
        """Start the UI Automation helpers on demand (None = keyboard mode)."""
        if (not self.v_bg.get() and not force) or not IS_WINDOWS:
            return None
        if getattr(self, "_uia", None) is None:
            pool = UiaPool()
            err = pool.start()
            if err:
                pool.close()
                self.log(f"Background mode unavailable ({err}). "
                         "Run: pip install pywinauto  -> using keyboard mode.")
                return None
            self._uia = pool
        return self._uia

    def show_info(self, parent=None):
        messagebox.showinfo(
            "Settings Info",
            "High network latency (slow or unstable connection):\n"
            "Increase \"Wait for warning after Ctrl+D\" so the tool waits longer "
            "for the warning before it decides the task is downloading.\n\n"
            "Slow computer:\n"
            "Increase \"Pause between attempts\" to give Ginger more time to "
            "respond between retries.\n\n"
            "Pull with Ginger's Auto Download:\n"
            "The tool switches Ginger's own \"Toogle Auto Download\" button on in the "
            "background (no focus needed) and just watches for the \"Downloading\" window. "
            "Before pressing Start, make sure Auto Download is OFF in Ginger, because the "
            "button state cannot be read. \"Auto Download stays ON after a pull\" tells the "
            "tool what Ginger does after a pull; untick it if Ginger switches it off by itself. "
            "Untick the main option to use the Ctrl+D retry method instead (the idle wait, "
            "Background mode and Keyboard fallback settings only apply to that method).\n\n"
            "Team mode (2 or more IDs):\n"
            "All pullers run until one of them pulls a task (Downloading). The others "
            "then pause (their Auto Download is switched off). When Ginger's \"Submiting\" window appears (exact title), every paused "
            "puller (and the one that pulled) starts again immediately. You can press "
            "Start on a paused ID at any time. With a single ID, nothing changes.\n\n"
            "Detect IDs:\n"
            "Looks at the open GingerBitmapPro windows and adds their Ginger IDs for you "
            "(it also does this automatically the first time you start the app).\n\n"
            "Task Tracker, hotkeys and report:\n"
            "After an ID pulls a task, its timer starts only when the \"Downloading\" window has closed "
            "(a pull that never shows a Downloading window, or where the Warning comes back, is "
            "ignored as a false pull and pulling continues). The timer stops when that "
            "ID's exact \"Submiting\" window appears; each of those counts as one completed task. "
            "\"Task Tracker\" opens a separate window with live timers, counts, opacity and size "
            "sliders and a \"Pause all pullers\" button. If a Ginger window closes by itself, that ID's "
            "task timer pauses and continues when the window is back. \"Export Excel\" saves a report (summary + every task). Hotkeys work in any "
            "app: type a new one (modifier + key, e.g. Ctrl+Alt+G) and press Enter.\n\n"
            "Wait until I'm idle:\n"
            "Ginger pulls itself to the front on every attempt, so the tool waits "
            "until you have not touched the mouse or keyboard for this many seconds "
            "before each attempt. Set 0 to turn this off.\n\n"
            "Background mode:\n"
            "Clicks Ginger's buttons directly so you can keep working in other "
            "windows. Turn it off to use the keyboard method instead.\n\n"
            "Keyboard fallback:\n"
            "If background clicks fail, the tool may bring Ginger to the front and "
            "use real keys. Turn this off if Ginger runs on a separate Windows "
            "virtual desktop, so the tool never switches your desktop.",
            parent=parent or self.root)

    def show_feedback(self):
        if self.feedback_win is None:
            self.feedback_win = FeedbackWindow(self)
        self.feedback_win.show()

    def toggle_log(self):
        self.log_visible = not self.log_visible
        self.log_card.set_visible(self.log_visible)
        self.hide_btn.configure(text="Hide" if self.log_visible else "Show")
        self.relayout()

    def clear_log(self):
        self.logbox.configure(state="normal")
        self.logbox.delete("1.0", "end")
        self.logbox.configure(state="disabled")

    # --- logging / events
    def log(self, msg):
        self.q.put(("log", f"[{time.strftime('%H:%M:%S')}] {msg}"))

    @staticmethod
    def _tag(msg):
        m = msg.lower()
        if "error" in m or "failed" in m:
            return "err"
        if "downloading" in m or "pulled" in m or "yes via" in m or "yes clicked" in m:
            return "ok"
        if "waiting" in m or "pausing" in m or "paused" in m or "not confirmed" in m or "did not" in m:
            return "warn"
        if "started" in m or "resumed" in m or "resuming" in m or "auto download turned on" in m:
            return "info"
        return ()

    def _refresh_group(self):
        ids = [r.v_id.get().strip() for r in self.rows if r.v_id.get().strip()]
        self.ids_cache = ids
        self._group_on = bool(self.v_group.get()) and len(set(ids)) >= 2

    def on_pulled(self, row):
        """Worker thread: one ID pulled a task -> pause the other running pullers."""
        if not self._group_on:
            return
        paused = []
        for r in list(self.rows):
            if r is not row and r.running:
                r.auto_state = "paused"
                r.stop_evt.set()
                paused.append(r.gid)
        if paused:
            self.log(f"[{row.gid}] pulled a task -> pausing: {', '.join(paused)}")

    def on_pull_event(self, ev):
        """Tk thread: result of watching a pulled task's Downloading window."""
        kind, gid = ev[0], ev[1]
        self.tracker.pending.pop(gid, None)
        if kind == "started":
            if self.tracker.start(gid, ev[2]):
                self.log(f"[{gid}] Download finished - task timer started")
            return
        # false pull: nothing was really pulled -> keep pulling
        if self.global_pause:
            self.log(f"[{gid}] False pull ignored ({ev[2]}) - pullers are paused")
            for r in self.rows:
                if r.gid == gid and not r.running:
                    r.held = True
                    r.status.set("Paused (by you)")
            return
        tr = self.tracker
        busy = [x for x in set(list(tr.active) + list(tr.pending)) if x != gid]
        self.log(f"[{gid}] False pull ignored ({ev[2]})" +
                 (" - staying paused while another ID has a task" if busy and self._group_on
                  else " - pulling again"))
        for r in list(self.rows):
            rg = r.v_id.get().strip()
            if r.running or not rg or rg in tr.active or rg in tr.pending:
                continue                          # never restart an ID that is working on a task
            if rg == gid or r.auto_state in ("paused", "pulled"):
                if busy and self._group_on:
                    r.auto_state = "paused"
                    r.status.set("Paused (resumes on Submit)")
                else:
                    r.start(auto_resume=True)

    def handle_submitting(self, gid):
        """Tk thread: a Submitting window appeared -> restart paused/pulled pullers."""
        if not self._group_on or self.global_pause:
            return
        todo = [r for r in self.rows if not r.running and r.auto_state in ("paused", "pulled")]
        if todo:
            self.log(f"Submitting detected ({gid}) -> resuming {len(todo)} puller(s)")
            for r in todo:
                r.start(auto_resume=True)

    def _pump(self):
        self._refresh_group()
        tr = self.tracker
        self.guard_state = ([g for g in tr.active if not tr.is_paused(g)],
                            [g for g in tr.active if tr.is_paused(g)])
        tr.heartbeat()
        txt = f"Completed: {self.tracker.count()}  (today {self.tracker.count(today=True)})"
        if txt != self._done_text:
            self._done_text = txt
            self.lbl_done.configure(text=txt)
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self.log_lines.append(val)
                    if len(self.log_lines) > 4000:
                        del self.log_lines[:1000]
                    self.logbox.configure(state="normal")
                    self.logbox.insert("end", val + "\n", self._tag(val))
                    self.logbox.see("end")
                    self.logbox.configure(state="disabled")
                elif kind == "hotkey":
                    self.on_hotkey(val)
                elif kind == "pulled":
                    gid, ts, seen = val
                    if gid not in self.tracker.active:
                        self.tracker.pending[gid] = ts
                        self.pull.add(gid, ts, seen)
                        self.log(f"[{gid}] Task pulled - the timer starts when its download finishes")
                elif kind == "pullev":
                    self.on_pull_event(val)
                elif kind == "guard":
                    ev, gid, t0 = val
                    if ev == "gone" and self.tracker.pause(gid, t0):
                        self.log(f"[{gid}] Ginger window closed - task timer paused")
                    elif ev == "back" and self.tracker.resume(gid, t0):
                        self.log(f"[{gid}] Ginger window is back - task timer resumed")
                elif kind == "submitting":
                    gid, ts = val if isinstance(val, tuple) else (val, None)
                    if self.pull.drop(gid) | (self.tracker.pending.pop(gid, None) is not None):
                        self.log(f"[{gid}] Submiting appeared before the download was confirmed - ignored")
                    rec = self.tracker.complete(gid, ts)
                    if rec:
                        self.log(f"[{gid}] Task completed in {fmt_dur(rec['seconds'])} "
                                 f"(#{self.tracker.count(gid)} for this ID, {self.tracker.count()} total)")
                    else:
                        self.log(f"[{gid}] Submiting seen but no task timer was running (not counted)")
                    self.handle_submitting(gid)
                elif kind == "done":
                    row, gid, (reason, attempts) = val
                    row.finished(reason, attempts)
                    if reason == "downloading":
                        self._alert(f"ID {gid}: task is downloading!",
                                    f"Ginger ID {gid} started downloading after {attempts} attempt(s).\n"
                                    "Automation for this ID has stopped.")
                    elif reason == "error":
                        self._alert(f"ID {gid}: stopped", "An error occurred. Check the log.", short=True)
        except queue.Empty:
            pass
        self.root.after(100, self._pump)

    def _alert(self, title, text, short=False):
        if self.v_sound.get() and self.backend:
            threading.Thread(target=self.backend.beep, daemon=True).start()  # one beep only
        if self.v_popup.get():
            self.root.deiconify()
            self.root.lift()
            self.root.attributes("-topmost", True)
            try:
                messagebox.showinfo(title, text, parent=self.root)
            finally:
                self.root.attributes("-topmost", False)

    def on_close(self):
        self.save_ids()
        self.tracker.save()
        if self.hotkeys is not None:
            self.hotkeys.stop_evt.set()
        live = [r for r in self.rows if r.running]
        for r in self.rows:
            r.stop_evt.set()
        end = time.time() + 6                  # give runners time to switch Auto Download OFF
        for r in live:
            try:
                r.thread.join(max(0.0, end - time.time()))
            except Exception:
                pass
        if getattr(self, "_uia", None):
            self._uia.close()
        self.root.destroy()


# --------------------------------------------------------------------------
# App icon (embedded, so the single .exe needs no extra files). Same artwork as
# ginger_task_puller.ico / .png next to the script.
# --------------------------------------------------------------------------
ICON_PNG_B64 = {
    32: (
        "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"
        "Qw1QAAAAAElFTkSuQmCC"
    ),
    48: (
        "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"
    ),
    64: (
        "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"
    ),
    80: (
        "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"
        "QtuqlvSOAAAAAElFTkSuQmCC"
    ),
    96: (
        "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"
    ),
    128: (
        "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"
        "xMLsJGevatE3VGPi5A9iJ3sd6+7YzdgtPyBpNlK8mknNmPhrlEk7E/UVoljCdp/JnkOPsGfP3pn9HLILMfh26H4ZNlgOu5oY"
        "Kx2ty2z4opDOLU3fgFdqMTh/HgkCmcszXU8Ix6cgew4k810XsA3YaBMnWuOk33oOJm6AStW9/yTp0N90Zg3xoDAH5r8Ael/u"
        "UBUmXSNm7DHVVEfHZlz3Txd5NjyNnqEePE+xJD9MrXIX4/tCFi3qI1x0EbuSBmHUoD4+AYc3Ur53DuVW2hBqj+8bM2vc284Q"
        "fDGrmhtI9q0+jeFPXk35hn+j9affIwo5hJBYmU4GpU+dNRkk0id4CL+ICYYoLjqRt37utdSOW8aTh4Ey5OpwoAwHjgJ9QA2o"
        "RAgVYPfcwfJFOb74uc9gTTIDlTrGs7iTr40hm81w51828fPLv48aejX2rOugvM0RSFqwMo/xuiHXA8Uhh0skcf13O2uYQWTx"
        "zBjJxJN87UOv51OXnU+zFZPL+Lz7s9dz3cOP4K1aR5IRbkXarM/cXlcjPIWtraereJhv/uu7KOR9dJKk08UpzMpYxiamueeh"
        "rdx+15XIeDMs/lhKZGKONSfp+7PWolSCnnya884/k7tu/CJxrAkyPv/49Rv5w+/vZ9uDXyGOE7KZgB/+4i988kPfQHkSHVg3"
        "Rp8G5TNwNTvD8D37b7a5FC3oDU1G9wbk3vrPqLpAP/U4ZHtB2xmYGLPrABYsHkJ5WNWF33ccb/vGO9lW7OOB+xy5My2gaREN"
        "kA0LdYGpCqzxka0yZnQHr377K/mbt72S/7f/Hnp6D0LnkCKPLiyA3CBGp2BMkpTirA2A9BAymBlcag+pKI9kajvEI7zkzBVI"
        "z6dQ9IiN4LEnnsI0ptHVdKWsDpxZF5IOzksolI0wRzaw7uw5vP9tL/y/vudPffj1XHH1PXzoo19GZVZgh97i5iaFSn1MSr9k"
        "NUL4yGgSXT3AWae9hmzWQ0mDH0jWP7WZF6wdIpf13Sytr3hs/dPYeApiH2IPKDhgq3BoJ3Q9XTlfmEEn2xkAqpC+e34xwpbr"
        "NG9roV7xIdi1D6GNWyMz69+sZpAjjhGeh9FFVr/2bJ7L9fHAAzEycNGozYAIBLaUKny6eZxdYPc+AqLKSy94IdYaklijPIXW"
        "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"
        "RK5CYII="
    ),
}

def _report_crash(exc_text):
    """Never fail silently (pythonw has no console): write a log and show a message."""
    try:
        with open(os.path.join(app_dir(), "ginger_error.log"), "a", encoding="utf-8") as f:
            f.write(time.strftime("[%Y-%m-%d %H:%M:%S]\n") + exc_text + "\n")
    except Exception:
        pass
    try:
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror("Auto Downloader crashed",
                             "The app hit an error and has to close.\n\n"
                             "Details were saved to ginger_error.log next to the program.\n\n"
                             + exc_text[-900:], parent=r)
        r.destroy()
    except Exception:
        pass


def main():
    import traceback
    try:
        _main()
    except Exception:
        _report_crash(traceback.format_exc())


def _main():
    import traceback
    if IS_WINDOWS:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)   # crisp text on high-DPI screens
        except Exception:
            pass
    if IS_WINDOWS:
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("GingerBitmapPro.TaskPuller")
        except Exception:
            pass
    root = tk.Tk()
    app = App(root)

    def on_cb_error(exc, val, tb):        # errors inside button clicks etc.: log, keep running
        text = "".join(traceback.format_exception(exc, val, tb))
        try:
            with open(os.path.join(app_dir(), "ginger_error.log"), "a", encoding="utf-8") as f:
                f.write(time.strftime("[%Y-%m-%d %H:%M:%S]\n") + text + "\n")
            app.log("Internal error - details in ginger_error.log")
        except Exception:
            pass

    root.report_callback_exception = on_cb_error
    root.mainloop()


if __name__ == "__main__":
    if "--uia-helper" in sys.argv:
        helper_main()
    else:
        main()
