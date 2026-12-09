"""
Ginger UIA probe #2 - finds out WHAT pops Ginger to the front and WHEN.

Setup (once):   pip install pywinauto
Run:            python ginger_uia_probe2.py
It clicks "Acquire New Task" in the background (up to 8 times, answering the
'Warning' with Yes), and records a timeline of which window is in front.
Saves: ginger_uia_report2.txt  (send me that file)

Before the countdown ends: click on another app (e.g. Notepad) and leave it
in front. Do not touch the mouse/keyboard until it says Done.
"""
import ctypes
import os
import sys
import time
from ctypes import wintypes

if not sys.platform.startswith("win"):
    sys.exit("Run this on the Windows PC where Ginger is open.")
try:
    from pywinauto import Desktop
    from pywinauto.controls.uiawrapper import UIAWrapper
    from pywinauto.uia_element_info import UIAElementInfo
except ImportError:
    sys.exit("pywinauto is missing. Run:  pip install pywinauto   then try again.")

REPORT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ginger_uia_report2.txt")
lines = []
T0 = time.time()


def out(msg=""):
    line = f"[{time.time() - T0:7.2f}s] {msg}"
    print(line)
    lines.append(line)


def save():
    with open(REPORT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


u = ctypes.WinDLL("user32")
u.GetForegroundWindow.restype = ctypes.c_void_p
u.GetWindowTextW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR, ctypes.c_int]
u.GetClassNameW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR, ctypes.c_int]
u.GetWindowThreadProcessId.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
u.IsWindowVisible.argtypes = [ctypes.c_void_p]
Enum = ctypes.WINFUNCTYPE(wintypes.BOOL, ctypes.c_void_p, ctypes.c_void_p)


def info(h):
    t = ctypes.create_unicode_buffer(256)
    c = ctypes.create_unicode_buffer(128)
    pid = wintypes.DWORD()
    u.GetWindowTextW(h, t, 256)
    u.GetClassNameW(h, c, 128)
    u.GetWindowThreadProcessId(h, ctypes.byref(pid))
    return t.value, c.value, pid.value


def fg():
    h = u.GetForegroundWindow()
    t, c, p = info(h) if h else ("", "", 0)
    return h, t, c, p


def windows_of(pid):
    res = []

    def cb(h, _):
        if u.IsWindowVisible(h):
            t, c, p = info(h)
            if p == pid and t:
                res.append((h, t))
        return True

    u.EnumWindows(Enum(cb), 0)
    return res


def find_button(win, prefix):
    for c in win.descendants():
        if c.element_info.control_type == "Button":
            n = (c.element_info.name or "").replace("&", "").strip().lower()
            if n.startswith(prefix):
                return c
    return None


def watch(seconds, pid, label):
    """Sample every 50 ms; print only changes of foreground / Ginger windows."""
    last_fg = last_w = None
    end = time.time() + seconds
    while time.time() < end:
        h, t, c, p = fg()
        key = (h, t)
        if key != last_fg:
            out(f"   {label}: FOREGROUND -> {t!r} class={c!r} {'(GINGER)' if p == pid else '(other app)'}")
            last_fg = key
        w = sorted(t2 for _, t2 in windows_of(pid))
        if w != last_w:
            out(f"   {label}: Ginger windows now: {w}")
            last_w = w
        names = [t2.lower() for _, t2 in windows_of(pid)]
        if "warning" in names or any(n == "downloading" for n in names):
            time.sleep(0.15)
            return
        time.sleep(0.05)


def main():
    gid = (sys.argv[1] if len(sys.argv) > 1 else input("Ginger ID: ")).strip()
    desk = Desktop(backend="uia")
    wins = [w for w in desk.windows() if gid in (w.window_text() or "") and w.is_visible()]
    if not wins:
        out(f"No visible window with '{gid}'.")
        return save()
    mw = wins[0]
    pid = mw.element_info.process_id
    out(f"Window: {mw.window_text()[:60]!r} pid={pid}")
    btn = find_button(mw, "acquire new task")
    if not btn:
        out("Acquire button not found.")
        return save()
    out("Acquire button found.")

    print("\nIn 8 seconds the test starts. Click on another app NOW and leave it in front.")
    time.sleep(8)
    h, t, c, p = fg()
    out(f"START. Foreground: {t!r} class={c!r} {'(GINGER)' if p == pid else '(other app)'}")

    for n in range(1, 9):
        out(f"--- Attempt {n}: invoke Acquire")
        t1 = time.time()
        try:
            btn.invoke()
            out(f"   invoke returned after {time.time() - t1:.2f}s")
        except Exception as e:
            out(f"   invoke failed: {e!r}")
            break
        watch(5, pid, f"A{n}")
        names = [t2.lower() for _, t2 in windows_of(pid)]
        if "warning" in names:
            dlg = next(hh for hh, t2 in windows_of(pid) if t2.lower() == "warning")
            out("   Warning dialog present -> invoking Yes")
            try:
                w = UIAWrapper(UIAElementInfo(dlg))
                yes = find_button(w, "yes")
                out(f"   Yes button found: {bool(yes)}")
                t2 = time.time()
                if yes:
                    yes.invoke()
                    out(f"   Yes invoke returned after {time.time() - t2:.2f}s")
            except Exception as e:
                out(f"   Yes click failed: {e!r}")
            watch(1.0, pid, f"Y{n}")
            time.sleep(0.5)
            continue
        if "downloading" in names:
            out("   Downloading window -> done (this is the normal stop condition)")
        else:
            out("   Neither Warning nor Downloading appeared")
        break

    h, t, c, p = fg()
    out(f"END. Foreground: {t!r} class={c!r} {'(GINGER)' if p == pid else '(other app)'}")
    out("Done. Report saved to " + REPORT)
    save()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        out(f"Unexpected error: {e!r}")
        save()
    input("\nPress Enter to close...")
