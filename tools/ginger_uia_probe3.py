"""
Ginger UIA probe #3 - LISTEN to Ginger's built-in "Toogle Auto Download".

Setup (once):   pip install pywinauto
Run:            python ginger_uia_probe3.py            (listen mode, 90 s)
                python ginger_uia_probe3.py --click    (we flip the toggle for you, in the background)
                python ginger_uia_probe3.py --seconds 180

LISTEN mode: the script only watches. Turn Auto Download ON yourself in Ginger,
then go work in another app. It records, with timestamps:
  - the Auto Download button state (on/off) and name
  - every window Ginger opens/closes (Warning, Downloading, Submiting ...)
  - which window is in front (does Ginger pull itself to the front?)
  - changes of Ginger's main window title (a pulled task changes "Project Info")
  - how many items the Tasks list holds
CLICK mode: same, but the script presses the toggle itself (no focus needed).

Saves: ginger_uia_report3.txt  (send me that file)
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
except ImportError:
    sys.exit("pywinauto is missing. Run:  pip install pywinauto   then try again.")

HERE = os.path.dirname(os.path.abspath(__file__))
REPORT = os.path.join(HERE, "ginger_uia_report3.txt")
lines, T0 = [], time.time()


def out(msg=""):
    line = f"[{time.time() - T0:7.1f}s] {msg}"
    print(line)
    lines.append(line)


def save():
    with open(REPORT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


u = ctypes.WinDLL("user32")
u.GetForegroundWindow.restype = ctypes.c_void_p
u.GetWindowTextW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR, ctypes.c_int]
u.GetWindowThreadProcessId.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
u.IsWindowVisible.argtypes = [ctypes.c_void_p]
Enum = ctypes.WINFUNCTYPE(wintypes.BOOL, ctypes.c_void_p, ctypes.c_void_p)


def title_pid(h):
    t = ctypes.create_unicode_buffer(300)
    pid = wintypes.DWORD()
    u.GetWindowTextW(h, t, 300)
    u.GetWindowThreadProcessId(h, ctypes.byref(pid))
    return t.value, pid.value


def fg():
    h = u.GetForegroundWindow()
    return (h, *title_pid(h)) if h else (0, "", 0)


def windows_of(pid):
    res = []

    def cb(h, _):
        if u.IsWindowVisible(h):
            t, p = title_pid(h)
            if p == pid and t:
                res.append((h, t))
        return True

    u.EnumWindows(Enum(cb), 0)
    return res


def norm(s):
    return "".join(ch for ch in (s or "").lower() if ch.isalnum())


def find_toggle(win):
    for c in win.descendants():
        if c.element_info.control_type == "Button" and "autodownload" in norm(c.element_info.name):
            return c
    return None


def toggle_info(btn):
    """Everything we can learn about on/off state of the button."""
    info = {}
    try:
        info["name"] = btn.element_info.name
    except Exception as e:
        info["name"] = f"<{e!r}>"
    try:
        info["toggle"] = btn.get_toggle_state()        # 0 off, 1 on, 2 indeterminate
    except Exception:
        info["toggle"] = None
    try:
        info["legacy_state"] = btn.legacy_properties().get("State")
    except Exception:
        info["legacy_state"] = None
    return info


def main():
    click = "--click" in sys.argv
    seconds = 90
    if "--seconds" in sys.argv:
        seconds = int(sys.argv[sys.argv.index("--seconds") + 1])
    gid = next((a for a in sys.argv[1:] if a.isdigit() and a != str(seconds)), None) or input("Ginger ID: ").strip()

    desk = Desktop(backend="uia")
    wins = [w for w in desk.windows() if gid in (w.window_text() or "") and w.is_visible()]
    if not wins:
        out(f"No visible Ginger window with '{gid}'.")
        return save()
    mw = wins[0]
    pid = mw.element_info.process_id
    out(f"Window: {mw.window_text()[:80]!r} pid={pid}")
    btn = find_toggle(mw)
    if not btn:
        out("Auto Download button NOT found (looked for a Button whose name contains 'Auto Download').")
        return save()
    out(f"Auto Download button found. Initial info: {toggle_info(btn)}")
    tree = None
    for c in mw.descendants():
        if c.element_info.control_type == "Tree":
            tree = c
            break

    if click:
        print("\nIn 8 seconds I press the Auto Download toggle in the BACKGROUND.")
        print("Click on another app (e.g. Notepad) now and leave it in front.")
        time.sleep(8)
        out(f"Foreground before click: {fg()[1]!r}")
        t1 = time.time()
        try:
            btn.invoke()
            out(f"invoke() returned after {time.time() - t1:.2f}s")
        except Exception as e:
            out(f"invoke() failed: {e!r}")
    else:
        print(f"\nLISTEN mode for {seconds}s. Turn Auto Download ON in Ginger yourself,")
        print("then switch to another app and work as usual. Don't close this window.")

    last = {"btn": None, "fg": None, "wins": None, "title": None, "tree": None}
    end = time.time() + seconds
    t_tree = 0
    while time.time() < end:
        try:
            ti = toggle_info(btn)
        except Exception:
            ti = {"gone": True}
        if ti != last["btn"]:
            out(f"BUTTON  {ti}")
            last["btn"] = ti

        h, t, p = fg()
        f_key = (h, t)
        if f_key != last["fg"]:
            out(f"FRONT   {t!r}  {'<-- GINGER' if p == pid else '(other app)'}")
            last["fg"] = f_key

        w = sorted(t2 for _, t2 in windows_of(pid))
        if w != last["wins"]:
            out(f"WINDOWS {w}")
            last["wins"] = w
            main_title = next((x for x in w if gid in x), None)
            if main_title and main_title != last["title"]:
                out(f"TITLE   {main_title[:140]!r}")
                last["title"] = main_title

        if tree is not None and time.time() - t_tree > 1.0:
            t_tree = time.time()
            try:
                n = len(tree.descendants())
            except Exception:
                n = None
            if n != last["tree"]:
                out(f"TASKS   list items: {n}")
                last["tree"] = n
        time.sleep(0.1)

    if click:
        ans = input("\nTurn Auto Download back OFF now? (y/n): ").strip().lower()
        if ans != "n":
            try:
                btn.invoke()
                out("Toggled again (OFF).")
            except Exception as e:
                out(f"Could not toggle back: {e!r}")
    out("Done. Report saved to " + REPORT)
    save()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        out(f"Unexpected error: {e!r}")
        save()
    input("\nPress Enter to close...")
