"""
Ginger UI Automation probe
--------------------------
Tests whether the Ginger app's buttons can be clicked WITHOUT bringing the
window to the front (so you can keep working elsewhere).

Setup (once, in Command Prompt):    pip install pywinauto
Run:                                python ginger_uia_probe.py
Then follow the prompts. It saves everything it sees to ginger_uia_report.txt
(send me that file + what the screen showed).
"""
import ctypes
import os
import sys
import time

if not sys.platform.startswith("win"):
    sys.exit("Run this on the Windows PC where Ginger is open.")

try:
    from pywinauto import Desktop
except ImportError:
    sys.exit("pywinauto is missing. Run:  pip install pywinauto   then try again.")

REPORT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ginger_uia_report.txt")
lines = []


def out(msg=""):
    print(msg)
    lines.append(str(msg))


def save():
    with open(REPORT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


user32 = ctypes.WinDLL("user32")
user32.GetForegroundWindow.restype = ctypes.c_void_p


def fg_title():
    h = user32.GetForegroundWindow()
    buf = ctypes.create_unicode_buffer(256)
    user32.GetWindowTextW(ctypes.c_void_p(h), buf, 256)
    return buf.value


def has_invoke(c):
    try:
        c.iface_invoke
        return True
    except Exception:
        return False


def describe(c):
    try:
        i = c.element_info
        r = c.rectangle()
        return (f"type={i.control_type!s:<12} name={i.name!r:<34} id={i.automation_id!r:<16} "
                f"class={i.class_name!r:<22} rect=({r.left},{r.top},{r.right},{r.bottom}) "
                f"invoke={has_invoke(c)} enabled={c.is_enabled()}")
    except Exception as e:
        return f"<error {e!r}>"


def dump(win, limit=500):
    items = []
    try:
        for c in win.descendants()[:limit]:
            items.append(c)
    except Exception as e:
        out(f"  could not list controls: {e!r}")
    return items


def main():
    gid = (sys.argv[1] if len(sys.argv) > 1 else input("Ginger ID (as in the window title): ")).strip()
    desk = Desktop(backend="uia")
    wins = [w for w in desk.windows() if gid in (w.window_text() or "") and w.is_visible()]
    if not wins:
        out(f"No visible window with '{gid}' in its title.")
        return save()
    main_win = wins[0]
    pid = main_win.element_info.process_id
    out(f"[1] Found window: {main_win.window_text()!r}")
    out(f"    pid={pid} class={main_win.element_info.class_name!r} "
        f"framework={main_win.element_info.framework_id!r}")

    out("\n[2] Controls inside the Ginger window (invoke=True means it can be clicked without focus):")
    items = dump(main_win)
    out(f"    {len(items)} controls listed")
    top = main_win.rectangle().top
    toolbar = []
    for c in items:
        d = describe(c)
        out("    " + d)
        try:
            r = c.rectangle()
            if r.top - top < 110 and c.element_info.control_type in ("Button", "MenuItem", "SplitButton"):
                toolbar.append(c)
        except Exception:
            pass

    out("\n[3] Likely toolbar buttons (top of window):")
    if not toolbar:
        out("    none found -> Ginger may not expose its buttons to UI Automation.")
        out("    (see the control list above; send me ginger_uia_report.txt)")
        return save()
    for n, c in enumerate(toolbar, 1):
        out(f"    {n}. {describe(c)}")
    save()

    ans = input("\nWhich number is the 'Acquire New Task' (download) button? (0 = skip test): ").strip()
    if not ans.isdigit() or int(ans) == 0 or int(ans) > len(toolbar):
        out("Test skipped.")
        return save()
    btn = toolbar[int(ans) - 1]

    print("\nIn 6 seconds I will click it WITHOUT focusing Ginger.")
    print("Click on another app (e.g. Notepad) NOW and leave it in front.")
    time.sleep(6)
    before = fg_title()
    out(f"\n[4] Foreground window before click: {before!r}")
    try:
        btn.invoke()
        out("    invoke() worked.")
    except Exception as e:
        out(f"    invoke() failed: {e!r}")
        try:
            btn.iface_toggle.Toggle()
            out("    toggle worked.")
        except Exception as e2:
            out(f"    toggle failed too: {e2!r}")
    time.sleep(1.5)
    after = fg_title()
    out(f"    Foreground window after click:  {after!r}")
    out("    Focus stolen? " + ("NO (good)" if after == before else "YES (Ginger came to front)"))

    out("\n[5] Looking for the 'Warning' dialog of the same Ginger process...")
    dlg = None
    for _ in range(10):
        for w in desk.windows():
            if w.element_info.process_id == pid and (w.window_text() or "").strip().lower() == "warning":
                dlg = w
                break
        if dlg:
            break
        time.sleep(0.3)
    if not dlg:
        out("    No warning appeared (task may be downloading, or click did nothing).")
        out("    Look at the Ginger window and tell me what happened.")
        return save()
    out("    Warning dialog found. Controls:")
    for c in dump(dlg):
        out("    " + describe(c))
    yes = None
    for c in dump(dlg):
        if c.element_info.control_type == "Button" and "yes" in (c.element_info.name or "").lower():
            yes = c
    if not yes:
        out("    No 'Yes' button found by name.")
        return save()
    before = fg_title()
    try:
        yes.invoke()
        out("    Clicked 'Yes' with invoke().")
    except Exception as e:
        out(f"    Yes invoke() failed: {e!r}")
    time.sleep(1)
    out(f"    Foreground before/after: {before!r} -> {fg_title()!r}")
    out("    Dialog closed? " + ("YES" if not [w for w in desk.windows()
        if w.element_info.process_id == pid and (w.window_text() or "").strip().lower() == "warning"] else "NO"))
    out("\nDone. Report saved to: " + REPORT)
    save()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        out(f"Unexpected error: {e!r}")
        save()
    input("\nPress Enter to close...")
