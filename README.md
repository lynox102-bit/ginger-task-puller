<div align="center">

# GingerBitmapPro Task Puller

**Automated task pulling, per-task time tracking and Excel reporting for GingerBitmapPro.**

![Version](https://img.shields.io/badge/version-1.0.0-4c6ef5)
![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-blue)
![Python](https://img.shields.io/badge/python-3.8%2B-3776ab)
![Visibility](https://img.shields.io/badge/source-private-red)

</div>

> **Private repository - internal use only.** Public downloads (the `.exe` only) live in
> `ginger-task-puller-releases`. By using the software you accept the [Usage Agreement](TERMS_OF_USE.md),
> [Disclaimer](DISCLAIMER.md) and [Privacy Notice](PRIVACY.md).

## Overview
A Windows desktop app (Python, tkinter, Windows UI Automation) that pulls tasks in GingerBitmapPro for one or more
Ginger IDs, alerts you when a task arrives, times each task and exports reports. It is shipped as a single `.exe`
built with PyInstaller.

<!-- Add screenshots to docs/images/ and reference them here, e.g. ![Main window](docs/images/main.png) -->

## Features
| Area | What it does |
| --- | --- |
| Pulling | Switches Ginger's own **Auto Download** on in the background (no focus stealing); classic Ctrl+D / Yes retry mode as fallback |
| Multi-ID | One row per Ginger ID with its own Start / Stop; IDs matched by the ID in the window title; **Detect IDs** adds the IDs of the open Ginger windows automatically |
| Team mode | 2+ IDs: all pull until one gets a task, the others pause; all resume on the exact **"Submiting"** window |
| Task timer | Starts when the **Downloading** window closes; false pulls ignored; pauses while the Ginger window is closed |
| Task Tracker | Separate window: live timers, counts, today / average, opacity + size sliders, always-on-top, **Pause / Resume all pullers** |
| Reports | Excel export (Summary + Tasks sheets, incl. paused time) - no extra packages needed |
| Alerts | One beep and optional popup; idle-wait so the tool never types over you (classic mode) |
| Hotkeys | Start all `Ctrl+Alt+G`, Stop all `Ctrl+Alt+S`, Tracker `Ctrl+Alt+T` (all changeable) |
| UI | Scalable glass-style window, Settings in their own window, settings remembered |
| Feedback | Built-in form; optional log with disclaimer, ID / user-name masking and preview |

## How it works
```
Start -> toggle Ginger "Auto Download" (UI Automation) -> watch for the "Downloading" window
      -> task pulled: alert, pause the other IDs (team mode)
      -> "Downloading" window closes -> task timer starts
      -> user submits -> "Submiting" window -> timer stops, count +1, pullers resume
```
Ginger's Auto Download on/off state cannot be read through UI Automation, so the app tracks it itself; users must
start with Auto Download **off**.

## Getting started (developers)
```bash
git clone https://github.com/OWNER/ginger-task-puller.git
cd ginger-task-puller
pip install -r requirements.txt
python ginger_auto_bg.py          # run from source (Windows)
build_exe_bg.bat                  # build dist\GingerTaskPuller.exe
Create_Desktop_Shortcut.bat       # desktop icon
```

## Project structure
| Path | Purpose |
| --- | --- |
| `ginger_auto_bg.py` | The whole app (single file, simple to build) |
| `ginger_task_puller.ico` / `.png` | App icon (also embedded in the code) |
| `build_exe_bg.bat`, `Run_Ginger_BG.bat`, `Create_Desktop_Shortcut.bat` | Build / run / shortcut helpers |
| `tools/` | UI Automation probes used to study Ginger's behaviour |
| `.github/workflows/release.yml` | Builds the exe and publishes it to the public releases repo |
| `releases-repo/` | README + legal files copied into the public repo |
| `docs/GITHUB_SETUP.md` | Repo setup and release process |
| `TERMS_OF_USE.md`, `DISCLAIMER.md`, `PRIVACY.md`, `LICENSE` | Legal documents |

## Release process
1. Bump `APP_VERSION` in `ginger_auto_bg.py`, add a section to `CHANGELOG.md`.
2. `git commit -am "Release x.y.z"`, `git tag vx.y.z`, `git push origin main --tags`.
3. GitHub Actions builds the exe and publishes it (with `SHA256.txt`) to the public releases repo.

See [docs/GITHUB_SETUP.md](docs/GITHUB_SETUP.md) for the one-time setup.

## Developer notes
- Never commit `ginger_ids.json`, `ginger_history.json`, `ginger_error.log` or `feedback/` (Ginger IDs, task data).
- Do not assign `self._w` on a tkinter widget subclass; custom widget attributes use the `_gx_` prefix.
- `FEEDBACK_EMAIL` at the top of `ginger_auto_bg.py` ends up inside the public exe - use a team mailbox.
- The exe re-launches itself with `--uia-helper` for UI Automation work (separate process so a blocked Ginger dialog
  cannot freeze the app).

## Legal
Copyright (c) 2026 [OWNER NAME]. All rights reserved. This is **unofficial** software, not affiliated with
GingerBitmapPro. See [LICENSE](LICENSE), [TERMS_OF_USE.md](TERMS_OF_USE.md), [DISCLAIMER.md](DISCLAIMER.md) and
[PRIVACY.md](PRIVACY.md).
