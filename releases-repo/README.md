<div align="center">

# GingerBitmapPro Task Puller

**Pull tasks automatically, track your time per task, and export clean reports.**

[![Download](https://img.shields.io/badge/Download-latest%20release-4c6ef5?style=for-the-badge&logo=windows)](https://github.com/OWNER/ginger-task-puller-releases/releases/latest)
![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-blue)
![No install](https://img.shields.io/badge/install-none%20(single%20.exe)-success)

</div>

> **Unofficial tool.** Not affiliated with or endorsed by GingerBitmapPro. Using automation may be restricted by your
> employer or project - read the [Disclaimer](DISCLAIMER.md) and the [Usage Agreement](TERMS_OF_USE.md) before use.

## What it does
GingerBitmapPro Task Puller keeps pressing "Acquire New Task" for you, so you don't have to sit and click.
When a task is pulled it alerts you, then times the task from the moment its download finishes until you submit it.

## Features
- **Multiple Ginger IDs** - one row per ID, each with its own Start / Stop, or Start All / Stop All. **Detect IDs** adds the IDs of your open Ginger windows for you.
- **Runs in the background** - uses Ginger's own *Auto Download* so the Ginger window does not have to be in front
  (a classic Ctrl+D method is available as a fallback).
- **Team mode** - with 2+ IDs, when one ID pulls a task the others pause, and everyone resumes when Ginger's
  "Submiting" window appears.
- **Smart task timer** - starts only after the download window has closed, ignores false pulls, and pauses by itself
  if the Ginger window closes (Ginger sometimes closes on its own).
- **Task Tracker window** - live timer per ID, completed count, today's total and average; adjustable transparency
  and size; always-on-top; **Pause / Resume all pullers** button.
- **Excel report** - summary per ID plus every task with start, finish and time spent.
- **Alerts** - one gentle beep and an optional popup when a task is pulled.
- **Global hotkeys** (changeable) - `Ctrl+Alt+G` start all, `Ctrl+Alt+S` stop all, `Ctrl+Alt+T` show/hide the tracker.
- **Modern glass-style window** that scales (Ctrl + mouse wheel to zoom); settings are remembered.
- **Feedback button** - optionally include a log (with a clear notice and the option to hide your IDs).

## Download and first run
1. Go to **[Releases](https://github.com/OWNER/ginger-task-puller-releases/releases/latest)** and download `GingerTaskPuller.exe`.
2. Double-click it. No installation and no Python needed.
3. Windows may show *"Windows protected your PC"* because the app is not code-signed:
   click **More info -> Run anyway**.
4. *(Optional)* Check the download: in PowerShell run `Get-FileHash .\GingerTaskPuller.exe` and compare it with
   `SHA256.txt` from the same release.

**Requirements:** Windows 10 or 11 and GingerBitmapPro installed and signed in.

## Quick start
1. Open GingerBitmapPro and sign in with your ID(s).
2. Open the Task Puller. It fills in your Ginger ID(s) automatically on the first run; later use **Detect IDs**
   (reads `User:XXXXXXXX` from the Ginger window titles) or **+ Add ID** to type one.
3. In Ginger make sure **Auto Download is OFF** (the app cannot read its on/off state, so it starts from "off").
4. Press **Start** (or **Start All**). The app turns Ginger's Auto Download on in the background.
5. When a task is pulled you get an alert. Do the task and submit it as usual - the timer stops when the
   "Submiting" window appears and the pullers continue.
6. Open **Task Tracker** to see times and counts, and **Export Excel** to save a report.

## Frequently asked questions
**Do I need Python?** No. The `.exe` is self-contained.

**Why does Windows / my antivirus warn me?** The program is not code-signed. Download only from this page and verify
the SHA-256 checksum.

**"No Ginger window with this ID found".** Open Ginger and sign in first, and check that the ID matches the one in the
window title.

**The timer paused by itself.** The Ginger window was closed or hidden for a few seconds. It resumes when the window is
back. The Excel report shows the paused time.

**Where is my data?** In files next to the `.exe` (`ginger_ids.json`, `ginger_history.json`). See the
[Privacy Notice](PRIVACY.md). Nothing is sent anywhere unless you send feedback yourself.

**Is it safe for my account?** Automation may be against the rules of your employer or project.
You are responsible for checking. See the [Disclaimer](DISCLAIMER.md).

## Feedback and support
Use the **Feedback** button inside the app. You decide whether to include the activity log; a notice explains what it
may contain and **Preview** shows exactly what will be sent.

## Legal
- [Usage Agreement](TERMS_OF_USE.md)
- [Disclaimer](DISCLAIMER.md)
- [Privacy Notice](PRIVACY.md)

The source code is private. Copyright (c) 2026 [OWNER NAME]. All rights reserved.
