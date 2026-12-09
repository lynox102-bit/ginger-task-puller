@echo off
REM Puts a "GingerBitmapPro Task Puller" icon on your Desktop.
REM Uses dist\GingerTaskPuller.exe (or GingerTaskPuller.exe next to this file) if it exists,
REM otherwise it starts ginger_auto_bg.py with pythonw.
cd /d "%~dp0"
set "HERE=%~dp0"
set "ICO=%HERE%ginger_task_puller.ico"
set "TARGET="
set "ARGS="
if exist "%HERE%dist\GingerTaskPuller.exe" set "TARGET=%HERE%dist\GingerTaskPuller.exe"
if not defined TARGET if exist "%HERE%GingerTaskPuller.exe" set "TARGET=%HERE%GingerTaskPuller.exe"
if not defined TARGET (
  for /f "delims=" %%P in ('where pythonw 2^>nul') do if not defined TARGET set "TARGET=%%P"
  set "ARGS=\"%HERE%ginger_auto_bg.py\""
)
if not defined TARGET (
  echo Could not find GingerTaskPuller.exe or pythonw. Build the exe first ^(build_exe_bg.bat^).
  pause
  exit /b 1
)
set "T=%TARGET%"
set "A=%ARGS%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'GingerBitmapPro Task Puller.lnk')); $s.TargetPath=$env:T; $s.Arguments=$env:A; $s.WorkingDirectory=$env:HERE; $s.IconLocation=$env:ICO; $s.Description='GingerBitmapPro Task Puller'; $s.Save()"
if errorlevel 1 (echo Could not create the shortcut. & pause & exit /b 1)
echo Desktop shortcut created: GingerBitmapPro Task Puller
pause
