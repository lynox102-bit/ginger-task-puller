@echo off
REM Builds a single GingerTaskPuller.exe with the Task Puller icon (run once; needs internet)
cd /d "%~dp0"
python -m pip install --upgrade pyinstaller pywinauto || goto :err
python -m PyInstaller --onefile --windowed --name GingerTaskPuller --icon ginger_task_puller.ico --collect-submodules pywinauto --collect-submodules comtypes ginger_auto_bg.py || goto :err
echo.
echo Done! Your exe is in the "dist" folder: dist\GingerTaskPuller.exe
echo Run Create_Desktop_Shortcut.bat to put the icon on your desktop.
pause
exit /b 0
:err
echo Build failed. Make sure Python is installed and "python" works in Command Prompt.
pause
