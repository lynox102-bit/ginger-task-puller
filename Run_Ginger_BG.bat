@echo off
cd /d "%~dp0"
python -m pip install pywinauto >nul 2>nul
where pythonw >nul 2>nul && (start "" pythonw ginger_auto_bg.py) || (python ginger_auto_bg.py & pause)
