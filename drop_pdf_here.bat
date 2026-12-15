@echo off
start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0desktop_convert.py" --in-place %*
