@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\pythonw.exe" goto go
echo Once setup.bat dosyasini calistirin.
pause
exit /b 1
:go
start "" ".venv\Scripts\pythonw.exe" main.py
