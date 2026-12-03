@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -m venv .venv
  if errorlevel 1 goto :error
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :error
".venv\Scripts\python.exe" main.py
pause
exit /b 0
:error
echo Co loi khi cai dat hoac chay ung dung. Kiem tra Python 3.10+ va ket noi mang de cai thu vien.
pause
exit /b 1
