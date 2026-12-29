@echo off
cd /d "%~dp0"
python -m pip install pywin32 pypdf || goto fine
python merge.py --install
:fine
pause
