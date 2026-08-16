@echo off
rem Build launcher: delegates to build_exe.py (Python handles UTF-8
rem names correctly; kept ASCII-only so cmd parses this file fine).
cd /d "%~dp0"
python build_exe.py
if errorlevel 1 pause
