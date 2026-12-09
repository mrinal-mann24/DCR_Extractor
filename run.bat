@echo off
REM Usage: run.bat "D:\path\to\DCR 06.11.26 TO 12.11.26"
if "%~1"=="" (echo Drag the DCR folder onto this file, or pass the folder path & pause & exit /b)
python -m pip install -q -r "%~dp0requirements.txt"
python "%~dp0dcr_extract.py" "%~1"
pause
