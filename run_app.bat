@echo off
REM Double-click to start the DCR Extractor web app. It opens in your browser.
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
python app.py
pause
