@echo off
REM Runs ONE region. Copy this file per region and change the name in quotes.
cd /d %~dp0
call .venv\Scripts\activate
python run_regions.py --region "Asia Pacific"
pause
