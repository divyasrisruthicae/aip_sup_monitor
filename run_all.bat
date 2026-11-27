@echo off
REM Double-click to run ALL countries (main + new) and send one combined email
cd /d %~dp0
call .venv\Scripts\activate
python run_all.py
pause