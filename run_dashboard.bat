@echo off
title BlinkIT Grocery Sales Analysis Dashboard
echo Starting pure-Python BlinkIT Dashboard on http://127.0.0.1:8501 ...
python "%~dp0dashboard_server.py" 8501
pause
