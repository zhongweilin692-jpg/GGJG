@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo OZON 改价工作台启动中... http://127.0.0.1:8765
python server.py
pause