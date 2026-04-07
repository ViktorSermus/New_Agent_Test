@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Установка зависимостей при первом запуске...
pip install -r requirements.txt -q
echo.
echo Откройте в браузере: http://127.0.0.1:5000
echo Закройте это окно, чтобы остановить сервер.
echo.
python app.py
pause
