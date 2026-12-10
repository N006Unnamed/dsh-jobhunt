@echo off
chcp 65001 >nul
setlocal
set "PY=C:\Users\lenovo\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
cd /d "%~dp0"
echo ============================================
echo    Kaogong Job Scraper - dsh-jobhunt
echo ============================================
"%PY%" runner.py %*
echo.
echo Done. Press any key to close.
pause >nul
