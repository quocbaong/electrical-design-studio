@echo off
setlocal
set "APP=%~dp0"
set "STUDIO_PYTHON=%APP%.venv-dev\Scripts\python.exe"
if not exist "%STUDIO_PYTHON%" (
    echo Thieu moi truong Python .venv-dev.
    echo Dung ban dong goi trong dist, hoac cai moi truong phat trien truoc.
    exit /b 1
)
cd /d "%APP%"
"%STUDIO_PYTHON%" desktop.py
exit /b %ERRORLEVEL%
