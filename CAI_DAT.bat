@echo off
title Excel Studio - Cai dat
cd /d "%~dp0"
set "PY="
py -3.12 -c "pass" >nul 2>&1 && set "PY=py -3.12"
if not defined PY py -3.13 -c "pass" >nul 2>&1 && set "PY=py -3.13"
if not defined PY python -c "import sys; sys.exit(0 if (3,11)<=sys.version_info[:2]<=(3,13) else 1)" >nul 2>&1 && set "PY=python"
if not defined PY (
    echo [LOI] Can Python 3.12. Tai tai https://www.python.org/downloads/ roi chay lai file nay.
    pause
    exit /b 1
)
echo Dang cai thu vien, cho vai phut...
if not exist ".venv-desktop\Scripts\python.exe" %PY% -m venv .venv-desktop || goto :loi
".venv-desktop\Scripts\python.exe" -m pip install "mcp==2.4.0" openpyxl pywin32 pywebview || goto :loi
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Excel Studio.lnk'); $s.TargetPath=Join-Path (Get-Location) '.venv-desktop\Scripts\pythonw.exe'; $s.Arguments='desktop.py'; $s.WorkingDirectory=(Get-Location).Path; $s.Save()" || goto :loi
echo.
echo [OK] Xong. Bam dup icon "Excel Studio" ngoai Desktop de mo.
start "" ".venv-desktop\Scripts\pythonw.exe" desktop.py
pause
exit /b 0
:loi
echo.
echo [LOI] Cai dat that bai. Chup man hinh nay gui lai de xu ly.
pause
exit /b 1
