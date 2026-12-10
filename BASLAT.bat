@echo off
chcp 65001 >nul
title MAGLY STOK
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" baslat.py %*
    goto :eof
  )
  echo Python bulunamadi. https://www.python.org adresinden Python 3 kurun.
  pause
  goto :eof
)
python baslat.py %*
pause
