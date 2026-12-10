@echo off
rem MAGLY STOK - sunucu bilgisayar kurulumu (bir kez calistirilir)
rem Sag tik > "Yonetici olarak calistir"
chcp 65001 >nul
title MAGLY STOK sunucu kurulumu
cd /d "%~dp0"

net session >nul 2>nul
if errorlevel 1 (
  echo.
  echo  Bu dosyayi SAG TIK ^> "Yonetici olarak calistir" ile acin.
  echo.
  pause
  goto :eof
)

echo.
echo  1/3  Guvenlik duvarinda 8780 portu aciliyor (diger bilgisayarlar baglanabilsin)...
netsh advfirewall firewall delete rule name="MAGLY STOK" >nul 2>nul
netsh advfirewall firewall add rule name="MAGLY STOK" dir=in action=allow protocol=TCP localport=8780 profile=private,domain >nul
if errorlevel 1 (echo      HATA: kural eklenemedi.) else (echo      Tamam.)

echo  2/3  Bilgisayar acilinca program kendiliginden baslasin...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Startup')+'\MAGLY STOK.lnk'); $s.TargetPath='%~dp0BASLAT.bat'; $s.Arguments='--tarayici-acma'; $s.WorkingDirectory='%~dp0'; $s.WindowStyle=7; $s.Save()"
if errorlevel 1 (echo      HATA: baslangic kisayolu olusturulamadi.) else (echo      Tamam.)

echo  3/3  Prize takiliyken bilgisayar uyku moduna gecmesin...
powercfg /change standby-timeout-ac 0
powercfg /change hibernate-timeout-ac 0
echo      Tamam.

echo.
echo  Ag ayari "Ozel" (Private) olmali. Kontrol: Ayarlar ^> Ag ve Internet ^> agin ozellikleri.
echo.
echo  Bu bilgisayarin adresleri (diger bilgisayarlarda tarayiciya bunu yazin):
powershell -NoProfile -Command "Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' } | ForEach-Object { '     http://' + $_.IPAddress + ':8780' }"
echo      http://%COMPUTERNAME%:8780
echo.
pause
