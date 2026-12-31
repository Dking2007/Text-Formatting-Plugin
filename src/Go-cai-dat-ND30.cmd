@echo off
rem Go ND30: chi xoa thu bo cai da chep va khai bao. Mau tu luu, khung rieng va cai dat rieng thi giu, tru khi nguoi dung go XOA.
setlocal DisableDelayedExpansion
title Go ND30
cd /d "%SystemRoot%"
set "MAU=%APPDATA%\Microsoft\Templates"
set "KHO=%APPDATA%\Microsoft\Word\STARTUP"
set "DOC=%LOCALAPPDATA%\ND30-docanh"
set "NHO=%LOCALAPPDATA%\ND30"
set "CAIDAT=HKCU\Software\VB and VBA Program Settings\ND30-AddIn"
set "MUCGO=HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\ND30"
set "RIENG="
set "CUA="
set "SOT="

echo.
echo  GO ADD-IN ND30
echo  --------------
if not defined APPDATA goto thieu
if not defined LOCALAPPDATA goto thieu

:cho_dong
set "CHAY="
for /f "delims=" %%a in ('tasklist /fi "imagename eq WINWORD.EXE" 2^>nul ^| findstr /i "WINWORD.EXE"') do set "CHAY=1"
if not defined CHAY goto tim
echo  [!] Word dang mo, co the dang chay ngam.
echo      Luu van ban, dong het cua so Word roi bam mot phim.
echo      Muon thoi thi dong cua so nay, chua co gi bi xoa.
pause >nul
goto cho_dong

:tim
for %%v in (14.0 15.0 16.0) do (
  for /f "tokens=2,*" %%a in ('reg query "HKCU\Software\Microsoft\Office\%%v\Word\Options" /v STARTUP-PATH 2^>nul ^| findstr /i "STARTUP-PATH"') do if not "%%b"=="" set "RIENG=%%b"
)
if defined RIENG call set "RIENG=%RIENG%"
if not defined RIENG set "RIENG=%KHO%"
if "%RIENG:~-1%"=="\" set "RIENG=%RIENG:~0,-1%"

if exist "%MAU%\ND30mau-*.dotx" set "CUA=1"
for %%d in ("%KHO%" "%RIENG%") do if exist "%%~d\ND30-khung\rieng\*.dotx" set "CUA=1"
reg query "%CAIDAT%" >nul 2>nul && set "CUA=1"
set "TRALOI="
if not defined CUA goto xoa
echo  May nay co thu do ban tu luu: Mau cua toi, bo chuan, tu dien,
echo  ten don vi hoac khung rieng. Giu lai thi cai lai ND30 la co ngay.
echo.
echo  Bam Enter de GIU. Go XOA roi Enter de xoa het, khong lay lai duoc.
set /p "TRALOI= > "
if defined TRALOI set "TRALOI=%TRALOI:"=%"

:xoa
for %%d in ("%KHO%" "%RIENG%") do (
  if exist "%%~d\ND30.dotm" del /f /q "%%~d\ND30.dotm"
  if exist "%%~d\ND30.dotm" call :sot "%%~d\ND30.dotm"
  if exist "%%~d\ND30-khung\rieng\DOC-TRUOC.txt" del /q "%%~d\ND30-khung\rieng\DOC-TRUOC.txt"
  if /i "%TRALOI%"=="XOA" if exist "%%~d\ND30-khung\rieng\*.dotx" del /q "%%~d\ND30-khung\rieng\*.dotx"
  rem Ban cu chep khung vao hai thu muc nay. rd khong co /s nen thu muc con file la thi giu nguyen.
  for %%k in (dang hanh-chinh) do if exist "%%~d\ND30-khung\%%k\*.dotx" del /q "%%~d\ND30-khung\%%k\*.dotx"
  for %%k in (dang hanh-chinh rieng) do rd "%%~d\ND30-khung\%%k" 2>nul
  rd "%%~d\ND30-khung" 2>nul
)
for %%k in (dang hanh-chinh) do (
  if exist "%MAU%\ND30-%%k-*.dotx" del /f /q "%MAU%\ND30-%%k-*.dotx"
  if exist "%MAU%\ND30-%%k-*.dotx" call :sot "%MAU%\ND30-%%k-*.dotx"
)
if exist "%DOC%\" rd /s /q "%DOC%"
if exist "%DOC%\" call :sot "%DOC%"
for %%d in ("%USERPROFILE%\Desktop" "%OneDrive%\Desktop") do for %%f in ("%%~d\*.lnk") do findstr /l /c:"ND30-docanh\DocAnh.exe" <"%%f" >nul 2>nul && del "%%f"

for %%k in ("HKCU\Software\Classes" "HKCU\Software\Classes\Wow6432Node") do (
  call :go_khoa "%%~k\ND30.DocAnh"
  call :go_khoa "%%~k\ND30.KhungDocAnh"
  call :go_khoa "%%~k\CLSID\{6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3001}"
  call :go_khoa "%%~k\CLSID\{6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3002}"
)
call :go_khoa "HKCU\Software\Microsoft\Office\Word\Addins\ND30.DocAnh"
if /i "%TRALOI%"=="XOA" (
  if exist "%MAU%\ND30mau-*.dotx" del /q "%MAU%\ND30mau-*.dotx"
  if exist "%MAU%\ND30mau-*.dotx" call :sot "%MAU%\ND30mau-*.dotx"
  call :go_khoa "%CAIDAT%"
)

echo.
if defined SOT (
  echo  [!] CHUA GO HET. Khong xoa duoc nhung muc ghi [SOT] o tren.
  echo      Dong Word roi chay lai file nay. May co quan co the chan, hay hoi bo phan CNTT.
  echo.
  pause
  exit /b 1
)
call :go_khoa "%MUCGO%"
echo  [OK] Da go ND30 khoi may.
if defined CUA if /i "%TRALOI%"=="XOA" (echo  [OK] Da xoa ca mau, khung rieng va cai dat cua ban.) else echo  [OK] Da giu mau, khung rieng va cai dat cua ban.
echo.
pause
rem Ban luu cua chinh file nay nam trong NHO. Thoat khoi file truoc roi moi xoa, neu khong cmd bao loi.
(goto) 2>nul & if exist "%NHO%\Go-cai-dat-ND30.cmd" (del /q "%NHO%\Go-cai-dat-ND30.cmd" & rd "%NHO%")

:thieu
echo  [LOI] Khong tim thay thu muc cua tai khoan Windows nay. Chua xoa gi.
echo.
pause
exit /b 1

:go_khoa
reg query "%~1" >nul 2>nul || exit /b 0
reg delete "%~1" /f >nul 2>nul
reg query "%~1" >nul 2>nul && call :sot "%~1"
exit /b 0

:sot
echo  [SOT] %~1
set "SOT=1"
exit /b 0
