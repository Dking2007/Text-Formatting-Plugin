@echo off
rem Chep add-in vao thu muc Startup cua Word va bao nhung thu lam tab khong hien.
rem Chi doc registry, khong sua cai dat nao cua Word.
setlocal DisableDelayedExpansion
title Cai ND30
set "GOC=%~dp0"
set "KHO=%APPDATA%\Microsoft\Word\STARTUP"
set "MAU=%APPDATA%\Microsoft\Templates"
set "WORD="
set "RIENG="
set "TAT="

echo.
echo  CAI ADD-IN ND30
echo  ---------------
if not exist "%GOC%ND30.dotm" goto chua_giai_nen
if not exist "%GOC%ND30-khung\" goto chua_giai_nen

:cho_dong
set "CHAY="
for /f "delims=" %%a in ('tasklist /fi "imagename eq WINWORD.EXE" 2^>nul ^| findstr /i "WINWORD.EXE"') do set "CHAY=1"
if not defined CHAY goto tim_word
echo  [!] Word dang mo, co the dang chay ngam.
echo      Luu van ban, dong het cua so Word roi bam mot phim.
echo      Muon thoi thi dong cua so nay.
pause >nul
goto cho_dong

:tim_word
for %%k in (HKLM HKCU) do for /f "delims=" %%a in ('reg query "%%k\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe" 2^>nul ^| findstr "REG_"') do set "WORD=1"
for %%v in (14.0 15.0 16.0) do (
  for /f "tokens=2,*" %%a in ('reg query "HKCU\Software\Microsoft\Office\%%v\Word\Options" /v STARTUP-PATH 2^>nul ^| findstr /i "STARTUP-PATH"') do if not "%%b"=="" set "RIENG=%%b"
  for /f "delims=" %%a in ('reg query "HKCU\Software\Microsoft\Office\%%v\Word\Resiliency\DisabledItems" 2^>nul ^| findstr "REG_BINARY"') do set "TAT=1"
)
if defined RIENG call set "KHO=%RIENG%"
if "%KHO:~-1%"=="\" set "KHO=%KHO:~0,-1%"

if not exist "%KHO%\" md "%KHO%"
copy /y "%GOC%ND30.dotm" "%KHO%\ND30.dotm" >nul || goto loi_chep
xcopy "%GOC%ND30-khung\rieng" "%KHO%\ND30-khung\rieng" /e /i /y /q >nul || goto loi_chep
rem Khung chung vao thu muc Templates, noi Word tin cay san
if not exist "%MAU%\" md "%MAU%"
copy /y "%GOC%ND30-khung\ND30-*.dotx" "%MAU%\" >nul || goto loi_chep
fc /b "%GOC%ND30.dotm" "%KHO%\ND30.dotm" >nul || goto loi_chep
echo  [OK] Da chep vao: %KHO%
echo  [OK] Da chep khung vao: %MAU%
rem Bo doc anh chi co trong goi day du
set "DOC=%LOCALAPPDATA%\ND30-docanh"
if not exist "%GOC%ND30-docanh\" goto xong_doc
set "KHO=%DOC%"
xcopy "%GOC%ND30-docanh" "%DOC%" /e /i /y /q >nul || goto loi_chep
fc /b "%GOC%ND30-docanh\DocAnh.exe" "%DOC%\DocAnh.exe" >nul || goto loi_chep
echo  [OK] Da chep bo doc anh vao: %DOC%
"%DOC%\DocAnh.exe" --loi-tat && echo  [OK] Da dat bieu tuong doc anh len man hinh nen || echo  [!] Chua dat duoc bieu tuong. Mo thang file DocAnh.exe trong thu muc tren.
:xong_doc

if not defined WORD (
  echo.
  echo  [!] KHONG THAY MICROSOFT WORD tren may nay.
  echo      Neu ban mo van ban bang WPS Office thi tab The thuc khong hien,
  echo      vi ND30 chi chay trong Microsoft Word tren Windows.
)
if defined RIENG (
  echo.
  echo  [!] Word tren may nay dung thu muc Startup rieng.
  echo      Neu tab hien ma bam nut khong chay, hoi nguoi quan tri ve Trusted Locations.
)
if defined TAT (
  echo.
  echo  [!] Word dang tat mot add-in hoac file sau lan loi truoc.
  echo      Vao File, Options, Add-ins. O Manage chon Disabled Items, bam Go.
  echo      Neu thay ND30 thi chon no, bam Enable roi mo lai Word.
)
echo.
echo  Tiep theo: mo Microsoft Word, tim tab "The thuc" sau tab Review / Xem lai.
echo  Khong thay thi vao File, Options, Add-ins, tim ND30.dotm trong danh sach
echo  roi gui anh chup man hinh do cung cua so nay tai trang GitHub cua ND30.
echo.
pause
exit /b 0

:chua_giai_nen
echo  [LOI] Khong thay ND30.dotm hoac thu muc ND30-khung canh file nay.
echo        Bam chuot phai vao ND30.zip, chon Extract All / Giai nen tat ca,
echo        roi chay lai file nay trong thu muc vua giai nen.
echo.
pause
exit /b 1

:loi_chep
echo  [LOI] Khong chep duoc vao: %KHO%
echo        Dong het Word roi chay lai. May co quan co the chan, hay hoi bo phan CNTT.
echo.
pause
exit /b 1
