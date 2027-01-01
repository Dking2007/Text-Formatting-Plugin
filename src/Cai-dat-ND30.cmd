@echo off
rem Chep add-in vao thu muc Startup cua Word va bao nhung thu lam tab khong hien.
rem Khai bao trong registry cua rieng nguoi dung: muc go cai dat, va khung doc anh neu la goi day du. Khong sua cai dat nao san co cua Word.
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
rem De san file go va ghi vao danh sach ung dung cua Windows. Buoc nay hong thi add-in van dung duoc.
set "GO=%LOCALAPPDATA%\ND30\Go-cai-dat-ND30.cmd"
set "HONG="
if not exist "%LOCALAPPDATA%\ND30\" md "%LOCALAPPDATA%\ND30"
copy /y "%GOC%Go-cai-dat-ND30.cmd" "%GO%" >nul 2>nul || set "HONG=1"
set "A=HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\ND30"
if not defined HONG (
  call :ghi "%A%" UninstallString "cmd.exe /c \"\"%GO%\"\""
  call :ghi "%A%" DisplayName "ND30 - Add-in the thuc van ban cho Word"
  call :ghi "%A%" DisplayVersion "0.0.0"
  call :ghi "%A%" Publisher "ND30, ma nguon mo"
  reg add "%A%" /v NoModify /t REG_DWORD /d 1 /f >nul 2>nul
  reg add "%A%" /v NoRepair /t REG_DWORD /d 1 /f >nul 2>nul
)
if defined HONG (echo  [!] Chua ghi duoc muc go vao Windows. Muon go thi chay Go-cai-dat-ND30.cmd canh file nay.) else echo  [OK] Muon go: Settings, Apps, tim ND30, hoac chay Go-cai-dat-ND30.cmd
rem Bo doc anh chi co trong goi day du
set "DOC=%LOCALAPPDATA%\ND30-docanh"
if not exist "%GOC%ND30-docanh\" goto xong_doc
set "KHO=%DOC%"
xcopy "%GOC%ND30-docanh" "%DOC%" /e /i /y /q >nul || goto loi_chep
rem Ban truoc co kem libcurl va cac thu vien cua no, nay khong dung nua
for %%f in (libssh2-1 libidn2-0 libpsl-5 libunistring-5 libintl-8 libbrotlidec libbrotlicommon) do if exist "%DOC%\tesseract\%%f.dll" del "%DOC%\tesseract\%%f.dll"
rem File tai tu mang bi danh dau, Word se khong nap. Ghi lai file nay de bo dau, roi so tung byte voi ban goc.
copy /b /y "%GOC%ND30-docanh\ND30.DocAnh.dll"+nul "%DOC%\ND30.DocAnh.dll" >nul || goto loi_chep
fc /b "%GOC%ND30-docanh\ND30.DocAnh.dll" "%DOC%\ND30.DocAnh.dll" >nul || goto loi_chep
rem Khai bao khung doc anh voi Word, chi cho nguoi dung nay. LoadBehavior 0: Word chi nap khi bam nut.
:khai_bao
set "HONG="
for %%k in ("HKCU\Software\Classes" "HKCU\Software\Classes\Wow6432Node") do (
  call :khai %%k {6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3001} ND30.DocAnh NoiVoiWord
  call :khai %%k {6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3002} ND30.KhungDocAnh KhungDocAnh
)
set "A=HKCU\Software\Microsoft\Office\Word\Addins\ND30.DocAnh"
call :ghi "%A%" FriendlyName "ND30 - Anh thanh van ban"
call :ghi "%A%" Description "Doc anh va PDF scan thanh van ban, ngay tren may"
reg add "%A%" /v LoadBehavior /t REG_DWORD /d 0 /f >nul 2>nul || call :hong "%A%"
if not defined HONG (
  echo  [OK] Da dat khung doc anh vao Word: tab The thuc, nut Anh thanh van ban
  goto da_khai
)
echo.
echo  [!] Windows tu choi nhung muc ghi [TU CHOI] o tren, nut Anh thanh van ban chua dung duoc.
echo      Cac nut khac van dung binh thuong. Neu phan mem diet virus dang hoi, doc ky roi tu quyet dinh.
echo      May co quan thi hoi bo phan CNTT, dung tat phan mem diet virus.
set "LAI="
set /p "LAI= Go L roi Enter de thu khai bao lai, chi Enter de bo qua: "
if defined LAI set "LAI=%LAI:"=%"
if /i "%LAI%"=="L" goto khai_bao
:da_khai
rem Ban 0.12.0 dung chuong trinh rieng va bieu tuong tren man hinh nen, nay khong can nua
if exist "%DOC%\DocAnh.exe" (
  del "%DOC%\DocAnh.exe"
  for %%d in ("%USERPROFILE%\Desktop" "%OneDrive%\Desktop") do for %%f in ("%%~d\*.lnk") do findstr /l /c:"ND30-docanh\DocAnh.exe" <"%%f" >nul 2>nul && del "%%f"
)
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

rem %1 goc, %2 ma so, %3 ten goi, %4 ten lop
:khai
call :ghi "%~1\%3\CLSID" "" "%2"
call :ghi "%~1\CLSID\%2" "" "%3"
call :ghi "%~1\CLSID\%2\ProgId" "" "%3"
set "I=%~1\CLSID\%2\InprocServer32"
call :ghi "%I%" "" "mscoree.dll"
call :ghi "%I%" ThreadingModel "Both"
call :ghi "%I%" Class "%4"
call :ghi "%I%" Assembly "ND30.DocAnh, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
call :ghi "%I%" RuntimeVersion "v4.0.30319"
call :ghi "%I%" CodeBase "file:///%DOC:\=/%/ND30.DocAnh.dll"
exit /b 0

rem %1 khoa, %2 ten gia tri, rong la gia tri mac dinh, %3 chu
:ghi
if "%~2"=="" (reg add "%~1" /ve /d %3 /f >nul 2>nul || call :hong "%~1") else reg add "%~1" /v %2 /d %3 /f >nul 2>nul || call :hong "%~1"
exit /b 0

:hong
echo  [TU CHOI] %~1
set "HONG=1"
exit /b 0
