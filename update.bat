@echo off
chcp 65001 >nul
setlocal
set PYTHONUTF8=1
cd /d "%~dp0"
rem Chay tay: nhap dup. Chay tu dong (TuDong\tu_dong.py): update.bat auto - khong pause, khong mo trinh duyet, khong clipboard.
set "AUTO="
if /i "%~1"=="auto" set "AUTO=1"
if defined AUTO set "GIT_TERMINAL_PROMPT=0"
if defined AUTO set "GCM_INTERACTIVE=never"
set "MSGARG="
if defined AUTO set "MSGARG=-Auto"
set "LINK=https://pvi-aviationdivision.github.io/dashboard_VST_BHMDM_PVI/"
echo.
echo  ==== Cap nhat dashboard BH Mot doi mot - Viettel Store ====
echo.
echo  [1/4] Doc file bao cao bhkh-*.xlsx trong thu muc BaoCao ...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build-data.ps1"
if errorlevel 1 (
  echo.
  echo  [LOI] khong doc duoc file bao cao. Kiem tra lai file xlsx.
  if not defined AUTO pause
  exit /b 1
)
echo.
echo  Doc bao cao thang cua Viettel Store - BaoCao\VST ...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build-vst.ps1"
if errorlevel 1 echo  [CANH BAO] Doc file VST bi loi - so lieu VST giu nhu lan truoc.
echo.
echo  [2/4] Tao tin nhan bao cao ...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\make-message.ps1" %MSGARG%
echo.
echo  [3/4] Trang gui Zalo mot cham (tin_nhan.html) - ma hoa tin nhan ...
set "PY="
if defined PYEXE if exist "%PYEXE%" set "PY="%PYEXE%""
if not defined PY py -c "import sys" >nul 2>nul && set "PY=py"
if not defined PY python -c "import sys" >nul 2>nul && set "PY=python"
if defined PY (
  %PY% "%~dp0scripts\tin_nhan_web.py"
  if errorlevel 1 echo  [CANH BAO] Trang Tin nhan khong cap nhat duoc.
) else (
  echo  [CANH BAO] Chua cai Python - bo qua trang Tin nhan.
)
echo.
echo  [4/4] Day len GitHub ...
where git >nul 2>nul
if errorlevel 1 (
  echo  [CANH BAO] Chua cai Git - bo qua buoc day len. Mo index.html de xem.
  goto done
)
if not exist ".git" (
  echo  [CANH BAO] Thu muc chua ket noi GitHub - hay chay setup-github.bat truoc.
  goto done
)
git add index.html data.js vst.js manifest.webmanifest assets scripts update.bat rebuild.bat setup-github.bat .gitignore README.md BaoCao/DOC-TRUOC.txt tin_nhan.html tin_nhan.webmanifest
if exist tin_nhan.enc.js git add tin_nhan.enc.js
git diff --cached --name-only | findstr /i /l "matkhau .xls tin_nhan.txt" >nul && (
  echo  [DUNG] Phat hien file khong duoc phep day len GitHub - khong push.
  git reset -q
  if not defined AUTO pause
  exit /b 1
)
git commit -m "Cap nhat so lieu %date% %time:~0,5%" >nul
if errorlevel 1 echo  Khong co thay doi moi de commit.
git push
if errorlevel 1 (
  echo  [LOI] khi push len GitHub. Kiem tra dang nhap / mang.
  if not defined AUTO pause
  exit /b 1
)
echo  Da day len GitHub. Trang se cap nhat sau khoang 1 phut.
echo  Dashboard: %LINK%
echo  Trang gui Zalo mot cham: %LINK%tin_nhan.html
:done
echo.
if defined AUTO exit /b 0
start "" "%~dp0index.html"
echo  Bam phim bat ky de dong cua so.
pause >nul
