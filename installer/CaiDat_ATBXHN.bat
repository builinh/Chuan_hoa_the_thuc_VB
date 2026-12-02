@echo off
chcp 65001 >nul
cls
echo ==============================================================
echo   CAI DAT ADD-IN CHUAN HOA THE THUC VAN BAN - CUC ATBXHN
echo   (Nghi dinh 30/2020/ND-CP)
echo ==============================================================
echo.
set "SRC=%~dp0ChuanHoa_ATBXHN.dotm"
set "DST=%APPDATA%\Microsoft\Word\STARTUP"

if not exist "%SRC%" (
    echo [!] Khong tim thay ChuanHoa_ATBXHN.dotm canh file cai dat.
    echo     Hay giai nen ^(Extract All^) toan bo file .zip roi chay lai.
    pause
    exit /b 1
)

:: Word dang mo thi file add-in bi khoa - nho nguoi dung luu va dong Word
set "LAN=0"
:KIEMTRA
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    if "%LAN%"=="3" goto TIEP
    set /a LAN+=1
    echo [!] Microsoft Word dang mo. Hay LUU bai va DONG het cua so Word,
    echo     roi bam phim bat ky de tiep tuc...
    pause >nul
    goto KIEMTRA
)
:TIEP

if not exist "%DST%" mkdir "%DST%" 2>nul
copy /Y "%SRC%" "%DST%\ChuanHoa_ATBXHN.dotm" >nul 2>&1
if errorlevel 1 (
    echo [!] Khong chep duoc add-in ^(Word con mo, hoac phan mem diet virus dang giu file^).
    pause
    exit /b 1
)

echo [+] Da cai dat: %DST%\ChuanHoa_ATBXHN.dotm
echo.
echo Mo lai Microsoft Word: co them tab "CUC ATBXHN" va nut
echo "Chuan hoa the thuc" o tab Home.
echo Khong can mo truc tiep file .dotm.
echo ==============================================================
pause
exit /b 0
