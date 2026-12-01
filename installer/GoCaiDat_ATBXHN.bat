@echo off
chcp 65001 >nul
cls
echo ==============================================================
echo   GO CAI DAT ADD-IN CHUAN HOA THE THUC VAN BAN - CUC ATBXHN
echo ==============================================================
set "DST=%APPDATA%\Microsoft\Word\STARTUP\ChuanHoa_ATBXHN.dotm"

tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    echo [!] Hay LUU bai va DONG het cua so Word, roi bam phim bat ky...
    pause >nul
)

if exist "%DST%" (
    del /F /Q "%DST%"
    if exist "%DST%" (
        echo [!] Chua xoa duoc ^(Word con mo^). Dong Word roi chay lai.
        pause
        exit /b 1
    )
    echo [+] Da go add-in.
) else (
    echo Add-in chua duoc cai tren may nay.
)
echo.
echo Thong tin co quan da luu ^(neu muon xoa^): chay lenh
echo   reg delete "HKCU\Software\VB and VBA Program Settings\ChuanHoaATBXHN" /f
pause
