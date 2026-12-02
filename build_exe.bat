@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==================================================
echo   DANG DONG GOI PhanTichUnT.exe TU excel.py ...
echo ==================================================
echo.

python -m PyInstaller --noconfirm --clean PhanTichUnT.spec
if errorlevel 1 (
    echo.
    echo [LOI] Dong goi that bai! Kiem tra lai loi o tren.
    pause
    exit /b 1
)

copy /Y "dist\PhanTichUnT.exe" "PhanTichUnT.exe" >nul
if errorlevel 1 (
    echo.
    echo [LOI] Khong ghi de duoc PhanTichUnT.exe.
    echo Hay dong PhanTichUnT.exe neu dang mo roi chay lai!
    pause
    exit /b 1
)

echo.
echo ==================================================
echo   HOAN TAT! Da cap nhat file: PhanTichUnT.exe
echo ==================================================
pause
