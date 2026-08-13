@echo off
setlocal EnableDelayedExpansion

REM ===========================================================
REM   Popdata Unicon Mahalla - PROFESSIONAL BUILD
REM   Windows 8 / 10 / 11 compatible
REM   (c) 2026 SysOne Digital Solutions
REM ===========================================================

REM --- Skript joylashgan papkaga o'tish ---
cd /d "%~dp0"

title Popdata Unicon - Build System

echo.
echo  ==========================================================
echo       POPDATA UNICON MAHALLA - BUILD SYSTEM
echo       Professional EXE Generator
echo       Windows 8 / 10 / 11 Compatible
echo  ==========================================================
echo.

REM ===========================================================
REM  [STEP 0] Python topish
REM ===========================================================
set "PYEXE="

REM 1) Loyiha papkasida portable python bor-yo'qligi
if exist "%~dp0python-embed\python.exe" (
    set "PYEXE=%~dp0python-embed\python.exe"
    echo [OK] Portable Python topildi.
    goto HAVE_PYTHON
)

REM 2) Standart o'rnatish yo'llari
for %%P in (
    "C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python311\python.exe"
    "C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python312\python.exe"
    "C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python310\python.exe"
    "C:\Python311\python.exe"
    "C:\Python312\python.exe"
    "C:\Python310\python.exe"
) do (
    if exist %%P (
        set "PYEXE=%%~P"
        echo [OK] Python topildi: %%~P
        goto HAVE_PYTHON
    )
)

REM 3) PATH orqali qidirish
where python >nul 2>&1
if %errorlevel% equ 0 (
    for /f "tokens=*" %%i in ('where python 2^>nul') do (
        set "PYEXE=%%i"
        echo [OK] Python PATH'dan topildi: %%i
        goto HAVE_PYTHON
    )
)

where py >nul 2>&1
if %errorlevel% equ 0 (
    set "PYEXE=py"
    echo [OK] Python Launcher topildi.
    goto HAVE_PYTHON
)

REM Python topilmadi
echo.
echo  [XATO] Python topilmadi!
echo.
echo  Quyidagilardan birini bajaring:
echo    1. python.org saytidan Python 3.10-3.12 o'rnating
echo    2. O'rnatishda 'Add Python to PATH' belgilang
echo    3. Yoki loyiha papkasida 'python 3.13.14.exe' ni ishga tushiring
echo.
pause
exit /b 1

:HAVE_PYTHON
echo.
"%PYEXE%" --version
echo.

REM ===========================================================
REM  [STEP 1] pip va kutubxonalar
REM ===========================================================
echo [1/4] pip yangilanmoqda...
"%PYEXE%" -m pip install --upgrade pip --quiet 2>nul
if %errorlevel% neq 0 (
    echo [!] pip yangilanmadi - davom ettirilmoqda...
)

echo [2/4] Kutubxonalar o'rnatilmoqda...
"%PYEXE%" -m pip install --upgrade pyinstaller selenium pandas openpyxl pynput colorama --quiet
if %errorlevel% neq 0 (
    echo [XATO] Kutubxona o'rnatishda muammo. Internet bor-yo'qligini tekshiring.
    pause
    exit /b 1
)
echo [OK] Barcha kutubxonalar tayyor.
echo.

REM ===========================================================
REM  [STEP 2] Eski build qoldiqlarini tozalash
REM ===========================================================
echo [3/4] Eski build tozalanmoqda...
if exist build rmdir /s /q build 2>nul
if exist dist rmdir /s /q dist 2>nul
if exist __pycache__ rmdir /s /q __pycache__ 2>nul
echo [OK] Tozalandi.
echo.

REM ===========================================================
REM  [STEP 3] PyInstaller Build
REM ===========================================================
echo [4/4] BUILD BOSHLANDI...
echo ----------------------------------------------------------
echo.

REM Spec fayl orqali build (barcha sozlamalar ichida)
"%PYEXE%" -m PyInstaller --noconfirm --clean --log-level WARN "PopUnicon.spec"

if %errorlevel% neq 0 (
    echo.
    echo  ==========================================================
    echo    [XATO] BUILD MUVAFFAQIYATSIZ!
    echo    Yuqoridagi xabar batafsil ko'rsatilgan.
    echo  ==========================================================
    echo.
    pause
    exit /b 1
)

REM ===========================================================
REM  [STEP 4] Natija tekshiruvi
REM ===========================================================
echo.
set "EXE_FILE=dist\Popdata Unicon Mahalla.exe"

if not exist "%EXE_FILE%" (
    echo [XATO] EXE fayl topilmadi: %EXE_FILE%
    echo Spec faylda nomi o'zgartirilgan bo'lishi mumkin.
    pause
    exit /b 1
)

REM Fayl hajmini olish
for %%A in ("%EXE_FILE%") do set "EXE_SIZE=%%~zA"
set /a "EXE_MB=%EXE_SIZE% / 1048576"

echo.
echo  ==========================================================
echo                                                            
echo      BUILD MUVAFFAQIYATLI YAKUNLANDI!                     
echo                                                            
echo      Fayl:  dist\Popdata Unicon Mahalla.exe               
echo      Hajm:  ~%EXE_MB% MB                                    
echo                                                            
echo      Foydalanish:                                         
echo        1. dist papkasiga ro'yhat.xlsx ni qo'ying            
echo        2. EXE faylni ishga tushiring                        
echo        3. Google Chrome o'rnatilgan bo'lsin                 
echo                                                            
echo      Moslik: Windows 8 / 10 / 11                         
echo                                                            
echo  ==========================================================
echo.

REM dist papkasini ochish
explorer.exe "dist"

echo Build vaqti: %date% %time%
echo.
pause
