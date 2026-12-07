@echo off
title Bina EXE - Sistem Automasi Dokumen PDF Ke Lejer v3.5.0 (Ocr2Lejer)
cd /d "%~dp0"

echo ========================================================
echo   MEMBINA FAIL EXE UNTUK VERSI 3.5.0 (Ocr2Lejer)
echo   Folder Kerja: %CD%
echo ========================================================
echo.

set "ENTRY_PY="
if exist "ocr2lejer_app_v3_5_0.py" set "ENTRY_PY=ocr2lejer_app_v3_5_0.py"
if not defined ENTRY_PY if exist "ocr2lejer_app_v3_4_0.py" set "ENTRY_PY=ocr2lejer_app_v3_4_0.py"
if not defined ENTRY_PY if exist "ocr2lejer_app_v3_3_3.py" set "ENTRY_PY=ocr2lejer_app_v3_3_3.py"
if not defined ENTRY_PY if exist "ocr2lejer_app_v3_3_2.py" set "ENTRY_PY=ocr2lejer_app_v3_3_2.py"
if not defined ENTRY_PY if exist "ocr2lejer_app_v3_3_1.py" set "ENTRY_PY=ocr2lejer_app_v3_3_1.py"
if not defined ENTRY_PY if exist "ocr2lejer_app_v3_3_0.py" set "ENTRY_PY=ocr2lejer_app_v3_3_0.py"

if not defined ENTRY_PY (
    echo [RALAT] Fail ocr2lejer_app_v3_5_0.py tidak dijumpai dalam folder ini!
    echo Sila pastikan fail sumber berada di %CD%.
    pause
    exit /b 1
)

echo [INFO] Fail sumber utama digunakan: %ENTRY_PY%
echo.

python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo [INFO] PyInstaller belum dipasang. Memasang PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo [RALAT] Gagal memasang PyInstaller. Sila periksa sambungan internet atau Python.
        pause
        exit /b 1
    )
)

set "TESS_FLAG="
if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
    set "TESS_FLAG=--add-data "C:\Program Files\Tesseract-OCR;Tesseract-OCR""
    echo [INFO] Tesseract OCR dikesan di C:\Program Files\Tesseract-OCR
) else (
    echo [PERHATIAN] Tesseract-OCR tidak dijumpai di lokasi lalai. EXE tetap dibina dan anda boleh pilih tesseract.exe melalui butang Tetapan OCR.
)

set "GIF_FLAG="
if exist "%CD%\CatRunning.gif" (
    set "GIF_FLAG=--add-data "%CD%\CatRunning.gif;.""
    echo [INFO] Animasi GIF CatRunning.gif dikesan dan akan disertakan.
) else (
    if exist "%CD%\BlueBearRunning.gif" (
        set "GIF_FLAG=--add-data "%CD%\BlueBearRunning.gif;.""
        echo [INFO] Animasi GIF BlueBearRunning.gif dikesan dan akan disertakan.
    )
)

set "EXCLUDE_FLAGS=--exclude-module pandas --exclude-module numpy --exclude-module scipy --exclude-module matplotlib --exclude-module pytest --exclude-module IPython"

echo.
echo [PROSES] Menjana Ocr2Lejer_v3.5.0.exe...
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "Ocr2Lejer_v3.5.0" %EXCLUDE_FLAGS% %TESS_FLAG% %GIF_FLAG% "%ENTRY_PY%"

if errorlevel 1 (
    echo.
    echo [RALAT] Proses binaan PyInstaller gagal. Sila semak mesej ralat di atas.
    pause
    exit /b 1
)

if exist "dist\Ocr2Lejer_v3.5.0.exe" (
    copy /y "dist\Ocr2Lejer_v3.5.0.exe" "%CD%\Ocr2Lejer_v3.5.0.exe" >nul
)

echo.
echo ========================================================
echo   BERJAYA! Fail EXE telah sedia di:
echo   %CD%\Ocr2Lejer_v3.5.0.exe
echo ========================================================
pause