@echo off
chcp 65001 >nul
title MAPEG PDF Reader - Kurulum
color 0A

echo.
echo  =====================================================
echo     MAPEG PDF Reader - EXE Olusturucu
echo  =====================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo  [HATA] Python bulunamadi!
    echo  https://www.python.org/downloads/ adresinden Python 3.10+ indirin.
    echo  Kurulum sirasinda "Add Python to PATH" secenegini isaretleyin.
    pause
    exit /b 1
)

echo  [1/3] Gerekli kutuphaneler yukleniyor...
pip install pdfplumber openpyxl Pillow pymupdf tkinterdnd2 pyinstaller --quiet --upgrade
if errorlevel 1 (
    echo  [HATA] Kutuphane kurulumu basarisiz!
    pause
    exit /b 1
)
echo  OK Kutuphaneler hazir.
echo.

echo  [2/3] EXE dosyasi olusturuluyor (2-4 dakika surebilir)...

pyinstaller --onefile --noconsole --name "MAPEG_PDF_Reader" ^
    --hidden-import "tkinterdnd2" ^
    --hidden-import "fitz" ^
    --collect-all "fitz" ^
    --clean main.py

if errorlevel 1 (
    echo  [HATA] EXE olusturma basarisiz!
    pause
    exit /b 1
)

echo  [3/3] EXE kopyalaniyor...
if exist "dist\MAPEG_PDF_Reader.exe" (
    copy /Y "dist\MAPEG_PDF_Reader.exe" "MAPEG_PDF_Reader.exe" >nul
    echo.
    echo  =====================================================
    echo     BASARILI! MAPEG_PDF_Reader.exe hazir.
    echo  =====================================================
) else (
    echo  [HATA] dist\ klasorune bakin.
)
echo.
pause
