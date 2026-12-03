@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
echo === Tarama Donusturucu kurulumu ===
echo.

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY goto nopython

echo [1/4] Sanal ortam olusturuluyor...
if not exist ".venv\Scripts\python.exe" %PY% -m venv .venv
if errorlevel 1 goto fail

echo [2/4] Kutuphaneler kuruluyor...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail

echo [3/4] Tesseract-OCR kontrol ediliyor...
set "TESS="
where tesseract >nul 2>nul && set "TESS=1"
if exist "%ProgramFiles%\Tesseract-OCR\tesseract.exe" set "TESS=1"
if exist "%ProgramFiles(x86)%\Tesseract-OCR\tesseract.exe" set "TESS=1"
if defined TESS goto tessok
where winget >nul 2>nul
if errorlevel 1 goto notess
echo Tesseract winget ile kuruluyor...
winget install --id UB-Mannheim.TesseractOCR -e --accept-package-agreements --accept-source-agreements
goto tessok
:notess
echo [UYARI] Tesseract bulunamadi. Elle kurun: https://github.com/UB-Mannheim/tesseract/wiki
:tessok

echo [4/4] Turkce/Ingilizce dil verisi indiriliyor...
if not exist tessdata mkdir tessdata
for %%L in (tur eng) do if not exist "tessdata\%%L.traineddata" powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://github.com/tesseract-ocr/tessdata_fast/raw/main/%%L.traineddata' -OutFile 'tessdata\%%L.traineddata'"
if not exist "tessdata\tur.traineddata" echo [UYARI] Turkce dil verisi indirilemedi. Internet baglantisini kontrol edip setup.bat'i tekrar calistirin.

echo.
echo Kurulum tamam. Programi baslatmak icin run.bat dosyasina cift tiklayin.
pause
exit /b 0

:nopython
echo [HATA] Python bulunamadi. https://www.python.org/downloads/ adresinden kurun, kurulumda "Add python.exe to PATH" kutusunu isaretleyin ve setup.bat'i tekrar calistirin.
pause
exit /b 1

:fail
echo [HATA] Kurulum basarisiz oldu. Yukaridaki mesajlari kontrol edin.
pause
exit /b 1
