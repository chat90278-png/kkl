@echo off
setlocal enabledelayedexpansion

REM KKL uygulamasini Windows .exe'ye cevirir (ikon/logo dahil).

cd /d "%~dp0"

echo [1/5] Python kontrol ediliyor...
where python >nul 2>&1
if errorlevel 1 (
  echo HATA: Python bulunamadi. Lutfen Python 3 kurup PATH'e ekleyin.
  exit /b 1
)

echo [2/5] Gerekli dosyalar kontrol ediliyor...
if not exist "main.py" (
  echo HATA: main.py bulunamadi.
  exit /b 1
)
if not exist "logo.png" (
  echo HATA: logo.png bulunamadi.
  exit /b 1
)
if not exist "app_icon.ico" (
  echo HATA: app_icon.ico bulunamadi.
  exit /b 1
)

echo [3/5] PyInstaller kuruluyor/guncelleniyor...
python -m pip install --upgrade pip pyinstaller
if errorlevel 1 (
  echo HATA: PyInstaller kurulumu basarisiz.
  exit /b 1
)

echo [4/5] Eski build klasorleri temizleniyor...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"

echo [5/5] EXE olusturuluyor...
python -m PyInstaller ^
  --noconfirm ^
  --windowed ^
  --name "KKL_Uretici" ^
  --icon "app_icon.ico" ^
  --add-data "logo.png;." ^
  --add-data "app_icon.ico;." ^
  "main.py"
if errorlevel 1 (
  echo HATA: EXE olusturma basarisiz.
  exit /b 1
)

echo.
echo BASARILI: Uygulama dist\KKL_Uretici klasorune olusturuldu.
echo Calistirilabilir dosya: dist\KKL_Uretici\KKL_Uretici.exe

exit /b 0
