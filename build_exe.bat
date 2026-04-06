@echo off
setlocal

REM Gerekli paketleri kur
python -m pip install --upgrade pip
pip install -r requirements.txt

REM EXE dosyasini olustur
pyinstaller --onefile --windowed --name HaliciStokElektrifikasyon main.py

echo.
echo Basarili! EXE dosyasi burada:
echo %CD%\dist\HaliciStokElektrifikasyon.exe
