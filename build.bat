@echo off
echo Сборка QR Excel Processor...

REM Обновление pip
python -m pip install --upgrade pip

REM Установка необходимых пакетов
pip install setuptools wheel
pip install PyQt5 openpyxl Pillow numpy opencv-python pyzbar
pip install pyinstaller

REM Сборка
pyinstaller --onefile --windowed --name="QR_Excel_Processor" qr_processor_fixed.py

echo Готово! EXE файл в папке dist
pause