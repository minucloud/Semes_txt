@echo off
chcp 65001 > nul
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 exit /b 1
python -m unittest discover -s tests -p "test_parts_collect.py"
if errorlevel 1 exit /b 1
python -m PyInstaller --noconfirm --clean --onefile --windowed --name PartsCollector --collect-all tkinterdnd2 --add-data "coordinates.py;." parts_collect.py
if errorlevel 1 exit /b 1
echo Done: dist\PartsCollector.exe
pause
