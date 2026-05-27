@echo off
setlocal
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller
python -m PyInstaller --onefile --windowed --name "재고조사대조프로그램" inventory_reconcile_app.py
echo.
echo Build complete. EXE location: dist\재고조사대조프로그램.exe
pause
