@echo off
REM Builds dist\EInvoiceGenerator.exe WITH the custom icon  (run this ON WINDOWS, from this folder)
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --name EInvoiceGenerator ^
  --icon assets\app_icon.ico ^
  --add-data "assets;assets" ^
  --hidden-import websocket ^
  --collect-all customtkinter run_app.py
echo.
echo Done. Your program is in the "dist" folder: EInvoiceGenerator.exe
echo (If Explorer still shows the old icon, press F5 or restart Explorer - Windows caches icons.)
pause
