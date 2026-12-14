@echo off
rem Build USB_Package\ISLA_Inventory.exe from source.
rem --uac-admin: Windows asks for administrator rights every time the exe starts
rem (needed for monitor serials and full hardware info).
rem Needs: pip install pyinstaller
cd /d "%~dp0"
python -m PyInstaller --noconfirm --onefile --windowed --uac-admin ^
  --name ISLA_Inventory --paths app ^
  --distpath USB_Package --workpath build --specpath build ^
  main.py
if errorlevel 1 (echo BUILD FAILED & exit /b 1)
echo Built USB_Package\ISLA_Inventory.exe
