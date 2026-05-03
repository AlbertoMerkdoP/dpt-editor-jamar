# Build script for Windows: creates venv, installs deps, runs PyInstaller
# Run from project root: .\build.ps1

python -m venv .venv
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt pyinstaller
.venv\Scripts\python.exe -m PyInstaller --onefile --noconfirm --console main.py

Write-Host "Build finished. Check the 'dist' folder for the executable."