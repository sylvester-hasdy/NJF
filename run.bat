@echo off
setlocal
cd /d "%~dp0"

if not exist ".env" (
    echo File .env belum ditemukan.
    echo Salin .env.example menjadi .env dan isi API_TOKEN terlebih dahulu, atau jalankan:
    echo   python check_contracts.py -i input_contracts.xlsx --token "TOKEN_ANDA"
    pause
    exit /b 1
)

python check_contracts.py -i input_contracts.xlsx -o input_contracts_result.xlsx --save-responses-dir responses
pause

