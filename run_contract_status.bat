@echo off
setlocal
cd /d "%~dp0"

if "%~1"=="" (
    python check_contract_status.py -i "check_status_kontrak.xlsx" -o "check_status_kontrak_status_result.xlsx" --json-output "check_status_kontrak_status_result.json"
) else (
    python check_contract_status.py -c %*
)
pause
