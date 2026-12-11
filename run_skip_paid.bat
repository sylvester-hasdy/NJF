@echo off
setlocal
cd /d "%~dp0"

if "%~1"=="" (
    python check_skip_paid.py -i "3.check.xlsx" -o "3.check_skip_result.xlsx" --json-output "3.check_skip_result.json"
) else (
    python check_skip_paid.py -c %*
)
pause
