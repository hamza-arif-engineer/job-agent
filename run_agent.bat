@echo off
setlocal

set PYTHON=C:\Users\pc\AppData\Local\Programs\Python\Python311\python.exe
set SCRIPT=C:\Users\pc\Documents\hightech\agentjob\job_agent.py
set OUTDIR=C:\Users\pc\Documents\hightech\agentjob
set STATUS=%OUTDIR%\run_status.json

cd /d %OUTDIR%

echo [%DATE% %TIME%] Starting job scraping agent...

%PYTHON% %SCRIPT% --cities Casablanca Rabat --country Morocco --pages 2 --days 14

if %ERRORLEVEL% == 0 (
    echo [%DATE% %TIME%] Script completed successfully.
    (
        echo {
        echo   "status": "success",
        echo   "exit_code": 0,
        echo   "timestamp": "%DATE% %TIME%",
        echo   "csv": "%OUTDIR%\job_results.csv",
        echo   "xlsx": "%OUTDIR%\job_results.xlsx"
        echo }
    ) > "%STATUS%"
) else (
    echo [%DATE% %TIME%] Script failed with exit code %ERRORLEVEL%.
    (
        echo {
        echo   "status": "failed",
        echo   "exit_code": %ERRORLEVEL%,
        echo   "timestamp": "%DATE% %TIME%"
        echo }
    ) > "%STATUS%"
)

endlocal
