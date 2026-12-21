@echo off
setlocal
cd /d "%~dp0"

set CLOSE_CHROME=0
set OPEN_DASH=1
set STARTED_OLLAMA=0
for %%A in (%*) do (
    if /I "%%~A"=="--close-chrome" set CLOSE_CHROME=1
    if /I "%%~A"=="--no-open" set OPEN_DASH=0
)

echo [1/6] Checking folders and Python dependencies...
if not exist "resumes" mkdir "resumes"
python -c "import requests, docx" >nul 2>&1
if errorlevel 1 (
    python -m pip install -q -r requirements.txt
    if errorlevel 1 (
        echo [!] pip install failed. Make sure Python is in PATH.
        pause
        exit /b 1
    )
)

if "%CLOSE_CHROME%"=="1" (
    echo [2/6] Closing Chrome to free RAM...
    taskkill /IM chrome.exe /F >nul 2>&1
) else (
    echo [2/6] Keeping Chrome open...
)

echo [3/6] Starting Ollama and ensuring qwen2.5:3b is available...
tasklist /FI "IMAGENAME eq ollama.exe" | find /I "ollama.exe" >nul
if errorlevel 1 (
    start "" /MIN ollama serve
    set STARTED_OLLAMA=1
    timeout /t 4 /nobreak >nul
)
ollama list | find /I "qwen2.5:3b" >nul 2>&1
if errorlevel 1 (
    ollama pull qwen2.5:3b
    if errorlevel 1 (
        echo [!] Failed to pull qwen2.5:3b. Check internet or Ollama service.
        pause
        exit /b 1
    )
)

echo [4/6] Running job scan and resume matching...
set LLM_BACKEND=ollama
set OLLAMA_MODEL=qwen2.5:3b
set OLLAMA_KEEP_ALIVE=5m
python job_scanner_dashboard.py --scan
set SCAN_ERR=%ERRORLEVEL%

if "%STARTED_OLLAMA%"=="1" (
    echo [5/6] Stopping Ollama started by this script...
    taskkill /IM "ollama.exe" /F >nul 2>&1
    taskkill /IM "ollama app.exe" /F >nul 2>&1
) else (
    echo [5/6] Leaving existing Ollama process running...
)

if not "%SCAN_ERR%"=="0" (
    echo [!] Job scan failed with exit code %SCAN_ERR%. Skipping dashboard launch.
    pause
    exit /b %SCAN_ERR%
)

if "%OPEN_DASH%"=="1" (
    if exist "job_dashboard.html" (
        echo [6/6] Opening job_dashboard.html...
        start "" "job_dashboard.html"
    )
) else (
    echo [6/6] Done. Dashboard saved to job_dashboard.html.
)

endlocal
