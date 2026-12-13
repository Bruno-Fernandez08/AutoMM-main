@echo off
setlocal
pushd "%~dp0"
set "PYTHONIOENCODING=utf-8"
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 goto failure
)
".venv\Scripts\python.exe" -c "import yaml,jsonschema,psutil,pypdf" >nul 2>&1
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r scripts\requirements.txt
    if errorlevel 1 goto failure
)
if "%~1"=="" (
    ".venv\Scripts\python.exe" scripts\pipeline\paper_queue.py --watch
) else (
    ".venv\Scripts\python.exe" scripts\pipeline\paper_queue.py %*
)
set "CODE=%ERRORLEVEL%"
if "%~1"=="" if not "%CODE%"=="0" if not "%CODE%"=="130" pause
popd
endlocal & exit /b %CODE%
:failure
if "%~1"=="" pause
popd
endlocal & exit /b 1
