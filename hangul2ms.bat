@echo off
setlocal enabledelayedexpansion

set "PYTHON_EXE=D:\hangul2ms\.venv\Scripts\python.exe"
set "IMPORT_PY=D:\hangul2ms\hwp_to_docx.py"
set "SAVE_PY=D:\hangul2ms\docx_to_hwp.py"

if not exist "%PYTHON_EXE%" (
    echo [ERROR] Python environment not found at %PYTHON_EXE%
    pause
    exit /b 1
)

if "%~1"=="" (
    echo =======================================================================
    echo          Hangul (.hwp) ^<--^> Microsoft Word Extension
    echo =======================================================================
    echo.
    echo Usage:
    echo   hangul2ms.bat "document.hwp"                    (Open/Import in Word)
    echo   hangul2ms.bat --to-hwp "document.docx"          (Save Word to HWP)
    echo   hangul2ms.bat --batch "C:\folder\path"          (Batch convert)
    echo.
    echo =======================================================================
    pause
    exit /b 0
)

if "%~1"=="--to-hwp" (
    shift
    "%PYTHON_EXE%" "%SAVE_PY%" "%~1" "%~2"
    exit /b %ERRORLEVEL%
)

if "%~1"=="--no-word" (
    shift
    "%PYTHON_EXE%" "%IMPORT_PY%" "%~1"
    exit /b %ERRORLEVEL%
)

if "%~1"=="--batch" (
    shift
    "%PYTHON_EXE%" "%IMPORT_PY%" --batch "%~1"
    exit /b %ERRORLEVEL%
)

:: Default: Import and open in Microsoft Word
"%PYTHON_EXE%" "%IMPORT_PY%" --open-in-word "%~1"
exit /b %ERRORLEVEL%
