@echo off
setlocal
for /f "tokens=2 delims=:" %%A in ('chcp') do set "ORIGINAL_CODE_PAGE=%%A"
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHON_EXE=py"
set "PYTHON_ARGS=-3"
if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
    set "PYTHON_ARGS="
)
set "PYTHONPATH=%~dp0src"
set "READ_MESSAGE_SCRIPT=%~dp0src\start_project\get_pdf_from_msg.py"
set "PDF_HASH_SCRIPT=%~dp0src\start_project\get_pdf_hash.py"

if "%PYTHON_EXE%"=="py" (
    where py.exe >nul 2>nul
    if errorlevel 1 (
        echo Python 3 launcher not found.
        echo Install Python 3 for Windows and follow the setup instructions in README.md.
        pause
        exit /b 1
    )
)

if "%~1"=="" (
    echo Drag and drop an Outlook .msg or .eml file onto this batch file.
    pause
    exit /b 2
)

set "OUTPUT_FILE=%TEMP%\StartProject-%RANDOM%-%RANDOM%.log"
"%PYTHON_EXE%" %PYTHON_ARGS% -m start_project "%~1" > "%OUTPUT_FILE%" 2>&1
set "EXIT_CODE=%ERRORLEVEL%"
chcp 65001 >nul
type "%OUTPUT_FILE%"

if not "%EXIT_CODE%"=="0" (
    chcp %ORIGINAL_CODE_PAGE% >nul
    del "%OUTPUT_FILE%" >nul 2>nul
    pause
    exit /b %EXIT_CODE%
)

set "PROJECT_MESSAGE_PATH="
set "READ_MESSAGE_DATA_DEFAULT=yes"
set "OPEN_AFTER_PROCESSING=no"
set "OPEN_AFTER_PROCESSING_PATH="
for /f "usebackq tokens=1,* delims==" %%A in ("%OUTPUT_FILE%") do (
    if "%%A"=="PROJECT_MESSAGE_PATH" set "PROJECT_MESSAGE_PATH=%%B"
    if "%%A"=="READ_MESSAGE_DATA_DEFAULT" set "READ_MESSAGE_DATA_DEFAULT=%%B"
    if "%%A"=="OPEN_AFTER_PROCESSING" set "OPEN_AFTER_PROCESSING=%%B"
    if "%%A"=="OPEN_AFTER_PROCESSING_PATH" set "OPEN_AFTER_PROCESSING_PATH=%%B"
)
chcp %ORIGINAL_CODE_PAGE% >nul
del "%OUTPUT_FILE%" >nul 2>nul

if not defined PROJECT_MESSAGE_PATH (
    echo Could not determine the project message path.
    pause
    exit /b 1
)

if /i "%READ_MESSAGE_DATA_DEFAULT%"=="no" (
    set "READ_MESSAGE_CHOICE="
    set /p "READ_MESSAGE_CHOICE=Read data from the message now? [y/N]: "
    if not defined READ_MESSAGE_CHOICE set "READ_MESSAGE_CHOICE=no"
) else (
    set "READ_MESSAGE_CHOICE="
    set /p "READ_MESSAGE_CHOICE=Read data from the message now? [Y/n]: "
    if not defined READ_MESSAGE_CHOICE set "READ_MESSAGE_CHOICE=yes"
)

if /i "%READ_MESSAGE_CHOICE%"=="yes" goto process_message
if /i "%READ_MESSAGE_CHOICE%"=="y" goto process_message
goto finished

:process_message
"%PYTHON_EXE%" %PYTHON_ARGS% "%READ_MESSAGE_SCRIPT%" "%PROJECT_MESSAGE_PATH%"
set "READ_EXIT_CODE=%ERRORLEVEL%"
if not "%READ_EXIT_CODE%"=="0" (
    echo Message data processing failed with exit code %READ_EXIT_CODE%.
    pause
    exit /b %READ_EXIT_CODE%
)

for %%I in ("%PROJECT_MESSAGE_PATH%") do set "PROJECT_MESSAGE_DIR=%%~dpI"
set "PROJECT_MESSAGE_DIR=%PROJECT_MESSAGE_DIR:~0,-1%"
set "HASH_CHOICE="
set /p "HASH_CHOICE=Run a PDF file hash check on the downloaded files? [y/N]: "
if /i not "%HASH_CHOICE%"=="y" if /i not "%HASH_CHOICE%"=="yes" goto finished

"%PYTHON_EXE%" %PYTHON_ARGS% "%PDF_HASH_SCRIPT%" "%PROJECT_MESSAGE_DIR%" --verbose
set "HASH_EXIT_CODE=%ERRORLEVEL%"
if not "%HASH_EXIT_CODE%"=="0" (
    echo PDF file hash check failed with exit code %HASH_EXIT_CODE%.
    pause
    exit /b %HASH_EXIT_CODE%
)

:finished
if /i "%OPEN_AFTER_PROCESSING%"=="yes" if defined OPEN_AFTER_PROCESSING_PATH start "" "%OPEN_AFTER_PROCESSING_PATH%"
exit /b 0
