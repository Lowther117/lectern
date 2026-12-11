@echo off
setlocal EnableExtensions
cd /d "%~dp0"
rem run.bat - run Lectern from source on Windows. Double-click it.
rem First run finds (or installs) Python, makes .venv-win and installs PyMuPDF
rem (PDF pages) and the voices. Everything but PDFs opens without them.
set "VENV=%~dp0.venv-win"

if exist "%VENV%\Scripts\pythonw.exe" goto :run

echo First run - setting up (finds/installs Python, creates .venv-win, installs PyMuPDF + voices)...
set "PY="
for /f "usebackq delims=" %%P in (`powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ensure_python.ps1"`) do if /i "%%~xP"==".exe" set "PY=%%P"
if not defined PY (
    echo Could not find or install Python.
    pause
    exit /b 1
)
"%PY%" -m venv "%VENV%" || (pause & exit /b 1)
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip --only-binary :all: >nul 2>&1
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: --no-deps "pymupdf>=1.24,<3" || echo (PyMuPDF did not install - PDFs will not open; everything else works)
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: "miniaudio>=1.59,<2" || echo (miniaudio did not install - read aloud uses winsound; online voices off)
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: "kokoro-onnx>=0.4,<1" || echo (kokoro-onnx did not install - no offline neural voices)
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: "edge-tts>=7,<8" || echo (edge-tts did not install - no online voices)
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: "imageio-ffmpeg>=0.5.1,<1" || echo (imageio-ffmpeg did not install - Save as audiobook needs an ffmpeg of your own)

:run
rem Scanned PDFs are read with the OCR built into Windows (winrt packages).
rem Fetched once into a venv made before Lectern could do this; tried once only.
if exist "%VENV%\.ocr-tried" goto :start
"%VENV%\Scripts\python.exe" -c "import winrt.windows.media.ocr" >nul 2>&1 && goto :start
echo Fetching Windows OCR support for scanned PDFs (once)...
"%VENV%\Scripts\python.exe" -m pip install --only-binary :all: "winrt-runtime>=3.1,<5" winrt-Windows.Foundation winrt-Windows.Foundation.Collections winrt-Windows.Globalization winrt-Windows.Graphics.Imaging winrt-Windows.Media.Ocr winrt-Windows.Storage.Streams || echo (Windows OCR support did not install - scanned PDFs will not be read unless Tesseract is installed)
echo tried> "%VENV%\.ocr-tried"

:start
start "" "%VENV%\Scripts\pythonw.exe" "%~dp0lectern_app.py" %*
exit /b 0
