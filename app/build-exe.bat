@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
set "APP=Lectern"
set "LOG=%~dp0build-win-log.txt"
set "VENV=%~dp0.venv-build"

echo ==== %APP% Windows build  %DATE% %TIME% ==== > "%LOG%"
echo.
echo  %APP% - Windows build
echo  (full log: app\build-win-log.txt)
echo.

echo [1/5] Finding or installing Python...
set "PY="
for /f "usebackq delims=" %%P in (`powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ensure_python.ps1"`) do if /i "%%~xP"==".exe" set "PY=%%P"
if not defined PY (
    echo Could not find or install Python. See app\build-win-log.txt.
    echo Could not find or install Python >> "%LOG%"
    goto :fail
)
echo       using %PY%
echo Python: %PY% >> "%LOG%"

echo [2/5] Creating build environment...
if exist "%VENV%\Scripts\python.exe" (
    "%VENV%\Scripts\python.exe" -c "import sys; sys.exit(0)" >nul 2>&1 || rmdir /s /q "%VENV%"
)
if not exist "%VENV%\Scripts\python.exe" (
    "%PY%" -m venv "%VENV%" >> "%LOG%" 2>&1 || goto :fail
)
set "VPY=%VENV%\Scripts\python.exe"
"%VPY%" -m pip install --upgrade pip --only-binary :all: >> "%LOG%" 2>&1

echo [3/5] Installing PyInstaller, PyMuPDF (PDF pages) and the voices...
"%VPY%" -m pip install --only-binary :all: "pyinstaller>=6.11,<7" >> "%LOG%" 2>&1 || goto :fail
rem Every package gets a floor (oldest tested) and a ceiling at the next major
rem version, so a new major is opted into after a test build rather than found
rem by a routine rebuild - PyMuPDF 2.0 broke two builds that way (Nov 2026).
rem PyMuPDF 2 asks pip for a layout add-on (its own ONNX models and runtime
rem bits). Loaded in the same process as kokoro-onnx's onnxruntime it dies
rem with an access violation - PyInstaller's dependency scan imports every
rem package in one child process, so the build failed with "Isolated
rem subprocess crashed while importing package 'kokoro_onnx'". Lectern only
rem renders pages and reads their text, which needs none of it. So: clear
rem what an earlier build left in the venv, install pymupdf on its own
rem (--no-deps), and remove the layout models that ship inside the pymupdf
rem folder (50 MB) so --collect-all pymupdf cannot pick them up.
rem onnxruntime itself stays - the voices need it.
"%VPY%" -m pip uninstall -y pymupdf pymupdf-layout pymupdf4llm networkx >> "%LOG%" 2>&1
"%VPY%" -m pip install --only-binary :all: --no-deps "pymupdf>=1.24,<3" >> "%LOG%" 2>&1 || echo       (PyMuPDF did not install - PDFs will not open; everything else works)
"%VPY%" -c "import importlib.util as u, os, shutil; s = u.find_spec('pymupdf'); s and shutil.rmtree(os.path.join(os.path.dirname(s.origin), 'layout'), ignore_errors=True)" >> "%LOG%" 2>&1
rem Read aloud: miniaudio = sound output + MP3 decode; kokoro-onnx = offline neural
rem voices (needs Python 3.10-3.13); edge-tts = Microsoft's online voices. All
rem optional - the app lists whatever installed, and the Windows voices always work.
"%VPY%" -m pip install --only-binary :all: "miniaudio>=1.59,<2" >> "%LOG%" 2>&1 || echo       (miniaudio did not install - read aloud uses winsound instead; online voices off)
"%VPY%" -m pip install --only-binary :all: "kokoro-onnx>=0.4,<1" >> "%LOG%" 2>&1 || echo       (kokoro-onnx did not install - no offline neural voices)
"%VPY%" -m pip install --only-binary :all: "edge-tts>=7,<8" >> "%LOG%" 2>&1 || echo       (edge-tts did not install - no online voices)
"%VPY%" -m pip install --only-binary :all: "imageio-ffmpeg>=0.5.1,<1" >> "%LOG%" 2>&1 || echo       (imageio-ffmpeg did not install - Save as audiobook will need ffmpeg on the computer)
rem Scanned PDFs: the OCR engine built into Windows, reached through the winrt
rem packages. They need a matching runtime, so capping the runtime pins the set.
rem Optional - without it a scan gets a warning.
"%VPY%" -m pip install --only-binary :all: "winrt-runtime>=3.1,<5" winrt-Windows.Foundation winrt-Windows.Foundation.Collections winrt-Windows.Globalization winrt-Windows.Graphics.Imaging winrt-Windows.Media.Ocr winrt-Windows.Storage.Streams >> "%LOG%" 2>&1 || echo       (Windows OCR support did not install - scanned PDFs will not be read unless Tesseract is installed)
set "EXTRA="
for /f "usebackq delims=" %%F in (`"%VPY%" build_flags.py`) do set "EXTRA=%%F"
echo       optional packages:
"%VPY%" build_flags.py --list
"%VPY%" build_flags.py --list >> "%LOG%"
rem Load the optional packages together once, the way the finished exe will.
rem A DLL clash between them kills the interpreter outright (exit code
rem -1073741819 / 0xC0000005) rather than raising, and inside PyInstaller
rem that only surfaces as "Isolated subprocess crashed".
"%VPY%" -c "import importlib, importlib.util; [importlib.import_module(m) for m in ('pymupdf','kokoro_onnx','edge_tts','miniaudio') if importlib.util.find_spec(m)]" >> "%LOG%" 2>&1
if errorlevel 1 (
    echo       ERROR: the optional packages crash when loaded together - see app\build-win-log.txt.
    echo       Delete .venv-build and run this again; if it persists, send the log.
    goto :fail
)
"%VPY%" -c "import kokoro_onnx" >nul 2>&1 || goto :build
echo       fetching the Kokoro voice files (about 140 MB, once, into %%LOCALAPPDATA%%\ReadAloud)...
"%VPY%" -c "import readaloud as r; print('      already there' if r.kokoro_models_present() else ('      ok' if r.download_kokoro_models(lambda d,t,n: None) else '      incomplete'))" || echo       (download failed - the app offers it again from its Voice list)

:build

echo [4/5] Building app\dist\%APP%.exe...
if exist "dist\%APP%.exe" del /q "dist\%APP%.exe"
"%VPY%" -m PyInstaller --noconfirm --clean --onefile --windowed --name "%APP%" ^
  --hidden-import lectern --hidden-import lectern_gui --hidden-import formats --hidden-import theme --hidden-import scrolling --hidden-import readaloud --hidden-import audiobook --hidden-import ocr ^
  --hidden-import tkinter --hidden-import tkinter.ttk --hidden-import tkinter.font ^
  --hidden-import zipfile --hidden-import xml.etree.ElementTree --hidden-import html.parser %EXTRA% ^
  lectern_app.py >> "%LOG%" 2>&1 || goto :fail

echo [5/5] Self-test...
if exist "dist\lectern-selftest.txt" del /q "dist\lectern-selftest.txt"
start "selftest" /wait "dist\%APP%.exe" selftest
echo selftest exit code: %ERRORLEVEL% >> "%LOG%"
set "RC=1"
if exist "dist\lectern-selftest.txt" (
    type "dist\lectern-selftest.txt"
    type "dist\lectern-selftest.txt" >> "%LOG%"
    findstr /C:"RESULT: OK" "dist\lectern-selftest.txt" >nul && set "RC=0"
) else (
    echo ^(no selftest output written^)
)
echo.
if not "%RC%"=="0" (
    echo PROBLEMS FOUND - see above and app\build-win-log.txt
    pause
    exit /b 1
)
echo Built: app\dist\%APP%.exe   (settings and the log are written beside the exe)
echo Build OK >> "%LOG%"
pause
exit /b 0

:fail
echo.
echo BUILD FAILED. Last lines of the log:
echo ----------------------------------------
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' -Tail 40"
echo ----------------------------------------
pause
exit /b 1
