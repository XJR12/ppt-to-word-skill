@echo off
setlocal
if defined PPT_PYTHON goto explicit
py -3 -c "import sys;sys.exit(sys.version_info[:2]<(3,10))" >nul 2>&1
if not errorlevel 1 goto launcher
python -c "import sys;sys.exit(sys.version_info[:2]<(3,10))" >nul 2>&1
if errorlevel 1 goto missing
set "PPT_PYTHON=python"
:explicit
"%PPT_PYTHON%" -B -X utf8 "%~dp0pipeline.py" %*
exit /b %errorlevel%
:launcher
py -3 -B -X utf8 "%~dp0pipeline.py" %*
exit /b %errorlevel%
:missing
echo Python 3.10+ required. Set PPT_PYTHON to the full interpreter path.
exit /b 2
