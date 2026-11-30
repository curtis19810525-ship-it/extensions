@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY=python"
python --version >nul 2>&1
if errorlevel 1 set "PY=py -3"

if exist "%~dp0home_pipeline.py" (
  %PY% "%~dp0home_pipeline.py"
  if errorlevel 1 goto fail
)
if exist "%~dp0merge_daily_report.py" (
  %PY% "%~dp0merge_daily_report.py"
  if errorlevel 1 goto fail
)

set "IMP="
for /f "delims=" %%I in ('dir /s /b "%~dp0import_jiujiu_diary.py"') do (
  set "IMP=%%I"
  goto runimp
)
echo missing import_jiujiu_diary.py
goto fail

:runimp
%PY% "%IMP%"
if errorlevel 1 goto fail
echo diary import done
pause
exit /b 0

:fail
echo diary import failed
pause
exit /b 1
