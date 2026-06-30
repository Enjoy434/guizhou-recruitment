@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PYTHONUNBUFFERED=1
echo ===== %date% %time% START ===== >> guizhou_recruitment.log
python -u guizhou_recruitment.py >> guizhou_recruitment.log 2>&1
echo ===== %date% %time% EXIT_CODE=%ERRORLEVEL% ===== >> guizhou_recruitment.log
