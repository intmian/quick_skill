@echo off
setlocal
cd /d "%~dp0"
python -m pip install -r packaging\requirements.txt || exit /b 1
python packaging\windows.py || exit /b 1
echo Built dist\QuickSkill-Windows-x64.zip
endlocal
